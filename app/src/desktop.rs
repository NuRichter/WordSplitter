//! The few things every desktop does in its own way: file dialogs, the trash,
//! showing a file, and opening the window.
//!
//! macOS and Linux are served by programs that ship with them, so the binary
//! needs no desktop library. `Err` from a dialog means there is none. The page
//! then uses the file picker of the browser.

use std::path::{Path, PathBuf};
use std::process::{Command, Stdio};

/// `Ok(None)` means the user closed the dialog.
pub type Picked = Result<Option<PathBuf>, String>;

pub use system::{open_window, pick_file, pick_folder, show};

/// Moves the original to the trash. Returns "recycled", "deleted" or "failed".
pub fn remove(path: &Path) -> &'static str {
    let result = system::remove(path);
    if path.exists() { "failed" } else { result }
}

#[cfg(not(windows))]
fn run(program: &str, args: &[&str]) -> std::io::Result<std::process::Output> {
    Command::new(program)
        .args(args)
        .stdin(Stdio::null())
        .output()
}

fn start(program: &str, args: &[&str]) -> bool {
    let quiet = || Stdio::null();
    Command::new(program)
        .args(args)
        .stdin(quiet())
        .stdout(quiet())
        .stderr(quiet())
        .spawn()
        .is_ok()
}

#[cfg(not(windows))]
fn path_from(output: std::process::Output) -> Option<PathBuf> {
    let text = String::from_utf8_lossy(&output.stdout);
    let path = text.trim_end_matches(['\n', '\r']);
    (output.status.success() && !path.is_empty()).then(|| path.into())
}

#[cfg(windows)]
mod system {
    use super::*;
    use windows::Win32::Foundation::ERROR_CANCELLED;
    use windows::Win32::Storage::FileSystem::GetDriveTypeW;
    use windows::Win32::System::Com::*;
    use windows::Win32::System::Registry::*;
    use windows::Win32::UI::HiDpi::{
        DPI_AWARENESS_CONTEXT_PER_MONITOR_AWARE_V2, SetProcessDpiAwarenessContext,
    };
    use windows::Win32::UI::Shell::Common::COMDLG_FILTERSPEC;
    use windows::Win32::UI::Shell::*;
    use windows::Win32::UI::WindowsAndMessaging::GetForegroundWindow;
    use windows::core::{HSTRING, PCWSTR, w};

    const DRIVE_FIXED: u32 = 3;

    pub fn pick_file(title: &str, kind: &str, folder: Option<&Path>) -> Picked {
        let name = HSTRING::from(kind);
        let filter = [COMDLG_FILTERSPEC {
            pszName: PCWSTR(name.as_ptr()),
            pszSpec: w!("*.docx"),
        }];
        pick(title, folder, FOS_FILEMUSTEXIST, &filter)
    }

    pub fn pick_folder(title: &str, folder: Option<&Path>) -> Picked {
        pick(title, folder, FOS_PICKFOLDERS, &[])
    }

    fn pick(
        title: &str,
        folder: Option<&Path>,
        extra: FILEOPENDIALOGOPTIONS,
        filter: &[COMDLG_FILTERSPEC],
    ) -> Picked {
        unsafe {
            // Without this Windows enlarges the dialog like a blurry picture.
            let _ = SetProcessDpiAwarenessContext(DPI_AWARENESS_CONTEXT_PER_MONITOR_AWARE_V2);
            let _ = CoInitializeEx(None, COINIT_APARTMENTTHREADED);
            let result = (|| -> windows::core::Result<PathBuf> {
                let dialog: IFileOpenDialog =
                    CoCreateInstance(&FileOpenDialog, None, CLSCTX_INPROC_SERVER)?;
                dialog.SetOptions(FOS_FORCEFILESYSTEM | FOS_DONTADDTORECENT | extra)?;
                dialog.SetTitle(&HSTRING::from(title))?;
                if !filter.is_empty() {
                    dialog.SetFileTypes(filter)?;
                }
                if let Some(folder) = folder.filter(|f| f.is_dir()) {
                    let item: IShellItem =
                        SHCreateItemFromParsingName(&HSTRING::from(folder), None)?;
                    dialog.SetFolder(&item)?;
                }
                // The browser window in front becomes the owner, so the dialog
                // opens on top of it.
                dialog.Show(Some(GetForegroundWindow()))?;
                let name = dialog.GetResult()?.GetDisplayName(SIGDN_FILESYSPATH)?;
                let path = PathBuf::from(name.to_string().unwrap_or_default());
                CoTaskMemFree(Some(name.0.cast()));
                Ok(path)
            })();
            CoUninitialize();
            match result {
                Ok(path) => Ok(Some(path)),
                Err(error) if error.code() == ERROR_CANCELLED.to_hresult() => Ok(None),
                Err(error) => Err(windows::core::Error::to_string(&error)),
            }
        }
    }

    /// The folder a drive letter made with `subst` or a junction stands for.
    /// Windows deletes files there for good, although the drive looks fixed.
    fn real_place(path: &Path) -> Option<PathBuf> {
        let folder = std::fs::canonicalize(path.parent()?).ok()?;
        let folder = folder.to_str()?.strip_prefix(r"\\?\")?;
        (!folder.starts_with("UNC")).then(|| Path::new(folder).join(path.file_name().unwrap()))
    }

    pub fn remove(path: &Path) -> &'static str {
        let real = real_place(path);
        let path = real.as_deref().unwrap_or(path);
        // Only fixed drives have a Recycle Bin. The question the user answered
        // says that files on other drives are deleted for good.
        let root: PathBuf = path.components().take(2).collect();
        if unsafe { GetDriveTypeW(&HSTRING::from(root.as_path())) } != DRIVE_FIXED {
            return if std::fs::remove_file(path).is_ok() {
                "deleted"
            } else {
                "failed"
            };
        }
        let mut name: Vec<u16> = HSTRING::from(path).to_vec();
        name.extend([0, 0]);
        let mut operation = SHFILEOPSTRUCTW {
            wFunc: FO_DELETE,
            pFrom: PCWSTR(name.as_ptr()),
            // The last one lets Windows ask before it deletes for good, for
            // example because the Recycle Bin is turned off.
            fFlags: (FOF_ALLOWUNDO
                | FOF_NOCONFIRMATION
                | FOF_NOERRORUI
                | FOF_SILENT
                | FOF_WANTNUKEWARNING)
                .0 as u16,
            ..Default::default()
        };
        let code = unsafe { SHFileOperationW(&mut operation) };
        if code == 0 && !operation.fAnyOperationsAborted.as_bool() {
            "recycled"
        } else {
            "failed"
        }
    }

    pub fn show(path: &Path) {
        use std::os::windows::process::CommandExt;
        // Explorer reads its command line in its own way, so it is passed raw.
        let _ = Command::new("explorer.exe")
            .raw_arg(format!("/select,\"{}\"", path.display()))
            .spawn();
    }

    /// Edge and Chrome can show a page as a plain window without tabs.
    pub fn open_window(url: &str) -> bool {
        for browser in ["msedge.exe", "chrome.exe"] {
            let key = HSTRING::from(format!(
                r"SOFTWARE\Microsoft\Windows\CurrentVersion\App Paths\{browser}"
            ));
            let mut path = [0u16; 1024];
            for root in [HKEY_LOCAL_MACHINE, HKEY_CURRENT_USER] {
                let mut size = size_of_val(&path) as u32;
                let buffer = Some(path.as_mut_ptr().cast());
                let found = unsafe {
                    RegGetValueW(
                        root,
                        &key,
                        PCWSTR::null(),
                        RRF_RT_REG_SZ,
                        None,
                        buffer,
                        Some(&mut size),
                    )
                };
                if found.is_ok() {
                    let path =
                        String::from_utf16_lossy(&path[..(size as usize / 2).saturating_sub(1)]);
                    if start(
                        path.trim_matches('"'),
                        &[&format!("--app={url}"), "--window-size=720,830"],
                    ) {
                        return true;
                    }
                }
            }
        }
        start("rundll32.exe", &["url.dll,FileProtocolHandler", url])
    }
}

#[cfg(target_os = "macos")]
mod system {
    use super::*;

    const DOCX: &str = "org.openxmlformats.wordprocessingml.document";

    /// Runs AppleScript. Texts are passed as arguments, never as code.
    fn script(lines: &[&str], args: &[&str]) -> Picked {
        let mut all = vec!["-e", "on run argv"];
        for line in lines {
            all.extend(["-e", line]);
        }
        all.extend(["-e", "end run"]);
        all.extend(args);
        let output = run("osascript", &all).map_err(|e| e.to_string())?;
        let error = String::from_utf8_lossy(&output.stderr).into_owned();
        if output.status.success() || error.contains("-128") {
            Ok(path_from(output))
        } else {
            Err(error)
        }
    }

    pub fn pick_file(title: &str, _kind: &str, folder: Option<&Path>) -> Picked {
        let folder = folder
            .filter(|f| f.is_dir())
            .unwrap_or(Path::new("/"))
            .to_string_lossy();
        let choose = format!(
            "return POSIX path of (choose file with prompt (item 1 of argv) of type {{\"{DOCX}\"}} \
             default location (POSIX file (item 2 of argv)))"
        );
        script(&["activate", &choose], &[title, &folder])
    }

    pub fn pick_folder(title: &str, folder: Option<&Path>) -> Picked {
        let folder = folder
            .filter(|f| f.is_dir())
            .unwrap_or(Path::new("/"))
            .to_string_lossy();
        let choose = "return POSIX path of (choose folder with prompt (item 1 of argv) \
                      default location (POSIX file (item 2 of argv)))";
        script(&["activate", choose], &[title, &folder])
    }

    pub fn remove(path: &Path) -> &'static str {
        // Finder has an `item` of its own, so the argument is read outside.
        let lines = [
            "set original to POSIX file (item 1 of argv) as alias",
            "tell application \"Finder\" to delete original",
        ];
        if script(&lines, &[&path.to_string_lossy()]).is_ok() {
            "recycled"
        } else {
            "failed"
        }
    }

    pub fn show(path: &Path) {
        start("open", &["-R", &path.to_string_lossy()]);
    }

    pub fn open_window(url: &str) -> bool {
        for browser in [
            "Google Chrome",
            "Microsoft Edge",
            "Brave Browser",
            "Chromium",
        ] {
            if Path::new(&format!("/Applications/{browser}.app")).exists() {
                return start(
                    "open",
                    &[
                        "-na",
                        browser,
                        "--args",
                        &format!("--app={url}"),
                        "--window-size=720,830",
                    ],
                );
            }
        }
        start("open", &[url])
    }
}

/// Linux, the BSDs, and every other system with a freedesktop.org desktop.
#[cfg(not(any(windows, target_os = "macos")))]
mod system {
    use super::*;

    /// Tries each dialog program. Exit code 1 means the user said no.
    fn ask(programs: &[(&str, Vec<String>)]) -> Picked {
        for (program, args) in programs {
            let args: Vec<&str> = args.iter().map(String::as_str).collect();
            if let Ok(output) = run(program, &args)
                && matches!(output.status.code(), Some(0 | 1))
            {
                return Ok(path_from(output));
            }
        }
        Err("no dialog program found (zenity or kdialog)".into())
    }

    fn begin_at(folder: Option<&Path>) -> String {
        let home = std::env::var("HOME").unwrap_or_else(|_| "/".into());
        let folder = folder
            .filter(|f| f.is_dir())
            .map_or(home, |f| f.to_string_lossy().into_owned());
        folder.trim_end_matches('/').to_string() + "/"
    }

    pub fn pick_file(title: &str, kind: &str, folder: Option<&Path>) -> Picked {
        let (title, folder) = (format!("--title={title}"), begin_at(folder));
        ask(&[
            (
                "zenity",
                vec![
                    "--file-selection".into(),
                    title.clone(),
                    format!("--filename={folder}"),
                    format!("--file-filter={kind} | *.docx *.DOCX"),
                ],
            ),
            (
                "kdialog",
                vec![
                    title,
                    "--getopenfilename".into(),
                    folder,
                    format!("*.docx *.DOCX | {kind}"),
                ],
            ),
        ])
    }

    pub fn pick_folder(title: &str, folder: Option<&Path>) -> Picked {
        let (title, folder) = (format!("--title={title}"), begin_at(folder));
        ask(&[
            (
                "zenity",
                vec![
                    "--file-selection".into(),
                    "--directory".into(),
                    title.clone(),
                    format!("--filename={folder}"),
                ],
            ),
            (
                "kdialog",
                vec![title, "--getexistingdirectory".into(), folder],
            ),
        ])
    }

    /// Without a trash the file stays. Deleting for good is not what was asked.
    pub fn remove(path: &Path) -> &'static str {
        let path = path.to_string_lossy();
        let done = run("gio", &["trash", "--", &path]).is_ok_and(|o| o.status.success())
            || run("kioclient", &["move", &path, "trash:/"]).is_ok_and(|o| o.status.success());
        if done { "recycled" } else { "failed" }
    }

    pub fn show(path: &Path) {
        if let Some(folder) = path.parent() {
            start("xdg-open", &[&folder.to_string_lossy()]);
        }
    }

    pub fn open_window(url: &str) -> bool {
        if std::env::var_os("DISPLAY").is_none() && std::env::var_os("WAYLAND_DISPLAY").is_none() {
            return false;
        }
        let app = format!("--app={url}");
        let browsers = [
            "google-chrome",
            "google-chrome-stable",
            "chromium",
            "chromium-browser",
            "microsoft-edge",
            "brave-browser",
        ];
        browsers
            .iter()
            .any(|browser| start(browser, &[&app, "--window-size=720,830"]))
            || start("xdg-open", &[url])
    }
}
