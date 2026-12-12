//! WordSplitter for the desktop.
//!
//! ```text
//! WordSplitter                              open the window
//! WordSplitter FILE.docx                    print the pages of a document
//! WordSplitter FILE.docx A B [FILE1 FILE2]  split without a window
//! WordSplitter --web OUT.html               write the browser version
//! WordSplitter --serve                      print the address, open nothing
//! ```

#![cfg_attr(not(test), windows_subsystem = "windows")]

mod desktop;
mod files;
mod server;
mod settings;
#[cfg(windows)]
mod word;

use std::path::Path;
use std::sync::Arc;
use std::sync::atomic::{AtomicBool, Ordering::SeqCst};

use serde_json::json;

#[macro_export]
macro_rules! log {
    ($($part:tt)*) => { $crate::settings::write_log(&format!($($part)*)) };
}

/// A flag one thread sets to stop the work of another.
#[derive(Default, Clone)]
pub struct Cancel(Arc<AtomicBool>);

impl Cancel {
    pub fn set(&self) {
        self.0.store(true, SeqCst);
    }

    pub fn is_set(&self) -> bool {
        self.0.load(SeqCst)
    }
}

/// Ends the program after Word has left.
pub fn leave(code: i32) -> ! {
    #[cfg(windows)]
    word::wait_until_closed();
    std::process::exit(code)
}

fn main() {
    std::panic::set_hook(Box::new(|info| log!("Internal error: {info}")));
    let args: Vec<String> = std::env::args_os()
        .skip(1)
        .map(|arg| arg.to_string_lossy().into_owned())
        .collect();
    let args: Vec<&str> = args.iter().map(String::as_str).collect();
    if !args.is_empty() {
        attach_console();
    }
    let result = match args[..] {
        [] | ["--serve"] => {
            log!(
                "WordSplitter {} on {}",
                env!("CARGO_PKG_VERSION"),
                std::env::consts::OS
            );
            files::sweep();
            server::run(args.is_empty()).map_err(|e| e.to_string())
        }
        ["--web", target] => std::fs::write(target, server::PAGE).map_err(|e| e.to_string()),
        ["--version" | "-V"] => {
            println!("WordSplitter {}", env!("CARGO_PKG_VERSION"));
            Ok(())
        }
        [file] if !file.starts_with('-') => split(file, None),
        [file, a, b] => split(file, Some([a, b, "Part 1", "Part 2"])),
        [file, a, b, one, two] => split(file, Some([a, b, one, two])),
        _ => Err(
            "usage: WordSplitter [FILE.docx [A B [FILE1 FILE2]]] | --web OUT.html | --serve".into(),
        ),
    };
    if let Err(why) = &result {
        eprintln!("{why}");
    }
    leave(result.is_err() as i32)
}

/// The command line: the same steps as the window, with JSON as the answer.
fn split(file: &str, request: Option<[&str; 4]>) -> Result<(), String> {
    let job = files::Job::open(Path::new(file), &Cancel::default()).map_err(|e| e.to_string())?;
    let mut job = job.expect("nobody can cancel here");
    println!("{}", job.describe());
    if let Some([a, b, one, two]) = request {
        let request = json!({ "a": a, "b": b, "one": one, "two": two });
        println!("{}", job.split(&request).map_err(|e| e.to_string())?);
    }
    Ok(())
}

/// A Windows program without a console can still write to the one it was
/// started from.
fn attach_console() {
    #[cfg(windows)]
    unsafe {
        use windows::Win32::System::Console::{ATTACH_PARENT_PROCESS, AttachConsole};
        let _ = AttachConsole(ATTACH_PARENT_PROCESS);
    }
}
