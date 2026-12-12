//! One document from selection to result, with every file operation around it.

use std::fs::{self, File};
use std::io::Write;
use std::path::{Path, PathBuf};
use std::sync::atomic::{AtomicU32, Ordering};
use std::time::{Duration, SystemTime};

use serde_json::{Value, json};
use wordsplitter_core::{Docx, Error, Result, rules};

#[cfg(windows)]
use crate::word;
use crate::{Cancel, desktop, log};

/// Word for Windows cannot open longer paths, even where the system can.
const WORD_MAX_PATH: usize = 255;

/// Size and time of a file. A different stamp means a different version.
type Stamp = (u64, Option<SystemTime>);

pub struct Job {
    pub source: PathBuf,
    stamp: Stamp,
    document: Docx,
    /// Microsoft Word itself counted the pages just now.
    by_word: bool,
}

fn stamp(path: &Path) -> Result<Stamp> {
    let info = fs::metadata(path).map_err(read_error)?;
    if !info.is_file() {
        return Err(Error::new("err.not_a_file"));
    }
    Ok((info.len(), info.modified().ok()))
}

fn read_error(error: std::io::Error) -> Error {
    let key = match error.kind() {
        std::io::ErrorKind::NotFound => "err.not_found",
        std::io::ErrorKind::PermissionDenied => "err.in_use",
        _ if error.raw_os_error() == Some(32) && cfg!(windows) => "err.in_use", // sharing violation
        _ => "err.read_failed",
    };
    Error::new(key).detail(error)
}

/// Reads one consistent version, even if another program is saving right now.
fn read_stable(path: &Path) -> Result<(Vec<u8>, Stamp)> {
    for _ in 0..3 {
        let before = stamp(path)?;
        let bytes = fs::read(path).map_err(read_error)?;
        if stamp(path)? == before && bytes.len() as u64 == before.0 {
            return Ok((bytes, before));
        }
    }
    Err(Error::new("err.source_changed"))
}

impl Job {
    /// Reads a document and finds its pages. `Ok(None)` means cancelled.
    pub fn open(path: &Path, cancel: &Cancel) -> Result<Option<Job>> {
        if !path
            .extension()
            .is_some_and(|e| e.eq_ignore_ascii_case("docx"))
        {
            return Err(Error::new("err.not_docx_ext"));
        }
        let source = std::path::absolute(path).unwrap_or_else(|_| path.into());
        let (bytes, stamp) = read_stable(&source)?;
        let job = |document, by_word| {
            Some(Job {
                source: source.clone(),
                stamp,
                document,
                by_word,
            })
        };

        // The file itself is checked first, so Word never sees a broken one.
        let stored = Docx::open(bytes.clone(), false);
        if stored.as_ref().is_err_and(|e| e.key != "err.no_pages") {
            return stored.map(|_| None);
        }
        let merged = stored.as_ref().map_or(true, Docx::has_merged_cells);
        let asked = ask_word(&bytes, merged, cancel);
        if cancel.is_set() {
            return Ok(None);
        }
        match asked {
            Some(Ok(document)) => Ok(job(document, true)),
            Some(Err(why)) => {
                log!("Word could not help: {why}");
                stored
                    .map(|document| job(document, false))
                    .map_err(|e| e.detail(why))
            }
            None => stored.map(|document| job(document, false)),
        }
    }

    pub fn describe(&self) -> Value {
        let mut info = self.document.describe();
        let name = |p: &Path| {
            p.file_name()
                .unwrap_or_default()
                .to_string_lossy()
                .into_owned()
        };
        info["path"] = json!(self.source.to_string_lossy());
        info["name"] = json!(name(&self.source));
        info["folder"] = json!(
            self.source
                .parent()
                .unwrap_or(Path::new(""))
                .to_string_lossy()
        );
        info["size"] = json!(self.stamp.0);
        info["by_word"] = json!(self.by_word);
        info
    }

    /// Splits and saves. Nothing is written before both halves are complete
    /// and checked in memory.
    pub fn split(&mut self, request: &Value) -> Result<Value> {
        let text = |name: &str| request[name].as_str().unwrap_or_default();
        // A second window may have opened another document in the meantime.
        let expected = request["path"].as_str().map(Path::new);
        if expected.is_some_and(|path| path != self.source) || stamp(&self.source)? != self.stamp {
            return Err(Error::new("err.source_changed"));
        }
        let page = rules::split_page(text("a"), text("b"), self.document.pages())?;
        let (one, two) = rules::file_names(text("one"), text("two"))?;
        let folder = match text("folder") {
            "" => self.source.parent().unwrap_or(Path::new("")).to_path_buf(),
            chosen => PathBuf::from(chosen),
        };
        if !folder.is_dir() {
            return Err(Error::new("err.dest_missing"));
        }
        let targets = [folder.join(one), folder.join(two)];
        for (target, label) in targets.iter().zip(["label.name1", "label.name2"]) {
            if same_path(target, &self.source) {
                return Err(Error::new("err.name_is_source").with("label", label));
            }
            if target.is_dir() {
                return Err(Error::new("err.commit_failed")
                    .with("label", label)
                    .with(
                        "name",
                        target.file_name().unwrap_or_default().to_string_lossy(),
                    )
                    .detail("a folder has this name"));
            }
            if cfg!(windows) && target.to_string_lossy().encode_utf16().count() > WORD_MAX_PATH {
                return Err(Error::new("err.output_path_too_long"));
            }
        }
        if request["overwrite"] != true {
            let existing = targets.iter().filter(|t| t.exists());
            let names: Vec<_> = existing.filter_map(|t| t.file_name()?.to_str()).collect();
            if !names.is_empty() {
                return Err(Error::new("err.outputs_exist")
                    .with("names", names.join(", "))
                    .with("list", names));
            }
        }

        let split = self.document.split(page)?;
        save([&targets[0], &targets[1]], &split.files)?;
        let mut notes = split.notes;
        let mut original = "kept";
        if request["delete_original"] == true {
            original = desktop::remove(&self.source);
            if original == "failed" {
                notes.push("warn.delete_failed");
            }
        }
        log!(
            "Split {} at page {page}. Original: {original}. Notes: {notes:?}",
            self.source.display()
        );
        let [one, two] = targets.map(|t| t.to_string_lossy().into_owned());
        Ok(json!({ "page": page, "one": one, "two": two, "original": original, "notes": notes }))
    }
}

#[cfg(windows)]
type Asked = std::result::Result<Docx, String>;

/// Word works on a thread of its own, so a cancel takes effect at once and the
/// cleanup happens unseen.
#[cfg(windows)]
fn ask_word(bytes: &[u8], merged: bool, cancel: &Cancel) -> Option<Asked> {
    use std::sync::mpsc::{RecvTimeoutError, channel};
    if !word::installed() {
        return None;
    }
    let (send, receive) = channel();
    let (bytes, stop) = (bytes.to_vec(), cancel.clone());
    word::in_background(move || {
        let _ = send.send(mark_pages(&bytes, merged, &stop));
    });
    loop {
        match receive.recv_timeout(Duration::from_millis(50)) {
            Ok(result) => return Some(result),
            Err(RecvTimeoutError::Timeout) if !cancel.is_set() => {}
            Err(why) => return Some(Err(why.to_string())),
        }
    }
}

#[cfg(windows)]
fn mark_pages(bytes: &[u8], merged: bool, cancel: &Cancel) -> Asked {
    let workspace = Workspace::new().map_err(|e| e.to_string())?;
    // Word remembers the name of a file it crashed on and asks about it next
    // time, so a name is never used twice.
    let (copy, marked) = (workspace.file("source"), workspace.file("marked"));
    fs::write(&copy, bytes).map_err(|e| e.to_string())?;
    word::mark_pages(&copy, &marked, merged, cancel)?;
    let marked = fs::read(&marked).map_err(|e| e.to_string())?;
    Docx::open(marked, true).map_err(|e| e.to_string())
}

/// Other systems have no Word that can be asked. The positions Word stored in
/// the file are used there.
#[cfg(not(windows))]
fn ask_word(_: &[u8], _: bool, _: &Cancel) -> Option<std::result::Result<Docx, String>> {
    None
}

/// A name that has never been used before.
pub fn unique() -> String {
    static COUNTER: AtomicU32 = AtomicU32::new(0);
    let time = SystemTime::now()
        .duration_since(SystemTime::UNIX_EPOCH)
        .unwrap_or_default()
        .as_nanos();
    format!(
        "{time:x}-{:x}-{:x}",
        std::process::id(),
        COUNTER.fetch_add(1, Ordering::Relaxed)
    )
}

/// A private folder for the copy Word opens. Removed when dropped.
struct Workspace(PathBuf);

fn workspaces() -> PathBuf {
    std::env::temp_dir().join("WordSplitter")
}

#[cfg_attr(not(windows), allow(dead_code))]
impl Workspace {
    fn new() -> std::io::Result<Self> {
        let folder = workspaces().join(format!("job-{}", unique()));
        fs::create_dir_all(&folder)?;
        Ok(Workspace(folder))
    }

    fn file(&self, prefix: &str) -> PathBuf {
        self.0.join(format!("{prefix}-{}.docx", unique()))
    }
}

impl Drop for Workspace {
    fn drop(&mut self) {
        // Word may hold its files for a moment after it was ended.
        for _ in 0..20 {
            if fs::remove_dir_all(&self.0).is_ok() || !self.0.exists() {
                return;
            }
            std::thread::sleep(Duration::from_millis(100));
        }
    }
}

/// Removes workspaces a power cut or crash left behind.
pub fn sweep() {
    let day = Duration::from_secs(24 * 60 * 60);
    for entry in fs::read_dir(workspaces()).into_iter().flatten().flatten() {
        let age = entry
            .metadata()
            .and_then(|m| m.modified())
            .ok()
            .and_then(|t| t.elapsed().ok());
        if entry.file_name().to_string_lossy().starts_with("job-")
            && age.is_some_and(|age| age > day)
        {
            let _ = fs::remove_dir_all(entry.path());
        }
    }
}

fn same_path(a: &Path, b: &Path) -> bool {
    match (fs::canonicalize(a), fs::canonicalize(b)) {
        (Ok(a), Ok(b)) => a == b,
        _ => false, // a file that does not exist yet cannot be the source
    }
}

/// Saves both files or none. Files that are replaced come back on failure.
fn save(targets: [&Path; 2], contents: &[Vec<u8>; 2]) -> Result<()> {
    let mut transaction = Transaction::default();
    let failed = |label: &str, target: &Path, error: std::io::Error| {
        let name = target
            .file_name()
            .unwrap_or_default()
            .to_string_lossy()
            .into_owned();
        Error::new("err.commit_failed")
            .with("label", label)
            .with("name", name)
            .detail(error)
    };
    let labels = ["result.file1", "result.file2"];
    // Everything slow or likely to fail happens before any existing file moves.
    let mut staged = Vec::new();
    for ((target, data), label) in targets.iter().zip(contents).zip(labels) {
        let path = target.with_file_name(format!("~wordsplitter-{}.tmp", unique()));
        transaction.staged.push(path.clone());
        let written = File::create_new(&path).and_then(|mut file| {
            file.write_all(data)?;
            file.sync_all()
        });
        written.map_err(|e| match e.kind() {
            std::io::ErrorKind::PermissionDenied => Error::new("err.dest_readonly").detail(e),
            _ => failed(label, target, e),
        })?;
        staged.push(path);
    }
    for (target, label) in targets.iter().zip(labels) {
        if target.exists() {
            let backup = target.with_file_name(format!("~wordsplitter-{}.old", unique()));
            fs::rename(target, &backup).map_err(|e| failed(label, target, e))?;
            transaction.backups.push((backup, target.to_path_buf()));
        }
    }
    for ((target, path), label) in targets.iter().zip(&staged).zip(labels) {
        fs::rename(path, target).map_err(|e| failed(label, target, e))?;
        transaction.written.push(target.to_path_buf());
    }
    transaction.done = true;
    Ok(())
}

#[derive(Default)]
struct Transaction {
    staged: Vec<PathBuf>,
    backups: Vec<(PathBuf, PathBuf)>,
    written: Vec<PathBuf>,
    done: bool,
}

impl Drop for Transaction {
    fn drop(&mut self) {
        if self.done {
            for (backup, _) in &self.backups {
                let _ = fs::remove_file(backup);
            }
            return;
        }
        for path in self.staged.iter().chain(&self.written) {
            let _ = fs::remove_file(path);
        }
        for (backup, target) in &self.backups {
            if let Err(error) = fs::rename(backup, target) {
                log!("Could not restore {}: {error}", target.display());
            }
        }
    }
}

#[cfg(test)]
mod tests {
    use super::*;

    fn folder() -> Workspace {
        Workspace::new().unwrap()
    }

    fn names(folder: &Path) -> Vec<String> {
        let mut names: Vec<_> = fs::read_dir(folder)
            .unwrap()
            .map(|e| e.unwrap().file_name().into_string().unwrap())
            .collect();
        names.sort();
        names
    }

    fn sample(folder: &Path) -> PathBuf {
        let texts = json!({"title": "T", "heading": "Page {n}", "body": "Body {n}", "file1": "1", "file2": "2", "lang": "en"});
        let path = folder.join("Source.docx");
        fs::write(&path, wordsplitter_core::sample::build(&texts)).unwrap();
        path
    }

    fn open(path: &Path) -> Result<Job> {
        let (bytes, stamp) = read_stable(path)?;
        Ok(Job {
            source: path.into(),
            stamp,
            document: Docx::open(bytes, false)?,
            by_word: false,
        })
    }

    fn key(result: Result<Value>) -> &'static str {
        result.err().map_or("ok", |e| e.key)
    }

    #[test]
    fn saves_both_files_and_nothing_else() {
        let dir = folder();
        let mut job = open(&sample(&dir.0)).unwrap();
        let result = job
            .split(&json!({"a": "6", "b": "7", "one": "A", "two": "B"}))
            .unwrap();
        assert_eq!(
            (result["page"].as_u64(), result["original"].as_str()),
            (Some(7), Some("kept"))
        );
        assert_eq!(names(&dir.0), ["A.docx", "B.docx", "Source.docx"]);
        for file in ["A.docx", "B.docx"] {
            assert_eq!(open(&dir.0.join(file)).unwrap().document.pages(), 6);
        }
    }

    #[test]
    fn asks_before_replacing() {
        let dir = folder();
        let mut job = open(&sample(&dir.0)).unwrap();
        fs::write(dir.0.join("A.docx"), "old").unwrap();
        let mut request = json!({"a": "1", "b": "2", "one": "A", "two": "B"});
        let error = job.split(&request).unwrap_err();
        assert_eq!(
            (error.key, &error.params["list"]),
            ("err.outputs_exist", &json!(["A.docx"]))
        );
        assert_eq!(fs::read(dir.0.join("A.docx")).unwrap(), b"old");
        request["overwrite"] = json!(true);
        job.split(&request).unwrap();
        assert_ne!(fs::read(dir.0.join("A.docx")).unwrap(), b"old");
        assert_eq!(names(&dir.0), ["A.docx", "B.docx", "Source.docx"]);
    }

    #[test]
    fn refuses_unsafe_targets() {
        let dir = folder();
        let source = sample(&dir.0);
        let mut job = open(&source).unwrap();
        let request = |one: &str, folder: &str| json!({"a": "1", "b": "2", "one": one, "two": "B", "folder": folder});
        assert_eq!(key(job.split(&request("Source", ""))), "err.name_is_source");
        assert_eq!(
            key(job.split(&request("A", "/no/such/folder"))),
            "err.dest_missing"
        );
        if cfg!(windows) {
            let deep = dir.0.join("d".repeat(80));
            fs::create_dir(&deep).unwrap();
            assert_eq!(
                key(job.split(&request(&"x".repeat(180), &deep.to_string_lossy()))),
                "err.output_path_too_long"
            );
            fs::remove_dir(&deep).unwrap();
        }
        fs::create_dir(dir.0.join("Folder.docx")).unwrap();
        assert_eq!(key(job.split(&request("Folder", ""))), "err.commit_failed");
        fs::remove_dir(dir.0.join("Folder.docx")).unwrap();
        let mut other = request("A", "");
        other["path"] = json!(dir.0.join("Other.docx"));
        assert_eq!(key(job.split(&other)), "err.source_changed");
        fs::write(&source, "changed").unwrap();
        assert_eq!(key(job.split(&request("A", ""))), "err.source_changed");
        assert_eq!(names(&dir.0), ["Source.docx"]);
    }

    #[test]
    fn a_failed_save_restores_everything() {
        let dir = folder();
        let (one, two) = (dir.0.join("A.docx"), dir.0.join("B.docx"));
        fs::write(&one, "old").unwrap();
        fs::create_dir_all(dir.0.join("missing")).unwrap();
        let unreachable = dir.0.join("missing/deeper/B.docx");
        let error = save([&one, &unreachable], &[b"new".to_vec(), b"new".to_vec()]).unwrap_err();
        assert_eq!(error.key, "err.commit_failed");
        assert_eq!(fs::read(&one).unwrap(), b"old");
        assert_eq!(names(&dir.0), ["A.docx", "missing"]);
        // The same when the second rename is what fails.
        let mut transaction = Transaction::default();
        let backup = dir.0.join("backup.old");
        fs::rename(&one, &backup).unwrap();
        fs::write(&one, "new").unwrap();
        transaction.backups.push((backup, one.clone()));
        transaction.written.push(one.clone());
        drop(transaction);
        assert_eq!(fs::read(&one).unwrap(), b"old");
        save([&one, &two], &[b"1".to_vec(), b"2".to_vec()]).unwrap();
        assert_eq!(names(&dir.0), ["A.docx", "B.docx", "missing"]);
    }

    #[test]
    fn rejects_files_it_cannot_split() {
        let dir = folder();
        let check = |name: &str, data: &[u8]| {
            let path = dir.0.join(name);
            fs::write(&path, data).unwrap();
            Job::open(&path, &Cancel::default()).err().map(|e| e.key)
        };
        assert_eq!(check("a.doc", b"x"), Some("err.not_docx_ext"));
        assert_eq!(check("a.docx", b""), Some("err.empty_file"));
        assert_eq!(check("b.docx", b"plain text"), Some("err.not_zip"));
        assert_eq!(
            check("c.docx", b"\xD0\xCF\x11\xE0\xA1\xB1\x1A\xE1rest"),
            Some("err.encrypted_or_legacy")
        );
        assert_eq!(
            check("d.docx", b"PK\x03\x04broken"),
            Some("err.zip_corrupt")
        );
        let missing = Job::open(&dir.0.join("none.docx"), &Cancel::default());
        assert_eq!(missing.err().map(|e| e.key), Some("err.not_found"));
        let folder = dir.0.join("folder.docx");
        fs::create_dir(&folder).unwrap();
        assert_eq!(
            Job::open(&folder, &Cancel::default()).err().map(|e| e.key),
            Some("err.not_a_file")
        );
    }
}
