//! Folders, preferences and the log.

use std::fs::{self, OpenOptions};
use std::io::Write;
use std::path::PathBuf;
use std::time::SystemTime;

use serde_json::{Map, Value};

const NAMES: [&str; 3] = ["language", "theme", "last_folder"];
const LOG_LIMIT: u64 = 1_000_000;

fn variable(name: &str) -> Option<PathBuf> {
    std::env::var_os(name)
        .filter(|v| !v.is_empty())
        .map(PathBuf::from)
}

/// The private folder of this program. Version 2 used the same one on Windows.
fn data_folder() -> PathBuf {
    let home = || variable("HOME").unwrap_or_else(std::env::temp_dir);
    let base = if cfg!(windows) {
        variable("LOCALAPPDATA").unwrap_or_else(std::env::temp_dir)
    } else if cfg!(target_os = "macos") {
        home().join("Library/Application Support")
    } else {
        variable("XDG_CONFIG_HOME").unwrap_or_else(|| home().join(".config"))
    };
    base.join("WordSplitter")
}

pub fn sample_folders() -> Vec<PathBuf> {
    let documents = documents().map(|d| d.join("WordSplitter"));
    documents
        .into_iter()
        .chain([data_folder().join("samples")])
        .collect()
}

#[cfg(windows)]
fn documents() -> Option<PathBuf> {
    use windows::Win32::System::Com::CoTaskMemFree;
    use windows::Win32::UI::Shell::{FOLDERID_Documents, KNOWN_FOLDER_FLAG, SHGetKnownFolderPath};
    // Asking Windows also finds a Documents folder that lives in OneDrive.
    unsafe {
        let name = SHGetKnownFolderPath(&FOLDERID_Documents, KNOWN_FOLDER_FLAG(0), None).ok()?;
        let path = name.to_string().ok();
        CoTaskMemFree(Some(name.0.cast()));
        path.map(PathBuf::from)
    }
}

#[cfg(not(windows))]
fn documents() -> Option<PathBuf> {
    variable("HOME")
        .map(|home| home.join("Documents"))
        .filter(|d| d.is_dir())
}

/// Known preferences that hold text. Anything else in the file is ignored.
fn known(value: &Value) -> Map<String, Value> {
    let get = |name: &&str| {
        value[*name]
            .as_str()
            .map(|text| (name.to_string(), text.into()))
    };
    NAMES.iter().filter_map(get).collect()
}

pub fn load() -> Value {
    let text = fs::read_to_string(data_folder().join("settings.json")).unwrap_or_default();
    known(&serde_json::from_str(&text).unwrap_or_default()).into()
}

/// Preferences are a convenience, so a failure here is never reported.
pub fn save(changes: &Value) {
    let mut all = known(&load());
    all.extend(known(changes));
    let path = data_folder().join("settings.json");
    let temporary = path.with_extension("tmp");
    let _ = fs::create_dir_all(data_folder());
    if fs::write(&temporary, Value::Object(all).to_string()).is_ok() {
        let _ = fs::rename(temporary, path);
    }
}

pub fn write_log(message: &str) {
    if cfg!(test) {
        return println!("{message}");
    }
    let folder = data_folder().join("logs");
    let path = folder.join("wordsplitter.log");
    let _ = fs::create_dir_all(&folder);
    if fs::metadata(&path).is_ok_and(|m| m.len() > LOG_LIMIT) {
        let _ = fs::rename(&path, path.with_extension("old.log"));
    }
    let seconds = SystemTime::now()
        .duration_since(SystemTime::UNIX_EPOCH)
        .unwrap_or_default()
        .as_secs();
    if let Ok(mut file) = OpenOptions::new().create(true).append(true).open(path) {
        let _ = writeln!(file, "{} [{}] {message}", utc(seconds), std::process::id());
    }
}

/// Seconds since 1970 as a readable UTC time.
fn utc(seconds: u64) -> String {
    let (days, rest) = (seconds / 86_400, seconds % 86_400);
    // Days are counted from 1 March of year 0, so leap days come last.
    let shifted = days + 719_468;
    let era = shifted / 146_097;
    let day_of_era = shifted % 146_097;
    let year_of_era =
        (day_of_era - day_of_era / 1460 + day_of_era / 36_524 - day_of_era / 146_096) / 365;
    let day_of_year = day_of_era - (365 * year_of_era + year_of_era / 4 - year_of_era / 100);
    let shifted_month = (5 * day_of_year + 2) / 153;
    let day = day_of_year - (153 * shifted_month + 2) / 5 + 1;
    let month = if shifted_month < 10 {
        shifted_month + 3
    } else {
        shifted_month - 9
    };
    let year = year_of_era + era * 400 + u64::from(month <= 2);
    format!(
        "{year:04}-{month:02}-{day:02}T{:02}:{:02}:{:02}Z",
        rest / 3600,
        rest / 60 % 60,
        rest % 60
    )
}

#[cfg(test)]
mod tests {
    use super::*;

    #[test]
    fn readable_time() {
        assert_eq!(utc(0), "1970-01-01T00:00:00Z");
        assert_eq!(utc(951_782_399), "2000-02-28T23:59:59Z");
        assert_eq!(utc(951_782_400), "2000-02-29T00:00:00Z");
        assert_eq!(utc(1_798_761_599), "2026-12-31T23:59:59Z");
    }

    #[test]
    fn only_known_preferences_survive() {
        let value =
            serde_json::json!({"language": "id", "theme": 3, "evil": "x", "last_folder": "C:\\"});
        assert_eq!(
            Value::Object(known(&value)),
            serde_json::json!({"language": "id", "last_folder": "C:\\"})
        );
    }
}
