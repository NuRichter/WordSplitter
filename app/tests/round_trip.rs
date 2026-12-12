//! Runs the real program on the sample documents. Where Microsoft Word is
//! installed, Word also counts the pages of both results.

use std::path::{Path, PathBuf};
use std::process::Command;

use serde_json::Value;

/// The lines of JSON that the program printed.
fn run(args: &[&str]) -> Vec<Value> {
    let output = Command::new(env!("CARGO_BIN_EXE_WordSplitter"))
        .args(args)
        // Keeps the log of the person who runs the tests clean.
        .envs(
            ["LOCALAPPDATA", "HOME", "XDG_CONFIG_HOME"]
                .map(|name| (name, env!("CARGO_TARGET_TMPDIR"))),
        )
        .output()
        .unwrap();
    let errors = String::from_utf8_lossy(&output.stderr);
    assert!(output.status.success(), "{args:?}: {errors}");
    String::from_utf8_lossy(&output.stdout)
        .lines()
        .filter_map(|line| serde_json::from_str(line).ok())
        .collect()
}

struct Folder(PathBuf);

impl Drop for Folder {
    fn drop(&mut self) {
        let _ = std::fs::remove_dir_all(&self.0);
    }
}

#[test]
fn splits_the_samples() {
    let folder = std::env::temp_dir().join(format!("ws-round-trip-{}", std::process::id()));
    std::fs::create_dir_all(&folder).unwrap();
    let folder = Folder(folder);
    let samples = Path::new(env!("CARGO_MANIFEST_DIR")).join("../samples");
    for (name, a, b) in [
        ("01-dasar-12-halaman.docx", "6", "8"),
        ("02-skripsi-section-toc-tabel.docx", "9", "10"),
        ("02-skripsi-section-toc-tabel.docx", "16", "17"),
        ("03-lacak-perubahan.docx", "4", "5"),
    ] {
        let source = folder.0.join(name);
        std::fs::copy(samples.join(name), &source).unwrap();
        let before = std::fs::read(&source).unwrap();

        let (one, two) = (format!("{a} one"), format!("{a} two"));
        let answers = run(&[source.to_str().unwrap(), a, b, &one, &two]);
        let [document, split] = &answers[..] else {
            panic!("{answers:?}");
        };
        assert_eq!(std::fs::read(&source).unwrap(), before, "{name} changed");
        assert_eq!(split["original"], "kept");

        let pages = |file: &str| {
            let answer = run(&[split[file].as_str().unwrap()]);
            answer[0]["by_word"]
                .as_bool()
                .unwrap()
                .then(|| answer[0]["pages"].as_u64().unwrap())
        };
        // Without Word nobody knows the pages of a file that was just made.
        if let (Some(one), Some(two)) = (pages("one"), pages("two")) {
            let cut = split["page"].as_u64().unwrap();
            let total = document["pages"].as_u64().unwrap();
            assert_eq!((one, two), (cut - 1, total - cut + 1), "{name} {a}|{b}");
        }
    }
}
