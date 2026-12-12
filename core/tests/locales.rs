//! All languages are complete, and the interface uses only texts that exist.

use std::collections::{BTreeMap, BTreeSet};
use std::fs;
use std::path::{Path, PathBuf};

type Texts = BTreeMap<String, String>;

fn root() -> PathBuf {
    Path::new(env!("CARGO_MANIFEST_DIR"))
        .parent()
        .unwrap()
        .into()
}

fn locales() -> BTreeMap<String, Texts> {
    let read = |path: PathBuf| {
        let code = path.file_stem().unwrap().to_str().unwrap().to_string();
        (
            code,
            serde_json::from_str(&fs::read_to_string(&path).unwrap()).unwrap(),
        )
    };
    fs::read_dir(root().join("locales"))
        .unwrap()
        .map(|entry| read(entry.unwrap().path()))
        .collect()
}

fn placeholders(text: &str) -> BTreeSet<&str> {
    text.split('{')
        .skip(1)
        .filter_map(|rest| rest.split_once('}'))
        .map(|(name, _)| name)
        .collect()
}

/// Everything in quotes that looks like a key of a known group.
fn used_keys(groups: &BTreeSet<&str>) -> BTreeSet<String> {
    let mut sources = vec![];
    for folder in ["web", "app/src", "core/src"] {
        sources.extend(
            fs::read_dir(root().join(folder))
                .unwrap()
                .map(|e| e.unwrap().path())
                .filter(|path| path.is_file())
                .map(|path| fs::read_to_string(path).unwrap()),
        );
    }
    let key = |piece: &&str| {
        let known = piece
            .split_once('.')
            .is_some_and(|(group, _)| groups.contains(group));
        known
            && piece
                .chars()
                .all(|c| c.is_ascii_lowercase() || c.is_ascii_digit() || "._".contains(c))
    };
    sources
        .iter()
        .flat_map(|s| s.split('"'))
        .filter(key)
        .map(String::from)
        .collect()
}

#[test]
fn thirty_complete_languages() {
    let locales = locales();
    let english = &locales["en"];
    assert_eq!(locales.len(), 30);
    for (code, texts) in &locales {
        assert!(
            texts.keys().eq(english.keys()),
            "{code}: keys differ from English"
        );
        for (key, text) in texts {
            assert!(!text.trim().is_empty(), "{code}: {key} is empty");
            assert_eq!(
                placeholders(text),
                placeholders(&english[key]),
                "{code}: {key}"
            );
        }
    }
}

#[test]
fn keys_and_sources_match() {
    let locales = locales();
    let english = &locales["en"];
    let groups: BTreeSet<&str> = english
        .keys()
        .filter_map(|k| k.split_once('.'))
        .map(|(group, _)| group)
        .collect();
    let used = used_keys(&groups);
    let known: BTreeSet<String> = english.keys().cloned().collect();
    assert_eq!(
        used.difference(&known).collect::<Vec<_>>(),
        Vec::<&String>::new(),
        "missing texts"
    );
    assert_eq!(
        known.difference(&used).collect::<Vec<_>>(),
        Vec::<&String>::new(),
        "unused texts"
    );
}

#[test]
fn every_language_can_be_chosen() {
    let script = fs::read_to_string(root().join("web/app.js")).unwrap();
    for code in locales().keys() {
        assert!(
            script.contains(&format!("[\"{code}\", \"")),
            "{code} is not in the language list"
        );
    }
}
