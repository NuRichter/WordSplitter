//! Puts the interface together: one HTML file that holds the page, the styles,
//! the script, all languages and the core as WebAssembly. The program embeds
//! this file. `WordSplitter --web` writes it out for use in any browser.

use std::path::Path;
use std::process::Command;
use std::{env, fs};

use serde_json::{Map, Value};

fn main() {
    let root = Path::new(env!("CARGO_MANIFEST_DIR")).parent().unwrap();
    let out = env::var("OUT_DIR").unwrap();
    for input in ["web", "locales", "core", "Cargo.lock"] {
        println!("cargo:rerun-if-changed={}", root.join(input).display());
    }

    let read =
        |name: &str| fs::read_to_string(root.join(name)).unwrap_or_else(|e| panic!("{name}: {e}"));
    let mut locales = Map::new();
    for entry in fs::read_dir(root.join("locales")).unwrap() {
        let path = entry.unwrap().path();
        let code = path.file_stem().unwrap().to_string_lossy().into_owned();
        let texts: Value = serde_json::from_str(&fs::read_to_string(&path).unwrap())
            .unwrap_or_else(|e| panic!("{}: {e}", path.display()));
        locales.insert(code, texts);
    }
    let icon = fs::read(root.join("assets/wordsplitter.png")).unwrap();
    let page = read("web/index.html")
        .replace("{{style}}", &read("web/style.css"))
        .replace("{{icon}}", &base64(&icon))
        .replace("{{script}}", &read("web/app.js"))
        .replace("{{version}}", &env::var("CARGO_PKG_VERSION").unwrap())
        .replace(
            "{{locales}}",
            &Value::Object(locales).to_string().replace('<', "\\u003c"),
        )
        .replace("{{core}}", &base64(&core(root, &out)));
    fs::write(Path::new(&out).join("WordSplitter.html"), page).unwrap();

    resources(root);
}

/// Compiles the core for the browser, in a build folder of its own.
fn core(root: &Path, out: &str) -> Vec<u8> {
    let target = Path::new(out).join("wasm");
    let status = Command::new(env::var("CARGO").unwrap())
        .current_dir(root)
        .args([
            "build",
            "--release",
            "--package",
            "wordsplitter-core",
            "--lib",
            "--target",
            "wasm32-unknown-unknown",
        ])
        .arg("--target-dir")
        .arg(&target)
        // Flags meant for the desktop target do not apply here.
        .env_remove("CARGO_ENCODED_RUSTFLAGS")
        .env_remove("RUSTFLAGS")
        .env_remove("RUSTC_WORKSPACE_WRAPPER")
        .status()
        .expect("cargo can be started");
    assert!(
        status.success(),
        "the core did not compile for wasm32-unknown-unknown"
    );
    fs::read(target.join("wasm32-unknown-unknown/release/wordsplitter_core.wasm")).unwrap()
}

fn base64(data: &[u8]) -> String {
    const ALPHABET: &[u8; 64] = b"ABCDEFGHIJKLMNOPQRSTUVWXYZabcdefghijklmnopqrstuvwxyz0123456789+/";
    let mut text = String::with_capacity(data.len().div_ceil(3) * 4);
    for chunk in data.chunks(3) {
        let bits =
            chunk.iter().fold(0u32, |bits, b| bits << 8 | u32::from(*b)) << (8 * (3 - chunk.len()));
        for i in 0..4 {
            let digit = ALPHABET[(bits >> (18 - 6 * i)) as usize & 63] as char;
            text.push(if i <= chunk.len() { digit } else { '=' });
        }
    }
    text
}

#[cfg(windows)]
fn resources(root: &Path) {
    if env::var("CARGO_CFG_TARGET_OS").as_deref() != Ok("windows") {
        return;
    }
    let compiled = winresource::WindowsResource::new()
        .set_icon(&root.join("assets/wordsplitter.ico").to_string_lossy())
        .set("ProductName", "WordSplitter")
        .set(
            "FileDescription",
            "WordSplitter - split a Word document into two files",
        )
        .set("CompanyName", "NuRichter")
        .set("OriginalFilename", "WordSplitter.exe")
        .set(
            "LegalCopyright",
            "Copyright (c) 2026 Ibnu Khoirul Anwar (NuRichter). MIT License.",
        )
        .compile();
    if let Err(why) = compiled {
        println!("cargo:warning=The program gets no icon, windres or rc.exe failed: {why}");
    }
}

#[cfg(not(windows))]
fn resources(_: &Path) {}
