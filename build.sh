#!/bin/sh
# Menguji lalu membangun WordSplitter ke folder dist (macOS, Linux, BSD).
set -eu
cd "$(dirname "$0")"
command -v cargo >/dev/null || { echo "Rust tidak ditemukan. Pasang dari https://rustup.rs lalu ulangi." >&2; exit 1; }
target="${CARGO_TARGET_DIR:-target}"

cargo test --locked --quiet
cargo build --locked --release
mkdir -p dist
cp "$target/release/WordSplitter" dist/
dist/WordSplitter --web dist/WordSplitter.html
ls -l dist
