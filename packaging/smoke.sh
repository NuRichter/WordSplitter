#!/bin/sh
# Uses a built WordSplitter the way people do, without a window, and fails at
# the first thing that does not work.
#
#   sh packaging/smoke.sh PROGRAM
set -eu
program=$1
work=$(mktemp -d)
trap 'kill "${server:-0}" 2>/dev/null || true; rm -rf "$work"' EXIT
cp samples/01-dasar-12-halaman.docx samples/02-skripsi-section-toc-tabel.docx "$work/"
fail() {
    echo "FAILED: $*" >&2
    exit 1
}

"$program" --version | grep -q "WordSplitter" || fail "--version"
"$program" "$work/01-dasar-12-halaman.docx" | grep -q '"pages":12' || fail "counting pages"
"$program" "$work/02-skripsi-section-toc-tabel.docx" 9 10 "Bab 1-3" "Bab 4-5" | grep -q '"page":10' ||
    fail "splitting"
"$program" "$work/Bab 1-3.docx" | grep -q '"pages":9' || fail "pages of File 1"
"$program" "$work/Bab 4-5.docx" | grep -q '"pages":10' || fail "pages of File 2"
if "$program" "$work/02-skripsi-section-toc-tabel.docx" 9 10 "Bab 1-3" "Bab 4-5" >/dev/null 2>&1; then
    fail "replaced files without asking"
fi
"$program" --web "$work/page.html"
grep -q "<title>WordSplitter</title>" "$work/page.html" || fail "--web"

# The window is a page served by the program itself.
"$program" --serve >"$work/serve.txt" &
server=$!
for _ in $(seq 50); do
    grep -q "http://" "$work/serve.txt" && break
    sleep 0.2
done
address=$(grep -o "http://[^ ]*" "$work/serve.txt") || fail "--serve printed no address"
if command -v curl >/dev/null; then
    curl -fsS -o "$work/window.html" "$address" || fail "the window's page"
    grep -q "<title>WordSplitter</title>" "$work/window.html" || fail "the window's page"
    if curl -fsS "${address%/*/}/" >/dev/null 2>&1; then fail "answered without the key"; fi
else
    echo "no curl here, the window's page is not checked"
fi
echo "all checks passed: $program"
