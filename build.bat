@echo off
setlocal
rem  Menguji lalu membangun WordSplitter ke folder dist.
cd /d "%~dp0"

where cargo >nul 2>&1
if errorlevel 1 (
    echo [ERROR] Rust tidak ditemukan. Pasang dari https://rustup.rs lalu ulangi.
    exit /b 1
)
if not defined CARGO_TARGET_DIR set "CARGO_TARGET_DIR=%cd%\target"

echo [1/3] Menjalankan pengujian ...
cargo test --locked --quiet || goto :failed

echo [2/3] Membangun program ...
cargo build --locked --release || goto :failed

echo [3/3] Menyalin hasil ke dist ...
if not exist dist mkdir dist
copy /y "%CARGO_TARGET_DIR%\release\WordSplitter.exe" dist >nul || goto :failed
dist\WordSplitter.exe --web dist\WordSplitter.html || goto :failed

echo.
echo === BUILD BERHASIL ===
for %%F in (dist\WordSplitter.exe dist\WordSplitter.html) do echo %%~fF  %%~zF byte
exit /b 0

:failed
echo [ERROR] Build dihentikan.
exit /b 1
