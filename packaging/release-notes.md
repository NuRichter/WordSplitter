Pembaruan besar. WordSplitter ditulis ulang seluruhnya dalam Rust: jauh lebih kecil, tidak lagi wajib Microsoft Word, dan kini tersedia untuk Windows, macOS, Linux, Android, iPhone, dan iPad.

**Yang baru**
- Satu mesin pemotong untuk semua sistem. Dokumen dipotong langsung pada isi `.docx` dalam sekitar 0,1 detik.
- Microsoft Word tidak wajib lagi. Bila Word ada di Windows, Word tetap dipakai untuk menghitung halaman.
- Program Windows 1,9 MB, sebelumnya 16,4 MB. Satu file tanpa dependensi.
- Aturan titik potong, tiga langkah pemakaian, 30 bahasa, dan tema terang/gelap tetap sama.

**Pilih file untuk perangkat Anda**

| Perangkat | File |
|---|---|
| Windows 10/11 64-bit | `WordSplitter-@VERSION@-windows-x64.exe` |
| Windows 11 pada ARM | `WordSplitter-@VERSION@-windows-arm64.exe` |
| Windows 10 32-bit | `WordSplitter-@VERSION@-windows-x86.exe` |
| macOS 11+, Intel dan Apple Silicon | `WordSplitter-@VERSION@-macos.dmg` |
| Debian, Ubuntu, Linux Mint, Pop!_OS, Raspberry Pi OS 64-bit | `WordSplitter-@VERSION@-linux-amd64.deb`, `-linux-arm64.deb` |
| Fedora, Red Hat, Rocky, AlmaLinux, openSUSE | `WordSplitter-@VERSION@-linux-x86_64.rpm`, `-linux-aarch64.rpm` |
| Arch Linux, Manjaro, EndeavourOS | `WordSplitter-@VERSION@-linux-x86_64.pkg.tar.zst`, `-linux-aarch64.pkg.tar.zst` |
| Linux lain | `WordSplitter-@VERSION@-linux-x86_64.tar.gz`, `-linux-aarch64.tar.gz` |
| Android 8+ dan Chromebook | `WordSplitter-@VERSION@-android.apk` |
| iPhone dan iPad | Aplikasi web: https://nurichter.github.io/WordSplitter/ (Safari → Bagikan → Tambahkan ke Layar Utama) |
| Perangkat lain dengan *browser* | `WordSplitter-@VERSION@.html` |

Program Windows, macOS, dan Android tidak ditandatangani oleh Microsoft, Apple, atau Google. Saat pertama kali dibuka: di Windows tekan *More info → Run anyway*, di macOS buka *System Settings → Privacy & Security → Open Anyway*, di Android izinkan pemasangan dari sumber tersebut. Cara memasang setiap paket ada di [README](https://github.com/NuRichter/WordSplitter#2-pilih-file-untuk-perangkat-anda).

Keaslian file bisa diperiksa dengan `SHA256SUMS.txt`.

**Full Changelog**: https://github.com/NuRichter/WordSplitter/compare/2.0.0...@VERSION@
