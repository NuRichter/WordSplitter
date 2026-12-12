# WordSplitter

> [!IMPORTANT]
> **Tercatat resmi pada Direktorat Jenderal Kekayaan Intelektual (DJKI), Kementerian Hukum Republik Indonesia.**
> Nomor pencatatan ciptaan: **`EC002026162898`** · Pencipta dan Pemegang Hak Cipta: **Ibnu Khoirul Anwar (NuRichter)** · Tanggal pencatatan: **` 2 September 2026`**
> Verifikasi keaslian surat pencatatan: **https://hakcipta.dgip.go.id/legal/c/MDAxNDY0NzM2**

[![Hak Cipta DJKI](https://img.shields.io/badge/Hak%20Cipta-DJKI%20Terdaftar-0A7B3E?style=flat-square)](https://hakcipta.dgip.go.id/legal/c/MDAxNDY0NzM2)
[![License: MIT](https://img.shields.io/badge/License-MIT-blue.svg?style=flat-square)](LICENSE)
![Versi](https://img.shields.io/badge/versi-3.0.0-185ABD?style=flat-square)
![Bahasa](https://img.shields.io/badge/bahasa-30-0E7C66?style=flat-square)

Aplikasi untuk memisahkan satu dokumen Microsoft Word `.docx` menjadi dua file, tepat di batas halaman yang Anda pilih. Berjalan di Windows, macOS, Linux, Android, iPhone, iPad, dan perangkat lain yang punya *browser*.

Aplikasi ini hanya punya satu fungsi, dan fungsi itu dibuat sebenar dan seaman mungkin. Tidak ada konversi format, tidak ada penyuntingan isi, tidak ada fitur tambahan yang tidak perlu.

```
Pilih file  →  Hitung halaman  →  Halaman A & Halaman B  →  Pisahkan  →  Dua file baru
```

| Tema terang · Bahasa Indonesia | Tema gelap · English | Kanan-ke-kiri · العربية |
|---|---|---|
| ![WordSplitter tema terang](docs/screenshot-id-light.png) | ![WordSplitter tema gelap](docs/screenshot-en-dark.png) | ![WordSplitter bahasa Arab](docs/screenshot-ar-rtl.png) |

---

## Daftar isi

1. [Apa yang baru di versi 3.0](#1-apa-yang-baru-di-versi-30)
2. [Pilih file untuk perangkat Anda](#2-pilih-file-untuk-perangkat-anda)
3. [Cara memakai](#3-cara-memakai)
4. [Simulasi dengan dokumen dummy](#4-simulasi-dengan-dokumen-dummy)
5. [Di mana tepatnya titik potong?](#5-di-mana-tepatnya-titik-potong)
6. [Dari mana nomor halaman berasal?](#6-dari-mana-nomor-halaman-berasal)
7. [Cara kerja di balik layar](#7-cara-kerja-di-balik-layar)
8. [Jaminan keamanan data](#8-jaminan-keamanan-data)
9. [Ukuran dan kecepatan](#9-ukuran-dan-kecepatan)
10. [Bahasa dan tema](#10-bahasa-dan-tema)

---

## 1. Apa yang baru di versi 3.0

WordSplitter ditulis ulang seluruhnya dalam **Rust**. Aturan titik potong, tiga langkah pemakaian, dan 30 bahasanya tetap sama. Mesinnya baru.

| | Versi 2.0 | Versi 3.0 |
|---|---|---|
| Sistem operasi | Windows 10 dan 11 | Windows, macOS, Linux, Android, iPhone, iPad, dan perangkat lain lewat *browser* |
| Microsoft Word | Wajib terpasang | Tidak wajib. Bila ada di Windows, tetap dipakai untuk menghitung halaman |
| Ukuran program | 16,4 MB | 1,9 MB |
| Yang memotong dokumen | Word, lewat otomasi | WordSplitter sendiri, langsung pada isi `.docx` |
| Waktu memisahkan | 1,3–4,3 detik | sekitar 0,1 detik |
| Yang dipasang | Python, pywin32, dan Tk di dalam exe | Satu file tanpa dependensi |

---

## 2. Pilih file untuk perangkat Anda

Semua file ada di halaman [Releases](https://github.com/NuRichter/WordSplitter/releases/latest). Ganti `3.0.0` di bawah dengan versi yang Anda unduh.

| Perangkat | File | Cara memasang |
|---|---|---|
| Windows 10 atau 11, 64-bit | `WordSplitter-3.0.0-windows-x64.exe` | Klik dua kali. Tidak perlu dipasang |
| Windows 11 pada ARM (Snapdragon, Surface Pro X) | `WordSplitter-3.0.0-windows-arm64.exe` | Klik dua kali. Tidak perlu dipasang |
| Windows 10, 32-bit | `WordSplitter-3.0.0-windows-x86.exe` | Klik dua kali. Tidak perlu dipasang |
| macOS 11 atau lebih baru, Intel dan Apple Silicon | `WordSplitter-3.0.0-macos.dmg` | Buka, lalu seret WordSplitter ke folder *Applications* |
| Debian, Ubuntu, Linux Mint, Pop!_OS, elementary OS, Zorin OS, Raspberry Pi OS 64-bit | `WordSplitter-3.0.0-linux-amd64.deb` atau `-linux-arm64.deb` | `sudo apt install ./WordSplitter-3.0.0-linux-amd64.deb` |
| Fedora, Red Hat, Rocky Linux, AlmaLinux, openSUSE | `WordSplitter-3.0.0-linux-x86_64.rpm` atau `-linux-aarch64.rpm` | `sudo dnf install ./WordSplitter-3.0.0-linux-x86_64.rpm`, di openSUSE `sudo zypper install --allow-unsigned-rpm ./WordSplitter-3.0.0-linux-x86_64.rpm` |
| Arch Linux, Manjaro, EndeavourOS | `WordSplitter-3.0.0-linux-x86_64.pkg.tar.zst` atau `-linux-aarch64.pkg.tar.zst` | `sudo pacman -U ./WordSplitter-3.0.0-linux-x86_64.pkg.tar.zst` |
| Linux lain: Alpine, Void, NixOS, Gentoo, Slackware, dan seterusnya | `WordSplitter-3.0.0-linux-x86_64.tar.gz` atau `-linux-aarch64.tar.gz` | Ekstrak, lalu jalankan `./WordSplitter` |
| Android 8 atau lebih baru, juga Chromebook | `WordSplitter-3.0.0-android.apk` | Buka file itu, lalu izinkan pemasangan dari sumber tersebut |
| iPhone dan iPad | Aplikasi web di https://nurichter.github.io/WordSplitter/ | Buka di Safari, tekan *Bagikan*, lalu *Tambahkan ke Layar Utama* |
| BSD, Windows lama, dan perangkat lain | `WordSplitter-3.0.0.html` atau aplikasi web di atas | Buka dengan *browser* keluaran 2022 atau lebih baru |

Paket Linux memasang WordSplitter ke menu aplikasi. Program Linux di dalamnya terhubung statis, jadi satu file berjalan di distribusi apa pun tanpa pustaka tambahan.

Program Windows, macOS, dan Android ini tidak ditandatangani oleh Microsoft, Apple, atau Google. Saat pertama kali dibuka:

* **Windows** mungkin menampilkan *Windows protected your PC*. Tekan *More info*, lalu *Run anyway*.
* **macOS** menolak membukanya. Buka *System Settings → Privacy & Security*, lalu tekan *Open Anyway*.
* **Android** meminta izin memasang aplikasi dari *browser* atau pengelola file yang dipakai.

Keaslian setiap file bisa diperiksa dengan `SHA256SUMS.txt` di halaman rilis yang sama.

File `.html` dan aplikasi web adalah aplikasi lengkap sebesar 1 MB. Keduanya bekerja tanpa internet setelah dibuka, dan dokumen Anda tidak pernah meninggalkan perangkat. iPhone dan iPad tidak menjalankan halaman yang tersimpan di perangkat, karena itu di sana dipakai alamat web.

Di Windows, macOS, dan Linux, jendela aplikasi ditampilkan oleh Edge, Chrome, atau *browser* bawaan yang sudah ada. Di Linux, dialog pemilih file memakai `zenity` atau `kdialog`. Bila keduanya tidak ada, pemilih file milik *browser* yang dipakai.

---

## 3. Cara memakai

1. Tekan **Pilih file Word…** dan pilih dokumen `.docx`. WordSplitter langsung menghitung halamannya.
2. Isi **Halaman A** dan **Halaman B**. Bilah berwarna di bawahnya menunjukkan halaman mana yang masuk File 1 dan File 2, lengkap dengan kata-kata pertama File 2.
3. Beri nama kedua file. Ekstensi `.docx` ditambahkan otomatis. Tekan **Ubah…** bila ingin menyimpan di folder lain.
4. Centang **Hapus file asli** hanya bila memang diinginkan. Opsi ini mati secara *default*.
5. Tekan **Pisahkan**. Bila nama file sudah ada, Anda bisa memilih *Timpa* atau *Pakai nama lain*.
6. Setelah selesai, tekan **Buka folder** untuk langsung melihat kedua file.

Pada versi *browser* dan Android, langkah 3 dan 4 tidak menampilkan folder dan opsi hapus. Kedua hasil disimpan lewat tombol **Unduh**, dan file asli tidak pernah disentuh. Di Android, tombol itu menanyakan tempat menyimpan setiap file. Dokumen juga bisa diseret ke halaman.

Pintasan: `Ctrl+O` memilih file, `Enter` di kolom halaman atau nama memulai pemisahan, `Esc` membatalkan, `F1` membuka Panduan.

WordSplitter juga bisa dipakai dari terminal:

```
WordSplitter dokumen.docx                          menampilkan jumlah halaman
WordSplitter dokumen.docx 10 11                    memisahkan setelah halaman 10
WordSplitter dokumen.docx 10 11 "Bab 1" "Bab 2"    memisahkan dengan nama sendiri
WordSplitter --web WordSplitter.html               membuat versi browser
```

---

## 4. Simulasi dengan dokumen dummy

Folder [`samples/`](samples) berisi tiga dokumen dummy yang mewakili kasus nyata. Dokumen pertama juga bisa dibuat dari dalam aplikasi: buka **Panduan** lalu tekan **Buat contoh dan coba**. WordSplitter membuat dokumen latihan dalam bahasa antarmuka Anda dan mengisi Halaman A = 6 dan Halaman B = 7.

![Panduan di dalam aplikasi](docs/screenshot-guide-id.png)

Hasil di bawah diukur dengan Word 16 (Microsoft 365) pada Windows 11. Jumlah halaman dokumen 02 dan 03 bisa sedikit berbeda di komputer dengan *font* atau *printer driver* lain, tetapi perilakunya sama.

### 4.1 `01-dasar-12-halaman.docx` (12 halaman, setiap halaman diawali *page break*)

| Halaman A | Halaman B | File 1 | File 2 | Catatan |
|---|---|---|---|---|
| 6 | 7 | halaman 1–6 (6 halaman) | halaman 7–12 (6 halaman) | Skenario latihan di Panduan |
| 6 | 8 | halaman 1–7 (7 halaman) | halaman 8–12 (5 halaman) | Titik tengah jatuh di halaman 7, jadi halaman 7 ikut File 1 |

### 4.2 `02-skripsi-section-toc-tabel.docx` (19 halaman, berbentuk skripsi)

Struktur: sampul (halaman 1, tanpa nomor) · bagian awal bernomor romawi berisi kata pengantar dan daftar isi (halaman 2–3, *header* "Bagian Awal") · Bab 1–5 bernomor arab mulai dari 1 (halaman 4–13, *header* "Isi Skripsi", ada catatan kaki) · lampiran *landscape* berisi tabel 90 baris dengan baris judul berulang (halaman 14–19, *header* "Lampiran").

| Halaman A | Halaman B | File 1 | File 2 | Yang diperiksa |
|---|---|---|---|---|
| 3 | 4 | sampul + bagian awal (3 halaman) | Bab 1 sampai lampiran (16 halaman) | File 1 tetap bernomor romawi dan ber-*header* "Bagian Awal"; File 2 diawali "BAB 1" dengan *header* "Isi Skripsi" |
| 9 | 10 | sampai Bab 3 (9 halaman) | Bab 4 sampai lampiran (10 halaman) | *Header* bab yang diwarisi dari *section* sebelumnya tetap muncul di File 2 |
| 13 | 14 | sampai Bab 5 (13 halaman) | lampiran saja (6 halaman) | File 2 tetap *landscape* |
| 16 | 17 | sampai tengah tabel (16 halaman) | sisa tabel (3 halaman) | File 2 dibuka dengan baris judul tabel "No · Responden · Skor · Keterangan" |

### 4.3 `03-lacak-perubahan.docx` (8 halaman, *Track Changes* aktif)

| Halaman A | Halaman B | File 1 | File 2 | Yang diperiksa |
|---|---|---|---|---|
| 4 | 5 | halaman 1–4 | halaman 5–8 | Isi File 2 benar-benar tidak ada di File 1. Dua revisi asli di halaman 1–4 tetap ada |

Tanpa Word, dokumen ini menampilkan peringatan posisi halaman, karena jumlah tanda halaman di dalamnya tidak cocok dengan jumlah halaman yang tercatat. Hasil potongnya tetap sama.

---

## 5. Di mana tepatnya titik potong?

Titik potong berada di batas halaman yang paling dekat dengan titik tengah Halaman A dan Halaman B.

```
halaman_awal_File_2 = ⌊(A + B) ÷ 2⌋ + 1
File 1 = halaman 1 … halaman_awal_File_2 − 1
File 2 = halaman_awal_File_2 … halaman terakhir
```

| A | B | Titik tengah | File 1 | File 2 |
|---|---|---|---|---|
| 10 | 11 | 10,5 | 1–10 | 11–akhir |
| 10 | 12 | 11 | 1–11 | 12–akhir |
| 10 | 13 | 11,5 | 1–11 | 12–akhir |
| 1 | 2 | 1,5 | 1 | 2–akhir |

Bila titik tengah jatuh tepat pada satu halaman (A = 10, B = 12), halaman itu ikut File 1. Urutan A dan B boleh terbalik; 11 dan 10 memberi hasil yang sama dengan 10 dan 11. Angka boleh diketik dengan digit Arab, Persia, Devanagari, atau angka lebar Jepang/Tiongkok.

Bila sebuah halaman dimulai di tengah baris tabel, seluruh baris itu ikut File 2 dan Anda diberi tahu.

---

## 6. Dari mana nomor halaman berasal?

Berkas `.docx` menyimpan aliran teks, bukan halaman. Letak "halaman 10 berakhir" ditentukan oleh Word saat menata dokumen dengan *font* dan *printer driver* yang ada. Karena itu WordSplitter memakai dua sumber, keduanya berasal dari Word:

| Keadaan | Sumber | Ketepatan |
|---|---|---|
| Windows dengan Word 2016 atau lebih baru | WordSplitter meminta Word menata salinan dokumen dan menandai awal setiap halaman | Sama dengan yang Anda lihat di Word |
| macOS, Linux, Android, *browser*, atau Windows tanpa Word | Tanda halaman yang ditulis Word ke dalam file setiap kali dokumen disimpan | Sesuai dengan tampilan Word saat file terakhir disimpan |

Word tidak menulis tanda untuk halaman yang diawali paragraf kosong. Letak halaman seperti itu diperkirakan dari jarak antartanda dan jumlah halaman yang dicatat Word. Bila tanda dan jumlah halaman tidak cocok, aplikasi menampilkan peringatan berwarna agar Anda memeriksa kata-kata pertama File 2 di pratinjau.

Pada 102 dokumen buatan Word yang diperiksa tanpa bantuan Word, 72 cocok di setiap halaman. Tiga puluh sisanya, kebanyakan berisi tabel dengan sel yang digabung, semuanya disertai peringatan itu.

Bila dokumen disunting dengan aplikasi selain Word, buka dan simpan sekali di Word agar tandanya diperbarui.

---

## 7. Cara kerja di balik layar

```
┌────────────────────────────┐          ┌────────────────────────────┐
│  web/   tampilan           │          │  app/   program desktop    │
│  HTML, CSS, JavaScript     │ ◀──────▶ │  file, dialog, dan Word    │
└─────────────┬──────────────┘  lokal   └─────────────┬──────────────┘
              │ WebAssembly                           │ Rust
              ▼                                       ▼
┌────────────────────────────────────────────────────────────────────┐
│  core/   mesin pemotong, sama persis di semua sistem operasi       │
└────────────────────────────────────────────────────────────────────┘
```

Satu mesin dan satu tampilan dipakai di semua sistem. Pada versi *browser*, mesin berjalan di dalam halaman sebagai WebAssembly. Pada versi desktop, program kecil melayani halaman yang sama hanya untuk komputer itu sendiri (`127.0.0.1`, dengan alamat acak yang berganti setiap kali dibuka), lalu berhenti sendiri lima detik setelah jendela ditutup.

**Cara memotong.** Dokumen tidak pernah dibangun ulang. File 1 adalah byte asli sebelum titik potong, File 2 adalah byte asli sesudahnya. *Styles*, *theme*, penomoran, tabel, gambar, *hyperlink*, catatan kaki, dan revisi ikut apa adanya. Yang disesuaikan hanya yang perlu:

* *header* dan *footer* yang diwarisi dari *section* sebelumnya disalin ke File 2, dan setiap *section* mempertahankan ukuran halaman, orientasi, dan gaya nomornya;
* baris judul tabel yang berulang ikut dibawa ke File 2;
* *page break* di ujung File 1 dibuang agar tidak ada halaman kosong;
* *field* yang terpotong, misalnya daftar isi atau daftar pustaka Zotero/Mendeley, diubah menjadi teks biasa dan Anda diberi tahu;
* *bookmark* yang melintasi titik potong ditutup di File 1 dan dibuka kembali di File 2, sedangkan komentar ikut ke File 2;
* gambar dan lampiran yang hanya dipakai bagian lain tidak ikut disimpan.

Setelah dipotong, teks File 1 ditambah File 2 dibandingkan dengan teks dokumen asli. Bila ada satu huruf yang berbeda, tidak ada file yang disimpan.

---

## 8. Jaminan keamanan data

* File asli hanya dibaca. Word, bila dipakai, hanya membuka salinan di folder kerja pribadi.
* Kedua hasil dibuat dan diperiksa di memori sebelum satu byte pun ditulis ke folder tujuan.
* Kedua file disimpan bersama atau tidak sama sekali. Bila penyimpanan gagal di tengah jalan, file lama yang akan ditimpa dikembalikan persis seperti semula.
* Dokumen yang berubah setelah dihitung akan dihitung ulang, dan Anda diminta memastikan Halaman A dan B.
* "Hapus file asli" memindahkan file ke Recycle Bin atau Trash. Di drive Windows yang tidak memilikinya, file dihapus permanen, dan hal ini disebutkan di dialog konfirmasi.
* Word yang menampilkan pertanyaan atau macet dihentikan otomatis, lalu posisi halaman yang tersimpan di file dipakai sebagai gantinya. Word milik WordSplitter ikut mati bila WordSplitter dimatikan paksa. Word yang sedang Anda pakai tidak disentuh.
* Versi *browser* dilarang membuka koneksi ke alamat lain oleh aturan keamanan di dalam file itu sendiri.

---

## 9. Ukuran dan kecepatan

Diukur pada Windows 11 dengan dokumen di folder `samples/`.

| | Versi 2.0 | Versi 3.0 desktop | Versi 3.0 *browser* |
|---|---|---|---|
| Ukuran | 16,4 MB | 1,9 MB | 1,0 MB |
| Menghitung halaman | 0,9–2,5 detik | 1,4–3,3 detik dengan Word | kurang dari 0,01 detik |
| Memisahkan | 1,3–4,3 detik | 0,1 detik | kurang dari 0,03 detik |
| CPU saat idle (15 detik) | 2,4 juta siklus | 0 siklus | – |
| Memori proses saat idle | 24 MB | 2,5 MB | – |

Angka memori versi 3.0 adalah milik program WordSplitter saja. Jendelanya digambar oleh Edge atau Chrome, yang memakai tambahan sekitar 190 MB selama jendela terbuka, setara dengan satu tab *browser*.

Dokumen 348 halaman dipotong dengan tepat menjadi 174 dan 174 halaman, dalam 0,1 detik di *browser*.

---

## 10. Bahasa dan tema

Antarmuka tersedia dalam 30 bahasa. Bahasa awal mengikuti bahasa sistem, dan bisa diganti kapan saja dari menu di kanan atas.

English · Bahasa Indonesia · Bahasa Melayu · Basa Jawa · Deutsch · Español · Filipino · Français · Italiano · Kiswahili · Nederlands · Polski · Português (Brasil) · Tiếng Việt · Türkçe · Русский · Українська · العربية · فارسی · اردو · हिन्दी · मराठी · বাংলা · தமிழ் · తెలుగు · ไทย · 简体中文 · 繁體中文 · 日本語 · 한국어

* Arab, Persia, dan Urdu memakai tata letak cermin kanan-ke-kiri.
* Satuan ukuran dan tanda desimal mengikuti bahasa, misalnya `1,50 Mo` dalam bahasa Prancis.
* Dokumen latihan di Panduan dibuat dalam bahasa yang sedang dipakai, termasuk arah teks kanan-ke-kiri.

Tema **Terang** dan **Gelap** tersedia. Pilihan awal mengikuti setelan sistem. Pilihan bahasa dan tema diingat untuk pemakaian berikutnya.

---

## Lisensi

[MIT](LICENSE) © 2026 Ibnu Khoirul Anwar (NuRichter)
