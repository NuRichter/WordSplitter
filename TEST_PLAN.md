# Test Plan WordSplitter 3.0

Pengujian dibagi menjadi tiga lapis.

1. **Pengujian otomatis** di `core/tests`, `app/tests`, dan di dalam kode. Semuanya berjalan di Windows, macOS, dan Linux. Bila Microsoft Word terpasang, Word ikut menghitung halaman hasil.
2. **Pemeriksaan dengan Microsoft Word asli** pada dokumen yang sengaja dibuat sulit.
3. **Pemeriksaan manual** untuk hal yang hanya bisa dinilai manusia: tampilan, bahasa, dan rasa pakai.

---

## A. Pengujian otomatis

```
cargo test
```

`build.bat` (Windows) dan `sh build.sh` (macOS, Linux, BSD) menjalankan seluruh pengujian, lalu menaruh program dan `WordSplitter.html` di folder `dist`. Build berhenti bila ada pengujian yang gagal.

Hasil terakhir: **50 pengujian, semuanya lulus** pada Windows 11 dengan Word 16.

Selain itu mesin pemotong diuji dengan 100.000 dokumen acak, sebagian sengaja dirusak: tidak ada yang membuat program berhenti, dan pada setiap potongan teks File 1 ditambah File 2 sama dengan dokumen asli. Dokumen dengan 200.000 elemen bersarang ditolak dengan pesan, bukan membuat program berhenti.

| Berkas | Cakupan utama |
|---|---|
| `core/src` (9) | Angka halaman dalam berbagai digit, aturan titik tengah, aturan nama file, pembacaan XML |
| `core/tests/cut.rs` (17) | File 1 + File 2 = dokumen asli di setiap titik potong; *section*, *header* warisan, baris judul tabel, *field*, *bookmark*, revisi, *page break* di ujung File 1 |
| `core/tests/pages.rs` (12) | Letak halaman dari tanda Word dan dari tanda yang tersimpan, termasuk baris tabel panjang dan halaman yang diawali paragraf kosong; dokumen di `samples/` |
| `core/tests/locales.rs` (3) | 30 bahasa lengkap, kunci yang dipakai sama dengan kunci yang ada, setiap bahasa muncul di menu |
| `app/src` (8) | Simpan dua file atau tidak sama sekali, pemulihan file lama, izin timpa, penolakan file yang tidak bisa dipotong, setelan |
| `app/tests/round_trip.rs` (1) | Program sungguhan memisahkan dokumen di `samples/`; file asli tidak berubah; Word menghitung halaman kedua hasil |

---

## B. Pemeriksaan dengan Microsoft Word asli

Diukur dengan Word 16 pada Windows 11. Kolom hasil berisi jumlah halaman File 1/File 2.

### B.1 Skenario README

| Dokumen | A\|B | Dengan Word | Tanpa Word | Pemeriksaan |
|---|---|---|---|---|
| 01 dasar | 6\|7 | 6/6 | 6/6 | – |
| 01 dasar | 6\|8 | 7/5 | 7/5 | aturan titik tengah |
| 02 skripsi | 3\|4 | 3/16 | 3/16 | romawi + "Bagian Awal" di File 1, "BAB 1" + "Isi Skripsi" di File 2 |
| 02 skripsi | 9\|10 | 9/10 | 9/10 | *header* bab di File 2 |
| 02 skripsi | 13\|14 | 13/6 | 13/6 | File 2 *landscape* |
| 02 skripsi | 16\|17 | 16/3 | 16/3 | File 2 dibuka baris judul tabel |
| 03 lacak perubahan | 4\|5 | 4/4 | 4/4 | 2 revisi asli tetap di File 1 |

### B.2 Dokumen sulit, dipotong di setiap halaman

| Dokumen | Hasil |
|---|---|
| Teks mengalir, kolom, *Track Changes*, *page break* manual | Semua potongan tepat, dengan dan tanpa Word |
| *Section* dengan halaman ganjil/genap | Tepat, kecuali halaman kosong yang disisipkan Word sendiri sebelum *section* genap |
| Tabel panjang dan tabel bersarang | Tepat dengan Word; tanpa Word jumlah halaman tabel bersarang bisa meleset satu dan peringatan tampil |
| Catatan kaki dan catatan akhir | Tepat; catatan akhir milik File 1 pindah ke akhir File 1 |
| Tabel dengan sel yang digabung ke bawah, juga di dalam tabel lain | Tepat dengan Word |
| Komentar dan balasannya, persamaan, gambar besar yang ditampilkan kecil, bentuk dan kotak teks, *field* nama file | Tepat; jumlah komentar, persamaan, gambar, bentuk, dan revisi File 1 + File 2 sama dengan aslinya, gambar tidak dikompresi ulang |
| Disimpan dalam tampilan *Web Layout*, *Outline*, atau *Draft* | Tepat; Word diminta menata ulang sebagai tampilan cetak |
| Dilindungi sebagai *read-only* atau formulir, ditandai *Final*, format *Strict*, mode kompatibilitas 2007, berisi *mail merge* | Tepat; perlindungan dan tanda *Final* tetap ada di kedua hasil. Formulir yang dikunci kata sandi dihitung dari posisi yang tersimpan |
| 348 halaman | 174/174 |

### B.3 Letak halaman tanpa Word

102 dokumen buatan Word dibandingkan dengan letak halaman menurut Word: 72 cocok di setiap halaman, 30 meleset dan semuanya disertai peringatan, 0 meleset tanpa peringatan. Yang meleset kebanyakan berisi tabel dengan sel yang digabung ke bawah.

### B.4 Ketahanan

| Skenario | Hasil |
|---|---|
| Batal saat Word sedang bekerja | Berhenti dalam 0,1 detik; dokumen yang sama bisa langsung dibuka lagi |
| WordSplitter dimatikan paksa saat Word bekerja | 0 proses Word tersisa setelah 1,5 detik |
| Dokumen sedang terbuka dan disunting di Word lain | Versi yang terakhir disimpan terhitung dan terpisah dengan benar |
| Dokumen berubah setelah dihitung | Pesan tampil, dokumen dihitung ulang |
| File tujuan sudah ada | Ditolak tanpa izin, ditimpa hanya setelah dipilih |
| Halaman dimuat ulang 300 kali berturut-turut | 0 gagal |
| Alamat salah atau nama *host* asing | Ditolak dengan 404 |
| Permintaan rusak, baris sepanjang 3 MB, 300 koneksi yang diputus di tengah | Ditolak atau diabaikan; program tetap melayani |
| Dua jendela terbuka, satu ditutup | Program tetap berjalan; berhenti 5 detik setelah jendela terakhir ditutup |
| Nama tujuan sudah dipakai sebuah folder | Ditolak dengan pesan; folder itu tidak disentuh |
| File tujuan sedang dibuka program lain | Tidak ada yang disimpan; file lama tetap utuh |
| Dokumen asli di drive `subst` | Masuk Recycle Bin, tidak terhapus permanen |
| Dokumen latihan yang sudah diubah pemakai | Tidak ditimpa; dokumen latihan baru diberi nomor |
| Nama file dengan huruf Arab, Tionghoa, emoji, `#`, dan `%20` | Terbaca dan tersimpan dengan benar |

### B.5 Sistem operasi

| Sistem | Yang sudah diperiksa |
|---|---|
| Windows 11 x64 | Program, jendela, dialog file, Recycle Bin, Word, versi *browser* di Chrome |
| Linux x86-64 | Program statis di sistem tanpa pustaka apa pun: memisahkan lewat terminal dan lewat jendela *browser*; hasilnya diperiksa dengan Word |
| Aplikasi web | Bisa dipasang, lalu terbuka dan memisahkan tanpa koneksi (Chrome) |
| FreeBSD, NetBSD | Kode lolos pemeriksaan kompilator; dipakai lewat versi *browser* |

### B.6 Paket rilis

Setiap *push* membuat semua paket di GitHub Actions lalu mencoba masing-masing seperti pemakai: menghitung halaman, memisahkan, menolak menimpa file, dan membuka halaman jendela (`packaging/smoke.sh`).

| Paket | Dicoba di |
|---|---|
| Windows x64, x86 | Windows Server terbaru |
| Windows ARM64 | Windows 11 ARM64 |
| macOS (Intel dan Apple Silicon dalam satu program) | macOS terbaru, langsung dari *disk image* |
| `.deb` | Debian stable dan Ubuntu 24.04 (x86-64), Debian stable (ARM64) |
| `.rpm` | Fedora dan openSUSE Tumbleweed (x86-64), Fedora (ARM64) |
| `.pkg.tar.zst` | Arch Linux (x86-64) |
| `.tar.gz` | Alpine (x86-64 dan ARM64) |
| Android | Emulator Android 14: aplikasi terbuka dan halaman di dalamnya berjalan |

Rilis hanya dibuat bila semua percobaan di atas lulus.

---

## C. Pemeriksaan manual

| No | Skenario | Kriteria lulus |
|---|---|---|
| 1 | Buka Panduan, tekan *Buat contoh dan coba*, tekan Pisahkan | Dokumen latihan muncul di `Documents/WordSplitter`, Halaman A/B terisi 6/7, hasil 6 dan 6 halaman |
| 2 | Ganti ke setiap bahasa | Tidak ada teks terpotong, istilah wajar untuk penutur asli |
| 3 | Bahasa Arab, Persia, Urdu | Tata letak cermin, rentang halaman dan `.docx` terbaca benar |
| 4 | Tema terang dan gelap | Semua kontrol terbaca |
| 5 | Layar 1366×768 dan layar ponsel 320–480 piksel | Semua kontrol bisa dijangkau tanpa geser ke samping |
| 6 | Input halaman salah (`0`, `-3`, `abc`, kosong, A = B, melebihi jumlah halaman) | Pesan merah yang jelas, tombol Pisahkan tidak menghasilkan file |
| 7 | Nama file sudah ada | Dialog *Timpa* / *Pakai nama lain* / *Batal* bekerja sesuai label |
| 8 | Hapus file asli | File asli masuk Recycle Bin atau Trash |
| 9 | Tutup jendela | Program berhenti dalam lima detik, tidak ada Word tersisa |
| 10 | macOS: buka `WordSplitter.app` | Jendela terbuka, dialog file tampil, file asli masuk Trash |
| 11 | Linux dengan dan tanpa `zenity`/`kdialog` | Dialog file tampil; tanpa keduanya pemilih file *browser* yang tampil |
| 12 | Aplikasi Android: pilih dokumen, pisahkan, tekan kedua tombol **Unduh** | Pemilih file sistem tampil, kedua hasil tersimpan di tempat yang dipilih, tombol *Back* menutup dialog |
| 13 | Aplikasi web di iPhone atau iPad: *Tambahkan ke Layar Utama*, lalu buka dalam mode pesawat | Aplikasi terbuka tanpa koneksi dan kedua hasil bisa disimpan ke *Files* |
