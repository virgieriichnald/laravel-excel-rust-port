# Laravel-Excel 4.x: port ke Rust

Port Rust dari [maatwebsite/excel](https://github.com/Maatwebsite/Laravel-Excel) 4.x (Laravel-Excel). Tujuannya: file yang ditulis dan dibaca port Rust harus sama dengan yang dihasilkan versi PHP, dan setiap bagian diverifikasi terhadap PhpSpreadsheet 5.13 (library yang dipakai Laravel-Excel).

## Isi repo

- `rust/`: crate `laravel_excel_port` (Rust, edition 2021).
- `PORTING-RUST.md`: spesifikasi port, dibagi per tahap (§1–§34). Setiap tahap mencatat hasil verifikasi, temuan kritik, dan deviasi yang tersisa. **Catatan pekerjaan yang sudah dan belum selesai ada di §33 dan di bagian "Status" di bawah.**
- `verification/php/`: tes PHPUnit (folder `e2e/`) dan skrip PHP (folder `scripts/`) yang dipakai untuk membandingkan keluaran PHP dan Rust.
- `LICENSE`: lisensi MIT dari proyek asli.

## Menjalankan

```bash
cd rust
cargo test          # 174 tes unit
cargo clippy --all-targets
```

Verifikasi terhadap PHP butuh PHP 8.3 dan dependency Composer. `verification/php/e2e/composer.json` memakai path lokal ke paket Laravel-Excel (`"url": "D:/Laravel-Excel-4.x"`), jadi path itu harus disesuaikan dengan lokasi paket di mesin Anda sebelum `composer install`. Skrip di `verification/php/scripts/` membaca file `.xlsx` yang dibuat tes atau probe. Path di dalamnya juga perlu disesuaikan.

## Status

### Sudah dikerjakan dan diverifikasi
- Ekspor dan impor XLSX dan CSV, termasuk `WithHeadings`, `WithColumns`, `WithCustomStartCell`, dan `WithMultipleSheets`.
- Format tanggal, angka, border, dan number format.
- Hyperlink, termasuk URL relatif (`file://` + path), `mailto:`, `file:///`, dan URL Unicode. `internal:` ditulis sebagai link lokal (lihat deviasi).
- Rich text: ekspor HTML ke rich text (30 kasus, readback sama dengan PHP), impor rich text dengan entitas HTML 4.01 (253 nama), warna tema dan indexed.
- Komentar kolom (`comment()`): 8 sel dibaca identik dengan PHP.
- Proteksi sheet (dengan dan tanpa password), page break, dan print area (satu rentang).
- Impor ODS (`Excel::import`): nilai sesuai `toArray` Laravel (66 sel dibandingkan, tanpa beda), formula dibalik ke sintaks Excel (lihat §39).
- Ekspor ODS (`Excel::ODS`): nilai, tipe sel, formula (dikonversi ke sintaks ODS seperti `Writer\Ods\Formula`), dan judul sheet. Dua sheet dibaca ulang identik dengan PHP.
- Drawing (`WithDrawings`) di XLSX: gambar dengan koordinat, offset, dan ukuran. Dibandingkan dengan PhpSpreadsheet (§41). Jenis anchor berbeda (`twoCellAnchor` dibanding `oneCellAnchor`).
- Ekspor PDF (`Excel::DOMPDF`) lewat `html2pdf-rs` (fork dompdf-rust, dikunci ke commit). Teks dan ukuran halaman sama dengan dompdf; posisi tabel berbeda (lihat §38).
- Ekspor HTML (`Excel::HTML`): nilai sel dan struktur tabel per sheet, diverifikasi dengan reader HTML PhpSpreadsheet. CSS gaya tidak ditulis.
- Impor HTML: nilai sel dan kursor baris/kolom mengikuti `Reader\Html` PhpSpreadsheet, 12 file uji identik. Gaya, gambar, dan komentar tidak dibaca.
- Freeze pane, lebar kolom, dan style per rentang.
- Lifecycle events (`BeforeExport`, `BeforeSheet`, `AfterSheet`, `BeforeWriting`).
- Queue driver `sync`.

### Belum dikerjakan
- **Chart** (`WithCharts`): kolom, bertumpuk, batang, garis, area, pie, doughnut (§42). Belum: scatter, bubble, combo, data label.
- **Model import:** perlu keputusan, trait persist sendiri atau integrasi `sqlx`.
- **Impor PDF dan export/impor XLS (BIFF).**
- **Event selain lifecycle, dan queue driver selain sync.**
- Break `0` dan `1048576`, serta lebih dari 1023 break unik (lihat §31–32).
- Password kosong pada proteksi sheet: PHP menulis `CE4B`, Rust menulis tanpa password. Belum diuji di Excel.

### Deviasi yang diketahui
- `Int` di atas 2^53 dibulatkan (ditulis sebagai `f64`).
- Tanggal dengan tahun dua digit: PHP memakai heuristik `date_parse`, Rust mengembalikan teks.
- URL di atas 2080 karakter ditolak (batas Excel). PHP menulisnya.
- `internal:Sheet1!A1` ditulis sebagai link lokal (`location=`), PHP menulisnya sebagai target eksternal.
- Formula XLSX menulis nilai cache `0` (`rust_xlsxwriter`), PHP tidak menulisnya.
- Posisi dan lebar tabel PDF berbeda dari dompdf (layout `html2pdf-rs`). Lebar kolom dan tinggi baris kustom belum dibaca. Formula di PDF tidak dihitung.
- Closure pada `url()`, `tooltip()`, dan `comment()` tidak didukung. Hanya nilai statis.
- Penulisan hex warna pada `toHtml`: huruf besar-kecil berbeda dari PHP.
- Komentar dengan author lebih dari 52 karakter UTF-16 diabaikan oleh `rust_xlsxwriter`.

Daftar lengkap dan rincian verifikasi ada di `PORTING-RUST.md`.
