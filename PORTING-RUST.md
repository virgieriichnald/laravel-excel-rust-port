# Porting spec: maatwebsite/excel 4.x → Rust

Dokumen ini merangkum perilaku yang harus dipertahankan saat porting ke Rust.
Sumber: seluruh `src/` dan `config/excel.php` (v4.x). Setiap klaim di sini
merujuk ke file PHP asli, sehingga bisa diverifikasi ulang.

Catatan keadaan repo:
- Tidak ada folder `tests/` (meski `composer.json` memetakannya). Tidak ada
  test referensi untuk memverifikasi kompatibilitas. Golden test harus dibuat
  dari output PHP asli.
- Bukan git repository.

---

## 1. Peta modul

| Area | PHP (`src/`) | Catatan |
|---|---|---|
| Facade | `Excel.php`, `Exporter.php`, `Importer.php` | download/store/queue/raw, import/toArray/toCollection/queueImport |
| Export | `Writer.php`, `Sheet.php` (export), `QueuedWriter.php`, `Jobs/*` | pipeline open → append → close → write |
| Import | `Reader.php`, `Sheet.php` (import), `ChunkReader.php`, `Jobs/ReadChunk.php` | load → per sheet → row callbacks |
| Kolom | `Columns/*` | `Column`, `ColumnCollection`, tipe kolom |
| Baris/sel | `Row.php`, `Cell.php` | cache baris, null/empty, pipeline middleware |
| Heading | `Imports/HeadingRow*`, `Helpers/*` | slug formatter, grouped heading |
| Validasi | `Validators/*` | Laravel-validation per baris |
| Model import | `Imports/ModelImporter.php`, `ModelManager.php` | batch insert/upsert |
| File | `Files/*`, `Factories/*` | temp file lokal/remote, deteksi tipe |
| Konfigurasi | `config/excel.php` | nilai default harus identik |

Ketergantungan eksternal yang harus diganti:
- PhpSpreadsheet (reader/writer XLSX, XLS, ODS, CSV, HTML, PDF) → crate `calamine` (baca) dan `rust_xlsxwriter` (tulis XLSX), `csv` untuk CSV.
- Laravel (container, queue, cache, validation, filesystem, Eloquent) → tidak ada padanan langsung; perlu trait/abstraksi sendiri.

---

## 2. Alur ekspor

### 2.1 `Writer::export` (sinkron)
1. `open()`: pasang value binder, buat spreadsheet baru atau muat template (`WithExportTemplate`), set properties dokumen (config `exports.properties` lalu `WithProperties` lalu `WithTitle`), background color, default styles.
2. Untuk setiap sheet (`WithMultipleSheets::sheets()` atau dirinya sendiri):
   - sheet baru (atau sheet template ke-n jika `WithExportTemplate`).
   - `Sheet::export()` → `open()` → handler sumber data → `close()`.
3. `write()`: set sheet aktif ke 0, tulis file, `disconnectWorksheets`.

### 2.2 `Sheet::open`
- Judul sheet (`WithTitle`): hapus karakter `* : / \ ? [ ]`, potong ke 31 karakter (batas Excel).
- Kombinasi konsern yang dilarang → exception:
  - `FromQuery|FromCollection|FromArray|FromScout` + `FromView`.
  - `WithColumns` + `WithHeadings`; `WithColumns` + `WithMapping`.
- `WithColumns`: bangun `ColumnCollection::makeFrom()`; kolom dengan `hasMultiple()` → error (hanya boleh di impor). Tulis heading dari `Column::title()`.
- `WithHeadings` (tanpa kolom): `append(headings, startCell)`. Jika `WithCustomStartCell`, pakai start cell.

### 2.3 Handler sumber data (`Handlers/*`)
Urutan registrasi: `FromGenerator`, `FromIterator`, `FromArray`, `FromCollection`, `FromScout`, `FromQuery`, `FromView`. `HandlerRegistry::register` memakai `array_unshift`, jadi handler terakhir terdaftar dicoba lebih dulu (perilaku yang harus dicermati saat port).

Kelas yang mengimplementasikan lebih dari satu interface (`FromQuery` dsb.) punya `buildJobs()` untuk mode antrean.

### 2.4 `Sheet::appendRows`
- Jika `WithCustomStartCell`, baris ditulis mulai dari start cell.
- `prepareRows()` (jika ada), lalu `WithMapping::map()` per baris.
- `mapArraybleRow()`: model Eloquent → `attributesToArray()`; `Arrayable` → `toArray()`; object lain → json roundtrip ke array.
- Baris dikelompokkan per 1000 (`chunk(1000)`) lalu `append()`.
- `append()`: jika start cell sudah punya baris (cek `startCellsWithRows` atau `cellExists`), tulis di baris `highestRow + 1`. Ini memungkinkan beberapa sumber data menambah ke sheet yang sama.
- `strictNullComparison` (`WithStrictNullComparison` atau config `strict_null_comparison`): menentukan apakah `null` dianggap nilai.

### 2.5 `Sheet::close` (urutan penting)
1. Kolom: `afterWriting` (auto filter, format kolom, style kolom, lebar, filter).
2. `WithCharts` → `addCharts`; `WithDrawings` → `addDrawings`.
3. `WithColumnFormatting`, `ShouldAutoSize` (hanya kolom yang lebarnya `-1`), `WithFreezePane`, `WithTabColor`, `WithSheetProtection`, `WithPageBreaks`, `WithPrintArea`, `WithColumnWidths`, `WithStyles`.
4. Event `AfterSheet`.

Catatan: `WithColumns` bisa menimpa `WithColumnFormatting`/`WithColumnWidths`/`WithStyles`. Konsern sheet-level menang jika tumpang tindih (sesuai doc di `WithColumns.php`).

### 2.6 Queue export
`QueuedWriter::store`:
- Buat `TemporaryFile`, bangun job per sheet: `QueueExport` (buka workbook, pre-create sheet), job `AppendDataToSheet` / `AppendQueryToSheet` / `AppendPaginatedToSheet` / `AppendViewToSheet`, lalu `CloseSheet` per sheet, lalu `StoreQueuedExport` (salin ke disk).
- `ShouldBatch` → `Bus::batch`, selain itu chain `PendingDispatch`.
- Setiap job membuka ulang file temporer (`reopen`) lalu menulis ulang. Ini mahal; desain Rust sebaiknya menghindarinya bila memungkinkan, tetapi harus menghasilkan file akhir yang sama.

### 2.7 Kolom, pemetaan letter
- `Column::make(title, attribute)`: attribute default `Str::snake(title)`.
- Kunci posisional (`0 => Column`) diberi index `index + columnOffset`, dengan offset `startCell` (0 jika tidak ada start cell).
- Kunci huruf (`'D' => Column`) bersifat absolut.
- Dua kolom di huruf yang sama → `ColumnCollisionException`.
- Kolom tanpa title dan tanpa key bukan data (`isReadable()` false).

---

## 3. Alur impor

### 3.1 `Reader::read` / `toArray` / `toCollection`
1. `getReader()`: deteksi tipe (`FileTypeDetector`: ekstensi → `config('excel.extension_detector')`; `null` jika tidak dikenal lalu `IOFactory::identify`). Salin file ke temp.
2. `ShouldQueue` tanpa `WithChunkReading` → `InvalidArgumentException`.
3. `WithChunkReading` → `ChunkReader::read` (lihat 3.4).
4. `loadSpreadsheet`: `buildSheetImports` (WithMultipleSheets → `sheets()`), `setLoadSheetsOnly` jika key berupa nama; sheet tanpa import khusus memakai import utama.
5. Per sheet: `Sheet::make()` (index numerik atau nama). Sheet tidak ditemukan → `SkipsUnknownSheets::onUnknownSheet` atau `SheetNotFoundException`.
6. `Sheet::import` atau `toArray`.
7. Transaksi per `transactions` (default `db`). `NullTransactionHandler` jika `null`.

### 3.2 Pembacaan baris (`Sheet::toArray` / `import`)
- Baris heading = `HeadingRowExtractor::headingRow()` (default 1). Start row = heading + 1 (atau `WithStartRow`).
- `EndRowFinder`: `WithLimit` → `start - 1 + limit`, dibatasi `highestRow`.
- `HeadingRowFormatter` default `slug` (`Str::slug($v, '_')`). Heading kosong → kunci = indeks asli (0-based). Formatter kustom lewat `extend()`.
- Heading duplikat (`WithGroupedHeadingRow`): nilai dikumpulkan jadi array per heading.
- `Row::toArray`: sel tanpa heading → kunci numerik. Heading kosong → kunci indeks. Hasil di-cache per argumen.
- `Row::isEmpty`: `null` dan `''` = kosong; `0` dan `false` = nilai.
- `SkipsEmptyRows` + `isEmptyWhen()`: skip baris.
- `WithColumnLimit` → `endColumn()`.
- `WithMapping::map()` per baris (dipanggil di `toArray`).
- `WithValidation`: `prepareForValidation` lalu validasi per baris.
  - Pesan `RowSkippedException` (`SkipsOnFailure`) → baris dibuang.
  - Selain itu `ValidationException` dengan `Failure[]`.
  - Aturan `required_*` dipetakan ke kolom `*.name` (`RowValidator::prefixColumns`).
- `SkipsOnError`: error per baris ditelan dan dilaporkan ke `onError()`.

### 3.3 Nilai sel (`Cell::getValue`)
1. Null → `$nullValue`.
2. `RichText` → plain text.
3. `WithCalculatedFormulas` → nilai hasil formula; gagal → nilai lama.
4. `WithFormatData` → `NumberFormat::toFormattedString` (nilai sesuai tampilan).
5. Pipeline middleware `config('excel.imports.cells.middleware')` (default kosong; `TrimCellValue`, `ConvertEmptyCellValuesToNull` tersedia).

### 3.4 Chunk reading (`ChunkReader` + `ReadChunk`)
- Per sheet: start row, end row (`EndRowFinder` memakai `totalRows` dari `listWorksheetInfo`).
- Satu job per chunk `[currentRow, currentRow + chunkSize)`. `ChunkReadFilter` hanya membaca heading row dan rentang chunk.
- `ShouldQueue` → dispatch chain; `ShouldBatch` → `Bus::batch`; `ShouldQueueWithoutChain` → dispatch langsung dengan dependensi.
- Tanpa queue: jalankan semua chunk sinkron (`dispatchNow`), lalu `AfterImportJob`.
- `AfterImportJob` polling dependensi via cache (`laravel-excel/read-chunk/<id>`), lalu `afterImport`.

### 3.5 Model import (`ToModel`)
- `ModelImporter`: baris diakumulasi; flush per `WithBatchInserts::batchSize()` (default 1).
- `ModelManager::flush` menurut mode:
  - `WithUpserts` → `upsert()` (mass) atau `save` per model.
  - `WithSkipDuplicates` → `insertOrIgnore`.
  - `PersistRelations` → cascade persist (BelongsTo sebelum parent, BelongsToMany setelah).
  - Default → `insert()` (mass) atau `saveOrFail()`.
- `timestamps`: diisi hanya jika null; untuk upsert, Eloquent yang mengurus.
- `SkipsOnError` menelan exception per flush.

### 3.6 `ColumnCollection::makeFrom` untuk impor
- Heading dicocokkan lewat `headingMap` (duplikat: yang pertama menang).
- Kolom yang tidak cocok dengan heading → `unmatched`, dibaca sebagai `null`.
- `Row::toArrayWithColumns`: isi `null` untuk unmatched; sel dibaca melalui `Column::read()`.

### 3.7 Pembacaan kolom (`Column::read`)
- `formatted` (tri-state, default ikut `WithFormatData`): `getFormattedValue()` jika true, `getCalculatedValue()` jika false.
- `nullable` dan nilai kosong (`blank`) → `null`.
- `cast()` per tipe, lalu `attribute` Closure bila ada: `fn($value, $cell)`.

### 3.8 Penulisan kolom (`Column::write`)
- Nilai: `resolveValue` → `data_get` (array, object, ArrayAccess, relasi Eloquent).
- `toExcelValue` per tipe.
- `null` + `nullable` → `TYPE_NULL`; `type` → `setValueExplicit`; selain itu `setValue` (value binder).
- Callback `writing()`, style sel (`CellStyle`), komentar, lalu dimensi kolom dan format di `afterWriting()`.

---

## 4. Tipe kolom (`Columns/*`)

| Kelas | Tipe sel | Format default | Export (`toExcelValue`) | Import (`cast`) |
|---|---|---|---|---|
| `Text` | string | `@` (FORMAT_TEXT) | `(string)` | `(string)`; `formatted` = true |
| `Number` | numeric | `#,##0` | `int` jika format FORMAT_NUMBER, selain `float` | sama |
| `Decimal` | numeric | `0.00` | `(float)` | `(float)` |
| `Percentage` | numeric | `0%` | `float`; `fromWholeNumbers` membagi 100 | `float`; kalikan 100 |
| `Price` | numeric | `#,##0` | format mata uang (`inEuros`, `inDollars`) | - |
| `Boolean` | bool | - | `filter_var(FILTER_VALIDATE_BOOLEAN)` | sama |
| `Date` | numeric | `dd/mm/yyyy` | Excel serial: `DateTimeInterface`, numerik sebagai serial langsung, string via `stringToExcel` | `excelToDateTimeObject`, jam dibuang kecuali `time` |
| `DateTime` | numeric | `dd/mm/yyyy hh:mm` | - | jam dipertahankan |
| `Time` | numeric | `hh:mm:ss` (`DATE_TIME4`) | - | jam dipertahankan |
| `Enum` | int/string | - | `BackedEnum->value` atau `->name` (`byName`) | `tryFrom` atau cocok nama |
| `Formula` | formula | - | - | `getValue()` atau `getCalculatedValue()` (`calculated()`) |
| `Hyperlink` | string | - | sel + URL + tooltip | `url()`/`tooltip()` membaca metadata sel |
| `Image` | - | - | gambar dari path, dikurung di `disk` (`realpath`) | `ImageContent` dari drawing |
| `RichText` | inline | - | HTML → rich text | HTML dari rich text |
| `EmptyCell` | null | - | `TYPE_NULL` | `null` |

Konvensi: `Column::multiple(...)` hanya untuk impor (beberapa nilai dari satu sel).

Penting: `Number::cast` memakai `format === FORMAT_NUMBER` untuk memutuskan int/float. Jika port tidak menyimpan format, perilaku ini akan hilang.

---

## 5. Konfigurasi (`config/excel.php`) yang berdampak

| Kunci | Default | Dampak |
|---|---|---|
| `exports.chunk_size` | `1000` (env `EXCEL_CHUNK_SIZE`) | ukuran batch export dan job |
| `exports.pre_calculate_formulas` | `false` | hitung formula saat tulis |
| `exports.strict_null_comparison` | `false` | `null` dianggap nilai |
| `exports.csv` | delimiter `,` dst. | pengaturan CSV ekspor |
| `exports.properties` | kosong | properti dokumen |
| `imports.read_only` | `true` | baca tanpa style; dinonaktifkan oleh kolom yang butuh style |
| `imports.ignore_empty` | `false` | sel kosong dibaca |
| `imports.heading_row.formatter` | `slug` | format heading |
| `imports.csv.*` | delimiter `null` (tebak), `input_encoding` `GUESS` | pembacaan CSV |
| `imports.cells.middleware` | kosong | pipeline nilai sel |
| `extension_detector` | xlsx/xlsm/xltx/xltm→XLSX; xls/xlt→XLS; ods/ots→ODS; csv→CSV; tsv→TSV; html/htm→HTML; pdf→DOMPDF; dll. | pemetaan ekstensi |
| `value_binder.default` | `DefaultValueBinder` | array di-`json_encode` |
| `cache.driver` | `memory` | cache sel |
| `cache.default_ttl` | `10800` | TTL cache |
| `transactions.handler` | `db` | transaksi per sheet |
| `temporary_files.local_path` | `storage/framework/cache/laravel-excel` | lokasi temp |

---

## 6. Quirk dan perilaku yang harus diikuti (atau sengaja diputuskan)

Ini bukan bug yang saya temukan saat review, tetapi perilaku yang tampak
tidak intuitif dan memengaruhi kompatibilitas:

1. `Excel::TSV = 'Csv'` dan `Excel::CSV = 'Csv'`: TSV dibedakan hanya lewat ekstensi `.tsv` saat menulis.
2. `HeadingRowFormatter::callFormatter` memakai `empty($value)` yang juga true untuk `"0"`. Heading `"0"` akan jatuh ke kunci indeks.
3. `Row::toArray` menyimpan cache per argumen; `Row::offsetGet` memanggil `toArray()` setiap akses (tanpa argumen).
4. `Sheet::toArray` mengatur ulang `rowNumbers` tiap pemanggilan; `validated()` bergantung padanya.
5. `Reader::getReader` memanggil `restoreValueBinder()` lalu menyimpan binder lama; binder adalah state global statis (`Cell::setValueBinder`). Port Rust tidak perlu meniru state global ini, tetapi harus menjaga efek tiap binder.
6. `Writer::open` menyimpan `previousValueBinder` lalu memulihkannya; tidak thread-safe di PHP sendiri. Di Rust, cukup pass binder sebagai parameter.
7. `ImageContent::from` untuk `Drawing` membaca seluruh file ke memori.
8. `CascadePersistManager` masih bertanda `@todo`.
9. `UPGRADE-4.x.md` menyebut `Excel::import` mengembalikan `static|PendingDispatch|PendingBatch`, sedangkan `Excel::toArray` mengembalikan array. Perbedaan tipe kembalian ini perlu dipetakan ke `Result` di Rust.

---

## 7. Ruang lingkup port (usulan)

**Fase 1 (inti, bisa diverifikasi):**
- Model data: `Value` (null/bool/int/float/string/date-serial), `Row`, `Sheet`, `Workbook`.
- Heading row + formatter slug, `LimitFilter`, start/end row, skip empty, `isEmpty`.
- Kolom: `Text`, `Number`, `Decimal`, `Percentage`, `Boolean`, `Date`, `DateTime`, `Time`, `Enum`, `EmptyCell`.
- Ekspor CSV dan XLSX (`rust_xlsxwriter`), impor CSV dan XLSX (`calamine`).
- Ekspor chunked (`chunk_size`) dan impor chunked (tanpa queue).
- Validasi per baris (aturan sederhana), `SkipsEmptyRows`, `SkipsOnError`.
- Golden test: hasil PHP asli dibandingkan dengan hasil Rust (file yang sama atau nilai yang sama).

**Fase 2:**
- Queue/batch (ditangani pemanggil), event bus, `WithEvents`.
- Style, drawing, chart, rich text, hyperlink, komentar, sheet protection, print area, page breaks.
- Model import (perlu ORM; kemungkinan `sqlx` atau trait `Persist`).
- ODS, XLS, HTML, PDF.

**Di luar cakupan:** `ExcelFake`, console command (`make:export`), macro Laravel (`downloadExcel`, `storeExcel`), `Blade` view export.

---

## 8. Prasyarat untuk mulai coding Rust

- Toolchain: `rustup` + `cargo` (belum terpasang di mesin ini).
- Interpreter PHP 8.3 + Composer (untuk membuat golden output; belum terpasang).
- Folder `tests/` atau fixture file untuk verifikasi (saat ini tidak ada).

---

## 9. Status implementasi Rust (`rust/`)

Diverifikasi dengan `cargo test` (toolchain GNU, MinGW dari WinLibs): **60 unit test lulus** (per putaran ini; daftar lengkap di bagian 10–18 untuk tiap fitur).
Belum diverifikasi terhadap PHP (tidak ada PHP 8.3 dan tidak ada golden test).

Sudah diport:
- Nilai, heading slug (`Str::slug`) dan snake key (`Str::snake`), fallback heading kosong/`"0"`.
- Kolom: Text, Number, Decimal, Percentage, Boolean, Date/DateTime/Time (sebagai serial).
- Baca baris: heading, start/limit, skip empty, kunci duplikat (Row: last-wins; kolom: first-wins).
- CSV baca/tulis; XLSX tulis/baca (`rust_xlsxwriter` 0.106, `calamine` 0.40).
- Tanggal Excel 1900 (termasuk aturan tahun kabisat palsu dan pembulatan waktu).

Deviasi yang diketahui (belum sama dengan PHP):
- Baris CSV kosong dilewati oleh crate `csv`; PHP mungkin mempertahankannya.
- `Int` di atas 2^53 kehilangan presisi karena ditulis sebagai f64.
- `NaN` dan `INF` ditulis sebagai teks.
- Serial negatif diterima tanpa error.
- Transliterasi non-ASCII pada slug belum ada.
- Nama sheet: apostrof di awal/akhir dibuang (PHP tidak membuangnya).
- Float besar ke teks memakai notasi `E+` mirip PHP, tetapi tidak selalu identik dengan presisi 14 digit.

Di luar cakupan (bergantung pada Laravel atau kerja besar yang belum dimulai):
- Model import dan `ModelManager` (butuh ORM), queue/batch, event bus, macro Laravel.
- Style, chart, drawing, komentar, proteksi sheet, page break, print area.
- ODS, XLS, HTML, PDF.

---

## 10. Tambahan: orkestrasi, multi-sheet, validasi (putaran 3–5)

Sudah diport: `export.rs` (WithHeadings, WithMapping, WithColumns, WithCustomStartCell,
WithTitle, konflik concern), `import.rs` (WithHeadingRow, WithStartRow, WithLimit,
SkipsEmptyRows, isEmptyWhen, WithColumns baik berbasis heading maupun posisi, WithMapping,
SkipsOnFailure), `validation.rs` (subset aturan Laravel), `export_workbook` /
`import_workbook` (WithMultipleSheets).

Keputusan dan deviasi tambahan:
- Judul sheet dipotong dalam satuan UTF-16 (batas Excel). PHP `Sheet.php` memakai
  `StringHelper::countCharacters` (code point). Untuk judul ASCII sama; untuk emoji berbeda.
- Nama sheet dicocokkan tanpa membedakan huruf besar-kecil (PhpSpreadsheet `getSheetByName`,
  belum diverifikasi).
- CSV hanya memuat sheet pertama (belum diverifikasi terhadap PhpSpreadsheet).
- `email` memakai pendekatan ketat, bukan validator RFC Laravel penuh.
- `min`/`max` membandingkan nilai numerik hanya jika `numeric` atau `integer` ada; jika
  tidak, membandingkan jumlah karakter (mengikuti `getSize` Laravel, dari ingatan, belum
  diverifikasi).
- `WithColumns` tanpa heading row membaca kolom berdasarkan posisi, bukan huruf kolom.
- Chunking tidak mengubah hasil; grid dibangun sepenuhnya di memori.
- Belum ada: `WithValidation` dengan closure dari PHP selain `validate()`, `SkipsUnknownSheets`,
  `WithChunkReading`, model import, event, style, chart, drawing, komentar, dan format ODS/XLS/HTML/PDF.

---

## 11. Chunk reading dan sheet tak dikenal

- `WithChunkReading`: `chunk_size()` membaca baris data dalam jendela. Hasilnya identik dengan pembacaan
  tanpa chunk (diuji pada beberapa ukuran chunk, termasuk `usize::MAX`).
- `limit` berlaku untuk seluruh impor, bukan per chunk. Ini sesuai `EndRowFinder` dan `Sheet::import`
  di PHP (dibaca dari sumber, belum dijalankan).
- Chunk size `0` dianggap tanpa chunk. PHP `ChunkReader.php` akan berulang tanpa henti dengan
  ukuran 0; port Rust sengaja lebih aman. Deviasi yang disengaja.
- `SkipsUnknownSheets`: sheet yang tidak ada menghasilkan daftar kosong dan urutan hasil tetap sejajar.

---

## 12. Format kolom, lebar, dan freeze pane (XLSX)

Sudah diport: `WithColumnFormatting` (format angka per kolom), `WithColumnWidths`, `WithFreezePane`.
Diperiksa dengan membaca XML di dalam file XLSX (`numFmt`, `<col width>`, `<pane>`).

Deviasi:
- Kolom memakai nomor 1-based, bukan huruf (`'B'`) atau rentang (`'B:D'`) seperti PHP.
- Format hanya diterapkan pada sel yang berisi nilai, bukan seluruh kolom sampai baris tertinggi
  seperti `formatColumn` di PHP. Sel yang diisi di Excel setelahnya tidak mewarisi format.
- Kolom di luar `1..=16384` diabaikan, dan lebar yang tidak positif tidak ditulis. PHP tidak
  melakukan validasi ini (belum diverifikasi).
- `Int` di atas 2^53 kehilangan presisi karena ditulis sebagai f64 (Excel hanya menyimpan 15 digit).
- `NaN` dan `INF` ditulis sebagai teks, perilaku PHP belum diverifikasi.
- `freeze (1, 1)` tidak menulis pane, karena tidak membekukan apa pun.

---

## 13. HeadingRowFormatter::extend()

- `ReadOptions::heading_formatter` menggantikan formatter slug default untuk satu impor.
- Deviasi: PHP `HeadingRowFormatter::extend()` mendaftarkan formatter secara global (per proses).
  Rust memakainya per opsi impor, sehingga tidak ada efek samping antar impor.
- Deviasi: Rust memakai `fn` pointer, jadi closure yang menangkap variabel tidak bisa dipakai langsung.
- Kolom di luar heading memakai kunci integer berikutnya (`max + 1`), sama seperti `$cells[]` di PHP.
  Sebelumnya kunci berurutan dari 0 bisa menimpa heading bernama "0" atau "1" (data loss); sudah diperbaiki.
- Deviasi: formatter dipanggil sekali per baris data, sedangkan PHP memformat heading sekali per sheet.
  Hasil sama, hanya biaya pemanggilan yang berbeda.
- Deviasi: heading numerik diteruskan ke formatter sebagai teks (`to_text`), sedangkan PHP meneruskan nilai mentahnya.

---

## 14. Opsi CSV: delimiter, enclosure, BOM

- `CsvOptions { delimiter, enclosure, use_bom }` dipasang lewat `Export::csv_options()` dan `Import::csv_options()`.
  Default: `,`, `"`, tanpa BOM, sama dengan `config/excel.php`.
- Tulis: BOM UTF-8 ditulis jika `use_bom`. Baca: BOM UTF-8 di awal file selalu dibuang
  (belum diverifikasi apakah PHP melakukan hal yang sama tanpa `use_bom`).
- `import_workbook` untuk CSV hanya memakai `csv_options()` dari impor pertama.
- Belum ada: `escape_character`, `include_separator_line`, dan `input_encoding`.
- Opsi CSV yang tidak valid (delimiter sama dengan enclosure, atau salah satunya `\n`/`\r`) sekarang
  menghasilkan error, bukan file yang rusak diam-diam.
- Tulis CSV: `write_csv` dan `write_grid_csv` sama-sama menerima baris dengan jumlah kolom berbeda (`flexible`).
- Deviasi: default impor memakai `,`. PHP memakai `delimiter => null` dan `test_auto_detect => true`
  (config/excel.php), sehingga file dengan `;` bisa terdeteksi otomatis di PHP tetapi tidak di Rust. Belum diport.
- Deviasi: quoting Rust hanya saat diperlukan. PHP `setEnclosureRequired` mungkin membungkus setiap field;
  hasil parsingnya sama, hanya byte-nya berbeda (belum diverifikasi).

---

## 15. Auto-deteksi delimiter (impor CSV)

- `CsvOptions::auto_detect` aktif secara default untuk impor (`Import::csv_options`), sesuai
  `delimiter => null` dan `test_auto_detect => true` di `config/excel.php`.
- Deteksi: hitung `,` `;` tab `|` di baris tidak kosong pertama, di luar enclosure. Yang paling sering
  menang; seri dimenangkan kandidat yang lebih dulu; tidak ada kandidat → `,`.
- Deviasi: detektor PhpSpreadsheet ada di vendor yang tidak ada di repo. Perilaku pada baris kutipan
  yang tidak seimbang dan pada seri belum diverifikasi.
- Deteksi kini memakai parser csv yang sama dengan pembacaan (per kandidat, pada record non-kosong pertama),
  sehingga kutipan, baris baru di dalam kutipan, `"` di tengah field, dan baris berisi tab/spasi ditangani
  dengan cara yang sama seperti saat membaca.
- Deviasi yang tersisa: pada seri (misal `Name\tCity, State`), `,` menang karena didahulukan.

---

## 16. Aturan validasi tambahan: alpha, alpha_num, alpha_dash, digits:N

- `alpha`, `alpha_num`, `alpha_dash` menerima string dan angka, dan menolak boolean, sesuai Laravel.
- `digits:N` mengharuskan tepat N digit ASCII.
- Deviasi: Laravel memakai regex Unicode `\pL`, `\pM`, `\pN`. Rust memakai `char::is_alphabetic`
  dan `char::is_numeric`, yang tidak persis sama (mis. combining mark `\pM` belum tercakup). Diverifikasi terhadap PCRE belum.
- Aturan yang tidak dikenal masih diterima diam-diam (`_ => None`). Laravel melempar error. Belum diubah.
- Koreksi: `alpha`/`alpha_num`/`alpha_dash` kini memakai kategori Unicode yang tepat (crate `unicode-general-category`):
  `\pL` = Lu, Ll, Lt, Lm, Lo; `\pM` = Mn, Mc, Me; `\pN` = Nd, Nl, No. Huruf Nl (mis. Ⅻ) sekarang ditolak oleh `alpha`
  dan combining mark diterima. Ini menutup deviasi di bagian 16.
- Deviasi yang tersisa: string kosong atau spasi saja untuk field non-required dilewati (sesuai desain blank-skip), berbeda dengan Laravel.
- Deviasi yang belum diverifikasi: `digits` terhadap nilai boolean. Laravel mungkin meneruskan `true` sebagai "1" tanpa cek tipe.

---

## 17. Aturan validasi yang tidak dikenal

- Nama aturan yang tidak diimplementasikan (mis. `date`, `unique`) sekarang menghasilkan
  `ImportError::UnsupportedRule` sebelum baris pertama dibaca. Sebelumnya dilewati diam-diam.
  Laravel juga menolak aturan tak dikenal, jadi ini lebih dekat ke perilaku asli.
- Daftar aturan yang didukung ada di `validation::SUPPORTED_RULES`.
- Konsekuensi: impor dengan aturan `date` atau `unique` sekarang gagal, bukan lolos. Pengguna harus
  menghapus aturan itu atau menunggu port aturan tersebut.
- Hasil kritik (lanjutan bagian 17): nama aturan dan argumen sekarang di-trim dengan cara yang sama
  di pengecekan awal dan di validasi (`min : 3` = `min:3`). Nama kosong (`:3`) dilaporkan sebagai seluruh bagian.
- `import_workbook` memeriksa aturan semua impor sebelum membaca sheet mana pun.
- `ImportError` diberi `#[non_exhaustive]`, sehingga menambah varian tidak merusak kode hilir yang `match` secara lengkap.
- Header `validation.rs` diperbarui: aturan tak dikenal bukan lagi "diabaikan".


---

## 18. Status pembersihan temuan terbuka

Sudah diperbaiki pada putaran ini:
- Format kolom (`WithColumnFormatting`) diterapkan ke setiap baris sampai baris tertinggi, termasuk sel kosong,
  seperti `formatColumn` di PHP (`B1:B{highestRow}`). Sel kosong hanya distyle sampai lebar data terlebar,
  supaya rentang seperti `A:XFD` tidak menulis ratusan juta sel kosong. Deviasi yang disengaja.
- Heading diformat sekali per sheet, bukan sekali per baris (sesuai `HeadingRowFormatter` di PHP).
- Aturan tak dikenal diuji juga di tingkat impor: gagal sebelum baris pertama dibaca.
- Dokumen status bagian 9 diperbarui.

Masih terbuka dan sengaja dibiarkan (butuh PhpSpreadsheet atau keputusan desain):
- Kolom ditulis sebagai nomor, bukan huruf atau rentang (`'B'`, `'B:D'`). Perlu keputusan API.
- Tie-break delimiter auto-detect: `,` menang saat seri (mis. `Name\tCity, State`).
- Heading numerik diteruskan ke formatter sebagai teks, bukan nilai mentah.
- `NaN`/`INF` ditulis sebagai teks; `Int` di atas 2^53 kehilangan presisi. Perilaku PHP belum diverifikasi.
- Quoting CSV: Rust hanya saat perlu, PHP mungkin selalu.
- Aturan `digits` terhadap boolean, dan perlakuan string kosong pada `alpha` (blank-skip).
- Aturan validasi yang belum diport (`date`, `unique`, `exists`, `regex`, `confirmed`) sekarang gagal dengan jelas.

---

## 19. Alamat kolom huruf (`column_ref`)

- `column_number("B")` → 2, `column_number("AA")` → 27, batas `XFD` = 16384.
- `expand_column_spec("B:D")` → `[2, 3, 4]`; rentang terbalik ditolak.
- Modul ini belum dihubungkan ke trait `Export` (`column_formats`, `column_widths`, `freeze_pane`), yang masih memakai nomor. Menghubungkannya berarti mengubah tipe kembalian trait; itu keputusan API yang belum diambil.

### 19b. Trait `Export` memakai kunci PHP

- `column_formats()` dan `column_widths()` menerima spec kolom: `"B"` atau `"B:D"`, seperti `formatColumn` dan `setWidth` di PHP.
- `freeze_pane()` menerima sel: `"A2"`, seperti `freezePane('A2')` di PHP.
- Spec yang tidak valid menghasilkan `ExportError::InvalidColumn` atau `ExportError::InvalidFreezePane`, bukan diabaikan diam-diam.
- Breaking change pada trait `Export` (belum dipakai di luar repo ini). Tipe lama (`usize`, `(row, col)`) sudah tidak ada.

### 19c. Koreksi kritik putaran ini

- Lookup format per kolom sekarang berindeks (`Vec` 16384), bukan pencarian linear per sel.
- CSV tidak lagi memvalidasi pengaturan yang hanya dipakai XLSX (format, lebar, freeze).
- `ExportError::InvalidColumnWidth`: lebar yang tidak finite atau tidak positif sekarang error di XLSX, bukan dibuang diam-diam.
- `$` diterima di spec kolom dan sel (`$A$2`), seperti PhpSpreadsheet.
- Pengecekan `set_column_format` (format seluruh kolom) dihapus karena melebihi perilaku PHP.
- Deviasi: CSV hanya memproses sheet pertama, dan spec XLSX tidak dicek untuk sheet tambahan saat CSV.

---

## 20. Hasil verifikasi

Diverifikasi:
- `cargo test`: 65 unit test lulus, 0 gagal (toolchain GNU, WinLibs).
- `cargo build`: 0 warning.
- XLSX hasil tulis dibaca langsung dari zip oleh Python (tanpa Rust): lebar kolom `B:B` tertulis di `<cols>`,
  `<pane ySplit="1" topLeftCell="A2" state="frozen">` tertulis, dan format `#,##0.00` hanya pada sel angka.

Belum diverifikasi:
- Terhadap PHP (golden test): PHP 8.3 tidak terpasang di mesin ini, dan `vendor/` tidak ada di repo. Composer ada, tetapi butuh PHP.
- `cargo clippy`: komponen clippy belum terpasang untuk toolchain GNU.
- Perilaku PhpSpreadsheet untuk kasus tepi (`AAAA`, spasi di rentang, tie-break delimiter). Semua masih dari ingatan.

Langkah untuk verifikasi penuh: pasang PHP 8.3 dan jalankan `composer install` di `D:\Laravel-Excel-4.x`, lalu bandingkan keluaran golden.

---

## 21. Verifikasi terhadap PHP (golden)

Lingkungan: PHP 8.3.37 (winget `PHP.PHP.8.3`, ekstensi zip/mbstring/fileinfo/gd/openssl/curl aktif),
`composer install --no-dev --ignore-platform-req=ext-sqlite3` (phpoffice/phpspreadsheet 5.13.0,
illuminate/support 13.x, voku/portable-ascii). `composer.lock` dan `vendor/` sekarang ada di repo.

Terbukti sama dengan PHP (test di repo):
- `Str::slug` untuk Latin dengan aksen (`Größe`→`grosse`, `Café Crème`→`cafe_creme`, `Ångström`→`angstrom`,
  `naïve façade`→`naive_facade`). Tabel transliterasi di `src/translit.rs` digenerate dari
  `voku/portable-ascii` (blok U+0080–U+24FF, 5381 entri).
- `Str::snake` untuk input yang diuji (`ID`→`i_d`, `userId`→`user_id`, `Qty (kg)`→`qty(kg)`, dst.).
- Auto-deteksi delimiter: 18 kasus identik dengan `Reader\Csv\Delimiter::infer()` (tes `detection_matches_phpspreadsheet_delimiter_infer`).
  Algoritma yang ditiru: 7 kandidat, median dan simpangan kuadrat, kutipan dibuang (flag `s`, bisa lintas baris), 999 baris pertama.
- Penulisan CSV: setiap field diberi kutipan (`enclosureRequired`), byte-per-byte sama dengan `Writer\Csv` (tes `csv_bytes_match_phpspreadsheet_writer`).
- Koordinat: `$A$2` diterima (freeze), `AAAA`/`XFE`/`B:D` ditolak sebagai kolom tunggal (sesuai `Coordinate`).

Diperbaiki karena temuan golden ini:
- Penulisan CSV tidak memberi kutipan; sekarang memberi kutipan pada semua field.
- Auto-deteksi menggunakan aturan lama (jumlah maksimum); sekarang memakai algoritma PhpSpreadsheet.
- Transliterasi Latin belum ada; sekarang ada.

Koreksi putaran ini (verifikasi lanjutan):
- Terminator CSV: PHP memakai `line_ending => PHP_EOL` (CRLF di Windows, LF di Linux). Rust sebelumnya
  selalu LF, sehingga test "byte-exact" sebelumnya hanya benar di Linux. Sekarang `CsvOptions::crlf`
  default `cfg!(windows)`, dan test memakai `platform_eol()`. Dicek: `PhpSpreadsheet` di Windows menulis `\r\n`.
- Pesan validasi dan aturan `email` diuji terhadap `Illuminate\Validation\Validator` (illuminate/validation 13.x,
  lang `en`): 62 kasus (pesan dan hasil) dan 33 kasus email. Perbedaan yang diperbaiki:
  - pola pesan `The :attribute field ...` (kata `field` ada);
  - `in` memakai `The selected x is invalid.`;
  - `alpha_dash` memakai `dashes, and underscores` (koma sebelum "and");
  - `email` menerima `a@b`, `a@localhost`, komentar `(...)`, local part berkutip, literal IP `[...]`, dan
    domain/local Unicode; menolak underscore pada domain. Aturan lama terlalu ketat.
- Impor CSV dengan baris tidak valid: Laravel melempar `ValidationException`. Pesan exception memakai
  `The 3.qty field must be an integer.`; `Failure::errors()` memakai `The qty field must be an integer.`.
  Rust mengembalikan `ImportError::Validation { row: 3, message }` dengan teks `Failure::errors()`.
  Bentuk pesan exception dengan awalan baris TIDAK ditiru (deviasi kecil, teks error tetap sama).

Verifikasi XLSX dua arah (PhpSpreadsheet 5.13.0 membaca hasil Rust dan sebaliknya):
- PHP membaca file Rust: nilai, format `#,##0.00` pada A2, lebar kolom B, dan freeze `A2` cocok.
  Sel kosong `''` menjadi `null` di kedua sisi (XLSX tidak menyimpan string kosong).
- Rust membaca file PHP: teks dan boolean cocok. Perbedaan tipe yang disengaja: angka bulat dibaca
  sebagai `Float(7.0)` (PHP: int 7). Nilai teksnya sama dan aturan `integer` menerimanya.

Verifikasi facade Laravel-Excel (paket `maatwebsite/excel` dari repo ini, Orchestra Testbench 11.4, PHP 8.3):
- Ekspor CSV lewat `Excel::store`: menghasilkan CRLF dan kutipan penuh, sama dengan Rust di Windows.
- Impor CSV dengan `WithHeadingRow` + `WithValidation`: baris tidak valid menghasilkan `ValidationException`
  dengan `row() == 3` dan `errors() == ['The qty field must be an integer.']`.
- Lingkungan: `pdo_sqlite` diaktifkan di php.ini PHP verifikasi (bukan repo).

Masih belum diverifikasi:
- Perilaku facade lain (download/store XLSX, queue, event) dan `Excel::import` XLSX untuk semua kombinasi.

Clippy (toolchain GNU, `cargo clippy --all-targets`): 16 warning diperbaiki (byte slice, `format!` tanpa argumen,
loop indeks, `map_or`, tipe kompleks dipindah ke alias `Sheets`, `repeat`). Hasil akhir: 0 warning, 71 test lulus.

Verifikasi lanjutan (lebar kolom, facade XLSX):
- Lebar kolom: `setWidth(25)` di PHP menulis `width="25"` mentah di XML. Rust menulis `width="25.7109375"`, karena
  `rust_xlsxwriter` mengonversi lebar karakter ke piksel lalu menambah padding. Keduanya menampilkan lebar yang setara.
  Deviasi yang diterima: nilai XML berbeda sekitar 0,71. Memaksa nilai mentah butuh pasca-pemrosesan XML.
- Freeze pane `A2`: setara di kedua file (`ySplit=1`, `topLeftCell=A2`, `state=frozen`).
- Facade `Excel::store` XLSX, `Excel::import` XLSX dengan `WithHeadingRow` (hasil `qty` angka), dan `Excel::download`
  (menghasilkan file ZIP) lulus.
- `Excel::queueImport` (ShouldQueue + WithChunkReading, queue `sync`, tabel `job_batches`): 3 chunk terbaca
  dan setiap chunk berisi baris yang benar. `PendingDispatch` baru dikirim saat objeknya dihancurkan (perilaku PHP;
  Rust tidak punya queue, lihat §18).
- Belum diuji: event Laravel-Excel (`ImportFinished`, dll.) dan queue selain `sync`.

## 22. Tipe kolom Enum dan EmptyCell (lengkap Fase 1)

Rust tidak punya objek enum. Kasusnya didaftarkan di kolom (`Column::with_enum_cases`), dan input ekspor
berupa nama kasus. Perilaku mengikuti `Columns/Enum.php` dan `Columns/EmptyCell.php`:
- Ekspor: kasus backed ditulis sebagai nilai backed (`Status::Active` -> `1`). `byName()` atau enum tanpa nilai
  ditulis sebagai nama (`Mode::Fast` -> `Fast`). Nilai yang bukan kasus lewat apa adanya.
- Impor: enum backed dicari dengan nilai (`tryFrom`), selain itu dengan nama. Nilai yang tidak dikenal menjadi null.
- `EmptyCell`: selalu null (sel kosong).

Diverifikasi terhadap PHP 8.3 + Laravel-Excel (test `EnumTest` di proyek scratch):
- CSV ekspor: `"1","Fast","x",""` dan `"0","Slow","y",""` (status backed, mode berdasarkan nama, plain apa adanya, blank kosong).
- Impor: `1 -> Active`, `0 -> Gone`, `Fast`, `Slow`; `9` dan `Nope` menjadi `null`.
Unit test Rust (`enum_backed_and_named_cases`, `empty_cell_is_always_null`) mengunci perilaku yang sama. Total 73 test lulus, clippy bersih.

Deviasi: input enum di Rust adalah nama kasus (string), bukan objek. Pencocokan nilai backed memakai teks,
jadi `"1"` dan `1` cocok. Di PHP, `tryFrom` dengan tipe yang salah bisa melempar TypeError.

Fase 1 (§7) sekarang lengkap. Fase 2 (event bus, WithEvents, style, chart, dll.) belum dikerjakan.

## 23. Fase 2, tahap 1: event lifecycle (`WithEvents`)

Callback opsional `on_event` ditambahkan ke alur ekspor dan impor. Fungsi lama (`export_workbook`,
`import_workbook`) tetap ada dan memakai callback kosong.
- Ekspor (`ExportEvent`): `BeforeExport`, lalu `BeforeSheet(i)`/`AfterSheet(i)` untuk setiap sheet, lalu `BeforeWriting`.
  Tidak ada `AfterExport`, karena PHP tidak memicunya.
- Impor (`ImportEvent`): `BeforeImport`, lalu `BeforeSheet(i)`/`AfterSheet(i)` untuk setiap sheet yang dibaca, lalu `AfterImport`.

Urutan diverifikasi ke PHP 8.3 + Laravel-Excel dengan listener `WithEvents` (proyek scratch, test `EventsTest`):
- XLSX satu sheet: `BeforeExport, BeforeSheet, AfterSheet, BeforeWriting`
- XLSX dua sheet: `BeforeExport, BeforeSheet, AfterSheet, BeforeSheet, AfterSheet, BeforeWriting`
- CSV dua sheet: urutan sama dengan XLSX. Kedua sheet memicu event, walaupun hanya sheet pertama yang ditulis.
- Impor CSV satu sheet: `BeforeImport, BeforeSheet, AfterSheet, AfterImport`
- Impor XLSX dua sheet: `BeforeImport, BeforeSheet, AfterSheet, BeforeSheet, AfterSheet, AfterImport`

Test Rust `export_events_match_laravel_order` dan `import_events_match_laravel_order` mengunci urutan yang sama.

Deviasi yang belum diverifikasi ke PHP:
- Payload event tidak membawa objek writer/reader/sheet. Hanya indeks sheet (posisi dalam daftar).
- Sheet impor yang dilewati (`skipsUnknownSheets`) tidak memicu event di Rust. Perilaku PHP belum diuji.
- Impor yang gagal di tengah tidak memicu `AfterImport`. Perilaku PHP belum diuji.
- `ImportFailed` dan `AfterChunk`/`AfterBatch` belum ada.

Hasil: 75 test lulus, clippy bersih.

## 24. Fase 2, tahap 2: `WithStyles` (style sel, rentang, dan baris)

Trait `Export::styles()` mengembalikan `(range, CellStyle)` dalam urutan. Range berupa `"A1"`, `"A1:B2"`
(urutan dinormalisasi), atau nomor baris (`3` = seluruh baris). Modul baru `src/style.rs`.
Atribut yang didukung: bold, italic, ukuran font, warna font (RGB), warna isi solid, alignment horizontal
(left/center/right), dan wrap text. Atribut yang tidak di-set tidak mengubah style sebelumnya (`merge`),
seperti `applyFromArray` di PHP.

Perbaikan yang ditemukan lewat verifikasi:
- Sel bertipe teks dan boolean sebelumnya tidak menerima format apa pun. Sekarang memakai format kolom dan style.

Diverifikasi terhadap PhpSpreadsheet 5.13.0: file PHP dengan `WithStyles` + `WithColumnFormatting` dan file Rust
dengan data dan style yang sama dibaca ulang dan dibandingkan per sel (10 sel: header, baris `2`, rentang `C3:E5`,
override `A1` bold=false). Hasil: 0 perbedaan pada bold, italic, ukuran, warna font, tipe dan warna isi,
alignment, wrap, dan format angka.

Deviasi yang diterima:
- Rentang eksplisit sampai 1.000.000 sel diisi penuh, termasuk sel kosong (seperti PHP). Rentang yang lebih besar dibatasi
  ke area data (`FULL_RANGE_LIMIT` di `style.rs`).
- Baris (`n`) diberi style dari kolom A sampai kolom terakhir yang berisi nilai di baris itu (`getHighestColumn`).
- Warna disimpan sebagai `u32` RGB. Parser string (`parse_rgb`) tersedia, tetapi trait menerima nilai `u32`, sehingga
  warna tidak valid tidak bisa sampai ke penulis.
- Style di luar area data (baris atau kolom yang tidak berisi nilai) tidak diterapkan, kecuali sel yang diberi range eksplisit.

Belum didukung (masuk tahap berikutnya): border, nama font, format angka lewat style, pola isi selain solid, indent, rotasi,
dan `WithStyles` pada sheet CSV (CSV tidak memiliki style).

Hasil: 79 test lulus, clippy bersih.

## 25. Putaran kritik dan verifikasi ulang

Agent kritik membaca seluruh crate dan mencari bug. Setiap temuan diverifikasi ke sumber PHP atau ke PHP 8.3 langsung
sebelum diperbaiki. Temuan yang terbukti:

1. `style::parse_rgb` panik pada input multi-byte (`"€ABCDE"`): slicing di luar batas karakter. Diperbaiki (`get`).
2. `numeric` menerima `inf`, `NAN`, `infinity`. PHP `is_numeric` menolaknya. Sekarang mengikuti `is_numeric`
   (spasi PHP di kedua sisi, tanda, pecahan, eksponen; hex ditolak). Berlaku juga untuk `min`/`max` di bawah `numeric`.
3. Ekspor `Date` memotong waktu (`floor`). PHP `Date::toExcelValue` mengembalikan angka apa adanya. Diperbaiki.
4. Ekspor `Date` dari string tanggal menghasilkan tahunnya (`"2024-01-15"` -> 2024). PHP memakai
   `stringToExcel` (45306). Diperbaiki dengan `dates::php_date_string_to_excel`, yang mengikuti format
   `Y-m-d`, `Y/m/d`, `d/m/Y`, dengan atau tanpa `H:i[:s]`. String lain atau tanggal tidak ada menjadi 0, seperti PHP.
5. `heading::snake_key` memisah sebelum huruf kapital non-ASCII. PHP `Str::snake` hanya ASCII
   (`Café Été` -> `caféété`). Diperbaiki.
6. `Number` memakai saturasi `as i64`. PHP `(int)` memakai aritmetika modular (`(int)1e30` = `5076964154930102272`),
   dan NaN/INF menjadi 0. Diperbaiki dengan `dates::php_int`.

Verifikasi:
- Kolom Date dan Number diekspor dengan Laravel-Excel di PHP dan nilai mentahnya dibaca PhpSpreadsheet. Hasilnya
  cocok untuk tanggal (45292.75, 45306, 45306.4375, 0, 0), NaN, INF, dan `2.9`.
- Tiga nilai Number di luar rentang juga cocok sebagai nilai double. Teksnya berbeda (lihat deviasi).
- Perbandingan style tetap 0 perbedaan (10 sel). Seluruh test facade PHP lulus.
- 86 test Rust lulus, clippy bersih.

Deviasi baru dan yang tetap ada:
- Parser tanggal (`dates::php_date_string_to_excel_on`) mengikuti PhpSpreadsheet `stringToExcel` untuk:
  format bertahun empat digit (`Y-m-d`, `d/m/Y`, `d.m.Y`, `Y/m/d`), bulan bernama (`15 Jan 2024`, `Jan 15 2024`,
  `15 Sept 2024`), tanpa tahun (`Jan 15` = tahun berjalan; `Jan 31` = 1931-01-01 karena token kedua di atas 29
  dibaca sebagai tahun), tahun empat digit dengan dua token (`Jan 2024` = 1 Jan, `2024 05` = 5 Jan),
  nol di hari, bulan, atau tahun diganti tanggal hari ini (`replaceIfEmpty` memakai `?:`, jadi 0 ikut tergantikan),
  pasangan numerik dicoba d/m lalu m/d (`0 15` = 15 Desember; `01/15/2024` = 15 Januari), jam `H:i` atau `H:i:s`
  (dibungkus modulo 24), dan detik pecahan. Pecahan diabaikan, kecuali nilainya di atas 31: PHP memecah tanggal
  di titik sehingga token pecahan itu menjadi tahun kedua (`.5`, `.12` diterima; `.55`, `.123` ditolak).
  Tanggal hari ini memakai UTC, karena PHP di mesin ini berjalan dengan zona UTC.
  Tabel 172 kasus dari PHP lulus (test `date_strings_differential_table_from_phpspreadsheet`); test memakai
  tanggal tetap 2026-12-18, hari saat tabel dibuat.

  Deviasi yang tetap ada (tidak ditiru, dengan alasan):
  - Tahun dua digit (`15/01/24` = 2015, `15 Jan 24` = 2024, `15/01/99` = 1999). PHP menyerahkan tebakan ke `date_parse`
    (timelib) dan urutan token, jadi ini membutuhkan port timelib. Dicatat tanpa tebakan.
  - Nol di posisi yang tidak konsisten: `2024-0-0` ditolak PHP, sedangkan `2024-00-00` diterima. `0 1930` juga berbeda.
  - Tanggal tanpa tahun yang disertai jam dengan kombinasi tertentu (`Jan 100 10:30`, `Jan 32 10:30`,
    `Jan 15 10:30:00.55`). PHP memberi hasil yang tidak konsisten. Kasus `Jan 31 10:30` dan `Jan 0 10:30` cocok.
  - Tahun 0 (`0000-01-01`) ditolak PHP, dan di sini juga ditolak (cocok).
- Integer di atas 2^53: Rust menulis teks desimal terpendek dari f64, sedangkan PHP menulis integer persis.
  Pembacaan balik dengan PhpSpreadsheet (`readcast.php`) memperlihatkan perbedaannya: file PHP dibaca sebagai int
  `5076964154930102272`, file Rust sebagai float `5076964154930102000`. Tipe dan digit yang dibaca berbeda, nilai double-nya sama.
  Tidak bisa diperbaiki tanpa patch `rust_xlsxwriter` (`write_number_cell` memformat f64 dengan ryu/zmij), atau dengan
  memodifikasi XML setelah ditulis. Keduanya tidak dilakukan.
- Input Date di Rust adalah angka atau string, karena model `Value` tidak punya objek `DateTime`.
- Performa: ekspor biasa 100.000 baris sekitar 2,25 detik pada build debug. Overhead format kolom sekitar 0,24 detik.

## 26. Fase 2 tahap 3: border dan format angka (WithStyles)

Ditambahkan ke `style.rs` dan `xlsx_io.rs`:
- `CellStyle.number_format` (PhpSpreadsheet `numberFormat.formatCode`).
- `CellStyle.borders: BorderSpec` dengan `all`, `outline`, `inside`, `top`, `right`, `bottom`, `left`,
  `horizontal`, `vertical`. Setiap sisi berisi `Edge { line, color }`. Garis memakai nama PhpSpreadsheet
  (`none`, `thin`, `mediumDashed`, ...).

Aturan resolusi mengikuti `Style::applyFromArray` dan `Borders::applyFromArray`:
- `allBorders` mengisi `outline` dan `inside` jika keduanya belum diisi; `outline` mengisi sisi luar; `inside` mengisi `horizontal`/`vertical`.
- Sisi luar range memakai sisinya sendiri (atau `outline`). Sisi dalam memakai `horizontal` (atas/bawah) atau `vertical` (kiri/kanan).
- Resolusi dilakukan per sel (`CellStyle::for_cell` dengan batas range), lalu baru di-merge. Ini penting karena gaya berikutnya menimpa sisi sel itu, bukan spesifikasi mentahnya.

Verifikasi: `e2e/tests/BordersTest.php` menulis file PHP dengan 9 gaya (termasuk baris penuh, `none`, dan `horizontal`/`vertical`).
Versi Rust dibaca balik dengan PhpSpreadsheet (`borders/readback_borders.php`): 120 sel (A1:L10),
dibandingkan per sisi (garis dan warna) dan format angka. Hasil: 0 perbedaan.

Batasan yang tetap ada:
- `diagonal` dan `diagonalDirection` belum didukung.
- Range besar di atas `FULL_RANGE_LIMIT` dibatasi ke area data, sehingga garis luar range penuh bisa tidak muncul di sel kosong di luar data.
- Warna border tanpa `color` dibaca PhpSpreadsheet sebagai `000000` di kedua sisi.

Tes Rust: 90 lulus. Clippy: 0 warning. Facade PHP: 9 test lulus (termasuk BordersTest).

## 27. Fase 2 tahap 4: Hyperlink

Ditambahkan: `ColumnKind::Hyperlink { read }` (`LinkRead::Value | Url | Tooltip`), `Column::with_link_url`, `with_link_tooltip`,
`hyperlink_for`, `xlsx_io::CellLink`, `read_xlsx_sheets_with_links`, `export::build_sheet`, dan pembacaan link di impor
(`import_grid_with_links`, `Row::read_*_linked`).

Aturan penulisan (diverifikasi di XML hasil PHP, `e2e/tests/HyperlinkTest.php`):
- URL = URL statis atau nilai sel. Tooltip = tooltip statis, lalu URL statis, lalu nilai sel.
- `<hyperlink>` hanya ditulis jika URL efektif tidak kosong. Baris judul tidak pernah mendapat link.

Impor (`e2e/tests/HyperlinkImportTest.php`): mode `url()`/`tooltip()` membaca URL atau tooltip sel, dan `''` bila sel tanpa link.
Mode nilai membaca nilai sel, dan `null` untuk sel kosong.

Verifikasi:
- Ekspor: 20 sel (nilai, URL, tooltip) dibandingkan dengan PhpSpreadsheet. 18 cocok. 2 berbeda, lihat deviasi.
- Impor: file PHP dibaca dengan 4 kolom (mode nilai, URL, tooltip, URL). 4 baris x 4 kolom: 0 perbedaan.
- Tes Rust: 93 lulus. Clippy: 0 warning. Facade PHP: 11 test lulus.

Deviasi yang tetap ada:
- Target tanpa skema (`Beta`, `123`) ditolak `rust_xlsxwriter` (`UnknownUrlType`). PHP menulisnya sebagai target relatif. Ekspor mengembalikan error, tidak diam-diam. Hanya `http(s)://`, `mailto:`, `file://`, `internal:`, dan `xxx://` yang didukung.
- Link pada sel dengan nilai kosong tidak ditulis. `rust_xlsxwriter` memakai URL sebagai teks saat teks kosong, sehingga nilai sel akan berubah. PHP menyimpan sel kosong dengan link yang tak terlihat. Dua sel di uji menunjukkan selisih ini.
- Link pada range hanya dipakai di sel awal range.
- Link internal (`location` tanpa target) dibaca sebagai URL kosong.
- `url(Closure)` dan `tooltip(Closure)` belum didukung. Nilai numerik sebagai URL belum didukung (lihat target tanpa skema).

Hasil kritik (agen, dibaca dan diverifikasi):
- Tooltip di atas 255 unit UTF-16 (batas Excel) dibuang, karena `rust_xlsxwriter` menolaknya. PHP menulis panjang apa pun. Ini deviasi.
- URL di atas 2080 unit UTF-16 menyebabkan ekspor error (`MaxUrlLengthExceeded`), sedangkan PHP berhasil. Error ini eksplisit, tidak diam-diam.
- Gaya link: sel link memakai format eksplisit, jadi tidak lagi diberi gaya biru bergaris bawah oleh library. Dicek dengan PhpSpreadsheet: font sel sama dengan PHP (Calibri, tanpa garis bawah, 000000).
- Impor: link yang tidak bisa di-parse (ref rusak) dibaca sebagai tidak ada, data tetap diimpor.
- Nilai sel yang diawali `internal:`, `mailto:`, atau `file://` ditulis sebagai link internal/mailto/file oleh library, sedangkan PHP menulisnya sebagai URL eksternal. Ini deviasi yang belum bisa diperbaiki tanpa mengubah library.
- Tes Rust: 94 lulus. Clippy: 0 warning.

## 28. Fase 2 tahap 5: RichText (ekspor dan impor)

Ditambahkan: `rust/src/rich_text.rs` (HTML ke run, mengikuti `Helper\Html::toRichTextObject`), `rust/src/html_colours.rs`
(tabel `COLOUR_MAP`, dibuat otomatis dari sumber PhpSpreadsheet, 517 entri), `rust/src/rich_import.rs` (membaca
`sharedStrings` dan `inlineStr` lalu membentuk HTML seperti `RichTextReader::toHtml`), `ColumnKind::RichText`,
`xlsx_io::CellRich`, `row::SheetCells` (link dan HTML rich per sheet), dan `Import::options` dengan heading kosong.

Ekspor (`Columns\RichText::toExcelValue` = `Html::toRichTextObject('<div>'.$value.'</div>')`):
- Tag: `b`, `strong`, `i`, `em`, `u`, `ins`, `s`, `del`, `sup`, `sub`, `font` (`color`, `size`, `face`). `br`, `p`, `h1`..`h6`, `ul`, `ol` memberi baris baru. Tag lain (`span`, `li`, `div`) hanya menyumbang teksnya.
- Aturan run: teks dibentuk menjadi run dengan flag yang aktif saat itu. Node yang hanya spasi tidak membentuk run dan ikut ke run berikutnya. Whitespace dinormalisasi, lalu spasi awal run pertama dan spasi setelah baris baru dibuang.
- Warna: `#RRGGBB`, `rgb(r,g,b)`, nama dari `COLOUR_MAP` (case-sensitive), dan run tanpa warna memakai default.
- Semua sel `RichText` ditulis sebagai rich string, termasuk teks biasa (PHP juga selalu menulis `RichText`).

Impor (`Columns\RichText::read` = `RichTextReader::toHtml`):
- Sel dengan run: `<span style="...">` dengan `font-weight`, `text-decoration`, `font-style`, `color`, `font-family`, `font-size` (default `#000000`, `Calibri`, `11pt`), `<sup>`/`<sub>` di dalam span.
- Run tanpa `rPr` dibaca sebagai teks biasa, sama seperti PhpSpreadsheet.
- Sel teks biasa: `htmlspecialchars` dari nilai. Sel kosong: string kosong.
- `Import::options` default sekarang `heading_row = None`. Di Laravel heading hanya dipakai dengan `WithHeadingRow`. Sebelumnya default Rust (baris 1) membuat `WithColumns` memetakan kolom dengan heading, bukan posisi. Tes yang bergantung pada heading sekarang menyatakannya secara eksplisit.

Verifikasi:
- Ekspor: 30 kasus HTML diekspor oleh PhpSpreadsheet, dibaca balik run demi run (teks, bold, italic, underline, strike, sup, sub, warna, ukuran, nama font). Tabel tes `runs_match_phpspreadsheet_html_import`: 0 perbedaan.
- Ekspor Rust: file ditulis dengan `write_sheet_specs`, dibaca balik PhpSpreadsheet. 0 perbedaan (sel rich).
- Impor: `RichTextReader::toHtml` PHP vs pembaca Rust pada file yang ditulis PHP (`tests/fixtures/php_rich_export.xlsx`, 31 sel): 0 perbedaan. Pada file yang ditulis Rust, sel teks biasa dibaca sebagai nilai yang di-escape (sama dengan PHP).
- Pipeline Laravel penuh (`e2e/tests/RichTextTest.php`, `Excel::import` dengan `RichText::make`): file PHP dan file Rust. Impor Rust: 0 perbedaan pada 32 dan 31 baris (termasuk sel null).
- Tes Rust: 105 lulus. Clippy: 0 warning.

Deviasi yang tetap ada:
- Warna tema (`<color theme="..."/>`) dan indexed dibaca sebagai default `000000`. Belum diverifikasi dengan PhpSpreadsheet.
- Tag HTML yang rusak tidak diperbaiki seperti libxml. Parser hanya menangani subset di atas; HTML yang sangat tidak valid bisa memberi hasil berbeda.
- Ukuran font dicetak dengan `{}` Rust. Untuk nilai biasa (`11`, `10.5`) hasilnya sama dengan PHP.
- Sel biasa tidak masuk peta rich; pemanggil meng-escape nilai calamine. Setara dengan PHP selama tidak ada run.
- Nilai `Int` di atas 2^53 tetap seperti sebelumnya (lihat §25).

Hasil kritik agen (11 temuan, diverifikasi dengan PhpSpreadsheet 5.13 dan kode Rust):
- Diperbaiki (CONFIRMED): spasi Unicode (NBSP, U+2003, U+0085) dinormalisasi seperti `\s` PCRE mode UTF; entity bernama umum dan numerik tanpa `;` (`&#67`); atribut duplikat, yang pertama menang; ukuran font dengan satuan (`12pt`) dan nilai tak valid (`NaN`, `abc`, `0`) mengikuti `(float)` dan aturan `Font::setSize` (nilai tidak > 0 menjadi 10); penutupan otomatis `<p>` memberi baris baru; tag inline yang salah bersarang ditutup seperti libxml (`<b><i>x</b>y</i>` menghasilkan `y` polos); teks yang berdampingan melewati tag penutup yang tidak punya pasangan tetap satu run; sel rich mempertahankan style sel (format kolom, WithStyles) lewat `write_rich_string_with_format`; `<si/>` kosong mendapat indeks; CDATA di `<t>` dibaca sebagai teks; referensi sel di luar XFD ditolak tanpa overflow.
- Diverifikasi PHP: `rust/src/rich_text.rs` `critic_edge_cases_match_phpspreadsheet` (19 kasus) 0 perbedaan.
- Deviasi yang tetap ada: tabel entity bernama hanya berisi nama yang umum (sekitar 60 dari ratusan entity HTML); entity lain tetap apa adanya. Kesalahan XML pada satu sheet menggagalkan pembacaan rich text semua sheet (PHP membaca sheet secara terpisah). Warna tema dan indexed belum diverifikasi.
- Tes Rust: 109 lulus. Clippy: 0 warning.

## 29. Verifikasi deviasi rich text (lanjutan §28)

Deviasi §28 yang tersisa, dicek satu per satu terhadap PhpSpreadsheet 5.13 dan PHP 8.3, lalu diperbaiki:

- Tabel entity bernama: sekarang lengkap, 253 entitas HTML 4.01 (libxml). Tabel diambil dari `get_html_translation_table`
  PHP, dan setiap nama diuji lewat `toRichTextObject("<div>&name;</div>")`: 253 cocok, 0 selisih
  (`all_html4_entities_decode_like_phpspreadsheet`).
- Warna tema dan indexed: diverifikasi dengan 20 sel varian (`theme` 0..11, `tint` positif dan negatif, `indexed` 2, 3, 8, 9, 10, 64,
  `rgb` 6 dan 8 digit, tanpa warna) dan 4 sel dengan palet indexed kustom di `styles.xml`: 0 selisih.
  Aturan yang diikuti dari sumber PhpSpreadsheet (`Reader/Xlsx/Styles::readColor`, `Style/RgbTint`, `Reader/Xlsx::extractPalette`):
  - `rgb` diutamakan, lalu `indexed`, lalu `theme` (dengan `tint`). Default hitam.
  - Tema: urutan `lt1, dk1, lt2, dk2`, lalu entri lain sesuai dokumen. Entri `sysClr` memakai `lastClr`.
  - Tint dihitung di HLS dengan pembulatan seperti PHP (`RgbTint`).
  - Indexed: bila indeks lebih kecil dari palet workbook, dipakai palet itu. Bila tidak, PhpSpreadsheet memakai
    `INDEXED_COLORS[indexed - 7]` (kunci 1..56). Ini quirk PhpSpreadsheet, bukan palet Excel. Port ini meniru perilaku PHP,
    jadi `indexed="2"` menjadi hitam walau Excel menyebutnya putih. Tercatat sebagai deviasi yang disengaja, demi kompatibilitas.
  - Implementasi: `rust/src/colour.rs`.
- Galat XML per sheet: `sharedStrings` yang rusak hanya menggagalkan sheet yang memakai string bersangkutan, dan sheet
  yang rusak hanya menggagalkan impor sheet itu (`read_xlsx_rich_html` mengembalikan `Result` per sheet).
- Entity dan whitespace dari kritik §28 tetap diuji (19 kasus, 0 selisih). Test regresi baru untuk warna: `workbook_colours_match_phpspreadsheet_reader`.

Deviasi yang masih ada:
- Parser HTML bukan libxml lengkap. Penutupan implisit `<p>`, tag yang salah bersarang, dan end tag tanpa pasangan sudah meniru libxml.
  Perbaikan HTML lain yang lebih kompleks (tabel, atribut tidak standar, namespace) belum dicakup.
- `indexed` memakai quirk `index - 7` seperti PhpSpreadsheet (disengaja, lihat di atas).

Hasil:
- Tes Rust: 113 lulus. Clippy: 0 warning.
- Impor Laravel (`RichTextTest.php`): file PHP 32 baris dan file Rust 31 baris, 0 selisih.

## 30. Fase 2 tahap 6: komentar kolom (`Commentable`)

Ditambahkan: `Column::with_comment(text, author)` (`rust/src/column.rs`), `export::SheetParts.comments`,
`xlsx_io::CellComment`, dan `SheetSpec.comments`. Penulisan memakai `Note` dari `rust_xlsxwriter` dengan
`add_author_prefix(false)`.

Aturan PHP (`Columns/Commentable.php`, `Columns/Writeable.php::write`):
- Komentar ditulis untuk setiap sel baris data, termasuk sel dengan nilai null atau kosong. Baris heading tidak mendapat komentar.
- Teks komentar kosong tidak menulis komentar.
- Author kosong memakai `Author` (default PhpSpreadsheet). Teks komentar tidak diawali author.
- Komentar tidak terlihat secara default (`visible = false`).

Verifikasi (`e2e/tests/CommentTest.php`, 2 kolom, 4 baris data, termasuk null dan string kosong):
- File PHP dan file Rust dibaca balik dengan PhpSpreadsheet: 8 sel komentar, teks, author, dan visibilitas. Hasil identik.
- Tes Rust: 114 lulus. Clippy: 0 warning.

Temuan selama verifikasi: `rust_xlsxwriter` secara default menulis author di awal teks komentar (`Writer:\nFull name`),
sedangkan PHP tidak. Diperbaiki dengan `add_author_prefix(false)`.

Deviasi yang tetap ada:
- Closure pada `comment()` dan callback per komentar belum didukung. Hanya teks statis.
- Author lebih dari 52 unit UTF-16 (batas Excel) diabaikan oleh `rust_xlsxwriter` dengan peringatan di stderr. PHP menulis author utuh.

## 31. Fase 2 tahap 7: proteksi sheet, page break, dan print area

Ditambahkan ke trait `Export` (`rust/src/export.rs`), sama seperti `freeze_pane`:
- `sheet_protection() -> Option<Option<String>>`: `Some(Some(pw))` melindungi dengan password, `Some(None)` melindungi tanpa password (PHP: `sheetProtection()` mengembalikan null), `None` tidak melindungi.
- `page_breaks() -> Vec<usize>`: baris yang mendapat break (PHP `setBreak('A' . $row)`).
- `print_area() -> Option<String>`: satu rentang `A1:C10` (PHP `setPrintArea`).

Aturan PHP (`Sheet.php::close`): proteksi memakai `setSheet(true)` dan `setPassword` hanya jika password tidak null. Break dan print area diterapkan setelah data ditulis.

Deviasi dan keputusan:
- `rust_xlsxwriter` secara default juga mengunci objek dan skenario. PHP hanya menulis `sheet="1"`. Untuk menyamakan, `edit_objects` dan `edit_scenarios` diset `true`. Tes `protection_writes_sheet_only_as_phpspreadsheet_does` memastikan atribut `objects`/`scenarios` tidak ditulis.
- Print area selain satu rentang (misalnya `A1:B2,C1:D2`) ditolak dengan `ExportError::InvalidPrintArea`. Di PHP, `setPrintArea` juga hanya menerima bentuk itu di sini.

Verifikasi (`e2e/tests/SheetSettingsTest.php`, dua sheet: sheet 1 dengan password, break di 3 dan 6, print area `A1:B4`; sheet 2 tanpa password, print area `B2:C3`):
- Pembacaan balik PhpSpreadsheet untuk kedua file (PHP dan Rust) dibandingkan pada: flag proteksi (semua 16 flag), hash password (`DAA7`), break per baris, dan print area. Hasil identik, 0 selisih.
- Temuan selama verifikasi: nilai break harus diteruskan apa adanya (`3` menghasilkan break di `A3`). Versi awal salah karena mengurangi 1.
- Tes Rust: 116 lulus. Clippy: 0 warning.

Yang belum dicakup: argumen `sheetProtection` untuk membuka sebagian rentang (`unprotectRange`), dan print area dengan lebih dari satu rentang.

### 31.1 Hasil kritik (agent kritik, 7 temuan)

Diperbaiki:
- Print area dengan `$` (`$A$1:$B$2`) atau spasi sekarang ditolak dengan `InvalidPrintArea`. PHP menolak `$` ("must not be absolute"), dan spasi di depan gagal saat `save()`.
- Rentang terbalik (`B4:A1`) ditolak dengan `InvalidPrintArea`. Versi sebelumnya lolos validasi tetapi gagal di `rust_xlsxwriter` dengan error umum. Perilaku ini berbeda dari PHP, lihat deviasi.
- Break di atas 1048575 (misalnya 1048576 atau 2000000) sekarang menjadi `InvalidPageBreak`. Versi sebelumnya gagal diam-diam di seluruh export.
- Validasi print area dan break berjalan juga untuk CSV, seperti `Sheet::close()` di PHP yang berjalan untuk semua format.

Diverifikasi dengan PHP (probe `probe_edges.php` dan `probe_breaks.php`):
- `setPrintArea('B4:A1')` disimpan dan ditulis apa adanya (`'Worksheet'!$B$4:$A$1`).
- `setBreak` dengan `0` dan `1048576` ditulis sebagai `<brk id="0">` dan `<brk id="1048576">`, tanpa error.
- `setPassword('')` ditulis sebagai `password="CE4B"`.

Deviasi yang tetap ada (dicatat, tidak bisa disamakan dengan `rust_xlsxwriter` 0.106):
- Rentang terbalik: PHP menulis apa adanya, Rust menolak. Pembacaan balik PHP tidak bisa dibandingkan untuk kasus ini.
- Break `0`: `rust_xlsxwriter` membuang nilai 0 dalam `process_pagebreaks`, sementara PHP menulis `<brk id="0">`.
- Break `1048576`: PHP menulisnya, Rust menolak dengan `InvalidPageBreak`. Break 2000000: PHP gagal saat `save()` dengan `Invalid cell coordinate A2000000`, jadi Rust yang menolak juga sudah sesuai.
- Password kosong (belum diuji di Excel): `rust_xlsxwriter` menulis `<sheetProtection sheet="1"/>` tanpa atribut password, karena hash-nya 0. PHP menulis `password="CE4B"`. Dampak di Excel belum saya uji.
- Lebih dari 1023 break unik: Rust gagal (batas `rust_xlsxwriter`), PHP menulis semuanya. Batas ini juga batas Excel, jadi belum saya anggap error.
- Hasil tes Rust sekarang: 117 lulus. Clippy: 0 warning. PHPUnit e2e: 15 tes lulus, 20 assert. Readback pengaturan sheet (PHP vs Rust, kode final): identik.

## 32. Verifikasi ulang lebih dalam (rich text, comments, pengaturan sheet)

Hasil:
- Rich text: readback PhpSpreadsheet dari 30 kasus HTML, PHP vs Rust, identik pada teks, run, bold, italic, underline, strike, superscript, subscript, warna, ukuran, dan font.
- Rich text: `RichTextReader::toHtml` (jalur import Laravel) pada file PHP dan file Rust. Identik, kecuali huruf besar-kecil hex warna (lihat deviasi).
- Comments: readback PhpSpreadsheet 8 sel, identik dengan PHP.
- Pengaturan sheet: readback proteksi, page break, dan print area, identik dengan PHP.
- PHPUnit e2e: 15 tes, 20 assert, OK. Tes Rust: 117 lulus. Clippy: 0 warning.

Temuan dan perbaikan:
- Run rich text tanpa format ditulis Rust tanpa `rPr`, sedangkan PHP menulis `rPr` lengkap (warna `000000`, Calibri, ukuran 11). Akibatnya PhpSpreadsheet membaca sel itu sebagai teks polos, dan `toHtml` Laravel menghasilkan `plain text`, bukan `<span style="color:#000000; font-family:'Calibri'; font-size:11pt">`. Perbaikan: `run_format` selalu menulis warna, ukuran, dan font, dengan default `000000`, `11`, dan `Calibri`.
- Klaim "0 selisih" pada tahap rich text sebelumnya tidak menangkap ini, karena perbandingannya tidak mencakup run tanpa format. Tabel acuan tes `rust_written_rich_cells_read_like_phpspreadsheet` sudah saya ganti dengan keluaran PHP terbaru, dan tes memakai perbandingan tanpa membedakan huruf besar-kecil hex.

Deviasi yang tetap ada:
- (Ditutup di §54) Huruf besar-kecil hex warna pada string CSS `toHtml`: PHP mempertahankan penulisan sumber (`#00ff00` tetap huruf kecil; nama `red` dan `rgb(...)` memakai huruf kecil), Rust menyimpan warna sebagai angka dan menulis huruf besar. Warna yang tampil sama. Tiga baris terdampak: kasus 12, 13, dan 26 (1-based indeks kasus di `cases.txt`).

## 33. Daftar pekerjaan yang tersisa

Urutan dikerjakan dari atas. Tanda `[butuh keputusan]` berarti menunggu jawaban pengguna sebelum mulai.

1. **Verifikasi deviasi lama** dengan probe PHP: tahun dua digit pada tanggal, `Int` di atas 2^53, URL relatif, link pada sel kosong, URL di atas 2080 karakter, dan prefix `internal:`, `mailto:`, `file://`.
2. **Verifikasi deviasi §31–32:** break `0` dan `1048576`, rentang print area terbalik, lebih dari 1023 break. Password kosong hanya bisa diuji di Excel, jadi tetap ditandai belum diuji.
3. ~~**Huruf besar-kecil hex warna pada `toHtml`:** simpan penulisan asli warna agar cocok dengan PHP. Opsional.~~ Selesai di §54.
4. ~~Sheet protection: `unprotectRange`~~ (dihapus: bukan fitur Laravel-Excel, lihat §35).
5. ~~Export HTML~~ (selesai, §35). ~~Impor HTML~~ (selesai, §36).
6. **Export ODS:** writer dan readback PhpSpreadsheet.
7. **Event selain lifecycle:** periksa API Laravel dan padanannya di Rust.
8. **Queue driver selain sync:** periksa API Laravel dan padanannya di Rust.
9. **Drawing dan chart:** dikerjakan bertahap per jenis, masing-masing diverifikasi dengan PhpSpreadsheet.
10. **Export XLS (BIFF):** writer baru, diverifikasi dengan readback PhpSpreadsheet.
11. **Model import** `[butuh keputusan]`: trait persist sendiri, atau integrasi `sqlx`.
12. **Export PDF** `[butuh keputusan]`: perlu menambah dompdf ke `composer.json`, karena `vendor/` belum memilikinya.
13. **Commit ke git** `[butuh keputusan]`: folder ini bukan repositori git.

## 34. Verifikasi deviasi lama (daftar pekerjaan butir 1)

Hyperlink (probe `e2e/tests/LinkEdgeTest.php`, readback PhpSpreadsheet, PHP vs Rust):
- URL relatif (`relative/path.html`): sebelumnya Rust menggagalkan seluruh export (`UnknownUrlType`). Diperbaiki: URL tanpa skema ditulis sebagai `file://` + path, yang oleh `rust_xlsxwriter` disimpan sebagai target relatif. Readback sama dengan PHP. Tes `hyperlink_tooltip_limit_and_relative_urls` diubah: relatif sekarang diterima.
- `mailto:`, `file:///`, dan URL Unicode (`https://ok.test/?q=ü`): identik dengan PHP.
- `internal:Sheet1!A1`: berbeda. PHP menulis target relasi eksternal `internal:Sheet1!A1`. Rust menulis link lokal `location="Sheet1!A1"`, yang juga yang dibaca Excel sebagai link ke sel. Readback PhpSpreadsheet menampilkan `sheet://Sheet1!A1`. Deviasi sengaja, sesuai daftar lama.
- URL 2100 karakter: PHP menulisnya utuh. Rust menolak (`MaxUrlLengthExceeded`, batas Excel 2080). Deviasi tetap.

Integer:
- `Int` di atas 2^53: PHP menulis digit persisnya (`9007199254740993` terbaca utuh). Rust mengubah ke `f64` sebelum menulis, sehingga dibulatkan ke `9007199254740992`. Perbaikannya butuh patch XML, karena `rust_xlsxwriter` hanya menerima `f64`. Deviasi tetap.

Tanggal dua digit tahun:
- PHP (`PhpSpreadsheet\Shared\Date::stringToExcel`) mengonversi, dan hasilnya tidak mengikuti aturan tahun sederhana: `01/02/24` → 2001-02-24, `15-Jan-99` → 1999-01-15, `31/12/69` → 1969-12-31, `01/02/70` → 1970-02-01, `24-01-15 10:00` → 2024-01-15 10:00. PHP memakai heuristik `date_parse`, jadi tidak bisa ditebak dari aturan tahun tunggal.
- Rust mengembalikan `None` (sel tetap teks) untuk semua kasus di atas. Meniru heuristik `date_parse` belum dikerjakan. Deviasi tetap, dengan data probe ini sebagai acuan.

Hasil: tes Rust 117 lulus, clippy 0 warning, PHPUnit 16 lulus (21 assert).

## 35. Export HTML (`Excel::HTML`)

Ditambahkan `Format::Html` (`rust/src/html_export.rs`, `export.rs`). Laravel-Excel menulis HTML dengan writer `PhpSpreadsheet\Writer\Html`, dan untuk `WithMultipleSheets` memanggil `writeAllSheets()` (`WriterFactory.php`).

Yang ditulis: dokumen XHTML, daftar sheet (`<ul class="navigation">`, hanya untuk lebih dari satu sheet), dan satu `<div>` dengan `<table>` per sheet berisi `<td>` setiap sel. Sel kosong `&nbsp;`, baris baru `<br />`, boolean `TRUE`/`FALSE` dengan `data-type="b"`. Teks di-escape `&`, `<`, `>`.

Verifikasi: output PHP (`e2e/tests/HtmlExportTest.php`, satu sheet dan dua sheet) dan output Rust untuk data yang sama, keduanya dibaca ulang dengan reader HTML PhpSpreadsheet (`IOFactory::createReader('Html')`, reader yang dipakai Laravel-Excel untuk impor HTML). Hasil readback identik, untuk satu sheet maupun dua sheet.

Deviasi:
- CSS gaya, kelas per sel, `@page`, dan metadata dokumen tidak ditulis. Target yang diverifikasi adalah nilai sel, bukan byte per byte.
- Formatting (font, warna, border, lebar kolom), hyperlink, rich text, dan komentar tidak ditulis.
- `WithMultipleSheets` dengan hanya satu sheet: PHP menulis daftar sheet, Rust tidak (Rust menentukan dari jumlah sheet). Belum diverifikasi.
- Impor HTML belum ada. Rust mengembalikan `ImportError::HtmlImportNotSupported`.

Koreksi daftar pekerjaan: `unprotectRange` (butir 4 di §33) bukan fitur Laravel-Excel. `WithSheetProtection` hanya punya `sheetProtection()`, jadi butir itu dihapus.

Hasil: tes Rust 118 lulus, clippy 0 warning, PHPUnit OK (2 tes HTML baru).

## 36. Impor HTML (`Excel::import` dengan file `.html`)

Ditambahkan `rust/src/html_import.rs`. Laravel-Excel membaca HTML dengan `PhpSpreadsheet\Reader\Html` (`Sheet::fromView` dan jalur impor), dan reader itu memuat seluruh dokumen ke sheet 0: setiap tabel, list, dan blok diproses berurutan, dengan kursor baris dan kolom.

Yang diikuti dari `Reader/Html.php`: urutan handler (`body`, `title`, `span/div/font/i/em/strong/b`, `hr`, `br`, `a`, `h1–h6/ol/ul/p`, `li`, `img`, `table`, `tr/col`, `td/th`, lainnya diproses sebagai anak); kursor (`table` menyimpan kolom awal per level, `tr` menaikkan baris, `td` menaikkan kolom dan melewati sel yang tertutup rowspan); `colspan` dan `rowspan`; teks dipangkas dan spasi berurutan dijadikan satu; `\u00a0` tunggal dianggap kosong; teks yang masih tertunda di akhir dokumen tidak pernah ditulis (tidak ada flush terakhir); `data-type="b"` dengan `TRUE`/`1`/`FALSE`/`0` menjadi boolean; kelas `comment` diabaikan.

Tokenizer dan entitas memakai `rich_text::tokenize` yang sama dengan rich text. Sebuah pohon DOM dibangun dengan penutupan implisit untuk `<p>`, `<li>`, `<tr>`, `<td>`, `<th>`, dan end tag yang tidak punya pasangan diabaikan. Tanpa `<body>`, kursor mulai di baris 1 (libxml menambahkan body implisit).

Verifikasi: 12 file HTML (keluaran ekspor PHP dan Rust, serta file uji dengan tag huruf besar, `<br/>`, atribut tanpa tanda kutip, tabel bersarang, colspan dan rowspan, list, `<hr>`, `<p>` tidak ditutup, teks di luar tabel, dan `data-type`). Grid Rust dibandingkan dengan keluaran `IOFactory::createReader('Html')->load()` PhpSpreadsheet (reader yang dipakai Laravel-Excel). Hasilnya 12 dari 12 identik, setelah baris kosong di akhir diabaikan dan lebar baris disamakan.

Deviasi:
- Hanya nilai sel yang dibaca. Gaya, gambar, komentar, dan formatting merge tidak dibaca.
- Nilai sel diperlakukan sebagai teks, sama seperti impor CSV di port ini. PhpSpreadsheet menjalankan value binder (`setCellValue`) yang mengubah teks numerik menjadi angka. Untuk CSV sudah disamakan di §49. HTML belum.
- Parser hanya memperbaiki markup yang dibutuhkan (penutupan implisit, end tag yatim). libxml memperbaiki lebih banyak, sehingga markup yang sangat rusak bisa menghasilkan kursor berbeda.
- Judul sheet dari `<title>` belum dipakai. Impor berdasarkan nama sheet untuk HTML menggunakan nama kosong.
- Laravel mengimpor HTML lewat `Sheet::import` dengan reader yang sama, tetapi verifikasi ini membandingkan grid langsung, bukan pipeline impor Laravel lengkap.

Hasil: tes Rust 124 lulus, clippy 0 warning.

## 37. Export ODS (`Excel::ODS`)

Hasil: `rust/src/ods_export.rs` menulis paket ODS. Format `Format::Ods` dipasang di `export.rs`. Impor ODS belum dibuat: `import` mengembalikan `ImportError::FormatNotSupported("ods")`.

Cara penulisan mengikuti `Writer\Ods` PhpSpreadsheet:
- Entri `mimetype` pertama dan tidak dikompresi. Entri lain (`META-INF/manifest.xml`, `content.xml`, `styles.xml`, `meta.xml`) dikompresi.
- `content.xml` tanpa spasi antar elemen. Reader PhpSpreadsheet berpindah dari satu `table:table` ke berikutnya dengan `next()`, dan spasi membuat daftar sheet kosong.
- `styles.xml` harus mendeklarasikan namespace `style`, `fo`, `table`, `text`, dan `number`. Reader memakai `lookupNamespaceUri` dari root dokumen. Tanpa itu, sheet tidak dibuat dan PhpSpreadsheet melempar "set a sheet active by the out of bounds index".
- Tipe sel: teks `string`, angka `float` dengan `office:value`, boolean `boolean` dengan `office:boolean-value`, kosong `<table:table-cell/>`.
- String yang diawali `=` dan panjangnya lebih dari satu byte menjadi formula. Aturan ini sama dengan `DefaultValueBinder` PHP. XLSX mengikuti aturan yang sama.
- Formula ODS dikonversi seperti `Writer\Ods\Formula::convertFormula` (`ods_export::convert_formula`): referensi sel menjadi `[.A1]`, referensi dengan sheet menjadi `['Sheet'.A1]`, rentang `[.A1:.B2]`, koma menjadi `;`, `CEILING`/`FLOOR` mendapat prefiks `COM.MICROSOFT.`, dan teks dalam `"..."` tidak diubah. Regex PHP ditulis ulang dengan tangan karena crate `regex` tidak punya lookahead dan tidak ada dependensi regex di proyek. Quirk PHP ikut ditiru, misalnya `A0` menjadi `[.A]` dan `Sheet 2!C3` menjadi `Sheet ['2'.C3]`.
- Judul sheet memakai `xlsx_io::sheet_names`, yaitu pembersihan `Sheet::open` (membuang `*:/\?[]`, memotong 31 unit UTF-16, kosong menjadi `Worksheet`) dan nama unik tanpa membedakan huruf besar-kecil (`X`, `x1`). XLSX ikut memakai fungsi ini.

Verifikasi:
- Dua sheet dengan data campuran (teks dengan `&`, `"`, `<`, baris baru, angka, boolean, sel kosong, `=1+2`) dibaca ulang dengan `Reader\Ods` PhpSpreadsheet. Hasilnya identik dengan file dari PHP (`ods_grid.php`).
- XLSX: `=1+2` ditulis sebagai formula oleh Laravel (`<f>1+2</f>`) dan dibaca ulang sebagai formula dengan nilai hitung 3, sama dengan PHP. Sebelumnya Rust menulisnya sebagai teks.
- Tes Rust 126 lulus, clippy 0 warning.

Deviasi yang tersisa:
- **Nama terdefinisi tidak dikonversi.** PhpSpreadsheet mengganti nama terdefinisi dengan `$$nama`. Laravel-Excel tidak membuat nama terdefinisi, jadi bagian ini tidak dipakai. Tanpa nama terdefinisi, `convertDefinedNames` di PHP tidak melakukan apa-apa, dan Rust juga tidak.
- **Pemindai formula hanya mengenali huruf ASCII `a-z` untuk kolom.** Regex PHP dengan flag `u` mungkin mengenali huruf Unicode di sana. Diverifikasi untuk `Ä1` dan `é2`: keduanya tidak menjadi referensi di PHP maupun Rust.
- Verifikasi formula ODS: 42 kasus dibandingkan dengan `convertFormula` PHP (tes `formulas_convert_like_phpspreadsheet_ods_formula_writer`). Sepuluh sel formula dari file Rust dibaca ulang dengan `Reader\Ods` dan sama persis dengan file PHP (tipe dan teks formula).
- Formula XLSX menulis nilai cache `<v>0</v>` lewat `rust_xlsxwriter`. PHP tidak menulisnya. Aplikasi yang tidak menghitung ulang formula bisa menampilkan `0`.
- `NaN` ditulis sebagai `NAN` di ODS. PHP juga menulis `NAN` (parity), tetapi itu bukan xsd:double yang valid.
- Karakter kontrol (`\x01`, `\x0b`) ditulis mentah sehingga `content.xml` tidak well-formed. PHP juga menulis mentah, jadi ini paritas, tetapi file yang dihasilkan rusak.
- `==` di XLSX tidak lagi menjadi formula kosong. Perilaku PHP untuk kasus ini belum diverifikasi.

Yang belum:
- Impor ODS.
- Sinkronisasi ke repo GitHub. Commit dan push belum dilakukan.

## 38. Export PDF (`Excel::DOMPDF`) dengan dompdf-rust

Keputusan: PDF dirender oleh `html2pdf-rs`, fork Rust dari dompdf di `https://github.com/virgieriichnald/dompdf-rust`. Dependensinya dikunci ke commit `87766f14ecd7c9a367a41e8b5e85c84ee98e1f9e` di `rust/Cargo.toml`.

Lisensi: repo itu berlisensi LGPL karena fork dari dompdf, sedangkan proyek ini MIT. LGPL mengizinkan pemakaian sebagai library dari proyek MIT. Jika binari yang memuat library ini didistribusikan, kewajiban LGPL berlaku (misalnya izin relink atau menyertakan lisensinya). Hal ini perlu diperiksa sebelum rilis.

Cara kerja: `Format::Pdf` memakai `html_export::write_pdf_html`, yaitu HTML yang meniru `generateHTMLAll` PhpSpreadsheet (blok `<style>` dengan font 11pt Calibri, `@page` per sheet dengan margin 0.7in/0.75in, lebar kolom 42pt, tinggi baris 15pt, kelas `s`/`n`/`b`/`null`). HTML itu dirender dengan `html2pdf_rs::render_html_bytes_with_options` memakai kertas Letter, karena PhpSpreadsheet memakai Letter sebagai default `PageSetup`.

Verifikasi (data uji: `Name | 3` dan `Ann | kosong`):
- Ukuran halaman sama: 612 x 792 pt, satu halaman.
- Teks hasil ekstraksi `pdftotext -layout` identik.
- Ukuran font sama: 11pt. Urutan dan jumlah teks sama.
- Tes PHP `PdfExportTest` memakai `Excel::DOMPDF` dengan dompdf 3 yang dipasang di proyek e2e scratchpad, bukan di repo.
- Tes Rust: 128 lulus, clippy 0 warning.

Deviasi yang tersisa:
- **Posisi dan lebar tabel berbeda.** Dompdf menyesuaikan lebar tabel dengan isinya (`x=34.8`, `3` di `x=114.8`). `html2pdf-rs` membuat tabel melebar penuh area halaman (`x=51.1`, `3` di `x=554.7`, rata kanan di tepi kanan). Ini perbedaan algoritma layout tabel di `html2pdf-rs`, bukan di ekspor. Memperbaikinya berarti mengubah layout tabel di repo dompdf-rust.
- Lebar kolom dan tinggi baris kustom belum dibaca dari sheet. Hanya nilai default yang ditulis.
- Formula ditulis sebagai teks (`=1+2`), tidak dihitung. Dompdf dari PhpSpreadsheet menampilkan nilai hitung (`3`).
- Tag struktur PDF (MCID, Artifact) ditulis oleh `html2pdf-rs`. Ini tidak diminta, dan tidak memengaruhi teks.
- Impor PDF tidak didukung (`FormatNotSupported`).

Hasil: tes Rust 128 lulus, clippy 0 warning.

## 39. Impor ODS (`Excel::import` dengan file `.ods`)

Hasil: `rust/src/ods_import.rs` membaca `content.xml` dari paket ODS dengan `quick-xml`. Nilainya mengikuti yang dikembalikan Laravel `toArray`, bukan nilai mentah reader PhpSpreadsheet. `ImportError::FormatNotSupported("ods")` diganti dengan pembaca ini, dan error baca memakai `ImportError::Ods`.

Aturan nilai (dari probe Laravel, lihat tabel di modul):
- boolean menjadi `Bool`; angka (float, persen, mata uang) menjadi `Int` jika utuh, selain itu `Float`;
- tanggal (`date-value`) menjadi nomor serial Excel (`2023-01-15` jadi `44941`); waktu (`time-value`) menjadi pecahan hari (`PT12H` jadi `0.5`);
- teks: paragraf digabung dengan `\n`, `text:s` menjadi spasi, `text:line-break` menjadi `\n`, `text:tab` tidak menambah apa-apa (perilaku PhpSpreadsheet yang dibaca Laravel);
- formula menjadi teks formula, bukan nilai hasil hitung. Formula dibalik ke sintaks Excel lewat `formula_from_ods`, port `Reader\Ods\FormulaTranslator::convertToExcelFormulaValue`;
- sel kosong menjadi `Null`. Baris dan kolom diisi sampai lebar terlebar, dan baris serta sel kosong di akhir dibuang.

Verifikasi:
- Empat file ODS dibaca Laravel (`Excel::import` memakai `ToArray`) dan dibaca Rust, lalu dibandingkan sel demi sel dengan pengecekan tipe yang ketat: `manual_types.ods` (tanggal, waktu, persen, mata uang, spasi, tab, baris baru, teks multi-paragraf, pengulangan sel dan baris, formula), `php_types.ods`, dan `php_formulas.ods`. Totalnya 66 sel, tanpa perbedaan.
- 42 kasus balik formula dibandingkan dengan `FormulaTranslator` PHP langsung (tes `formulas_read_back_like_phpspreadsheet`).
- Roundtrip: ekspor ODS Rust lalu impor Rust menghasilkan nilai yang sama.
- Tes Rust 132 lulus, clippy 0 warning.

Deviasi dan yang belum:
- Sheet kosong (`<table:table/>`) dipertahankan sebagai sheet tanpa baris. Belum dibandingkan dengan Laravel.
- Nilai tanggal hanya dikonversi dari `date-value`. Tanggal yang ditulis dengan format lain tidak diuji.
- Formula dengan nama terdefinisi (`$$`) tidak diuji, karena ekspor Laravel-Excel tidak membuatnya.

## 40. Impor XLSX: angka utuh sebagai `int`

Masalah: impor XLSX memberi `Float` untuk semua angka, sedangkan Laravel memberi `int` untuk angka utuh (`1` menjadi `int`). Tanggal yang diformat juga dikembalikan sebagai nomor serial utuh (`45000`, `int`).

Perbaikan: `value::number_value` (dipakai XLSX dan ODS) mengubah angka utuh menjadi `Int`, selain itu `Float`. Data tanggal XLSX memakai aturan yang sama. Tes yang mengharapkan `Float(7.0)` untuk hasil baca diubah menjadi `Int(7)`. Input tulis tetap `Float`.

Verifikasi: file XLSX dengan 12 sel (bool, pecahan, angka utuh, tanggal berformat, persen, waktu, teks dengan spasi, baris baru, teks kosong, formula, teks angka `007`, teks) dibaca `Excel::import` Laravel dan impor Rust. 11 dari 12 sel cocok dengan tipe yang sama.

Sel formula: sebelumnya Rust mengembalikan nilai cache (`2`), sedangkan Laravel mengembalikan teks formula (`=C1*2`). Sekarang impor XLSX membaca formula lewat `worksheet_formula` calamine dan menulisnya sebagai `=formula`, sama dengan ODS. Formula bersama (`t="shared"`) diperluas oleh calamine.

Verifikasi formula: file dengan formula di dua sheet, formula teks (`="a"&"b"`), referensi antar-sheet (`=Other!A1+1`), dan formula bersama (A1 master, A2 dan A3 turunan) dibaca Laravel (`Excel::import`) dan Rust. Semua sel cocok (11 sel, tipe sama). File `php_types.xlsx` juga sekarang 12 dari 12 sel cocok.

Biaya: formula dibaca dengan membaca ulang sheet XML, jadi impor XLSX membaca sheet dua kali. Belum diukur kecepatannya.

Hasil: tes Rust 132 lulus, clippy 0 warning.

## 41. Drawing (`WithDrawings`): gambar di sheet XLSX

Hasil: `Export::drawings()` mengembalikan `drawing::Drawing` (path file gambar, koordinat sel, offset dalam piksel, lebar dan tinggi). Hanya XLSX yang menulisnya, seperti PhpSpreadsheet yang tidak menulis drawing di HTML dan CSV.

Aturan ukuran, mengikuti `BaseDrawing::setWidth`/`setHeight` dengan `resizeProportional` (default):
- hanya lebar: tinggi mengikuti rasio piksel gambar;
- hanya tinggi: lebar mengikuti rasio piksel gambar;
- keduanya: dipakai apa adanya;
- tidak ada: ukuran piksel gambar.

Di PhpSpreadsheet, hasil `setWidth` lalu `setHeight` bergantung urutan pemanggilan. Rust tidak punya urutan, jadi kasus dua ukuran diisi memakai nilai yang diberikan.

Ukuran dihitung dari piksel mentah gambar. `rust_xlsxwriter` secara default menskalakan menurut DPI file (`96/dpi`), jadi skala dihitung ulang agar ukuran akhir sama dengan PhpSpreadsheet. Tanpa koreksi ini, gambar 40 px menjadi 53 px.

Verifikasi (gambar 64×64 piksel; `B2` lebar 40 dengan offset 5,3; `D5` ukuran asli; `F1` tinggi 24):
- Laravel `WithDrawings` menulis file; PhpSpreadsheet membaca koordinat, offset, lebar, dan tinggi: `[B2,5,3,40,40]`, `[D5,0,0,64,64]`, `[F1,0,0,24,24]`.
- Rust menulis tiga gambar yang sama; PhpSpreadsheet membacanya dengan hasil yang sama. Urutan elemen berbeda: `rust_xlsxwriter` mengurutkan gambar menurut baris, Laravel menurut urutan penambahan. Excel tidak memperhatikan urutan ini.
- Tes Rust: gambar tertulis dengan `xl/drawings/drawing1.xml` dan `xl/media/image1.png`; file gambar tidak ada dan koordinat tidak valid menghasilkan error.

Deviasi:
- **Jenis anchor.** PhpSpreadsheet menulis `oneCellAnchor`. `rust_xlsxwriter` menulis `twoCellAnchor editAs="oneCell"`. Perilakunya di Excel sama, yaitu pindah tanpa mengubah ukuran, tetapi XML-nya berbeda.
- Gambar dibaca dari file lokal saja. Path URL tidak didukung.
- Dua ukuran yang diisi dipakai apa adanya, tidak mengikuti urutan pemanggilan PhpSpreadsheet.

Yang belum: chart (`WithCharts`).

## 42. Chart (`WithCharts`): diagram di sheet XLSX

Hasil: `Export::charts()` mengembalikan `chart::Chart`. Jenisnya: kolom, kolom bertumpuk, batang, garis, area, pie, doughnut. Setiap chart punya judul, judul sumbu x dan y, legenda (atau tanpa legenda), beberapa seri, dan posisi serta ukuran. Hanya XLSX yang menulisnya.

Seri: nama literal (opsional), rentang kategori (opsional), dan rentang nilai. Rentang ada di sheet yang sama dengan chart, ditulis sebagai `"B2:B4"` atau `"$B$2"`. Nama sheet ditambahkan oleh writer dengan nama akhir sheet, jadi tetap benar meski judul sheet dibersihkan.

Verifikasi: chart yang sama dibuat dua kali, dengan Laravel `WithCharts` (PHP) dan dengan Rust. Keduanya dibaca PhpSpreadsheet (`setIncludeCharts(true)`). Dibandingkan: tipe grup (`barChart`, `pieChart`), arah (`col`), pengelompokan (`clustered`), judul, judul sumbu x dan y, legenda (`b`, `r`), posisi kiri-atas dan kanan-bawah (`E1`→`K16`, `E18`→`K33`), dan referensi rentang tiap seri. Diff hanya menunjukkan deviasi di bawah.

Deviasi:
- **Posisi dan ukuran.** PhpSpreadsheet memakai sel kiri-atas dan kanan-bawah. Rust memakai sel kiri-atas plus ukuran dalam piksel (default 480×288). Dengan ukuran 384×300 hasilnya sama dengan `E1`→`K16` pada lebar kolom dan tinggi baris default. Ukuran lain harus dihitung manual. (Sejak §56, `Chart::with_bottom_right` menghitung ukurannya dari sel.)
- **Penulisan referensi sheet.** PhpSpreadsheet menulis `'Sales'!$A$2:$A$4`. `rust_xlsxwriter` menulis `Sales!$A$2:$A$4` karena nama tanpa spasi tidak perlu kutip. Keduanya valid di Excel.
- **Cache nilai.** `rust_xlsxwriter` menulis cache nilai seri, PhpSpreadsheet tidak. Excel menghitung ulang dari sel, jadi tidak ada efek visual.
- **Nama seri literal.** PhpSpreadsheet menulis `<c:tx><c:strRef><c:f/>…` dan pembacanya mengenali nama itu. `rust_xlsxwriter` menulis `<c:tx><c:v>Sales</c:v>`. Excel membaca keduanya sebagai nama yang sama, tetapi pembaca PhpSpreadsheet mengembalikan `null` untuk nama versi Rust.
- **Nama objek chart** (`chart1`, `share`) tidak terbaca oleh PhpSpreadsheet di kedua file, jadi tidak bisa dibandingkan.
- **Tidak didukung:** scatter, bubble, stock, radar, combo chart, sumbu sekunder, data label, warna dan gaya per seri, `WithCharts` di sheet non-XLSX.

Tes Rust: rentang dan posisi, error untuk posisi atau rentang tidak valid, dan paket XLSX yang berisi `barChart` serta judul.

## 43. Event selain lifecycle: `AfterChunk` dan `ImportFailed` pada impor

Yang dicek di Laravel 4.x (`src/Events/*`, `Reader`, `ChunkReader`, `ReadChunk`, `AppendQueryToSheet`, `AfterImportJob`):

| Event | Dipicu oleh | Dikerjakan di Rust |
|---|---|---|
| `AfterChunk` (impor) | `ReadChunk`, setiap chunk `WithChunkReading` | Ya (`ImportEvent::AfterChunk`) |
| `ImportFailed` | `Reader::read` (jalur biasa), `ReadChunk::failed` dan `AfterImportJob::failed` (queue) | Ya, jalur biasa (`ImportEvent::ImportFailed`) |
| `AfterChunk` (ekspor) | `AppendQueryToSheet`, job ekspor `FromQuery` | Tidak, lihat di bawah |
| `AfterBatch` | `ModelImporter`, impor model | Tidak, menunggu keputusan model import (§33 butir 11) |

Urutan event diukur dengan probe PHP (`EventsProbeTest`, Laravel 4.x, PHP 8.3), tiap skenario di proses terpisah:
- **Impor biasa** (tanpa `WithChunkReading`), file valid: `BeforeImport`, `BeforeSheet`, `AfterSheet`, `AfterImport`.
- **Impor biasa**, file rusak: hanya `ImportFailed` (berisi `Reader\Exception`), lalu exception dilempar. `BeforeImport` tidak terpicu karena gagal sebelum sheet dimuat.
- **Impor chunk** (sinkron), 6 baris sheet tanpa heading, chunk 2: `BeforeImport`, lalu per chunk `BeforeSheet`, `AfterSheet`, `AfterChunk(startRow)` dengan startRow 1, 3, 5. Tidak ada `BeforeSheet`/`AfterSheet` di luar chunk.
- **Impor chunk** dengan heading row 1: startRow 2, 4, 6.
- **Impor chunk**, file rusak: `BeforeImport`, lalu exception. Tidak ada `ImportFailed`. Dengan dispatch sinkron, `ReadChunk::failed` tidak dipanggil, jadi event itu hanya muncul lewat queue.

Yang diimplementasikan:
- `ImportEvent` tidak lagi `Copy` karena `ImportFailed(String)` membawa teks error. Teksnya diambil dari format `Debug` `ImportError`, karena `ImportError` tidak punya `Display`. Isi teks tidak dibandingkan dengan PHP.
- Impor chunk memancarkan `BeforeSheet`/`AfterSheet` per window dan `AfterChunk(baris pertama)`, dengan urutan di atas. Output tetap sama dengan pembacaan tanpa chunk (sudah diuji di §12).
- `ImportFailed` dipancarkan saat error, kecuali jika ada import chunk dalam daftar. Error sebelum `BeforeImport` (format tidak dikenal, aturan tidak didukung) juga memicu `ImportFailed`, sama dengan jalur biasa di PHP.

Tes Rust: `chunked_import_events_match_laravel_order` (dua kasus: tanpa heading dan dengan heading, sama dengan probe), `failed_import_raises_import_failed_unless_chunked`.

Deviasi:
- `ImportFailed` dengan `WithChunkReading` tidak dipancarkan. Ini mengikuti PHP sinkron. Di queue, PHP memanggil `failed()` yang Rust tidak punya.
- Aturan tidak didukung dicek sebelum `BeforeImport`. PHP melemparnya di dalam `Sheet::import`, setelah `BeforeImport`. Urutan event berbeda pada kasus ini.
- Sheet dengan chunk dianggap berisi baris sampai `grid.len()`. PHP memakai `getHighestRow()`, yang bisa berbeda jika ada baris kosong di ujung.

Tidak dikerjakan:
- `AfterChunk` ekspor. Rust tidak punya `query()` (`FromQuery` adalah Eloquent), jadi tidak ada chunk query untuk dipancarkan.
- `AfterBatch`, `ImportFailed` di queue, dan event `WithEvents` untuk queue driver. Menunggu keputusan model import dan queue (§33 butir 8 dan 11).

## 44. Export XLS (`Excel::XLS`): BIFF8 dalam compound file

Hasil: `Format::Xls` menulis workbook BIFF8 (`xls_export.rs`). Kontainer OLE2 dibuat oleh crate `cfb` (versi 3, 512 byte per sektor), stream `Workbook` ditulis dengan record BIFF8 sendiri. Layout mengikuti `Writer\Xls` PhpSpreadsheet: urutan record globals (BOF, WINDOW1, FONT, XF, STYLE, BOUNDSHEET, SST, EOF), BOF per sheet, DEFCOLWIDTH, COLINFO per kolom sampai kolom terakhir yang dipakai, DIMENSIONS, WINDOW2, sel, EOF. Font default Calibri 11, sehingga lebar default 9.140625 sama dengan PHP.

Yang ditulis: nilai (string lewat SST, angka sebagai NUMBER, boolean sebagai BOOLERR), judul sheet (dibersihkan seperti XLSX dan ODS), lebar kolom. Sel yang kosong dan `null` tidak ditulis.

Verifikasi: workbook dua sheet yang sama dibuat dua kali, dengan Laravel `WithMultipleSheets` dan dengan Rust. Keduanya dibaca PhpSpreadsheet (`IOFactory::load`), lalu dibandingkan tipe dan nilai setiap sel, judul, dan lebar kolom. Isinya mencakup string 9000 karakter (melewati satu record, memakai CONTINUE), string UTF-16 5000 karakter, boolean, bilangan negatif dan desimal, sel kosong, serta tab di dalam teks. Hasilnya sama, kecuali satu deviasi di bawah. Pembacaan Rust juga dilakukan dengan `calamine` (tes `values_read_back_through_calamine`).

Yang ditemukan dan diperbaiki selama verifikasi:
- PhpSpreadsheet membaca lebar kolom 9.140625 untuk kolom yang dipakai tanpa lebar khusus, karena penulisnya membuat COLINFO untuk setiap kolom dengan lebar default font. Rust sekarang melakukan hal yang sama.
- Aturan null longgar Laravel (lihat §45) ikut berlaku. Sebelum itu, Rust menulis `0`, `false`, dan `""` sebagai sel, sedangkan Laravel tidak menulisnya.

Deviasi:
- **Formula ditulis sebagai teks** (diperbarui di §47: formula yang bisa di-encode sekarang ditulis sebagai ptg BIFF8). Sel `=B2*2` terbaca sebagai string `=B2*2` di Rust dan sebagai formula di PHP. Ini satu-satunya selisih pada uji ini.
- ~~**Gaya, format angka, border, warna, freeze pane, page setup, link, komentar, gambar, dan chart tidak ditulis.**~~ Gaya, format angka, border, warna, dan freeze pane sudah ditulis (§63, §64). Yang belum: page setup, komentar, gambar, dan chart.
- **Impor XLS belum ada.** `Format::Xls` di impor memberi `FormatNotSupported("xls")`, sama seperti PDF.
- **Batas BIFF8** (65536 baris, 256 kolom, 32767 karakter per sel, angka NAN/INF) menghasilkan error. Perilaku PHP pada kasus ini belum diuji.
- Excel sendiri tidak dipakai untuk membuka file (tidak tersedia di lingkungan ini). Pembacaan dilakukan dengan PhpSpreadsheet dan calamine saja.
- `WithStrictNullComparison` pada format XLS mengikuti §45 dan belum diuji pada XLS secara terpisah.

## 45. Null longgar Laravel dan boolean di CSV

Ditemukan saat memverifikasi §44. Laravel menulis baris lewat `Sheet::append`, yang memanggil `fromArray` dengan `$strictNullComparison` (`src/Sheet.php` dan `Writer\Xls`/`Worksheet::fromArray` PhpSpreadsheet). Tanpa `WithStrictNullComparison`, PhpSpreadsheet melewati setiap nilai yang `$value != null`. Akibatnya `0`, `0.0`, `false`, dan `""` tidak pernah menjadi sel di format mana pun. Semua export tanpa `WithColumns` terpengaruh: CSV, XLSX, ODS, HTML, XLS.

Yang dikerjakan:
- `Export::strict_null_comparison()` (default `false`, sama dengan konsern `WithStrictNullComparison` di Laravel).
- Tanpa `WithColumns` dan tanpa strict, `build_sheet` mengubah `0`, `0.0`, `false`, dan `""` menjadi `Null`. Heading juga melewati aturan ini, karena Laravel menulisnya lewat `append` juga. Dengan `WithColumns`, semua nilai ditulis (`writeValue` memanggil `setValue`).

Verifikasi dengan CSV, karena hasilnya bisa dilihat langsung. Satu baris dengan 14 kolom (`0`, `false`, `""`, `"0"`, `0.0`, `null`, `1.5`, dan seterusnya):
- Laravel, tanpa strict: `"zero","","false","","empty","","zero-string","0","float","","null","","half","1.5"`. Byte-nya sama dengan Rust.
- Laravel, dengan `WithStrictNullComparison`: `"zero","0","false","FALSE","empty","","zero-string","0","float","0","null","","half","1.5"`. Rust menghasilkan teks yang sama.

Temuan kedua, juga dari perbandingan itu: boolean di CSV. PhpSpreadsheet menulis `TRUE`/`FALSE` (nilai terformat sel), sedangkan Rust menulis `1` dan kosong lewat `Value::to_text`. `to_text` tetap dipakai untuk kolom bertipe Text, karena di sana Laravel melakukan cast `(string)`. Penulis CSV sekarang memakai `csv_io::cell_text`, yang menulis `TRUE`/`FALSE`.

Tes: `loosely_null_values_are_left_out_unless_strict` (mode longgar dan strict, dengan teks yang diverifikasi di atas).

Catatan: aturan ini berlaku untuk export tanpa `WithColumns`. Jalur `WithColumns` belum diverifikasi dengan PHP secara terpisah pada baris yang berisi nilai kosong.

## 46. Impor XLS (`Excel::import` dengan file `.xls`)

Hasil: `Format::Xls` di impor membaca BIFF8 dengan calamine (`Xls`). `xlsx_io::read_xls_sheets` membentuk grid dengan cara yang sama seperti XLSX (`range_grid`), dan formula dibaca sebagai `=teks` lewat `place_formulas`, yang sekarang generik atas `calamine::Reader`. Catatan §44 tentang "impor XLS belum ada" sudah tidak berlaku.

Verifikasi, dua arah, dengan `Excel::import` Laravel (`ToArray`):
- File XLS yang dibuat PhpSpreadsheet berisi bilangan bulat besar, desimal, negatif, string dengan spasi di tepi, string Unicode, boolean true dan false, tanggal (45306 dengan format tanggal), jam (0,5), persen (0,25), error `#DIV/0!`, formula `=A1*2`, dan sel kosong. Impor Rust memberi nilai yang sama persis dengan Laravel untuk ketiga baris, termasuk tipe `Int`, `Float`, `Bool`, dan teks error.
- File XLS yang ditulis Rust (§44), dua sheet, dengan string panjang dan UTF-16. Laravel dan Rust membaca kedua sheet dengan isi yang sama setelah sel kosong di ujung baris dibuang.

Yang ikut dicek: file yang bukan XLS menghasilkan error (`read_xls_sheets` mengembalikan `Err`, dan `import_bytes` memakai `XlsxIoError::Read`).

Deviasi:
- **Hyperlink tidak dibaca dari XLS.** Calamine tidak menyediakan hyperlink XLS di jalur ini, jadi kolom `Hyperlink` hanya mendapat teks. PhpSpreadsheet membaca hyperlink dari XLS, dan itu belum diverifikasi.
- **Rich text tidak dibaca dari XLS.** Teks dibaca sebagai teks biasa, sama seperti untuk XLSX yang tidak memerlukannya.
- **Tanggal dengan sistem 1904** belum diuji. Calamine mengatur epoch, tetapi tidak ada file uji yang memakainya.
- **Formula** dibaca sebagai teks formula (`=...`), sama dengan XLSX. Perhitungan ulang tidak dilakukan.
- Komentar dan gambar di file XLS tidak dibaca. Itu sejalan dengan impor XLSX yang juga tidak membacanya.

Tes Rust: `xls_round_trip_reads_values_and_rejects_other_files` (round-trip dari export ke pembaca dan penolakan file bukan XLS).

## 47. Formula BIFF8 untuk ekspor XLS

Hasil: formula di ekspor XLS sekarang ditulis sebagai record FORMULA (0x0006) dengan token ptg, bukan sebagai teks. Encoder ada di `xls_formula.rs`. Tabel fungsi dibuat otomatis dari `Writer\Xls\Parser.php` (252 fungsi, `xls_functions.rs`) dengan skrip, supaya ID dan jumlah argumennya tidak diketik ulang.

Yang didukung: referensi sel dan rentang di sheet yang sama (`$` menjadi bit relatif), angka (`ptgInt` untuk bilangan bulat 0..65535, `ptgNum` untuk yang lain), string sampai 255 karakter (`""` menjadi `"`), TRUE/FALSE, error literal (`#N/A`, `#DIV/0!`, dan lainnya), operator aritmetika, `&`, perbandingan, `%`, tanda kurung (`ptgParen`), dan fungsi dari tabel. Argumen tetap diperiksa jumlahnya, dan fungsi dengan argumen variabel memakai `ptgFuncVarV`.

Yang tidak didukung dan tetap ditulis sebagai teks: referensi lintas sheet (`Sheet1!A1`), nama yang didefinisikan, fungsi di luar tabel, kolom di luar IV, formula yang membuat record lebih dari 8224 byte, dan karakter lain seperti `;`. Ini deviasi yang disengaja, bukan diam-diam: PhpSpreadsheet menulis formula ini sebagai ptg lintas sheet dengan tabel EXTERNSHEET, dan itu belum diport.

Presedensi operator mengikuti Excel, bukan grammar PHP: negasi unary mengikat lebih kuat daripada `^` (`-2^2` = 4), `^` lebih kuat daripada `*` dan `/`, dan `^` tidak sejajar dengan `+` dan `-` seperti di PHP. Grammar PHP juga keliru untuk `-A1+1` (negasi memakan sisa ekspresi), jadi Rust tidak meniru bagian itu.

Nilai hasil (cache) ditulis 0, karena ekspor tidak menghitung formula. Pembaca yang memakai nilai cache akan melihat 0 sampai formula dihitung ulang. Verifikasi bagaimana Excel dan LibreOffice membukanya belum dilakukan.

Verifikasi, dua arah, dengan PhpSpreadsheet (`formulas.txt`, 24 formula):
- File yang ditulis PhpSpreadsheet dan file yang ditulis Rust dibaca ulang dengan `IOFactory::load`. 21 dari 24 formula sama persis. Tiga selisih ada di sisi PHP: `=(1+2)%` terbaca `=(1+2)` (PHP menghilangkan `%` setelah tanda kurung), `=1.5+2E3` terbaca `=1.5+2` (PHP memotong `E3`), dan `=TRUE` terbaca `="x"`. Tiga-tiganya benar di file Rust.
- Nilai hitung file Rust dengan mesin formula PhpSpreadsheet sesuai dengan perilaku Excel untuk formula tanpa referensi melingkar, misalnya `(1+2)%` = 0,03, `2^3^2` = 64 (kiri ke kanan), `ROUND(1.5,0)` = 2, `LEN("a""b")` = 3, `A1/B1-C1` = #DIV/0!. Formula di A1:A3 mengarah ke dirinya sendiri, jadi hasil untuk yang bergantung padanya tidak bermakna.

Tes Rust: `xls_formula::tests` (9 kasus: byte ptg untuk referensi, rentang, fungsi tetap dan variabel, string, boolean, error, persen, presedensi, dan kasus yang harus error) dan `formulas_are_written_as_formula_records_and_read_back_as_text` (round-trip lewat calamine: formula yang di-encode terbaca sebagai `=...`, yang tidak di-encode tetap sebagai teks).

## 48. Siklus lanjutan: status daftar sisa

Daftar dikerjakan menurut `CLAUDE.md`. Permintaan pengguna selama siklus: PDF (impor dan layout) ditunda dan tidak dikerjakan sekarang.

Ditutup dengan membaca sumber PHP (tanpa perubahan kode):
- **HTML dengan `WithMultipleSheets` dan satu sheet.** `Writer\Html::writeAllSheets()` hanya mengatur `sheetIndex = null`. Navigasi `<ul class="navigation">` ditulis hanya jika sheet lebih dari satu (`generateNavigation`, cabang `count($sheets) > 1`). Rust juga hanya menulis navigasi untuk lebih dari satu sheet, jadi keduanya sama.
- **Nama sheet default.** PhpSpreadsheet memakai `Worksheet`, dan Rust memakai fallback `Worksheet`, `Worksheet1`, ... (`xlsx_io::sheet_names`). Ini sama dengan kode PHP.

Tidak dikerjakan dan ditandai terbuka:
- **`AfterBatch`**: hanya dimunculkan oleh `Imports/ModelImporter.php`. Bergantung pada impor model, yang menunggu keputusan pengguna.
- **`AfterChunk` untuk ekspor**: hanya dimunculkan oleh `Jobs/AppendQueryToSheet` (`ShouldQueue`). Jalur sinkron tidak memicunya. Rust belum punya antrean.
- **Queue driver selain sync**: membutuhkan keputusan tentang runtime antrean. Tercatat `[butuh keputusan]`.
- **Impor model** dan **PDF** (impor dan layout): tidak dikerjakan, sesuai permintaan pengguna dan keputusan yang belum dibuat.

Belum diverifikasi atau belum diperbaiki (dibawa ke siklus berikutnya):
- Break halaman `0` dan `1048576`, dan lebih dari 1023 break (§32).
- ~~Huruf besar-kecil hex warna pada `toHtml` (§32).~~ Selesai di §54.
- Tahun dua digit pada tanggal, heuristik `date_parse` (§34).
- `Int` di atas 2^53 (§34). Butuh patch XML karena `rust_xlsxwriter` hanya menerima `f64`.
- Drawing dengan `oneCellAnchor` (PHP) dan chart dengan ukuran bottom-right anchor (§41–42).
- Chart `scatter`, `bubble`, dan kombinasi (§42).
- XLS: hyperlink dan sistem tanggal 1904 belum diverifikasi (§46).
- Formula XLS dengan nilai cache 0: belum diverifikasi cara Excel dan LibreOffice membukanya (§47).

## 49. Impor model (`ToModel`) dan binder nilai CSV

### 49.1 Binder nilai CSV

PhpSpreadsheet memakai `DefaultValueBinder` untuk setiap sel CSV. Teks yang terbaca sebagai angka menjadi angka, dan sel kosong menjadi null di Laravel. Rust sebelumnya membiarkan semuanya sebagai teks. Sekarang `csv_io::bind_field` menirunya:
- Kosong menjadi `Null`.
- `^[+-]?(\d+\.?\d*|\d*\.?\d+)([Ee][-+]?[0-2]?\d{1,3})?$` menjadi angka. Bilangan bulat tanpa titik dan eksponen menjadi `Int`, sisanya `Float`, sama dengan `0 + $value` di `Cell::setValueExplicit`.
- Tetap teks: angka dengan nol di depan (`007`, `0e5`), lebih dari 15 digit tanpa titik atau eksponen (batas `999999999999999`), eksponen yang tidak lolos regex, dan nilai yang tidak finite.

Verifikasi: `ToArray` PHP dan impor Rust pada `model_input.csv` (7 baris, termasuk `qty` kosong) sama persis: `1, 0, 3, 4, 0, 6, null`. Tes `csv_fields_bind_like_phpspreadsheet_default_value_binder` memeriksa kasus batas di atas.

Deviasi: HTML belum memakai binder ini (§36).

### 49.2 Model import

Trait `ToModel` (`rust/src/model_import.rs`), dipilih pengguna: trait persist sendiri, tanpa antrean.
- `model(row) -> Vec<Model>`: nol model melewati baris, lebih dari satu model menulis semuanya, seperti `Collection::wrap` di Laravel.
- `batch_size()`: batch dihitung per baris yang dibaca, termasuk baris yang `model()`-nya kosong. Batch satu baris disimpan baris per baris, seperti `singleFlush`.
- `persist(batch)`: menerima semua model dalam satu batch. Batch tanpa model tidak disimpan, tetapi `AfterBatch` tetap muncul.
- `transaction(f)`: default hanya memanggil `f`. Laravel membungkus seluruh impor dalam `DB::transaction` (`Reader.php`), jadi kegagalan di batch mana pun membatalkan semua batch. Pengguna harus menimpa `transaction` dengan transaksi database agar perilaku ini sama.

Verifikasi dengan `Excel::import` Laravel (`tests/ModelImportTest.php`, SQLite memori, tiga skenario, setiap skenario proses terpisah). Daftar model yang dibuat `model()` dan event `AfterBatch` dibandingkan dengan probe Rust (`examples/model_probe.rs`, sekarang dihapus):
- Batch 1, tanpa null: model 7 sama, `AfterBatch` 2..8 sama.
- Batch 2, null untuk `qty` 0: model 5 sama, `AfterBatch` 2, 4, 6, 8 sama.
- Batch 1, dua model per baris, null untuk `qty` 0: model 10 sama, `AfterBatch` sama.
- Isi tabel PHP sama dengan model yang dihasilkan.

Verifikasi kegagalan (PHP):
- Validasi gagal di baris 4 dengan batch 1: tabel kosong. Pada batch sebelumnya, `a` dan `b` sudah disimpan, lalu dibatalkan oleh transaksi. Rust juga tidak menyimpan apa pun, karena membaca dan memvalidasi sebelum menyimpan.
- Gagal menyimpan baris 3 (kolom tidak ada): tabel kosong, termasuk `a` dan `b`. Ini sesuai dengan rollback, dan ditiru Rust lewat `transaction`.

Tes Rust: `model_import::tests` (4 tes: batch dan baris yang dilewati, rollback saat gagal menyimpan, validasi yang tidak menyimpan apa pun, dan default `transaction` yang tidak membatalkan batch yang sudah tersimpan).

Deviasi yang tetap:
- ~~**Urutan event.**~~ Selesai di §57: `AfterBatch` sekarang muncul sebelum `AfterSheet`, seperti Laravel.
- **Yang tidak diport dari `ModelImporter`:** `WithUpserts`, `WithUpsertColumns`, `WithSkipDuplicates`, `PersistRelations` (cascade), `SkipsOnError`, `rememberRowNumber`, dan `WithColumns` untuk model. Hanya `ToModel`, `WithBatchInserts`, `WithValidation` (lewat `Import::rules`), dan `SkipsEmptyRows` yang ikut lewat pembacaan.
- **`AfterBatch` memakai nomor baris pertama batch.** Ini cocok dengan PHP pada ketiga skenario.
- **Default `transaction` tidak melakukan apa-apa.** Pengguna yang tidak menimpanya mendapat hasil yang berbeda dari Laravel saat gagal menyimpan. Tes `default_transaction_keeps_batches_that_were_saved` mendokumentasikan hal ini.

## 50. Page break dan print area: `rowBreaks` ditulis sendiri

`set_page_breaks` (rust_xlsxwriter) membuang break di baris 0 dan menolak baris yang diterima PHP, jadi break tidak lagi diberikan ke sana. `xlsx_io::row_breaks_xml` membuat elemen `rowBreaks` dengan bentuk yang sama seperti `Writer\Xlsx\Worksheet` (`brk id man`, dan `max` hanya kalau sheet punya print area). `add_to_parts` menyisipkannya ke `xl/worksheets/sheetN.xml` setelah workbook disimpan, sebelum elemen yang urutannya sesudah `rowBreaks` (`colBreaks`, `drawing`, dan seterusnya). Break duplikat dibuang seperti PHP menimpa kunci sel yang sama.

Batas validasi: nomor baris sampai 1048576 diterima, di atas itu `InvalidPageBreak`. Ini sesuai PHP: `setBreak('A1048576')` ditulis, `A1048577` gagal saat simpan. Tes `invalid_settings_are_rejected_for_every_format_like_phpspreadsheet_close` sekarang memakai 1048577, dan asumsi lama di §31 bahwa 1048576 ditolak sudah keliru.

Verifikasi (`e2e/tests/BreaksTest.php` menulis `php_breaks.xlsx`, `breaks_read.php` membacanya; Rust menulis `rs_breaks.xlsx` dibandingkan dengan readback yang sama). Tiga sheet:
- Sheet A: break 0, 3, 6, 1048576, print area `A1:B4`. Readback: `A0, A3, A6, A1048576` dan `A1:B4`, sama dengan PHP.
- Sheet B: hanya print area `B2:C3`. Sama.
- Sheet C: 1101 break (lebih dari 1023). Readback 1101 break, sama.

## 51. Hyperlink XLS, tanggal 1904, dan nilai cache formula XLS

Hyperlink XLS (`rust/src/xls_links.rs`, impor): calamine tidak membaca `HLINK`, jadi modul ini membaca stream `Workbook` sendiri. Posisi tiap sheet diambil dari `BOUNDSHEET`, lalu record `HLINK` dibaca sampai `EOF`. Tipe link dan bentuk field mengikuti `Reader\Xls::readHyperLink`: URL (moniker `0xE0`), file lokal dengan `..\` untuk setiap naik direktori, `sheet://` untuk link ke workbook, dan `#` setelah URL atau file lokal kalau link punya teks (tidak untuk `sheet://`). Link UNC dan tipe tak dikenal diabaikan. Link yang mencakup banyak sel diterapkan ke tiap sel selama total sel tidak melebihi 2500; sesudah itu hanya sel kiri-atas.

Verifikasi: file XLS yang ditulis PhpSpreadsheet dengan delapan link (URL, `mailto:`, `sheet://Two!A1`, file lokal `other.xls`, `..\up\file.xls`, sel di dalam range merge, dan link di sheet kedua). Readback PhpSpreadsheet dan pembacaan Rust menghasilkan himpunan sel dan URL yang sama. Batas 2500 diuji dengan tes unit (`a_range_past_the_budget_keeps_only_its_top_left_cell`), belum dengan PHP.

Tanggal 1904: file dengan kalender 1904 (`Date::CALENDAR_MAC_1904`) diimpor Laravel `ToArray` dan Rust. Nilai mentah sama: `42369` (2020-01-01), `42797.25`, dan `1.5` serta `7` di kolom lain. Sel teks dan header juga sama.

Nilai cache formula XLS (ditulis 0): LibreOffice menghitung ulang formula saat membuka file dari Rust. `=1+2*3` terbaca 7 dan `(1+2)%` terbaca 0,03, bukan 0. Excel belum diuji.

## 52. Sisa deviasi dan pekerjaan yang belum dikerjakan

Dikerjakan di siklus ini tetapi dengan deviasi yang tetap:
- **Radar.** Jenis dan jumlah series sama dengan PHP, tetapi grouping berbeda. PHP menulis `<c:grouping val="standard"/>` di dalam `radarChart`, sedangkan Rust menulis `<c:radarStyle val="marker"/>` karena rust_xlsxwriter tidak punya gaya `standard`.
- **Scatter.** Sama dengan PHP pada jenis, grouping, legend, judul, dan label series. Rust juga menulis numCache, yang tidak ditulis PhpSpreadsheet, dan sheet dirujuk sebagai `Sales!` bukan `'Sales'!`. Keduanya merujuk sel yang sama.

Belum dikerjakan:
- ~~**`Int` di atas 2^53** (§34).~~ Selesai di §55.
- ~~**Anchor drawing `oneCellAnchor`, dan ukuran chart dengan bottom-right cell.**~~ Chart: selesai di §56. Gambar (`oneCellAnchor`) belum diverifikasi ulang terhadap PHP.
- **Chart `bubble` dan kombinasi.** rust_xlsxwriter tidak menyediakannya.
- ~~**Event `AfterBatch` terhadap `AfterSheet`** (§49).~~ Selesai di §57.
- ~~**Tanggal dua digit tahun.**~~ Selesai sebagian di §59: triplet tanpa nol cocok dengan PHP. Triplet yang mengandung nol masih deviasi.
- **Verifikasi Excel.** Nilai cache formula dan hyperlink XLS belum dibuka di Excel, hanya di LibreOffice dan PhpSpreadsheet.

Tidak dikerjakan karena keputusan pengguna: impor model dan queue (sudah diputuskan: trait persist sendiri, tanpa antrean, §49), dan PDF (ditunda oleh pengguna).

## 53. Hyperlink pada ekspor XLS

`xls_export::write_xls` menulis satu record `HLINK` (0x01B8) per sel berlink, sebelum `EOF`. Isinya mengikuti `Writer\Xls\Worksheet::writeUrlWeb`: rentang baris dan kolom (0-based), 20 byte pertama yang tidak terdokumentasi, opsi `0x03` (file atau URL, tanpa teks), 16 byte moniker URL, panjang URL dalam byte, lalu URL UTF-16LE dengan terminator nol. `build_sheet` mengisi `XlsSheet::links`, jadi link yang sama dipakai XLSX dan XLS. Sel yang berisi nilai tetap menyimpan nilainya; link tidak mengganti teks.

**Temuan PHP:** `writeUrlRange` memanggil `Preg::isMatch('[^internal:]', $url)`. Karena `[` dipakai sebagai pembatas, pola ini sebenarnya mencocokkan teks `^internal:]`, dan tidak pernah cocok. Akibatnya semua URL, termasuk `internal:`, ditulis sebagai URL web. Dibuktikan dengan PhpSpreadsheet: `setUrl('internal:One!A1')` dibaca kembali sebagai `internal:One!A1`, bukan `sheet://One!A1`. Rust meniru hasil ini.

**Verifikasi:** file yang ditulis PhpSpreadsheet berisi tiga link (`https://ok.test/x?y=1`, `internal:One!A1`, `mailto:a@b.test`). File yang ditulis Rust dengan link yang sama dibaca PhpSpreadsheet dan hasilnya identik. Tes `hyperlinks_are_written_as_hlink_records_and_read_back` juga membacanya lewat `xls_links`.

**Deviasi yang disengaja:**
- URL non-ASCII. PhpSpreadsheet memecah URL per byte (`Preg::split("''")` tanpa flag `u`), jadi `https://ok.test/café` terbaca kembali sebagai `https://ok.test/cafÃ©`. Rust menulis UTF-16LE yang benar, sehingga terbaca `café`. Ini sengaja tidak meniru kerusakan PHP.
- Panjang URL. Record HLINK berisi 52 byte header dan URL UTF-16 dengan terminator, dan batas record BIFF8 adalah 8224 byte. Jadi URL terpanjang adalah 4085 karakter ASCII. Rust menerima 4085 dan menolak 4086 dengan galat (tes `hyperlink_longest_url_is_4085_characters`). PHP (`xls_hlink_limit.php`) menulis 4086 karakter tanpa galat dan PhpSpreadsheet membacanya utuh. Record 4086 karakter jadi 8226 byte, 2 byte di atas batas. Untuk 4087 karakter PHP juga menulis tanpa galat, tetapi PhpSpreadsheet hanya membaca 4086 karakter. Panjang record PHP untuk 4087 belum diperiksa dengan pemindai BIFF, jadi penyebab pemotongan itu belum dipastikan. Deviasi: Rust lebih ketat satu karakter dari PHP di 4086 dan menolak lebih awal daripada PHP untuk 4087 ke atas.
- Link `external:` tidak ditangani secara khusus. Karena cabang `external:` di PHP juga tidak pernah tercapai, semuanya ditulis sebagai URL web, sama seperti PHP.

Tidak ada perubahan di jalur XLSX.

## 54. Huruf besar-kecil warna pada rich text XLSX

Penyebab: HTML diubah ke run lewat `html_to_runs`, dan warna disimpan sebagai `u32`, jadi kasus hurufnya hilang. rust_xlsxwriter menulis warna run sebagai `FF` dan enam digit huruf besar.

PhpSpreadsheet menyimpan warna sebagai string dari sumbernya (`Helper\Html`): `#...` dipotong `#` dan kasusnya tetap, nama dari `COLOUR_MAP` huruf kecil, `rgb(...)` lewat `dechex` jadi huruf kecil. Writer menulis `ff` dan digit itu apa adanya. Dibuktikan dengan `Helper\Html::toRichTextObject` dan `Xlsx` (`php_rich_colour.xlsx`), SST berisi `ffFF0000` (dari `#FF0000`), `ffff0000` (dari `red`), `ff0080ff` (dari `rgb`), `ffff00aa` (dari `#ff00aa`). Warna default tetap `FF000000` di kedua pihak.

Perbaikan:
- `RichRun::colour_text`: enam digit warna seperti yang disimpan PhpSpreadsheet. Diisi di `build_text_run` hanya jika valid.
- `xlsx_io::patch_rich_colour_case`: setelah `save_to_buffer`, setiap `<color rgb="FFxxxxxx"/>` pada `xl/sharedStrings.xml` diganti `ff` + `colour_text`, menurut urutan run. Sel rich dipetakan ke indeks SST lewat `t="s"` di `sheetN.xml`. Jika jumlah warna tidak cocok dengan run, string dibiarkan.
- `rewrite_parts`: pembungkus zip umum. `add_to_parts` (rowBreaks, §50) memakai fungsi yang sama.

Verifikasi:
- `RichTextReader::toHtml` (Laravel) pada file yang ditulis Rust dengan 28 kasus HTML. Keluaran PHP diambil sebagai acuan dan dipakai sebagai tabel acuan tes `rust_written_rich_cells_read_like_phpspreadsheet`. Tes sekarang membandingkan persis, termasuk huruf warna. Hasil Rust sama dengan PHP untuk semua baris.
- Tabel acuan lama diisi dari keluaran Rust yang sebelumnya huruf besar, jadi tidak mencerminkan PHP. Tabel sekarang diganti seluruhnya dengan keluaran PHP.
- Tes unit `rich_colours_keep_the_case_of_their_source` (xlsx_io) mengunci `ff00Ff00`, `ffff0000`, dan `FF000000` untuk run tanpa warna.
- Tes Rust: 167 lulus. Clippy: 0 peringatan.

Deviasi yang tersisa:
- ~~Dua sel dengan rich text sama secara isi tetapi beda kasus warna menjadi satu entri SST.~~ Selesai di §61.
- Warna dari sumber selain HTML (API `RichRun` langsung tanpa `colour_text`) tetap huruf besar.

## 55. Bilangan bulat di atas 999999999999999

PhpSpreadsheet `DefaultValueBinder::dataTypeForValue`: `int` dengan nilai absolut di atas `FIFTEEN_NINES` (999999999999999) ditulis sebagai tipe string, bukan angka. Laravel `fromArray` dan `setCellValue` lewat binder yang sama, jadi bilangan seperti `9007199254740993` disimpan sebagai teks dengan semua digitnya. Rust sebelumnya menulis `i as f64`, sehingga digit terakhir hilang.

Perbaikan: `export::build_sheet` mengubah `Value::Int` di atas batas menjadi `Value::Str` dengan teks yang sama (`binder_int`). Semua format ekspor memakai grid ini: XLSX, XLS, ODS, CSV. Tes unit `integers_above_fifteen_nines_are_text_like_the_value_binder` mengunci batas: 999999999999999 tetap angka, 1000000000000000 menjadi teks, `i64::MIN` menjadi teks, dan `Float` tidak berubah.

Verifikasi (`scratchpad/golden/e2e/bigint_read.php`): lima nilai (`9007199254740993`, `9007199254740992`, `-9007199254740993`, `1234567890123456789`, `999999999999999`) ditulis PHP dan Rust sebagai XLSX dan XLS, lalu dibaca PhpSpreadsheet. Tipe dan nilai identik untuk keempat file. Empat nilai pertama terbaca sebagai string dengan digit lengkap, dan nilai terakhir sebagai angka.

Deviasi:
- ~~Impor angka XLSX di atas 2^53.~~ Selesai di §62. XLS tetap: keduanya menyimpan `f64`, jadi `9007199254740993` dibulatkan ke `9007199254740992` oleh PHP dan Rust. Untuk `1234567890123456`, PHP membaca Float dan Rust membaca Int dengan nilai sama; tipenya beda, nilainya sama.

## 56. Chart dengan sel kanan-bawah

PhpSpreadsheet menulis chart dengan `setTopLeftPosition` dan `setBottomRightPosition` sebagai `xdr:twoCellAnchor` dengan sel dan offset. Default offset kiri-atas 0, kanan-bawah 10 piksel (95250 EMU). Rust sebelumnya hanya punya sel kiri-atas dan ukuran piksel.

Perbaikan:
- `Chart::with_bottom_right(cell)` dan `with_bottom_right_offset(cell, x, y)`. `ResolvedChart::bottom_right` menyimpan baris, kolom, dan offset kanan-bawah (1-based, piksel).
- `xlsx_io::chart_extent` menghitung ukuran chart dari sudut: lebar kolom dalam piksel memakai rumus rust_xlsxwriter (`round(w * 7) + 5`, dan `round(w * 12)` untuk lebar di bawah 1; kolom tanpa lebar 64 piksel), tinggi baris 20 piksel. rust_xlsxwriter mengubah ukuran itu kembali ke sel, sehingga Excel menampilkan persegi yang sama.

Verifikasi (`scratchpad/golden/e2e/anchor_php.php` dan probe Rust sementara, dibuang setelah dipakai):
- Chart dari E1 ke K16 tanpa offset khusus. Anchor PHP: from (kolom 4, offset 0; baris 0, offset 0), to (kolom 10, 95250; baris 15, 95250). Anchor Rust: sama persis, dan keduanya `twoCellAnchor` tanpa `editAs`.
- Kolom B lebar 20 dan F lebar 12, sudut sama. Anchor PHP dan Rust sama persis.
- Tes unit `chart_extent_between_two_corners_matches_excel_columns` dan `bottom_right_cell_is_resolved_with_its_offsets`.
- Tes Rust: 170 lulus. Clippy: 0 peringatan.

Deviasi dan batas:
- Hanya chart. Gambar (`oneCellAnchor`) belum diverifikasi ulang terhadap PHP di sesi ini.
- Rumus piksel mengikuti rust_xlsxwriter, bukan Excel. Untuk lebar yang tidak bulat, pembulatan bisa berbeda satu piksel dari Excel. Pada tes di atas tidak ada kasus seperti itu.
- Tinggi baris diasumsikan 20 piksel. `SheetSpec` belum punya tinggi baris kustom, jadi tidak ada yang bisa berbeda.

## 57. Urutan event `AfterBatch` pada impor model

Laravel mem-flush `ModelImporter` di tengah pembacaan sheet, jadi `AfterBatch` muncul sebelum `AfterSheet` dan `AfterImport`. Sebelumnya Rust membaca semua baris dulu, lalu menyimpan batch, sehingga `AfterBatch` muncul setelah `AfterImport` (§49).

Perbaikan: `model_import::import_models` sekarang dua tahap.
- Tahap 1 membaca dan memvalidasi semua baris lewat `import_workbook_with_events`. Event yang diteruskan hanya `BeforeImport`, `BeforeSheet`, dan `ImportFailed`. `AfterSheet`, `AfterChunk`, dan `AfterImport` ditahan. Tidak ada model yang disimpan di tahap ini.
- Tahap 2 menyimpan batch di dalam `transaction`. Setiap batch diikuti `AfterBatch` dengan baris pertamanya. Setelah itu baru `AfterSheet` dan `AfterImport`.
- Jika menyimpan gagal, `ImportFailed` dikeluarkan dan tidak ada `AfterSheet`/`AfterImport`. Sebelumnya event ini tidak dikeluarkan untuk kegagalan simpan.

Dua tahap dipilih supaya validasi yang gagal tidak menyisakan batch tersimpan, bahkan jika `transaction` tidak melakukan rollback (default-nya no-op). Tanpa ini, validasi di tengah sheet akan menyimpan batch sebelumnya. PHP membungkus seluruh impor dalam transaksi, jadi hasilnya tetap kosong.

Verifikasi (`scratchpad/golden/e2e/tests/ModelImportTest.php`, probe mencatat semua event, `MODEL_BATCH=2`):
- `model_input.csv` tanpa kegagalan. PHP: `BeforeImport, BeforeSheet, AfterBatch 2, 4, 6, 8, AfterSheet, AfterImport`. Rust (tes sementara, dibuang setelah dipakai): urutan yang sama persis.
- `MODEL_BOGUS=1` (simpan gagal di baris `c`). PHP: `BeforeImport, BeforeSheet, AfterBatch 2, ImportFailed`, tabel kosong (rollback). Rust: tes `a_failed_save_raises_import_failed_after_the_batches_before_it` mengunci urutan yang sama; hasil simpan dan rollback diuji di tes `a_failed_batch_rolls_back_the_batches_before_it`.
- Tes `events_run_in_laravel_order_with_batches_before_after_sheet` mengunci urutan lengkap pada CSV lima baris.

Tes Rust: 172 lulus. Clippy: 0 peringatan.

Deviasi yang tersisa:
- Model import membaca sheet sebagai satu window. Jika `chunk_size` diberikan, PHP membuat `AfterChunk` per chunk, dan Rust tidak mengirim per-chunk pada impor model. `ToModel` belum punya chunking, jadi ini belum dibandingkan.
- Model disimpan setelah seluruh sheet dibaca. Untuk file besar, memori untuk baris dua kali lipat dibanding streaming. Ini biaya dari validasi-dulu.

## 58. Anchor gambar (`oneCellAnchor`)

PhpSpreadsheet menulis gambar tanpa sel kanan-bawah sebagai `xdr:oneCellAnchor` dengan `xdr:from` dan `xdr:ext`. rust_xlsxwriter menulis `xdr:twoCellAnchor editAs="oneCell"` dengan `from` dan `to`. Sebelum butir ini, bentuk ini belum dibandingkan.

Verifikasi (`e2e/tests/DrawingExportTest.php` dan probe Rust sementara yang dibuang setelahnya): tiga gambar 64×64 piksel, `B2` lebar 40 dengan offset (5, 3), `D5` ukuran asli, `F1` tinggi 24.
- Posisi awal dan ukuran sama di kedua file. Readback PhpSpreadsheet: `B2` (5, 3, 40×40), `D5` (0, 0, 64×64), `F1` (0, 0, 24×24) pada PHP dan Rust.
- Di XML, `to` dari Rust dihitung rust_xlsxwriter dari piksel. Contoh: `B2` dari kolom 1 offset 47625 sampai kolom 1 offset 428625 (40 piksel), baris 1 offset 28575 sampai baris 3 offset 28575 (dua baris 20 piksel, 40 piksel). Ukuran sama dengan `ext` PHP (381000 EMU).

Deviasi yang tersisa:
- Elemen anchor berbeda: `oneCellAnchor` di PHP, `twoCellAnchor editAs="oneCell"` di Rust. Keduanya menampilkan gambar di tempat dan ukuran yang sama. `editAs="oneCell"` berarti gambar ikut pindah dengan sel tetapi tidak mengubah ukurannya, jadi di Excel perilakunya hampir sama dengan `oneCellAnchor`. Belum diuji di Excel.
- Urutan gambar dalam file. PHP mengikuti urutan pemanggilan (B2, D5, F1). rust_xlsxwriter menyimpan gambar dalam `BTreeMap` berkunci baris, jadi urutannya F1, B2, D5. Readback tetap berisi ketiga gambar dengan geometri yang sama.

## 59. Tanggal dua digit tahun (`d/m/yy`)

PhpSpreadsheet `Shared\Date::stringToExcel` memanggil `date_parse` (timelib) untuk teks seperti `15/01/24`. Tebakan tahun dan urutan bulan-hari ditentukan oleh nilai token, bukan oleh satu format tetap. Sebelum mengimplementasikan, aturannya diturunkan dari tabel diferensial PHP.

Tabel: `tests/fixtures/php_triplet_dates.txt`, berisi 1728 triplet `a/b/c` dengan `a`, `b`, `c` dari nilai `0, 1, 2, 5, 12, 13, 24, 31, 32, 69, 70, 99`. Dibuat dengan `Date::stringToExcel` (PHP 8.3.37, PhpSpreadsheet 5.13.0), dengan tanggal hari ini tetap 2026-12-18. Tes `two_digit_year_triplets_match_phpspreadsheet` memeriksa 1331 triplet tanpa nol dan semuanya cocok.

Aturan (`two_digit_year_parts` di `src/dates.rs`), dengan `yy` = 1932..1999 untuk 32..99 dan 2001..2031 untuk 1..31:
- `a > 31` dan `c <= 31`: tahun di depan, `yy/mm/dd`.
- `c > 31`: tahun di belakang. Jika `a > 31` ditolak. Jika `b <= 12` maka `dd=a`, `mm=b`, selain itu `mm=a`, `dd=b`.
- `b > 12`: tahun di tengah, `mm=a`, `dd=c`.
- `b == 12`, atau `c >= 12`, atau `a == 31`: tahun di depan, `mm=b`, `dd=c`.
- Selain itu: tahun di belakang, `mm=b`, `dd=a`.
- Hasil yang tidak valid (bulan di luar 1..12 atau hari di luar bulan) menjadi `None`, sama dengan PHP.

Kasus yang tidak direproduksi (tetap `None`, sel tetap teks):
- Triplet yang mengandung `0` (397 kasus, dari 1728 triplet): sekarang direproduksi (`dates.rs::zero_part_parts`). Alurnya sama dengan `DateValue::fromString2`: angka 32 sampai 99 menjadi 1932 sampai 1999, `0` sebagai bagian terakhir menjadi tahun ini (`strtok(...) ?: format('Y')`), lalu `setUpArray` membaca "a-b-c" dengan `date_parse`. Bulan di atas 12 adalah galat parse, sehingga "b-a-c" dibaca. Bagian nol hasil diganti tanggal hari ini (`replaceIfEmpty`), lalu tanggal harus valid. Dicek terhadap tabel PHP: 1728 dari 1728 triplet cocok. Kasus yang tersisa: tidak ada.
- Triplet dengan `a > 31` dan `c > 31` sudah cocok (`None`).
- Tanggal dua digit dengan jam (`15/01/24 10:00`). Aturan tidak diturunkan dan tetap `None`, karena token jam mengubah urutan timelib.
- Tahun 2 digit tanpa urutan yang jelas di luar tabel (misalnya bagian lebih dari dua digit) tetap sesuai aturan lama.

Verifikasi: tes Rust 173 lulus, clippy 0 warning. Verifikasi dilakukan pada fungsi `stringToExcel` PhpSpreadsheet, bukan pada file XLSX, karena nilai yang dibaca dari XLSX dan sel teks sudah diuji di §25 dan §34.


## 60. Batas panjang URL hyperlink XLS (verifikasi §53)

Probe: `verification/php/xls_hlink_limit.php` (menulis URL 4000 sampai 4100 karakter dengan PhpSpreadsheet dan membacanya kembali) dan `xls_hlink_limit_read.php` (membaca panjang URL dari file tertentu). Tes Rust `hyperlink_longest_url_is_4085_characters`.

Hasil:
- PhpSpreadsheet membaca utuh untuk 4000, 4080, 4085, dan 4086 karakter. Untuk 4087 dan 4100 hanya 4086 karakter yang terbaca. Tidak ada galat saat menulis.
- Rust menulis 4085 karakter dan menolak 4086 dengan galat (batas record 8224 byte, 52 byte header, URL UTF-16 dengan terminator).

Deviasi:
- Rust lebih ketat satu karakter dari PHP di 4086. Record PHP untuk 4086 karakter berukuran 8226 byte, sehingga melampaui batas BIFF8. Rust tidak menirunya.
- Pemindai record BIFF (`php_hlink_len_4087.xls`): satu record HLINK, panjang 8224 byte, tepat di batas record BIFF8 dan tanpa CONTINUE. Jadi PHP memotong URL agar record tetap valid (52 byte header + data UTF-16 sampai 8224 byte). Pemotongan di 4087 disebabkan batas record itu, bukan kesalahan tulis.
- Verifikasi di Excel belum dilakukan.

## 61. Entri SST terpisah untuk warna yang beda kasus

PhpSpreadsheet (`Writer\Xlsx\StringTable`) memberi kunci dedupe dari `RichText::getHashCode()`, yang memasukkan hash warna dan case-sensitive. `#FF0000` dan `#ff0000` jadi dua entri SST. Pada §54 Rust menyatukannya karena rust_xlsxwriter mendedupe berdasarkan XML yang sudah ditulis.

Perbaikan (`xlsx_io::patch_rich_colour_case`): setelah `save_to_buffer`, sel dikelompokkan menurut indeks SST dan daftar warnanya. Warna pertama untuk sebuah indeks tetap di indeks itu. Sel dengan daftar warna lain mendapat entri baru di ujung tabel (salinan entri asli yang sudah diwarnai ulang, `append_shared_strings`), lalu atribut `uniqueCount` dinaikkan. Referensi sel di `sheetN.xml` diarahkan ke indeks baru (`retarget_cell`). `count` tidak berubah karena jumlah referensi sel tetap.

Verifikasi:
- PHP membaca file yang ditulis Rust (`verification/php/sst_case_readback.php`, file `rs_sst_case.xlsx`): A1 `FF0000`, A2 `ff0000`, A3 `FF0000`. Ini sama dengan PhpSpreadsheet untuk `#FF0000`, `#ff0000`, `#FF0000`.
- Tes `colour_case_that_differs_gets_its_own_shared_string`: dua entri SST, `uniqueCount="2"`, dan sel A2 menunjuk entri kedua.
- Tes Rust: 175 lulus. Clippy: 0 peringatan.

Deviasi yang tersisa: tidak ada. Rich text dengan warna yang sama persis tetap berbagi satu entri, sama seperti PHP.

## 62. Impor bilangan bulat XLSX di atas 2^53

calamine 0.40 membaca setiap `<v>` XLSX sebagai `f64` (`cells_reader.rs:865-867`), jadi `9007199254740993` sudah kehilangan satu digit sebelum kode Rust melihatnya. PhpSpreadsheet (`Reader\Xlsx`) memeriksa `is_numeric` lalu `+= 0`, sehingga integer yang muat di int64 tetap int persis.

Perbaikan (`xlsx_io::apply_big_integers`): setelah grid sebuah sheet dibangun, sel angka (tanpa `t`, atau `t="n"`) dibaca ulang teks `<v>`-nya (`numeric_text_cells`). Jika teks itu bilangan bulat dengan nilai absolut di atas 2^53 dan muat di i64, dan sel di grid berupa `Float`, sel diganti `Int`. Di bawah 2^53 hasilnya sudah benar dari calamine dan tidak disentuh. Sheet dipetakan ke `xl/worksheets/sheet{N}.xml` menurut urutan sheet, pola yang sama dengan §54.

Verifikasi:
- File `bigint_probe.xlsx` yang ditulis PHP (`bigint_import_probe.php`): A1 `1234567890123456` dan A2 `9007199254740993` dibaca PhpSpreadsheet sebagai `integer` persis. Rust membacanya sebagai `Int(1234567890123456)` dan `Int(9007199254740993)`.
- Tes `integers_above_2_53_are_read_exactly_like_phpspreadsheet`: teks `9007199254740993` diganti di XML, impor menghasilkan `Int`, dan `1.5` tetap `Float`.
- Tes Rust: 176 lulus. Clippy: 0 peringatan.

Deviasi:
- Pemetaan sheet memakai urutan `sheetN.xml`, bukan relasi di `workbook.xml`. Benar untuk file dari Excel, PhpSpreadsheet, dan rust_xlsxwriter, tetapi file dengan urutan part yang tidak biasa bisa salah petak. Dicatat sebagai batasan.
- XLS tidak diubah: format itu menyimpan `f64`, jadi presisi di atas 2^53 hilang di file itu sendiri.

## 63. Freeze pane pada ekspor XLS

Ekspor XLS sekarang menulis freeze pane. Sebelumnya `WithFreezePane` hanya berlaku di XLSX. Urutan record mengikuti `Writer\Xls\Worksheet`: `WINDOW2` (bit `fFrozen` = 0x0008), lalu `PANE` (x, y, baris atas, kolom kiri, pane aktif), lalu `SELECTION` (A1 di pane aktif). Pane aktif mengikuti `writePanes`: x = 0 dan y = 0 → 3, x = 0 → 2, y = 0 → 1, selain itu 0.

Verifikasi (`scratchpad/golden/e2e/xls_freeze_probe.php`): PhpSpreadsheet menulis `freezePane` untuk B3, A2, dan A1, lalu membaca kembali `getFreezePane()`. File yang ditulis Rust dibaca dengan cara yang sama: B3 dan A2 terbaca sama dengan PHP. A1 tidak membekukan apa pun di kedua pihak (NULL). Tes `freeze_panes_write_window2_pane_and_selection` mengunci isi record. Tes Rust: 177 lulus, clippy 0 warning.

Deviasi: tidak ada. Record `SCL` (zoom) belum ditulis, karena tidak ada zoom yang diatur dari sisi API.

## 64. Gaya sel pada ekspor XLS

`xls_styles.rs` menulis record `FONT`, `FORMAT`, `XF`, dan `PALETTE`, mengikuti `Writer\Xls` PhpSpreadsheet (`Workbook`, `Font`, `Xf`, `Style\CellBorder`, `Style\CellFill`, `Style\CellAlignment`). Gaya per sel memakai `xlsx_io::cell_styles_of`, sama dengan XLSX. Format kolom (`WithColumnFormatting`) diterapkan ke sel bernilai dan sel kosong sampai baris data terakhir, dan atribut gaya menimpa format kolom.

Isi yang ditulis: tebal, miring, ukuran font, warna font, isian solid, perataan horizontal, wrap, format angka, dan empat sisi border (garis dan warna). Sel kosong yang bergaya ditulis sebagai `BLANK`.

Indeks palet mengikuti PhpSpreadsheet: 56 entri default (slot 8 sampai 63), warna yang tidak ada di palet memakai slot kosong berikutnya. Slot putih (9) dan hitam (8) dicadangkan. Warna isian default adalah putih (`FFFFFF`) dan border tanpa warna adalah hitam, karena PhpSpreadsheet menulis keduanya begitu. Font 4 dilewati, seperti di `Workbook::addFont`.

Verifikasi (`scratchpad/golden/e2e/xls_styles_probe.php`): PhpSpreadsheet menulis sheet yang sama, lalu kedua file dibaca per sel. Delapan sel (A1, A2, A3, B1, B2, B3, C1, C2) sama pada semua atribut: nilai, tebal, miring, ukuran, warna font, jenis isian, warna isian, format angka, perataan, wrap, dan warna serta garis border kiri. Tes unit di `xls_styles`: XF default, font tebal-merah, format mulai dari 164, border dan isian, serta pemakaian ulang palet. Tes Rust: 182 lulus, clippy 0 peringatan.

Deviasi:
- Perataan vertikal tidak dimodelkan di `CellStyle`. XF ditulis dengan perataan vertikal 0 (atas), seperti sebelumnya.
- Palet hanya 56 slot. Warna baru yang melewati slot itu menghasilkan galat. PhpSpreadsheet diam-diam memetakannya ke warna default.
- Urutan slot warna custom tidak sama dengan PhpSpreadsheet (PhpSpreadsheet memakai indeks terakhir yang ditulis, sehingga bisa menimpa slot yang sudah dirujuk). Warna yang terbaca kembali tetap sama.
- Page setup, komentar, gambar, dan chart belum ditulis.


## 65. Proteksi sheet, page break, dan print area pada ekspor XLS

Tiga fitur `WithSheetProtection`, `WithPageBreaks`, dan `WithPrintArea` sekarang ditulis ke XLS.

- **Proteksi.** Record `PROTECT` (0x0012) dengan nilai 1, lalu `PASSWORD` (0x0013) bila ada kata sandi. Nilai kata sandi adalah hash legacy 16-bit yang sama dengan `Shared\PasswordHasher::defaultHashPassword`, diporting di `legacy_password_hash`. Record ditulis setelah BOF, seperti urutan PhpSpreadsheet. `SCENPROTECT` dan `OBJECTPROTECT` tidak ditulis, karena API Rust tidak punya opsi itu dan PhpSpreadsheet menulisnya hanya bila opsi aktif.
- **Page break.** Record `HPAGEBREAK` (0x001B) untuk baris yang diberi break. Baris diurutkan dan tanpa duplikat, dan break di baris 0 dibuang, seperti `Writer\Xls\Worksheet::writeBreaks`. Break mencakup kolom 0 sampai 255.
- **Print area.** Untuk sheet dengan print area, globals berisi `SUPBOOK` internal (0x01AE), `EXTERNSHEET` (0x0017) dengan satu entri per sheet, dan record `NAME` built-in `Print_Area` (flag 0x20, nama karakter 0x06) dengan formula `ptgArea3d` (0x3B). Urutannya sama dengan PhpSpreadsheet: setelah BOUNDSHEET dan sebelum SST.

Verifikasi:
- `xls_protect_probe.php`: file Rust dan file PhpSpreadsheet sama. Sheet terproteksi, kata sandi `secret` terbaca sebagai `DAA7` di keduanya, dan page break di A5 dan A10 terbaca sama.
- `xls_print_probe.php`: dua sheet dengan print area (`A1:B2` dan `A2:C4`) terbaca sama di file Rust dan PHP.
- Tes Rust: 182 lulus, clippy 0 peringatan.

Deviasi:
- Pengaturan halaman (orientasi, kertas, margin, header, footer, skala) tidak ada di API export Rust, dan XLSX juga tidak menulisnya. Karena itu tidak ada yang perlu ditulis ke XLS.
- Print area hanya satu rentang per sheet, karena `SheetSpec` menyimpan satu rentang. PhpSpreadsheet bisa menulis lebih dari satu, tetapi di API ini tidak tersedia.
- Kata sandi dengan algoritma selain legacy belum didukung. Export ini hanya memakai legacy, yang juga dipakai PhpSpreadsheet secara default.

## 66. Gambar (`WithDrawings`) pada ekspor XLS

Gambar PNG dan JPEG sekarang ditulis ke XLS sebagai record Escher. Sebelumnya gambar hanya ditulis ke XLSX (§41), dan XLS diam-diam membuangnya. PhpSpreadsheet ternyata menulisnya: tiga gambar dari `Excel::raw(..., XLS)` terbaca kembali dengan `getDrawingCollection()`.

Struktur, mengikuti `Writer\Xls\Workbook::buildWorkbookEscher`, `Writer\Xls\Escher`, dan `Writer\Xls\Worksheet::writeMsoDrawing` (`rust/src/xls_escher.rs`):
- `MSODRAWINGGROUP` (0x00EB) sesudah record nama, sebelum SST: `DggContainer` dengan `Dgg` (id shape tertinggi, cluster per sheet bergambar, jumlah shape) dan `BstoreContainer` berisi satu BSE per gambar. Gambar tidak dideduplikasi, sama seperti PHP. BSE membawa blip PNG (0xF01E, instance 0x6E0) atau JPEG (0xF01D, instance 0x46A) dengan byte file asli.
- Per sheet: `DgContainer` dengan `Dg`, `SpgrContainer` berisi shape grup, lalu satu `SpContainer` per gambar (flags 0x0A00, `Opt` 0x4104 berisi nomor blip, `ClientAnchor`, `ClientData`).
- Record `MSODRAWING` (0x00EC) dibagi per gambar: bagian pertama memuat `DgContainer` sampai gambar pertama, bagian berikutnya satu `SpContainer` per gambar. Setiap bagian diikuti `OBJ` (0x005D) dengan `ftCmo` tipe gambar dan id gambar dalam sheet. Ini mengikuti `writeMsoDrawing`.
- Anchor dihitung seperti `Shared\Xls::oneAnchor2twoAnchor`: lebar kolom default 64 piksel, lebar kolom eksplisit `round(w * 64 / 9.140625)` (Calibri 11), tinggi baris 20 piksel, offset dalam 1/1024 kolom dan 1/256 baris.
- Ukuran gambar sama dengan jalur XLSX (`xlsx_io::drawing_pixel_size`): satu sisi menjaga rasio, tanpa sisi memakai piksel gambar, dan kedua sisi dipakai apa adanya (§41).
- Drawing group yang lebih panjang dari 8224 byte dipecah dengan record `CONTINUE` (0x003C). Ini wajib untuk gambar yang besar.

Verifikasi:
- Byte: satu gambar di B2 (40×40) ditulis dari Rust dan dari PHP (`xls_one_image.php`). Dump Escher-nya identik (DGG, BSE, DG, SPGR, SP, Opt, ClientAnchor, OBJ), kecuali posisi record. Selisih pertama ada di flags shape (0x0A dengan 0x0A00): diperbaiki.
- Readback PhpSpreadsheet (`xls_pictures_probe.php`), dua sheet, enam gambar: PNG di B2, D5, dan F1 (offset 3,4 dengan ukuran 24); lebar kolom B 20; JPEG di A3 (offset 5,7, lebar 120 saja, tinggi mengikuti rasio); PNG 200×200 (34 KB, melewati 8224 byte) di C2 dengan ukuran 100×50. Koordinat, offset, lebar, dan tinggi terbaca sama semua: `SAME`.
- Laravel: `DrawingXlsExportTest` (`WithDrawings`, tiga gambar) menghasilkan XLS yang dibaca PhpSpreadsheet dengan tiga gambar.
- Tes Rust: 190 lulus, clippy 0 peringatan. Tes baru: anchor pada sel default dan lebar kolom eksplisit, deteksi tipe blip, layout record per gambar, indeks blip lintas sheet, dan `CONTINUE` untuk gambar 20 KB, dengan calamine tetap membaca sel.

Chart dan komentar pada XLS (dicek, tidak ditulis di kedua sisi):
- Chart: `Excel::raw(ChartXlsExportTest, XLS)` menghasilkan 0 chart terbaca, sedangkan kontrol XLSX dengan data sama menghasilkan 2. PHP tidak menulis chart ke XLS, dan Rust juga tidak (`XlsSheet` tidak punya field chart). Sama.
- Komentar: `xls_comment_probe.php` menulis komentar sel ke XLS dan hasilnya 0 komentar terbaca. Rust juga tidak menulisnya. Sama.

Deviasi yang disengaja:
- Format gambar selain PNG dan JPEG (GIF, BMP, TIFF, dan sebagainya) menghasilkan error `PictureFormatInXls`. PhpSpreadsheet mengonversinya ke PNG lewat GD. Rust tidak punya konversi itu, dan tidak mau menulis gambar yang diam-diam hilang.
- Lebar dan tinggi yang diberikan keduanya dipakai apa adanya, seperti di XLSX (§41). Di PhpSpreadsheet dengan `resizeProportional` aktif (default), `setWidth(100)` lalu `setHeight(50)` menghasilkan 50×50, karena `setHeight` menghitung ulang lebar. Hasilnya bergantung pada urutan pemanggilan, yang tidak bisa diwakili API Rust. Verifikasi dilakukan dengan `setResizeProportional(false)`.
- Gambar di kolom atau baris dengan lebar nol menghasilkan error `XlsAnchor`. PhpSpreadsheet tidak memberi anchor (`oneAnchor2twoAnchor` mengembalikan null). Rust tidak punya baris dengan tinggi kustom, jadi tinggi baris selalu 20 piksel.
- Tidak ada chart, komentar, atau pengaturan halaman di XLS (lihat di atas dan §64).

## 67. Pencarian bug lintas modul (siklus bug hunt)

Enam agent memindai bagian berbeda secara paralel. Agent hanya melapor, tidak mengubah `src/`. Setiap temuan di bawah sudah direproduksi dengan `#[test]` sementara sebelum diperbaiki, lalu tes sementara dihapus.

Yang diperbaiki:

- **CSV impor** (`csv_io.rs`): `true`/`false` menjadi Bool (PHP `convertBoolean`); BOM UTF-16 (FF FE / FE FF) didekode; baris `sep=X` di awal menentukan pemisah dan dilewati; baris kosong menjadi baris `[null]` seperti `fgetcsv`. Posisi `csv::Reader` berhenti setelah `\r` pada CRLF, jadi `\n` yang tertinggal dilewati agar tidak terhitung sebagai baris kosong.
- **HTML impor** (`html_import.rs`): `colspan`/`rowspan` yang melewati batas Excel dipotong ke 16384 kolom dan 1048576 baris (`saturating_add`), dan sel di luar batas dibuang. Sebelumnya `colspan="99999999999"` mengalokasikan grid padat dan membuat proses abort.
- **ODS impor** (`ods_import.rs`): sel kosong yang berulang tidak lagi dimaterialisasi di ujung baris; `number-rows-repeated` dibatasi ke 1048576 baris.
- **ODS ekspor** (`ods_export.rs`): karakter kontrol XML 1.0 (`\x00-\x08`, `\x0B`, `\x0C`, `\x0E-\x1F`) dibuang sebelum di-escape, seperti `Writer/Ods/Content.php`.
- **Validasi** (`validation.rs`): `integer` menerima Bool(true) dan menolak float di atas 1e15; `numeric` menolak `\x0B`/`\x0C`; `1e400` dianggap numerik; `email` menolak lebih dari 254 byte dan CR/LF; `min`/`max` dengan argumen non-finite ditolak; nama atribut di pesan memakai snake case (`fullName` menjadi "full name").
- **Tanggal** (`dates.rs`, `from_excel_serial`): waktu dipotong ke detik seperti `H:i:s` PHP (mikrodetik disimpan, seperti Carbon); serial 60 memakai base 1899-12-30 sehingga menjadi 1900-02-28; serial di bawah 1 memakai epoch 1970; nilai non-finite atau di luar rentang mengembalikan `None`. Tes lama yang menyatakan 45292.9999999999 jadi 2024-01-02 diperbaiki menjadi 2024-01-01 23:59:59.
- **Rich text dan warna** (`rich_text.rs`, `colour.rs`): `<font color>` yang bukan enam digit hex menjadi hitam (`Color::validateColor`), bukan tanpa warna; komponen `rgb()` yang overflow jadi `i64::MAX` seperti `(int)` PHP; indeks warna negatif memakai `saturating_sub` dan tidak panic.
- **Transliterasi** (`translit.rs`): U+0080..U+009F dibuang, seperti voku `to_ascii`.
- **XLS ekspor** (`xls_export.rs`, `xls_styles.rs`, `xls_links.rs`): nama sheet di BOUNDSHEET dihitung dalam UTF-16; FORMAT `cch` dihitung dalam UTF-16 dan format yang lebih dari 8224 byte per record ditolak; WINDOW2 sekarang 18 byte seperti `writeWindow2`; HLINK dengan rentang terbalik dilewati, tidak underflow.
- **Dokumentasi**: `InvalidPageBreak` sekarang menulis batas yang benar, "paling besar 1048576". Pengecekannya memang `> 1048576`.

Deviasi yang disengaja (dicatat, tidak diubah):

- **Panjang judul sheet** dihitung dalam unit UTF-16 (batas 31 unit, seperti Excel), sedangkan PhpSpreadsheet menghitung code point. Untuk karakter di luar BMP hasilnya berbeda.
- **Judul sheet kosong** menjadi `Worksheet`; PhpSpreadsheet menulis judul kosong apa adanya. Excel tidak menerima nama sheet kosong.
- **Duplikat judul** diberi akhiran spasi dan angka ("Same 1"), mengikuti PhpSpreadsheet.
- **`from_excel_serial`** tidak lagi mengembalikan tuple langsung, melainkan `Option`. Tidak ada pemanggil di dalam crate; hanya API publik yang berubah.

Temuan yang tidak dikonfirmasi (belum diverifikasi, tidak diubah):

- Id bentuk gambar XLS (`sheet << 10 | index`) bisa tumpang tindih jika ada lebih dari 1023 gambar per sheet. Belum direproduksi.
- Nilai `HPAGEBREAK` di atas 65535 ditulis dengan `as u16`. Belum dicek terhadap PhpSpreadsheet.
- `auto_detect` CSV bisa memilih pemisah yang sama dengan enclosure. Belum dibandingkan dengan PHP.
