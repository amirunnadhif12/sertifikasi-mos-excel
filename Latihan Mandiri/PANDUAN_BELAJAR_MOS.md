# Panduan & Langkah Belajar — Paket Latihan Mandiri MOS Excel

Dokumen ini khusus membahas langkah belajar menggunakan semua file di folder **`Latihan Mandiri`**. Centang (`[x]`) setiap bagian yang sudah Anda selesaikan.

---

## Tahap 1 — Pahami Kata Kunci & Shortcut (15–20 Menit)
Sebelum menyentuh file Excel-nya, biasakan dulu mata Anda dengan pola soal:

- [ ] **Baca `KAMUS_KATA_KUNCI_MOS.md`**
  - Pahami **Trik 3 Detik Baca Soal**: cukup cari **Nama Sheet**, **Alamat Sel/Kolom**, **Kata Kunci Perintah**, dan **Teks dalam tanda kutip**.
  - Kenali pasangan kata kunci penting (seperti `Every other row is shaded` = *Format as Table*, `Remain visible as you scroll` = *Freeze Panes*, `Appear on all printed pages` = *Print Titles*, `Only the first letter is capitalized` = `PROPER`).
- [ ] **Baca `SHORTCUT_KEYBOARD_MOS.md`**
  - Hafalkan **Top 10 Shortcut** terlebih dahulu, terutama:
    - **`Alt + Q`** → kotak Search Excel untuk mencari menu apa saja kalau lupa letaknya
    - **`F4`** → mengunci sel (`$B$15`) saat mengetik rumus
    - **`Ctrl + G`** → lompat langsung ke *Named Range*
    - **`Ctrl + T`** → ubah range jadi *Table*
    - **`Ctrl + ~`** → tampilkan semua rumus (*Show Formulas*)

---

## Tahap 2 — Praktik Simulasi Overview 1 (20–30 Menit)
*Fokus: Tabel, Sortir, Rumus Dasar, Format Angka, & Pembersihan Data.*

- [ ] Buka **`SOAL_SIMULASI_OVERVIEW.md`** bagian **Simulasi Overview 1** dan buka file **`Simulasi_Overview_1.xlsx`**.
- [ ] Kerjakan **Task 1–7** secara berurutan:
  - [ ] Task 1: *Format as Table* di `Customers` (baris selang-seling otomatis)
  - [ ] Task 2: *Multi-level Sort* 3 tingkat (`Country` Z–A → `City` A–Z → `PostalCode` A–Z)
  - [ ] Task 3: Rumus `=AVERAGE(...)` usia pelanggan di `L2`
  - [ ] Task 4: Format 3 angka di belakang koma pada `Unit Price` di `Products`
  - [ ] Task 5: *Conditional Formatting > Above Average* di `Orders`
  - [ ] Task 6: Rumus `=MAX(...)` di `Orders!G2`
  - [ ] Task 7: *Remove Duplicates* berdasarkan `FirstName` saja di `Customers by Order`
- [ ] Tekan **`Ctrl + S`** untuk menyimpan hasil kerja.

---

## Tahap 3 — Praktik Simulasi Overview 2 (25–35 Menit)
*Fokus: Rumus Teks, Logika `IF`, Referensi Absolut (`$`), `COUNTIF`/`SUMIF`, Sparklines, & Chart.*

- [ ] Buka **`SOAL_SIMULASI_OVERVIEW.md`** bagian **Simulasi Overview 2** dan buka file **`Simulasi_Overview_2.xlsx`**.
- [ ] Kerjakan **Task 1–8** secara berurutan:
  - [ ] Task 1: Gabung `LastName, FirstName` pakai `=CONCAT(B2, ", ", A2)` atau `=B2&", "&A2`
  - [ ] Task 2: Kapitalisasi huruf awal kota pakai `=PROPER(D2)`
  - [ ] Task 3: Hitung komisi pakai referensi terkunci `=J2*$B$15` (gunakan tombol `F4`)
  - [ ] Task 4: Rumus logika `=IF(J2>500, "Yes", "No")`
  - [ ] Task 5: Tambah *Column Sparklines* di `M2:M11`
  - [ ] Task 6: Hitung jumlah & total penjualan `>=500` pakai `=COUNTIF(...)` dan `=SUMIF(...)`
  - [ ] Task 7: Buat *3-D Pie Chart* (`Category` & `Total`), geser ke kanan, pakai *Style 3*, ubah judul
  - [ ] Task 8: *Unhide* sheet `Summary`
- [ ] Tekan **`Ctrl + S`** untuk menyimpan hasil kerja.

---

## Tahap 4 — Praktik Simulasi Overview 3 (25–35 Menit)
*Fokus: Import Data `.txt`, Hyperlink, Named Range, Pengaturan Halaman, View, & Print.*

- [ ] Buka **`SOAL_SIMULASI_OVERVIEW.md`** bagian **Simulasi Overview 3** dan buka file **`Simulasi_Overview_3.xlsx`**.
- [ ] Kerjakan **Task 1–10** secara berurutan:
  - [ ] Task 1: Import `data_supplier.txt` ke sheet `Main Data` mulai sel `A4`
  - [ ] Task 2: Buat *Hyperlink* email di `B2`
  - [ ] Task 3: Lompat ke *Named Range* `OldWarehouse` pakai `Ctrl + G` lalu hapus isinya
  - [ ] Task 4: Tambah sheet baru `Archive` dan geser `Main Data` jadi sheet pertama
  - [ ] Task 5: Atur *Custom Margins* di sheet `Inventory`
  - [ ] Task 6: *Hide* baris `20:21` dan *Delete* kolom `D` (`OldNotes`)
  - [ ] Task 7: *Freeze Panes* pada baris `5` (agar baris `1–4` tetap terlihat saat scroll)
  - [ ] Task 8: Atur *Print Titles* agar baris `4` tercetak di tiap halaman
  - [ ] Task 9: Tambah nomor halaman `Page 1 of ?` di tengah *Footer*
  - [ ] Task 10: Aktifkan *Show Formulas* (`Ctrl + ~`) di sheet `Formula Check`
- [ ] Tekan **`Ctrl + S`** untuk menyimpan hasil kerja.

---

## Tahap 5 — Ulangi Pakai Timer (30–45 Menit)
- [ ] Buat salinan kosong (atau undo perubahan) lalu kerjakan ulang **Simulasi 1, 2, dan 3** dengan target **maksimal 8 menit per Simulasi** tanpa melihat bagian **ID:** di `SOAL_SIMULASI_OVERVIEW.md`.
- [ ] Saat hari ujian nanti: ingat **`Alt + Q`** jika lupa menu, **`F4`** untuk mengunci sel `$`, cek pemisah rumus (`,` atau `;`), dan ketik teks dalam tanda kutip secara persis.
