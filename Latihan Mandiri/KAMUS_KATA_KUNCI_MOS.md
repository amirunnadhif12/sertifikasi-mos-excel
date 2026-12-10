# Kamus Kata Kunci Soal MOS Excel (MO-200)

Gunakan catatan ini untuk melatih mata Anda mengenali **kalimat perintah bahasa Inggris** di soal ujian MOS dan langsung tahu **menu atau rumus Excel** apa yang harus dipakai.

---

## Trik 3 Detik Membaca Soal MOS
Jangan menerjemahkan kata per kata. Cari **4 hal ini** di setiap soal:
1. **Nama Sheet** → selalu ada di dalam tanda kutip setelah kata `On the "..." worksheet`.
2. **Alamat Sel / Kolom** → contoh: `cell N2`, `A1:G19`, `column F`, atau nama kolom `"Order Total"`.
3. **Kata Kunci Perintah** → lihat tabel kamus di bawah.
4. **Teks / Nama Persis** → semua kata di dalam tanda kutip seperti `"Yes"`, `"No"`, `"Average Score"` tinggal diketik persis hurufnya.

---

## 1. Kata Kerja Perintah Dasar

| Kata di Soal | Arti | Contoh di Soal MOS |
| :--- | :--- | :--- |
| **Add / Insert** | Tambah / Masukkan | *Add a new worksheet*, *Insert a formula* |
| **Apply** | Terapkan | *Apply Style 3*, *Apply a number format* |
| **Modify / Change / Format** | Ubah / Atur tampilan | *Modify column F*, *Change the margins* |
| **Configure / Set** | Atur pengaturan | *Configure the worksheet so that...* |
| **Remove / Clear / Delete** | Hapus *(lihat bedanya!)* | *Clear contents* = hapus isi sel; *Delete* = hapus baris/kolom |
| **Hide / Unhide** | Sembunyikan / Munculkan lagi | *Hide rows 29 and 30*, *Unhide the "Summary" worksheet* |
| **Arrange / Move** | Pindah urutan / posisi | *Arrange the worksheet so that "..." is first* |
| **Replace** | Ganti teks (`Ctrl + H`) | *Replace all instances of "11079" with "11080"* |
| **Join / Combine** | Gabungkan teks | *Join Lastname to Firstname* |

---

## 2. Tabel & Format (`Home` & `Table Design`)

- [ ] **Every other row is shaded (automatically updates if you insert a new row)**
  - **Arti:** Baris berwarna selang-seling yang otomatis ikut rapi kalau ada baris baru.
  - **Klik di Excel:** `Home > Format as Table` (pastikan **Banded Rows** aktif).

- [ ] **Remove the table functionality... Retain the cell formatting**
  - **Arti:** Ubah tabel menjadi range/sel biasa tanpa menghapus warna dan formatnya.
  - **Klik di Excel:** Klik dalam tabel > `Table Design > Convert to Range`.

- [ ] **Above-average values (Green Fill with Dark Green Text)**
  - **Arti:** Beri warna otomatis pada sel yang nilainya di atas rata-rata.
  - **Klik di Excel:** `Home > Conditional Formatting > Top/Bottom Rules > Above Average`.

- [ ] **Display numbers to three decimal places**
  - **Arti:** Tampilkan angka dengan 3 angka di belakang koma.
  - **Klik di Excel:** `Home > Number > Increase Decimal` (atau `Format Cells > Number > Decimal places: 3`).

- [ ] **Apply Table Style (misal: Rose, Table Style Light 17)**
  - **Arti:** Ubah gaya warna tabel sesuai nama style yang diminta.
  - **Klik di Excel:** Klik dalam tabel > `Table Design > Table Styles`.

- [ ] **Add a Total Row**
  - **Arti:** Tambahkan baris total otomatis di paling bawah tabel (`SUM`, `AVERAGE`, `NONE`).
  - **Klik di Excel:** Klik dalam tabel > `Table Design > centang Total Row`.

- [ ] **Display text on two lines**
  - **Arti:** Buat teks turun menjadi 2 baris di dalam satu sel.
  - **Klik di Excel:** `Home > Wrap Text`.

---

## 3. Rumus & Fungsi Teks (`Formulas`)

- [ ] **Higher than / Greater than** (`>`)
  - **Arti:** Lebih besar dari (tanpa sama dengan).
  - **Rumus:** `=IF(H2>719, "Yes", "No")`

- [ ] **... or more** (misal: *12 or more*) (`>=`)
  - **Arti:** Sama dengan atau lebih besar dari.
  - **Rumus:** `=COUNTIF(range, ">=12")` atau `=SUMIF(range, ">=12", sum_range)`

- [ ] **Even if the order of the rows is changed**
  - **Arti:** Hasil harus tetap benar meski urutan baris diganti.
  - **Rumus:** Wajib pakai rumus (`COUNTIF`, `SUMIF`, `AVERAGE`, `MAX`), **jangan** hitung manual.

- [ ] **Only the first letter is capitalized**
  - **Arti:** Huruf pertama tiap kata menjadi huruf besar.
  - **Rumus:** `=PROPER(D2)`

- [ ] **Joins Lastname to Firstname separated by a comma and space** (Contoh: `Campbell, David`)
  - **Arti:** Gabungkan nama belakang, tanda koma + spasi, dan nama depan.
  - **Rumus:** `=CONCAT(B2, ", ", A2)` atau `=B2&", "&A2`

- [ ] **Return the highest / lowest value**
  - **Arti:** Cari nilai tertinggi / terendah.
  - **Rumus:** `=MAX(range)` / `=MIN(range)`

- [ ] **Return the average**
  - **Arti:** Hitung nilai rata-rata.
  - **Rumus:** `=AVERAGE(range)`

- [ ] **Count empty cells / non-empty cells / numeric cells**
  - **Arti:** Hitung sel kosong / sel terisi / sel berisi angka.
  - **Rumus:** `=COUNTBLANK(range)` / `=COUNTA(range)` / `=COUNT(range)`

- [ ] **First three characters / Last three characters / Middle characters**
  - **Arti:** Ambil beberapa huruf dari kiri / kanan / tengah.
  - **Rumus:** `=LEFT(sel, 3)` / `=RIGHT(sel, 3)` / `=MID(sel, mulai, jumlah)`

- [ ] **All lowercase / All uppercase / Number of characters**
  - **Arti:** Huruf kecil semua / huruf kapital semua / jumlah karakter.
  - **Rumus:** `=LOWER(sel)` / `=UPPER(sel)` / `=LEN(sel)`

---

## 4. View, Halaman & Cetak (`View`, `Page Layout`, `Insert`)

- [ ] **Remain visible as you scroll vertically**
  - **Arti:** Kunci baris atas agar tidak ikut tergulung saat scroll ke bawah.
  - **Klik di Excel:** Klik baris **tepat di bawahnya** (misal ingin baris 1–8 tetap terlihat → klik baris 9) > `View > Freeze Panes > Freeze Panes`.

- [ ] **Appear on all printed pages / every page that is printed**
  - **Arti:** Ulangi baris judul di setiap halaman yang dicetak.
  - **Klik di Excel:** `Page Layout > Print Titles > Rows to repeat at top`.

- [ ] **Present but not visible**
  - **Arti:** Tetap ada datanya, tapi disembunyikan dari layar.
  - **Klik di Excel:** Blok baris/kolom > Klik kanan > `Hide`.

- [ ] **Unhide the worksheet**
  - **Arti:** Munculkan sheet yang disembunyikan.
  - **Klik di Excel:** Klik kanan tab sheet di bawah > `Unhide...`.

- [ ] **Display the formulas that are in the cells**
  - **Arti:** Tampilkan tulisan rumusnya di sel, bukan hasil angkanya.
  - **Klik di Excel:** `Formulas > Show Formulas` (atau shortcut `Ctrl + ~`).

- [ ] **Change the margins / Landscape orientation**
  - **Arti:** Atur batas tepi cetak / arah kertas mendatar.
  - **Klik di Excel:** `Page Layout > Margins > Custom Margins` / `Orientation > Landscape`.

- [ ] **Insert page numbering in the footer using the format `Page 1 of ?`**
  - **Arti:** Masukkan nomor halaman di footer.
  - **Klik di Excel:** `Insert > Header & Footer` > klik `Go to Footer` > pilih `Page Number` & `Number of Pages` (`Page &[Page] of &[Pages]`).

---

## 5. Data, Chart & Pemeriksaan File (`Data`, `Chart Design`, `File`)

- [ ] **Remove all records with duplicate values**
  - **Arti:** Hapus baris kembar berdasarkan kolom yang ditentukan.
  - **Klik di Excel:** `Data > Remove Duplicates` *(klik Unselect All dulu, lalu centang kolom yang diminta saja)*.

- [ ] **Ascending / Descending**
  - **Arti:** Urutkan `A to Z` (kecil ke besar) / `Z to A` (besar ke kecil).
  - **Klik di Excel:** `Data > Sort`.

- [ ] **Import data from tab-delimited source file (`.txt` / `.csv`)**
  - **Arti:** Ambil data dari file teks ke dalam Excel.
  - **Klik di Excel:** `Data > Get Data / From Text/CSV`.

- [ ] **Navigate to the range named "..."**
  - **Arti:** Langsung lompat ke range yang sudah diberi nama.
  - **Klik di Excel:** Klik **Name Box** (pojok kiri atas di samping formula bar) atau `Ctrl + G` (*Go To*).

- [ ] **Hyperlink cell to the email address**
  - **Arti:** Jadikan sel sebagai tautan email.
  - **Klik di Excel:** Klik sel > `Insert > Link` (`Ctrl + K`) > pilih `E-mail Address`.

- [ ] **Switch Row/Column / Move Chart / Select Data**
  - **Arti:** Tukar sumbu chart / pindah chart ke sheet baru / ubah sumber data chart.
  - **Klik di Excel:** Klik chart > tab `Chart Design`.

- [ ] **Insert Column Sparklines**
  - **Arti:** Grafik mini di dalam satu sel.
  - **Klik di Excel:** `Insert > Sparklines > Line / Column`.

- [ ] **Check for accessibility problems / Alternative Text Title (Alt Text)**
  - **Arti:** Periksa masalah aksesibilitas dan tambahkan teks deskripsi pada objek/tabel/chart.
  - **Klik di Excel:** `File > Info > Check for Issues > Check Accessibility` (atau klik kanan objek > `Edit Alt Text`).

- [ ] **Check for hidden properties & remove personal information / Compatibility**
  - **Arti:** Bersihkan metadata tersembunyi atau cek kecocokan versi Excel.
  - **Klik di Excel:** `File > Info > Check for Issues > Inspect Document` / `Check Compatibility`.
