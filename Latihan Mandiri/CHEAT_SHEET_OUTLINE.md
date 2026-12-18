# Cheat Sheet & Latihan Lengkap `outline.txt` (MOS Excel MO-200)

Dokumen ini membahas **100% semua poin di `outline.txt`** secara berurutan (Bagian A), lalu langsung mengajak Anda mempraktikkannya di file **`Simulasi_Outline_Lengkap.xlsx`** + **`produk_import.csv`** (Bagian B).

---

## Bagian A — Peta Klik Semua Poin `outline.txt` (1 s.d. 7)

### 1. Import Data from File (Power Query)
- **Import file (`.txt` / `.csv`):** `Data > Get Data > From File > From Text/CSV` → pilih file → klik **`Transform Data`** *(jangan langsung Load!)*.
- **Rename column:** di *Power Query Editor*, klik 2× nama kolom → ketik nama baru → `Enter`.
- **Change data type / format:** klik ikon kecil di sebelah kiri judul kolom (`ABC`, `123`, `1.2`) → pilih tipe data yang diminta (*Whole Number*, *Decimal Number*, *Currency*, *Text*, *Date*).
- **Rename / data correction:** klik kanan kolom (atau tab `Transform`) → **`Replace Values`** → isi teks salah (*Value To Find*) dan teks benar (*Replace With*).
- **Transform data after being loaded:** jika sudah terlanjur di-Load, buka tab **`Data > Queries & Connections`** → klik 2× nama query-nya untuk membuka *Power Query Editor* lagi.
- **Refresh queries and connection:** jika isi file sumber (`.csv`/`.txt`) berubah, buka Excel lalu klik **`Data > Refresh All`**.

### 2. About Data Displayed
- **Find & replace data (also replace formatting):** tekan **`Ctrl + H`** → klik **`Options >>`** → klik **`Format...`** di baris *Find what* dan *Replace with* untuk mengganti isi sekaligus warnanya.
- **Hyperlink:** klik sel → **`Ctrl + K`** (atau `Insert > Link`) → pilih *Existing File/Web Page* atau *E-mail Address*.
- **Page layout / print layout (header & footer):** tab **`View > Page Layout`** (atau `Insert > Header & Footer`) → isi bagian Left / Center / Right header & footer → kembali ke **`View > Normal`**.
- **Named range:** blok sel → ketik nama di **Name Box** (pojok kiri atas) lalu `Enter`. Untuk melihat/mengedit: **`Formulas > Name Manager`**. Untuk melompat ke sana: **`Ctrl + G`**.
- **Customize Quick Access Toolbar (QAT):** klik tanda panah kecil di pojok kiri paling atas jendela Excel → **`More Commands...`** → pilih perintah → **`Add >>`** → **`OK`** *(bisa atur "For this workbook only" di dropdown kanan atas jendela)*.
- **Freeze / unfreeze panes:** klik baris **di bawah** baris yang mau dikunci (atau kolom di kanannya) → **`View > Freeze Panes > Freeze Panes`** (atau `Unfreeze Panes`).
- **Split view:** klik sel titik pembagi → **`View > Split`** (geser garis pembagi jika perlu; klik **`Split`** lagi untuk menghapus).
- **Display formula in cell (not calculated result):** tekan **`Ctrl + ~`** *(atau **`Formulas > Show Formulas`**)*.
  > *Catatan koreksi `outline.txt`: di Excel, tombol `F9` dipakai untuk menghitung/mengevaluasi rumus, sedangkan untuk menampilkan tulisan rumus di dalam sel pakainya **`Ctrl + ~`** atau **`Formulas > Show Formulas`**.*

### 3. Enable Collaboration (`File > Info` & `Export`)
- **Publishing file:** **`File > Export > Create PDF/XPS`** (atau `File > Share / Publish`).
- **Hidden properties, personal information:** **`File > Info > Check for Issues > Inspect Document`** → centang *Document Properties and Personal Information* → **Inspect** → **Remove All**.
- **Accessibility issues:** **`File > Info > Check for Issues > Check Accessibility`** (atau `Review > Check Accessibility`) → perbaiki error (misalnya tambah *Alt Text*).
- **Compatibility issues (Excel version):** **`File > Info > Check for Issues > Check Compatibility`** → cek versi Excel yang diminta di *Select versions to show*.

### 4. Number Format and Data Manipulation (`Home`)
- **Merge cell:** blok range → **`Home > Merge & Center`** (klik panah kecil untuk *Unmerge Cells*).
- **Number formatting (accounting, currency, number, text, date):** blok sel → tekan **`Ctrl + 1`** (atau grup `Home > Number`) → pilih kategori dan atur simbol/desimal.
- **Rotate text:** blok sel → **`Home > Alignment > Orientation`** (ikon `ab↗`) → pilih *Rotate Text Up* / *Angle Counterclockwise*, dll.
- **Text wrap:** **`Home > Wrap Text`**.
- **Simple formula:** selalu awali dengan `=` (misal `=C4*D4`).
- **Copy, autofill, paste special:** tarik kotak kecil di pojok kanan bawah sel (*AutoFill Handle*) atau **`Ctrl + C`** lalu **`Ctrl + Alt + V`** (*Paste Special*: pilih *Values*, *Formats*, dll.).
- **Format painter:** klik sel sumber → klik **`Home > Format Painter`** (klik **2×** jika ingin menempel ke beberapa tempat) → klik sel tujuan.
- **Add marker (color fill / icon):** blok angka → **`Home > Conditional Formatting`** → *Highlight Cells Rules* / *Top-Bottom Rules* / *Icon Sets*.

### 5. Format as Table (`Home` & `Table Design`)
- **Format as Table:** blok data → **`Ctrl + T`** (atau `Home > Format as Table`).
- **Convert back to range:** klik di dalam tabel → **`Table Design > Convert to Range`**.
- **Add total row:** klik di dalam tabel → **`Table Design`** → centang **`Total Row`** → pilih `SUM`, `AVERAGE`, `COUNT`, atau `NONE` di baris paling bawah.
- **Sort & filter (multilevel):** **`Data > Sort`** → atur Level 1 → klik **`Add Level`** untuk Level 2, dst. Untuk filter, klik panah kecil di header tabel (atau `Ctrl + Shift + L`).

### 6. Formula (`Formulas`)
- **Absolute cell/range reference:** saat mengetik rumus (misal `I11`), tekan **`F4`** agar otomatis menjadi **`$I$11`**.
- **Function (`SUM`, `AVERAGE`, `COUNT`, `COUNTA`, `COUNTBLANK`, `MAX`, `MIN`):** ketik `=NAMA_FUNGSI(range)`.
- **Text function (`LEFT`, `MID`, `RIGHT`):**
  - `=LEFT(sel, jumlah_karakter)` → ambil dari kiri
  - `=MID(sel, mulai_karakter_ke, jumlah_karakter)` → ambil dari tengah
  - `=RIGHT(sel, jumlah_karakter)` → ambil dari kanan
- **Simple IF condition:** `=IF(syarat, "jika_benar", "jika_salah")`.

### 7. Charts (`Insert` & `Chart Design`)
- **Create, format, modify:** blok data → **`Insert > Charts`** → klik chart untuk membuka **`Chart Design`** & **`Format`** (atur *Chart Style*, warna, posisi).
- **Change data source:** klik chart → **`Chart Design > Select Data`** (tambah/hapus series atau ubah range).
- **Add/modify labels:** klik chart → klik tombol **`+`** di pojok kanan atas chart → centang **`Data Labels`** (atau **`Chart Design > Add Chart Element > Data Labels`**).
- **Change title:** klik langsung teks judul di dalam chart dan ketik judul baru (atau via **`+ > Chart Title`**).

---

## Bagian B — Praktik Langsung di `Simulasi_Outline_Lengkap.xlsx`

Buka file **`Simulasi_Outline_Lengkap.xlsx`** dan kerjakan berurutan per sheet di bawah ini:

### Sheet 1: `Import & Refresh` (Poin 1 `outline.txt`)
1. Buka tab **`Data > Get Data > From File > From Text/CSV`** → pilih **`produk_import.csv`**.
2. Klik **`Transform Data`** (*Power Query Editor* terbuka):
   - Ubah nama kolom **`qty_old`** menjadi **`Quantity`**.
   - Ubah tipe data kolom **`Harga`** menjadi **Currency** (atau Decimal Number).
   - Pada kolom **`Kategori`**, klik kanan → **`Replace Values`** → ganti **`Bku`** menjadi **`Buku`**.
3. Klik **`Close & Load > Close & Load To...`** → pilih **Table** di **Existing worksheet** sel **`=$A$3`** → OK.
4. *(Uji Refresh)*: Buka `produk_import.csv` pakai Notepad, ubah qty baris pertama dari `50` jadi `75` lalu Save. Kembali ke Excel dan klik **`Data > Refresh All`** → angka di Excel ikut berubah jadi `75`!

### Sheet 2: `View & Replace` (Poin 2 `outline.txt`)
1. **Find & Replace + Format:** Tekan **`Ctrl + H`** → klik **`Options >>`**.
   - *Find what:* ketik `Lama`, klik **`Format...`** → pilih Fill warna kuning (atau pakai *Choose Format From Cell* lalu klik `C6`).
   - *Replace with:* ketik `Selesai`, klik **`Format...`** → pilih Fill warna hijau muda → klik **`Replace All`**.
2. **Named Range:** Tekan **`Ctrl + G`** → pilih **`TargetArea`** → OK (lihat area yang otomatis terblok).
3. **Freeze vs Split:**
   - Klik baris `4` → **`View > Freeze Panes > Freeze Panes`** → coba scroll ke bawah → lalu pilih **`Unfreeze Panes`**.
   - Klik sel `D10` → **`View > Split`** → coba geser masing-masing panel → klik **`Split`** lagi untuk menghapus.
4. **Customize QAT:** Klik panah kecil di pojok kiri paling atas Excel → **`More Commands...`** → tambahkan **Calculator** (dari *Commands Not in the Ribbon*) atau **Quick Print** → OK.
5. **Show Formulas:** Tekan **`Ctrl + ~`** untuk melihat rumus di kolom `G`, lalu tekan **`Ctrl + ~`** lagi untuk kembali normal.

### Sheet 3: `Format & Manipulation` (Poin 4 `outline.txt`)
1. **Merge & Center:** Blok **`A1:G1`** → **`Home > Merge & Center`**.
2. **Number Format:**
   - Blok **`C4:C9`** dan **`E4:E9`** → tekan **`Ctrl + 1`** → pilih **Accounting** (atau Currency) dengan 0 desimal.
   - Blok **`B4:B9`** → ubah format menjadi **Date** (misal *Long Date*).
3. **Rotate Text & Wrap Text:**
   - Blok header **`A3:G3`** → **`Home > Orientation > Rotate Text Up`** (atau *Angle Counterclockwise*), lalu atur tinggi baris `3` agar rapi.
   - Blok **`G4:G9`** → aktifkan **`Home > Wrap Text`**.
4. **Format Painter:** Klik sel **`B11`** → klik **`Home > Format Painter`** 2× → klik sel **`F5`** dan **`F8`** → tekan `Esc`.
5. **Add Marker:** Blok **`E4:E9`** → **`Home > Conditional Formatting > Icon Sets`** (pilih salah satu ikon, misal 3 Traffic Lights).
6. **Paste Special:** Copy **`E4:E9`** (`Ctrl + C`), klik **`H4`** → **`Ctrl + Alt + V`** → pilih **`Values`** → OK.

### Sheet 4: `Table & Formulas` (Poin 5 & 6 `outline.txt`)
1. **Total Row:** Klik di dalam tabel **`TabelPenjualan`** (`A3:F11`) → tab **`Table Design`** → centang **`Total Row`** → di baris Total, pilih **`SUM`** pada kolom `Total` dan **`AVERAGE`** pada kolom `Harga`.
2. **Multi-level Sort:** Klik dalam tabel → **`Data > Sort`** → Level 1: **`Cabang`** (`A to Z`), klik **`Add Level`** → Level 2: **`Total`** (`Largest to Smallest`) → OK.
3. **Convert to Range:** Klik dalam tabel → **`Table Design > Convert to Range`** → Yes.
4. **Text Functions (`H4:K8`):**
   - `I4`: `=LEFT(H4, 3)` → tarik ke `I8`
   - `J4`: `=MID(H4, 5, 4)` → tarik ke `J8`
   - `K4`: `=RIGHT(H4, 2)` → tarik ke `K8`
5. **Absolute Reference (`$`) & `IF`:**
   - `M4`: `=L4*$I$11` *(tekan **`F4`** setelah klik `I11`)* → tarik ke `M8`
   - `N4`: `=IF(L4>=$I$12, "Bonus", "Normal")` → tarik ke `N8`

### Sheet 5: `Charts` + Pemeriksaan File (Poin 3 & 7 `outline.txt`)
1. **Change Data Source:** Klik chart di `F3` → **`Chart Design > Select Data`** → ubah *Chart data range* dari `=Charts!$A$3:$C$7` menjadi `=Charts!$A$3:$D$7` (supaya kolom **`Target`** ikut masuk) → OK.
2. **Change Title:** Klik judul chart (`Chart Title`) → ganti menjadi **`Penjualan vs Target`**.
3. **Add/Modify Labels:** Klik ikon **`+`** di kanan atas chart → centang **`Data Labels`**.
4. **Collaboration (`File`):**
   - **`File > Info > Check for Issues > Inspect Document`** (cek *Document Properties*)
   - **`File > Info > Check for Issues > Check Accessibility`**
   - **`File > Info > Check for Issues > Check Compatibility`**
   - **`File > Export > Create PDF/XPS`**
5. **ALWAYS REMEMBER TO SAVE FILE (`Ctrl + S`)!**
