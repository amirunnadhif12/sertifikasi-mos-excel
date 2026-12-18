# Ringkasan Pre-Test MOS Excel (UISI 2026) & Paket Latihan 10 Overview

Dari seluruh 34 paket peserta Pre-Test (`MOS_P0001` s.d. `MOS_P0034`), seluruh soalnya ternyata berasal dari **6 Tema Project dengan total 30 variasi Task** (masing-masing peserta mendapat 24 Task acak).

Di bawah ini adalah **Bagian 1: Ringkasan Semua 30 Task Pre-Test + Cara Jawabnya**, dan **Bagian 2: Paket Soal Latihan Baru (10 Overview / 46 Task)** untuk file `Latihan_Lanjutan_Pretest.xlsx` + `Produk_Latihan.csv` + `Supplier_Latihan.txt`.

---

## Bagian 1 — Ringkasan Semua 30 Soal Pre-Test (+ Cara Mengerjakannya)

### Tema 1: Sales Daybook (`Daybook - Blank`) — 7 Variasi Task
1. **Apply cell style `"Title"` to `"Sales Daybook"` cell** → klik `A1` → `Home > Cell Styles > Title`.
2. **Merge and center cells `A1:D1`** → blok `A1:D1` → `Home > Merge & Center`.
3. **Make the text wrap in cell `A1`** → klik `A1` → `Home > Wrap Text`.
4. **Set Print Area to be `A1:D8`** → blok `A1:D8` → `Page Layout > Print Area > Set Print Area`.
5. **Align `'No'` column to be centered** → pilih kolom `No` (`A2:A8` atau kolom `A`) → `Home > Center`.
6. **Format column to AutoFit Column Width** → blok kolom → `Home > Format > AutoFit Column Width`.
7. **Format the `Gross` column to be Accounting with `"Rp Indonesian"`** → blok `D3:D8` → `Ctrl + 1` → `Accounting` → Symbol: **`Rp Indonesian`**.

### Tema 2: Student Data Management (`Enrolled Students - Blank`) — 5 Variasi Task
1. **Conditional Formatting on `NIM` for duplicate values (Light Red Fill with Dark Red Text)** → blok kolom `NIM` (`D2:D141`) → `Home > Conditional Formatting > Highlight Cells Rules > Duplicate Values...` → OK.
2. **Remove conditional formatting on `Program Studi` column** → blok kolom `E` (`E2:E141`) → `Home > Conditional Formatting > Clear Rules > Clear Rules from Selected Cells`.
3. **Convert the whole cell ranges into a table** → klik salah satu sel data → `Ctrl + T` → pastikan *My table has headers* tercentang → OK.
4. **Fill `Nama KTP` with uppercase version of `Nama` (use a formula)** → di sel `C2`, ketik `=UPPER(B2)` (atau `=UPPER([@Nama])` jika sudah jadi Table) → AutoFill ke bawah.
5. **Filter the table by cell color on column `NIM`** → klik panah filter di header `NIM` → **Filter by Color** → pilih warna merah muda (Light Red).

### Tema 3: Revenue Forecast and Visualization (`Income Statement - Blank`) — 4 Variasi Task
1. **Create a clustered column chart based on `C5:H5`** → blok `C5:H5` → `Insert > Column Chart > Clustered Column`.
2. **Edit horizontal axis labels of the chart to the respective years (`2021-2026`)** → klik chart → `Chart Design > Select Data` → di kotak kanan (*Horizontal Axis Labels*), klik **Edit** → blok **`C3:H3`** → OK.
3. **Change title of the chart to `Revenue Forecast - ACME Gresik`** → klik judul chart lalu ketik persis `Revenue Forecast - ACME Gresik`.
4. **Add linear forecast trendline chart element to the chart** → klik chart → tombol **`+`** di kanan atas chart → arahkan ke **Trendline** → klik panah kanannya → pilih **`Linear`** (atau `More Options... > Linear`).

### Tema 4: Income Statement (`Income Statement - Blank`) — 4 Variasi Task
1. **Calculate the EBT row on `H12` by adding 2026's Gross Profit and `Expenses_2026`** → di `H12`, ketik **`=SUM(H7,Expenses_2026)`** *(menggunakan Named Range `Expenses_2026`!)*.
2. **Freeze the top row of the worksheet** → `View > Freeze Panes > Freeze Top Row`.
3. **Copy and paste the formats of `C7:H7` to `C12:H12` (make sure the data doesn't change)** → blok `C7:H7` → `Home > Format Painter` → klik/blok `C12:H12` *(atau `Ctrl+C` lalu `Ctrl+Alt+V > Formats`)*.
4. **Insert a column sparkline for Net Income (`C15:H15`) on cell `I15`** → klik `I15` → `Insert > Sparklines > Column` → Data Range: `C15:H15` → OK.

### Tema 5: Grades Management (`Grades - Blank`) — 4 Variasi Task
1. **Load data from `'Grades.csv'` to the `'Grades - Blank'` worksheet on cell `A1`** → buka sheet `Grades - Blank` → `Data > Get Data > From File > From Text/CSV` → pilih `Grades.csv` → klik panah sebelah **Load > Load To...** → pilih **Table**, **Existing worksheet**, **`=$A$1`** → OK.
2. **Get the first 3 numbers of `NIM` to the `Nomor Program Studi` column** → di kolom `Nomor Program Studi` (`E2`), ketik **`=LEFT([@NIM], 3)`** *(atau `=LEFT(C2, 3)`)*.
3. **Change the table style to `'Dark Teal, Table Style Medium 2'`** → klik dalam tabel → `Table Design > Table Styles` → pilih `Dark Teal, Table Style Medium 2`.
4. **Sort the table based on `Program Studi` (A to Z) and then `IPK` (largest to smallest)** → `Data > Sort` → Level 1: `Program Studi` (`A to Z`) → **Add Level** → Level 2: `IPK` (`Largest to Smallest`) → OK.

### Tema 6: Customer Leads Management (`Leads - Blank`) — 6 Variasi Task
1. **If `Total Purchase` > `750000`, `Premium Eligibility` = `'Yes'`, else empty** → di `G2`, ketik **`=IF(F2>750000, "Yes", "")`** → AutoFill ke `G41`.
2. **On cell `G42`, use a formula to count all `"Yes"` from `Premium Eligibility`** → di `G42`, ketik **`=COUNTIF(G2:G41, "Yes")`**.
3. **On `Full Name` column, join `First Name` and `Last Name` with a space in between** → di `D2`, ketik **`=CONCAT(B2, " ", C2)`** atau **`=B2&" "&C2`** → AutoFill ke `D41`.
4. **Convert the cell ranges (`A1:G41`) to table** → blok `A1:G41` *(jangan ikutkan `G42`!)* → `Ctrl + T` → OK.
5. **Name the table to `"Leads"`** → klik dalam tabel → `Table Design > Table Name` (pojok kiri atas) → ketik `Leads` → `Enter`.
6. **Filter table to show only non-members with premium eligibility** → di header `Membership Status`, centang `Non Member` saja; di header `Premium Eligibility`, centang `Yes` saja.

---

## Bagian 2 — Paket Soal Latihan Baru: 10 Overview (`Latihan_Lanjutan_Pretest.xlsx`)

Buka file **`Latihan_Lanjutan_Pretest.xlsx`**, **`Produk_Latihan.csv`**, dan **`Supplier_Latihan.txt`** di folder `Pretest`.
- **Overview 1–6** melatih pola Pre-Test UISI 2026 dengan data baru.
- **Overview 7–10** melatih fitur wajib MOS Excel lainnya (*Print Titles, Margins, Hide/Delete, PROPER/MID/RIGHT, `$` absolut, Power Query Transform, Hyperlink, Named Range, Unhide, Total Row, Convert to Range, 3-D Pie Chart, Alt Text, Inspect Document & Export PDF*).

> **Catatan:** Pada sheet `VIP Members - Blank`, data tabelnya adalah **`A1:G16`**, sedangkan **`G18`** adalah sel rekap di luar tabel.

### Overview 1 — Sales Log (`Sales Log - Blank`)
1. Apply cell style `"Title"` to `"Sales Log - PT Maju Bersama Surabaya"` cell (`A1`).
2. Merge and center cells `A1:D1`, and make the text wrap in cell `A1`.
3. Align `'No'` column (`A2:A8`) to be centered.
4. Format the `Amount` column (`D3:D8`) to be **Accounting** with **`Rp Indonesian`**.
5. Format all columns `A:D` to **AutoFit Column Width**, then set **Print Area** to `A1:D8`.

### Overview 2 — Employee Data (`Employees - Blank`)
1. Create a conditional formatting rule on `NIP` (`D2:D11`) to find **duplicate values** and format them with **Light Red Fill with Dark Red Text**.
2. Remove conditional formatting from the **`Divisi`** column (`E2:E11`).
3. Convert the cell range `A1:I11` into a table.
4. Fill **`Nama ID Card`** (`C2:C11`) with the **uppercase** version of `Nama` using a formula.
5. Filter the table by **cell color** on column `NIP` to display only the highlighted duplicate rows *(lalu clear filter setelah dicek)*.

### Overview 3 — Profit Forecast Chart (`Profit Report - Blank`)
1. Create a **2D Clustered Column** chart based on **`C5:H5`** (`Revenue`).
2. Edit horizontal axis labels of the chart to the respective years (`2021-2026` in **`C3:H3`**).
3. Change title of the chart to **`Revenue Trend - PT Maju Bersama`**.
4. Add a **Linear** trendline element to the chart.

### Overview 4 — Profit Report (`Profit Report - Blank`)
1. Calculate the EBT cell on **`H12`** by adding 2026's Gross Profit (`H7`) and Named Range **`Biaya_2026`**.
2. **Freeze the top row** of the worksheet.
3. Copy and paste the **formats only** of `C7:H7` to `C12:H12` (make sure the formula/data in row 12 does not change).
4. Insert a **Column Sparkline** for Net Profit (`C15:H15`) in cell **`I15`**.

### Overview 5 — Product Catalog (`Catalog - Blank`)
1. Load data from **`Produk_Latihan.csv`** to the **`Catalog - Blank`** worksheet starting at cell **`A1`** as a Table.
2. In the **`Kode Gudang`** column, use a formula to get the **first 3 numbers** of **`SKU`**.
3. Change the table style to **`Dark Teal, Table Style Medium 2`**.
4. Sort the table based on **`Kategori`** (`A to Z`) and then **`Harga`** (`Largest to Smallest`).

### Overview 6 — VIP Members (`VIP Members - Blank`)
1. In column **`Full Name`** (`D2:D16`), use a formula to join `First Name` (`B2`) and `Last Name` (`C2`) with a space in between (example: `Raka Mahendra`).
2. In column **`VIP Eligibility`** (`G2:G16`), use a formula: if `Total Spend` (`F2`) is **`> 900000`**, display **`"Yes"`**, otherwise leave it **empty** (`""`).
3. In cell **`G18`** (outside the table), use a formula to count all **`"Yes"`** from the `VIP Eligibility` column.
4. Convert the cell range **`A1:G16`** into a table and name the table **`"VIPMembers"`**.
5. Filter the table to show only **`Non Member`** with **`VIP Eligibility`** = **`Yes`**.

### Overview 7 — Warehouse Print & View (`Inventory - Blank`)
1. Change the page margins to **`1.0"`** on the top and bottom, **`0.75"`** on the left and right, with a **`0.5"`** header and footer (`Page Layout > Margins > Custom Margins`).
2. **Hide** rows `12` and `13`, and **Delete** column `C` (`"Catatan Lama"`).
3. Configure **Freeze Panes** so that rows `1` through `3` remain visible as you scroll vertically *(klik baris `4` → `View > Freeze Panes > Freeze Panes`)*.
4. Configure row `3` to repeat on every printed page (`Page Layout > Print Titles > Rows to repeat at top: $3:$3`), and insert page numbering in the center of the footer using the format **`Page 1 of ?`** (`Page &[Page] of &[Pages]`).

### Overview 8 — Training Scores & Formulas (`Training Scores - Blank`)
1. In column **`Nama Rapi`** (`C2:C11`), use a function to put a copy of `Nama Asli` (`B2:B11`) so that **only the first letter of each word is capitalized**.
2. In **`Tahun`** (`D2:D11`), extract the 4-digit year from `Kode Peserta` (`A2:A11`). In **`No Urut`** (`E2:E11`), extract the last 2 characters from `Kode Peserta`.
3. In **`Bonus Poin`** (`G2:G11`), multiply `Nilai` (`F2`) by the multiplier in cell **`B14`** using an **absolute cell reference** (`F4`) so every row still uses `B14`.
4. In **`B15`**, calculate the **average** of `Nilai` (`F2:F11`); in **`B16`**, return the **highest** `Nilai`; in **`B17`**, calculate the **sum** of `Nilai` for participants who scored **`>= 80`**.
5. **Display the formulas** in the cells instead of their calculated results (`Formulas > Show Formulas` atau `Ctrl + ~`).

### Overview 9 — Import Transform, Links & Sheets (`Supplier Import - Blank`)
1. Import data from **`Supplier_Latihan.txt`** (tab-delimited) using **`Transform Data`** (*Power Query*): rename column **`Kota_Lama`** to **`Kota`**, replace all **`"Sby"`** with **`"Surabaya"`**, then **Close & Load To...** cell **`A4`** on `"Supplier Import - Blank"`.
2. Hyperlink cell **`B2`** to the email address **`admin@majubersama.id`** with subject **`"Konfirmasi Supplier"`**.
3. Navigate to the Named Range **`"AreaHapus"`** (`Ctrl + G`) and clear/remove its contents (`Clear Contents` / `Delete`).
4. **Unhide** the **`"Ringkasan - Hidden"`** worksheet, and arrange the worksheets so **`"Supplier Import - Blank"`** is first.

### Overview 10 — Sales Channels, Chart & Collaboration (`Sales Channels - Blank`)
1. On table **`TabelChannel`** (`A1:F5`), add a **Total Row**: display **`SUM`** in `Total` (`F6`) and **`AVERAGE`** in `Q4` (`E6`). Then **convert the table back to a normal range** while retaining formatting (`Table Design > Convert to Range`).
2. Create a **3-D Pie Chart** using **`Channel`** (`A1:A5`) and **`Total`** (`F1:F5`) columns only. Position it to the right of the table, apply **Style 3**, and change the Chart Title to **`"Penjualan per Channel"`**.
3. Add Alternative Text Title **`"Grafik Channel Penjualan"`** to the 3-D Pie Chart (`klik kanan chart > Edit Alt Text` atau `Check Accessibility`).
4. Check the workbook for hidden properties (`File > Info > Check for Issues > Inspect Document`), export as PDF (`File > Export > Create PDF/XPS`), and **Save (`Ctrl + S`)**.

---

## Kunci Jawaban Rumus Latihan Baru (Cek Mandiri)
- **Overview 2 (`Employees - Blank!C2`):** `=UPPER([@Nama])` *(atau `=UPPER(B2)`)*
- **Overview 4 (`Profit Report - Blank!H12`):** `=SUM(H7,Biaya_2026)`
- **Overview 5 (`Catalog - Blank!E2`):** `=LEFT([@SKU], 3)` *(atau `=LEFT(C2, 3)`)*
- **Overview 6 (`VIP Members - Blank!D2`):** `=CONCAT(B2, " ", C2)` *(atau `=B2&" "&C2`)*
- **Overview 6 (`VIP Members - Blank!G2`):** `=IF(F2>900000, "Yes", "")`
- **Overview 6 (`VIP Members - Blank!G18`):** `=COUNTIF(G2:G16, "Yes")`
- **Overview 8 (`Training Scores - Blank`):**
  - `C2` (`Nama Rapi`): `=PROPER(B2)`
  - `D2` (`Tahun`): `=MID(A2, 5, 4)`
  - `E2` (`No Urut`): `=RIGHT(A2, 2)`
  - `G2` (`Bonus Poin`): `=F2*$B$14`
  - `B15` (Rata-rata): `=AVERAGE(F2:F11)`
  - `B16` (Tertinggi): `=MAX(F2:F11)`
  - `B17` (Total >= 80): `=SUMIF(F2:F11, ">=80")`
