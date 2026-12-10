# Latihan Simulasi MOS Excel (MO-200) — Gaya Soal Overview

Gunakan file Excel yang ada di folder `Latihan Mandiri` ini. Setiap Simulasi berisi soal **Bahasa Inggris** (seperti ujian Certiport asli) lengkap dengan **arti sederhana & petunjuk menu** di bawahnya.

> **Tips:** Sebelum mulai, simpan salinan cadangan (*copy*) jika ingin mengulang dari awal, dan jangan lupa **Save** setelah selesai mengerjakan.

---

## Simulasi Overview 1 — File: `Simulasi_Overview_1.xlsx`
*Fokus: Format as Table, Multi-level Sort, Rumus Dasar, Number Format, Conditional Formatting, Remove Duplicates.*

| Task | Soal Gaya Ujian (EN) & Arti Sederhana (ID) |
| :--- | :--- |
| **Task 1** | **EN:** On the `"Customers"` worksheet, format the data `A1:I21` as a table so that every other row is shaded. Use a technique that automatically updates the formatting if you insert a new row.<br>**ID:** Ubah `A1:I21` di sheet `Customers` menjadi Tabel agar baris berwarna selang-seling otomatis (pakai **Home > Format as Table**, pastikan *My table has headers* & *Banded Rows* aktif). |
| **Task 2** | **EN:** On the `"Customers"` worksheet, sort the table by `"Country"` with customers in the `"USA"` first and `"Canada"` second. Then sort alphabetically (A to Z) by `"City"`, and finally in ascending order by `"PostalCode"`.<br>**ID:** Urutkan tabel 3 tingkat: (1) `Country` urutan **Z to A** (supaya `USA` dulu baru `Canada`), (2) `City` **A to Z**, (3) `PostalCode` **A to Z**. *(Pakai **Data > Sort** → Add Level).* |
| **Task 3** | **EN:** On the `"Customers"` worksheet, enter a formula in cell `L2` that uses an Excel function to return the average age of the customers based on the `"CurrentAge"` column.<br>**ID:** Di sel `L2`, masukkan rumus rata-rata untuk kolom `CurrentAge` (`=AVERAGE(...)`). |
| **Task 4** | **EN:** On the `"Products"` worksheet, apply a number format to display the numbers in the `"Unit Price"` column (`C2:C13`) to three decimal places.<br>**ID:** Format kolom `Unit Price` (`C2:C13`) menjadi **Number** dengan **3 angka di belakang koma** (**Home > Number** launcher atau **Increase Decimal**). |
| **Task 5** | **EN:** On the `"Orders"` worksheet, use an automatic formatting method to format cells in `"Order Total"` (`D2:D16`) that contain above-average values with **Green Fill with Dark Green Text**.<br>**ID:** Tandai nilai di atas rata-rata pada `D2:D16` secara otomatis (**Home > Conditional Formatting > Top/Bottom Rules > Above Average**). |
| **Task 6** | **EN:** On the `"Orders"` worksheet, enter a formula in cell `G2` that returns the highest `"Order Total"` value.<br>**ID:** Di sel `G2`, cari nilai tertinggi dari kolom `Order Total` (`=MAX(D2:D16)`). |
| **Task 7** | **EN:** On the `"Customers by Order"` worksheet, use an Excel data tool to remove all records with duplicate `"FirstName"` values from the table. Do not remove any other columns' checks.<br>**ID:** Hapus data ganda berdasarkan kolom `FirstName` saja (**Data > Remove Duplicates** → Unselect All → centang `FirstName` saja). |

---

## Simulasi Overview 2 — File: `Simulasi_Overview_2.xlsx`
*Fokus: Rumus Teks (`CONCAT`, `PROPER`), Referensi Absolut (`$`), `IF`, `COUNTIF`, `SUMIF`, Sparklines, Chart, Unhide Sheet.*

| Task | Soal Gaya Ujian (EN) & Arti Sederhana (ID) |
| :--- | :--- |
| **Task 1** | **EN:** On the `"Sales Team"` worksheet, in cell `C2`, insert a function that joins `"LastName"` (`B2`) to `"FirstName"` (`A2`) separated by a comma and space (Example: `Santoso, Budi`). Fill down to `C11`.<br>**ID:** Gabungkan `B2` dan `A2` dipisah `", "` lalu tarik ke `C11` (`=CONCAT(B2, ", ", A2)` atau `=B2&", "&A2`). |
| **Task 2** | **EN:** On the `"Sales Team"` worksheet, in cell `E2`, use a function to put a copy of cell `D2` so that only the first letter is capitalized. Fill down to `E11`.<br>**ID:** Ubah tulisan kota di `D2` agar huruf awalnya kapital di sel `E2` lalu tarik ke `E11` (`=PROPER(D2)`). |
| **Task 3** | **EN:** On the `"Sales Team"` worksheet, in cell `K2`, enter a formula that multiplies `"Total"` (`J2`) by the Commission Rate in cell `B15`. Fill down to `K11` so every row still uses `B15`.<br>**ID:** Kalikan `J2` dengan `$B$15` (`=J2*$B$15`) agar referensi `B15` terkunci saat ditarik ke `K11`. |
| **Task 4** | **EN:** In cell `L2` on `"Sales Team"`, use an `IF` function to display `"Yes"` if `"Total"` (`J2`) is higher than `500`, otherwise display `"No"`. Fill down to `L11`.<br>**ID:** Buat logika `IF`: jika `J2 > 500` tampilkan `"Yes"`, selain itu `"No"` (`=IF(J2>500, "Yes", "No")`). |
| **Task 5** | **EN:** On `"Sales Team"`, insert Column Sparklines in `M2:M11` showing the quarterly sales in `F2:I11`.<br>**ID:** Blok `M2:M11` → **Insert > Sparklines > Column** → Data Range: `F2:I11`. |
| **Task 6** | **EN:** On `"Sales Team"`, in cell `B17`, calculate the number of salespeople with `"Total"` of `500` or more. In cell `B18`, calculate the total sum of `"Total"` for those with `500` or more.<br>**ID:** Di `B17` hitung jumlah orang (`=COUNTIF(J2:J11, ">=500")`). Di `B18` hitung total penjualannya (`=SUMIF(J2:J11, ">=500")`). |
| **Task 7** | **EN:** On the `"Category Sales"` worksheet, use the `"Category"` (`A1:A6`) and `"Total"` (`F1:F6`) columns only to create a **3-D Pie chart**. Position it to the right of the table, apply **Style 3**, and set the Chart Title to `"Total Sales by Category"`.<br>**ID:** Blok `A1:A6`, tahan **Ctrl** lalu blok `F1:F6` → **Insert > Pie Chart > 3-D Pie**. Geser ke kanan tabel, pilih **Chart Style 3**, ubah judul chart. |
| **Task 8** | **EN:** Unhide the `"Summary"` worksheet.<br>**ID:** Klik kanan tab sheet mana saja di bawah → pilih **Unhide** → pilih `Summary`. |

---

## Simulasi Overview 3 — File: `Simulasi_Overview_3.xlsx` (+ `data_supplier.txt`)
*Fokus: Import Data `.txt`, Hyperlink, Named Range, Move/Add Sheet, Margins, Hide/Delete, Freeze Panes, Print Titles, Footer, Show Formulas.*

| Task | Soal Gaya Ujian (EN) & Arti Sederhana (ID) |
| :--- | :--- |
| **Task 1** | **EN:** Beginning at cell `A4` of the `"Main Data"` worksheet, import the data from the tab-delimited source file `data_supplier.txt` located in the same folder.<br>**ID:** Buka sheet `Main Data` → tab **Data > Get Data / From Text/CSV** (atau Text Import) → pilih `data_supplier.txt` → Load ke `Existing worksheet` sel `=$A$4`. |
| **Task 2** | **EN:** On the `"Main Data"` worksheet, hyperlink cell `B2` to the email address `admin@nusantara.co.id`.<br>**ID:** Klik `B2` → **Insert > Link** (atau `Ctrl+K`) → pilih **E-mail Address** → isi `admin@nusantara.co.id`. |
| **Task 3** | **EN:** Navigate to the range named `"OldWarehouse"` and remove the contents of the selected cells.<br>**ID:** Klik **Name Box** (pojok kiri atas di samping formula bar) → pilih `OldWarehouse` → tekan **Delete** (atau **Home > Clear > Clear Contents**). |
| **Task 4** | **EN:** Add a new worksheet named `"Archive"` to the workbook, and arrange the worksheets so that `"Main Data"` is first.<br>**ID:** Klik tombol `+` di bawah untuk buat sheet baru bernama `Archive`, lalu seret tab `Main Data` ke posisi paling kiri. |
| **Task 5** | **EN:** On the `"Inventory"` worksheet, change the margins to `1.0"` on the top and bottom, `0.75"` on the left and right, with a `0.5"` header and footer.<br>**ID:** Buka sheet `Inventory` → **Page Layout > Margins > Custom Margins** → atur angka sesuai instruksi. |
| **Task 6** | **EN:** On the `"Inventory"` worksheet, hide rows `20` and `21`, and delete column `D` (`"OldNotes"`).<br>**ID:** Blok baris `20:21` → klik kanan → **Hide**. Lalu klik huruf kolom `D` → klik kanan → **Delete**. |
| **Task 7** | **EN:** On the `"Inventory"` worksheet, configure the sheet so rows `1` through `4` remain visible as you scroll vertically.<br>**ID:** Klik angka baris **5** (tepat di bawah baris 4) → **View > Freeze Panes > Freeze Panes**. |
| **Task 8** | **EN:** Configure the `"Inventory"` worksheet so row `4` appears on every printed page.<br>**ID:** **Page Layout > Print Titles** → pada *Rows to repeat at top*, pilih baris **4** (`$4:$4`) → OK. |
| **Task 9** | **EN:** Insert page numbering in the center of the footer on the `"Inventory"` worksheet using the format `Page 1 of ?`.<br>**ID:** **Insert > Header & Footer** (atau lewat *Page Setup > Header/Footer > Custom Footer*) → di kotak **Center**, klik tombol **Page Number** dan **Number of Pages** agar jadi `Page &[Page] of &[Pages]`. |
| **Task 10** | **EN:** Display the formulas that are in the cells of the `"Formula Check"` worksheet.<br>**ID:** Buka sheet `Formula Check` → **Formulas > Show Formulas** (atau `Ctrl + ~`). |

---

## Ringkasan Kunci Rumus (Untuk Cek Mandiri)
- **Simulasi 1:**
  - `Customers!L2`: `=AVERAGE(I2:I21)` *(atau `=AVERAGE(Table1[CurrentAge])`)*
  - `Orders!G2`: `=MAX(D2:D16)`
- **Simulasi 2:**
  - `Sales Team!C2`: `=CONCAT(B2, ", ", A2)` *(atau `=B2&", "&A2`)*
  - `Sales Team!E2`: `=PROPER(D2)`
  - `Sales Team!K2`: `=J2*$B$15`
  - `Sales Team!L2`: `=IF(J2>500, "Yes", "No")`
  - `Sales Team!B17`: `=COUNTIF(J2:J11, ">=500")`
  - `Sales Team!B18`: `=SUMIF(J2:J11, ">=500")`
