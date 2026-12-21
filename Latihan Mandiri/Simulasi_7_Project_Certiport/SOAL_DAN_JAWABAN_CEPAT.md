# Soal & Jawaban Cepat Sertifikasi MOS Excel (35 Task / 7 Project)

> **Tips Kilat Saat Ujian:**
> - Teks bergaris bawah titik-titik di layar soal **klik 1× = otomatis Copy**, tinggal **`Ctrl + V`** di Excel.
> - Jika Excel pakai satuan **cm** (bukan inci): `1.0"` = **`2.54`**, `0.75"` = **`1.9`**, `0.5"` = **`1.27`**.
> - Jika pemisah rumus di laptop ujian pakai titik koma, ganti `,` menjadi `;`.

---

## Project 1 of 7 — Tailspin Toys (7 Task)

| No | Soal (Kata Kunci) | Jawaban Langsung (Menu / Rumus) |
| :-: | :--- | :--- |
| **1** | `"Customers"` — every other row shaded, auto-updates | Klik dalam tabel → **`Table Design`** → centang **`Banded Rows`** |
| **2** | `"Customers"` — sort `CountryOrRegion` (US first, Canada second), `StateOrProvince` (A-Z), `PostalCode` (Asc) | **`Data > Sort`** → Lv1: `CountryOrRegion` (**`Z to A`**) → *Add Level* Lv2: `StateOrProvince` (**`A to Z`**) → *Add Level* Lv3: `PostalCode` (**`A to Z`**) |
| **3** | `"Customers"`! `N2` — average age (`CurrentAge`) | Klik `N2` → **`=AVERAGE(K2:K31)`** *(atau klik kolom `CurrentAge`)* |
| **4** | `"Products"` — `Weight` to 3 decimal places | Blok angka `Weight` (`E2:E15`) → **`Ctrl + 1`** → **`Number`** → *Decimal places:* **`3`** |
| **5** | `"Orders"` — `OrderTotal` above-average (`Green Fill with Dark Green Text`) | Blok angka `OrderTotal` (`G2:G25`) → **`Home > Conditional Formatting > Top/Bottom Rules > Above Average`** → **`Green Fill with Dark Green Text`** |
| **6** | `"Orders"`! `J2` — highest `OrderTotal` | Klik `J2` → **`=MAX(G2:G25)`** *(atau klik kolom `OrderTotal`)* |
| **7** | `"Customers by Order"` — remove duplicate `CustomerID` only | Klik dalam tabel → **`Data > Remove Duplicates`** → **`Unselect All`** → centang **`CustomerID`** saja → OK |

---

## Project 2 of 7 — Bike Tours (5 Task)

| No | Soal (Kata Kunci) | Jawaban Langsung (Menu / Rumus) |
| :-: | :--- | :--- |
| **1** | `"Summer Bookings"`! `M9` — count groups `12` or more | Buka **`Summer Bookings`** → klik `M9` → **`=COUNTIF(G8:G25, ">=12")`** *(atau `=COUNTIF(Summer[Group Size], ">=12")`)* |
| **2** | `"Summer Bookings"`! `M10` — sum `Total` for groups `12` or more | Klik `M10` → **`=SUMIF(G8:G25, ">=12", I8:I25)`** *(wajib **`SUMIF`**, bukan `SUM`!)* |
| **3** | `"Summer Bookings"`! `C8` — `Lastname`, `Firstname` (`Campbell, David`) | Klik `C8` → **`=CONCAT(E8, ", ", D8)`** *(wajib ada koma **+ spasi** `", "`!)* |
| **4** | `"Spring Bookings"` — remove table functionality, retain formatting | Buka **`Spring Bookings`** → klik tabel → **`Table Design > Convert to Range`** → **Yes** |
| **5** | `"Spring Bookings"` — center footer `Page 1 of ?` | **`Page Layout > panah sudut Page Setup > Header/Footer`** → *Footer:* **`Page 1 of ?`** → OK |

---

## Project 3 of 7 — Farmers Market (5 Task)

| No | Soal (Kata Kunci) | Jawaban Langsung (Menu / Rumus) |
| :-: | :--- | :--- |
| **1** | `"Summer Sales"` — 3-D Pie chart (`Products` & `Total`), right of column charts | Blok `Products` (`B8:B14`), tahan **`Ctrl`**, blok `Total` (`F8:F14`) → **`Insert > Pie > 3-D Pie`** → geser ke kanan column charts |
| **2** | `"Summer Sales"` — add `Total` for 3 product groups to `"Top Sellers"` chart | Klik chart **`Top Sellers`** → **`Chart Design > Select Data > Add`** → *Series name:* **`F8`** → *Series values:* **`F12:F14`** *(hanya 3 baris terbawah!)* → OK |
| **3** | `"Spring Sales"` — column chart title `"New Products"`, vertical `"Gross Sales"`, horizontal `"Months"` | Buka **`Spring Sales`** → klik column chart → tombol **`+`** → centang **`Chart Title`** & **`Axis Titles`** → Judul atas: **`New Products`**, Kiri: **`Gross Sales`**, Bawah: **`Months`** |
| **4** | `"Spring Sales"` — 3-D Pie chart `Style 3` & `Monochromatic Palette 2` | Klik 3-D Pie chart → **`Chart Design`** → pilih **`Style 3`** → **`Change Colors`** → **`Monochromatic Palette 2`** (baris ke-2 Monochromatic) |
| **5** | `"Summer Sales"` — switch rows with columns on first column chart | Buka **`Summer Sales`** → klik column chart paling kiri → **`Chart Design > Switch Row/Column`** |

---

## Project 4 of 7 — Tree Inventory (4 Task)

| No | Soal (Kata Kunci) | Jawaban Langsung (Menu / Rumus) |
| :-: | :--- | :--- |
| **1** | Margins: `1.0"` (`2.54 cm`) top/bottom, `0.75"` (`1.90 cm`) left/right, `0.5"` (`1.27 cm`) header/footer | **`Page Layout > Margins > Custom Margins`** → isi **`1 / 0.75 / 0.5`** *(atau **`2.54 / 1.9 / 1.27`** jika satuan cm)* → OK |
| **2** | `"Tree Inventory"` — hide row `8` | Klik kanan angka baris **`8`** → **`Hide`** |
| **3** | Row `9` and WordArt remain visible as you scroll | Klik angka baris **`10`** → **`View > Freeze Panes > Freeze Panes`** |
| **4** | Check accessibility, fix error in `Warnings` section | **`Review > Check Accessibility`** → buka **`Warnings > Merged Cells`** → **`Unmerge`** *(atau Name Box ketik `A8:F8` → `Home > Merge & Center > Unmerge Cells`)* |

---

## Project 5 of 7 — City Sports (4 Task)

| No | Soal (Kata Kunci) | Jawaban Langsung (Menu / Rumus) |
| :-: | :--- | :--- |
| **1** | `"Adult Program"`! `H11` — Column sparkline for Basketball (`Years 1-5`) | Klik `H11` → **`Insert > Sparklines > Column`** → *Data Range:* **`B11:F11`** *(Years 1–5 saja, jangan ikut `Total`!)* → OK |
| **2** | `"Youth Program"` — create table `A9:G19` with row `9` as headers | Buka **`Youth Program`** → blok **`A9:G19`** → **`Ctrl + T`** → centang *My table has headers* → OK |
| **3** | Unhide `"Summary"` worksheet | Klik kanan tab sheet bawah → **`Unhide...`** → **`Summary`** → OK |
| **4** | `"Adult Program"` — Alternative Text Title `"Adult Enrollment"` on table | Buka **`Adult Program`** → klik kanan tabel → **`Table > Alternative Text...`** → *Title:* **`Adult Enrollment`** → OK |

---

## Project 6 of 7 — Donor List (5 Task)

| No | Soal (Kata Kunci) | Jawaban Langsung (Menu / Rumus) |
| :-: | :--- | :--- |
| **1** | `"$5,000 Donors"`! `A5` — import `Contributors.txt` (tab-delimited, defaults) | Buka **`$5,000 Donors`** → klik `A5` → **`Data > From Text/CSV`** → pilih `Contributors.txt` → panah **`Load > Load To...`** → **`Existing worksheet`** (`=$A$5`) → OK |
| **2** | Navigate to `"Oregon"`, remove contents | Klik **Name Box** (kiri atas) → pilih **`Oregon`** → tekan **`Delete`** |
| **3** | Add new worksheet `"$1,000 Donors"` | Klik **`+`** di tab bawah → ganti nama jadi **`$1,000 Donors`** |
| **4** | `"$5,000 Donors"`! `C3` — hyperlink to `"john@bellowscollege.com"` | Buka **`$5,000 Donors`** → klik `C3` → **`Ctrl + K`** → **`E-mail Address`** → isi **`john@bellowscollege.com`** → OK |
| **5** | Arrange worksheets so `"$5,000 Donors"` is first | Drag tab **`$5,000 Donors`** ke posisi paling kiri |

---

## Project 7 of 7 — Car Inventory (5 Task)

| No | Soal (Kata Kunci) | Jawaban Langsung (Menu / Rumus) |
| :-: | :--- | :--- |
| **1** | `"Car Inventory"` — row `9` headings appear on all printed pages | **`Page Layout > Print Titles`** → *Rows to repeat at top:* **`$9:$9`** → OK |
| **2** | Replace all `"Pickup"` with `"Truck"` | **`Ctrl + H`** → *Find what:* **`Pickup`** → *Replace with:* **`Truck`** → **`Replace All`** |
| **3** | `J10:J40` — `"Discounted Price"` is `95` percent of `"Price"` | Klik `J10` → **`=G10*95%`** *(atau `=G10*0.95`, **jangan lupa `%`**!)* → AutoFill ke `J40` |
| **4** | `J9` — display text on two lines | Klik `J9` → **`Home > Wrap Text`** |
| **5** | Apply `Rose, Table Style Light 17` to `"Inventory"` table | Klik dalam tabel `A9:H40` → **`Table Design > Table Styles`** → bagian *Light*: **`Rose, Table Style Light 17`** |
