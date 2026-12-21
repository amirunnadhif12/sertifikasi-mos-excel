# Soal Lengkap & Jawaban Langsung — Sertifikasi MOS Excel (7 Project / 35 Task)

> **Tips Kilat Saat Ujian:**
> - Teks bergaris bawah titik-titik di layar soal **klik 1× = otomatis Copy**, tinggal **`Ctrl + V`** di Excel.
> - Jika Excel memakai satuan **cm** (bukan inci): `1.0"` = **`2.54`**, `0.75"` = **`1.9`**, `0.5"` = **`1.27`**.
> - Jika pemisah rumus di komputer ujian memakai titik koma, ganti `,` menjadi `;`.

---

## Project 1 of 7 — Tailspin Toys (7 Task)
*You are evaluating customer data and order data for your online toy store.*

1. **Task 1:** On the `"Customers"` worksheet, format the table so that every other row is shaded. Use a technique that automatically updates the formatting if you insert a new row.
   - **Jawaban:** Klik sembarang sel di dalam tabel → tab **`Table Design`** → centang **`Banded Rows`**.

2. **Task 2:** On the `"Customers"` worksheet, sort the table to order the records by the `"CountryOrRegion"` field, with customers in the United States first and customers in Canada second. Then sort the customers in each country alphabetically (from A to Z) by the `"StateOrProvince"` field. Finally, sort the customers in each state or province in ascending order by the `"PostalCode"` field.
   - **Jawaban:** Klik dalam tabel → **`Data > Sort`**:
     - Level 1: `CountryOrRegion` → Order: **`Z to A`** *(agar United States di atas Canada)*
     - Klik **`Add Level`** → Level 2: `StateOrProvince` → Order: **`A to Z`**
     - Klik **`Add Level`** → Level 3: `PostalCode` → Order: **`A to Z`** *(atau `Smallest to Largest`)* → **OK**.

3. **Task 3:** On the `"Customers"` worksheet, enter a formula in cell `N2` that uses an Excel function to return the average age of the customers based on the values in the `"CurrentAge"` column.
   - **Jawaban:** Klik sel **`N2`** → ketik **`=AVERAGE(K2:K31)`** *(atau `=AVERAGE(CustomersTable[CurrentAge])` / blok kolom `CurrentAge`)* → **`Enter`**.

4. **Task 4:** On the `"Products"` worksheet, apply a number format to display the numbers in the `"Weight"` column to three decimal places.
   - **Jawaban:** Buka sheet `Products` → blok semua angka di kolom **`Weight`** (`E2:E15`) → **`Ctrl + 1`** → pilih **`Number`** → *Decimal places:* **`3`** → **OK**.

5. **Task 5:** On the `"Orders"` worksheet, use an automatic formatting method to format cells in the `"OrderTotal"` column that contain above-average values by applying **Green Fill with Dark Green Text**. Use a technique that automatically updates the formatting if the column values change.
   - **Jawaban:** Buka sheet `Orders` → blok semua angka di kolom **`OrderTotal`** (`G2:G25`) → **`Home > Conditional Formatting > Top/Bottom Rules > Above Average...`** → pilih **`Green Fill with Dark Green Text`** → **OK**.

6. **Task 6:** On the `"Orders"` worksheet, enter a formula in cell `J2` that uses an Excel function to return the `"OrderTotal"` value of the individual order that has the highest `"OrderTotal"` value.
   - **Jawaban:** Klik sel **`J2`** → ketik **`=MAX(G2:G25)`** *(atau `=MAX(Orders[OrderTotal])`)* → **`Enter`**.

7. **Task 7:** On the `"Customers by Order"` worksheet, use an Excel data tool to remove all records with duplicate `"CustomerID"` values from the table. Do not remove any other records.
   - **Jawaban:** Buka sheet `Customers by Order` → klik dalam tabel → **`Data > Remove Duplicates`** → klik **`Unselect All`** → centang **`CustomerID`** saja → **OK** → **OK**.

---

## Project 2 of 7 — Bike Tours (5 Task)
*You are summarizing trail rides that have been booked for the next six months.*

1. **Task 1:** On the `"Summer Bookings"` worksheet, enter a formula in cell `M9` that calculates the number of groups that have `12` or more people. The formula should automatically update if the table row order changes.
   - **Jawaban:** Buka sheet **`Summer Bookings`** → klik sel **`M9`** → ketik **`=COUNTIF(G8:G25, ">=12")`** *(atau `=COUNTIF(Summer[Group Size], ">=12")`)* → **`Enter`**.

2. **Task 2:** On the `"Summer Bookings"` worksheet, enter a formula in cell `M10` that sums the `"Total"` sales for groups that have `12` or more people. The formula should automatically update if the row order changes.
   - **Jawaban:** Di sheet **`Summer Bookings`**, klik sel **`M10`** → ketik **`=SUMIF(G8:G25, ">=12", I8:I25)`** *(atau `=SUMIF(Summer[Group Size], ">=12", Summer[Total])` — wajib **`SUMIF`**, bukan `SUM`!)* → **`Enter`**.

3. **Task 3:** On the `"Summer Bookings"` worksheet, enter a formula in cell `C8` that displays the `"Lastname"` and `"Firstname"` fields separated by a comma and space. *(Example: `Campbell, David`)*
   - **Jawaban:** Di sheet **`Summer Bookings`**, klik sel **`C8`** → ketik **`=CONCAT(E8, ", ", D8)`** *(atau `=CONCAT([@Lastname], ", ", [@Firstname])` — wajib ada koma **dan spasi** `", "`)* → **`Enter`** *(pastikan baris `C8:C25` terisi semua)*.

4. **Task 4:** On the `"Spring Bookings"` worksheet, remove the table functionality from the table. Retain the cell formatting and location of the data.
   - **Jawaban:** Pindah ke sheet **`Spring Bookings`** → klik dalam tabel → **`Table Design > Convert to Range`** → **Yes**.

5. **Task 5:** On the `"Spring Bookings"` worksheet, insert the page number in the center of the footer, using the format `Page 1 of ?` (`Page [Page Number] of [Number of Pages]`).
   - **Jawaban:** Di sheet **`Spring Bookings`**, buka **`Page Layout > klik panah kecil di pojok kanan bawah grup Page Setup > tab Header/Footer`** → di dropdown *Footer:* pilih **`Page 1 of ?`** → **OK**.

---

## Project 3 of 7 — Farmers Market (5 Task)
*You are creating a report which shows the products sold during the season.*

1. **Task 1:** On the `"Summer Sales"` worksheet, use the data in the `"Products"` and `"Total"` columns only to create a **3-D Pie** chart. Position the new chart to the right of the column charts.
   - **Jawaban:** Buka sheet **`Summer Sales`** → blok `B8:B14` (`Products`), tahan **`Ctrl`**, blok `F8:F14` (`Total`) → **`Insert > Pie > 3-D Pie`** → geser chart baru ke sebelah kanan column charts.

2. **Task 2:** On the `"Summer Sales"` worksheet, add the `"Total"` values for the three product groups to the `"Top Sellers"` chart. Do not change the chart type.
   - **Jawaban:** Di sheet **`Summer Sales`**, klik chart **`Top Sellers`** → **`Chart Design > Select Data > Add`** → *Series name:* klik **`F8`** → hapus isi *Series values:* lalu blok **`F12:F14`** *(hanya 3 produk terbawah!)* → **OK** → **OK**.

3. **Task 3:** On the `"Spring Sales"` worksheet, add the title `"New Products"` to the column chart. Label the vertical axis `"Gross Sales"` and the horizontal axis `"Months"`.
   - **Jawaban:** Buka sheet **`Spring Sales`** → klik column chart → klik tombol **`+`** → centang **`Chart Title`** dan **`Axis Titles`** → isi judul atas: **`New Products`**, label sumbu vertikal (kiri): **`Gross Sales`**, label sumbu horizontal (bawah): **`Months`**.

4. **Task 4:** On the `"Spring Sales"` worksheet, apply **Style 3** and **Monochromatic Palette 2** *(the second palette in the Monochromatic section)* to the 3-D Pie chart.
   - **Jawaban:** Di sheet **`Spring Sales`**, klik 3-D Pie chart → **`Chart Design`** → pilih **`Style 3`** → **`Change Colors`** → pilih baris ke-2 bagian *Monochromatic* (**`Monochromatic Palette 2`**).

5. **Task 5:** On the `"Summer Sales"` worksheet, switch the rows with the columns on the first column chart.
   - **Jawaban:** Buka sheet **`Summer Sales`** → klik column chart pertama (paling kiri) → **`Chart Design > Switch Row/Column`**.

---

## Project 4 of 7 — Tree Inventory (4 Task)
*You are updating the inventory worksheet for a local tree farm.*

1. **Task 1:** Change the margins to `1.0"` (`2.54 cm`) on the top and bottom, `0.75"` (`1.90 cm`) on the left and right, with a `0.5"` (`1.27 cm`) header and footer.
   - **Jawaban:** **`Page Layout > Margins > Custom Margins...`** → Top & Bottom: **`1`** *(atau `2.54` jika satuan cm)*, Left & Right: **`0.75`** *(atau `1.9`)*, Header & Footer: **`0.5`** *(atau `1.27`)* → **OK**.

2. **Task 2:** On the `"Tree Inventory"` worksheet, hide row `8`.
   - **Jawaban:** Klik kanan angka baris **`8`** → **`Hide`**.

3. **Task 3:** Configure the worksheet so that row `9` and the WordArt/banner remain visible as you scroll vertically.
   - **Jawaban:** Klik angka baris **`10`** *(tepat di bawah baris 9)* → **`View > Freeze Panes > Freeze Panes`**.

4. **Task 4:** Check the spreadsheet for accessibility problems. Correct the error that is reported in the **Warnings** section.
   - **Jawaban:** **`Review > Check Accessibility`** → buka **`Warnings > Merged Cells`** → klik panah pada `A8:F8` → **`Unmerge`**. *(Jika di Excel versi baru Warning tidak muncul karena baris 8 tersembunyi: ketik **`A8:F8`** di Name Box → `Enter` → **`Home > Merge & Center > Unmerge Cells`**).*

---

## Project 5 of 7 — City Sports (4 Task)
*You are analyzing enrollment data.*

1. **Task 1:** On the `"Adult Program"` worksheet, in cell `H11`, insert a **Column** sparkline that charts the `"Basketball"` enrollment for Years 1–5.
   - **Jawaban:** Buka sheet **`Adult Program`** → klik sel **`H11`** → **`Insert > Sparklines > Column`** → *Data Range:* **`B11:F11`** *(Years 1–5 saja, jangan ikutkan `Total` `G11`!)* → **OK**.

2. **Task 2:** On the `"Youth Program"` worksheet, create a table from the cell range `A9:G19`. Include row `9` as headers.
   - **Jawaban:** Buka sheet **`Youth Program`** → blok **`A9:G19`** → tekan **`Ctrl + T`** → pastikan *My table has headers* tercentang → **OK**.

3. **Task 3:** Unhide the `"Summary"` worksheet.
   - **Jawaban:** Klik kanan tab sheet mana saja di bawah → **`Unhide...`** → pilih **`Summary`** → **OK**.

4. **Task 4:** On the `"Adult Program"` worksheet, add the Alternative Text Title `"Adult Enrollment"` to the table.
   - **Jawaban:** Buka sheet **`Adult Program`** → klik kanan sembarang sel di dalam tabel → **`Table > Alternative Text...`** → isi kotak **`Title:`** dengan **`Adult Enrollment`** → **OK**.

---

## Project 6 of 7 — Donor List (5 Task)
*You are updating a workbook containing lists of donors.*

1. **Task 1:** Beginning at cell `A5` of the `"$5,000 Donors"` worksheet, import the data from the tab-delimited source file, `Contributors.txt`, located in the Documents folder. *(Accept all defaults.)*
   - **Jawaban:** Buka sheet **`$5,000 Donors`**, klik sel **`A5`** → **`Data > From Text/CSV`** → pilih `Contributors.txt` → klik panah kecil **`Load > Load To...`** → pilih **`Existing worksheet` (`=$A$5`)** → **OK**.

2. **Task 2:** Navigate to the range named `"Oregon"`, and remove the contents of the selected cells.
   - **Jawaban:** Klik **Name Box** (pojok kiri atas) → pilih **`Oregon`** → tekan tombol **`Delete`** di keyboard *(Clear Contents)*.

3. **Task 3:** Add a new worksheet named `"$1,000 Donors"` to the workbook.
   - **Jawaban:** Klik tombol **`+`** di sebelah tab sheet bawah → klik 2× nama sheet baru → ketik **`$1,000 Donors`** → **`Enter`**.

4. **Task 4:** On the `"$5,000 Donors"` worksheet, hyperlink cell `C3` to the email address `"john@bellowscollege.com"`.
   - **Jawaban:** Buka sheet **`$5,000 Donors`**, klik sel **`C3`** → **`Ctrl + K`** → pilih **`E-mail Address`** → masukkan **`john@bellowscollege.com`** → **OK**.

5. **Task 5:** Arrange the worksheets so that `"$5,000 Donors"` is first.
   - **Jawaban:** Klik dan tahan (*drag*) tab **`$5,000 Donors`** ke urutan paling kiri.

---

## Project 7 of 7 — Car Inventory (5 Task)
*You are preparing an inventory list for a big annual sale.*

1. **Task 1:** Configure the `"Car Inventory"` worksheet so the column headings in row `9` appear on all printed pages.
   - **Jawaban:** **`Page Layout > Print Titles`** → klik kotak *Rows to repeat at top:* → klik baris `9` (**`$9:$9`**) → **OK**.

2. **Task 2:** Simultaneously replace all instances of the text `"Pickup"` with the text `"Truck"`.
   - **Jawaban:** **`Ctrl + H`** → *Find what:* **`Pickup`** → *Replace with:* **`Truck`** → **`Replace All`** → **OK** → **Close**.

3. **Task 3:** The `"Discounted Price"` is `95` percent of the `"Price"`. Enter a formula in cells `J10:J40` that calculates the `"Discounted Price"` for each car.
   - **Jawaban:** Klik sel **`J10`** → ketik **`=G10*95%`** *(atau `=G10*0.95` — jangan lupa `%` atau `0.`!)* → **`Enter`** → tarik/AutoFill sampai **`J40`**.

4. **Task 4:** Modify the cell formatting of cell `J9` to display the text on two lines.
   - **Jawaban:** Klik sel **`J9`** → **`Home > Wrap Text`**.

5. **Task 5:** Apply the **Rose, Table Style Light 17** (`Table Style Light 17`) table style to the `"Inventory"` table.
   - **Jawaban:** Klik sembarang sel di dalam tabel `Inventory` (`A9:H40`) → **`Table Design > Table Styles`** → bagian *Light*, pilih **`Rose, Table Style Light 17`**.
