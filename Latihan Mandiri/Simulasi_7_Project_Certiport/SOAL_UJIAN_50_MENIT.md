# Simulasi Ujian Certiport MOS Excel (MO-200) — Timer 50 Menit

Folder ini berisi **7 Project (35 Task)** yang meniru **100% paket ujian asli Certiport** dari video referensi Anda, lengkap dengan sistem **Cek Skor Otomatis (Skor Maksimal 1.000, Batas Lulus 700)**.

## Cara Memakai Paket Simulasi Ini
1. **Pasang Timer 50 Menit** di HP/jam Anda.
2. Kerjakan berurutan dari **`Project_1_TailspinToys.xlsx`** sampai **`Project_7_CarInventory.xlsx`** hanya dengan membaca **Soal Bahasa Inggris** di bawah ini (jangan membuka file kunci jawaban dulu).
3. Setiap selesai 1 Project, tekan **`Ctrl + S`** (*Save*) lalu tutup file Excel-nya dan lanjut ke Project berikutnya (target rata-rata: **maksimal 7 menit per Project**).
4. Setelah ke-7 file selesai disimpan dan ditutup, jalankan perintah ini di terminal / PowerShell (atau klik 2× jika Python terasosiasi) untuk melihat **Skor Certiport Anda (0–1.000)**:
   ```powershell
   python "d:\Kuliah\Sertifikasi MOS\Pelatihan\Latihan Mandiri\Simulasi_7_Project_Certiport\cek_skor.py"
   ```
5. Jika ingin **mengulang ujian dari nol (mereset semua 7 file kembali kosong/bersih)**, tutup semua Excel lalu jalankan:
   ```powershell
   python "d:\Kuliah\Sertifikasi MOS\Pelatihan\Latihan Mandiri\Simulasi_7_Project_Certiport\reset_ulang.py"
   ```

---

## Project 1 of 7: Tailspin Toys
**File:** `Project_1_TailspinToys.xlsx`
*You are evaluating customer data and order data for your online toy store.*

- **Task 1:** On the `"Customers"` worksheet, format the table so that every other row is shaded. Use a technique that automatically updates the formatting if you insert a new row.
- **Task 2:** On the `"Customers"` worksheet, sort the table to order the records by the `"CountryOrRegion"` field, with customers in the United States first and customers in Canada second. Then sort the customers in each country alphabetically (from A to Z) by the `"StateOrProvince"` field. Finally, sort the customers in each state or province in ascending order by the `"PostalCode"` field.
- **Task 3:** On the `"Customers"` worksheet, enter a formula in cell `N2` that uses an Excel function to return the average age of the customers based on the values in the `"CurrentAge"` column.
- **Task 4:** On the `"Products"` worksheet, apply a number format to display the numbers in the `"Weight"` column to three decimal places.
- **Task 5:** On the `"Orders"` worksheet, use an automatic formatting method to format cells in the `"OrderTotal"` column that contain above-average values by applying **Green Fill with Dark Green Text**. Use a technique that automatically updates the formatting if the column values change.
- **Task 6:** On the `"Orders"` worksheet, enter a formula in cell `J2` that uses an Excel function to return the `"OrderTotal"` value of the individual order that has the highest `"OrderTotal"` value.
- **Task 7:** On the `"Customers by Order"` worksheet, use an Excel data tool to remove all records with duplicate `"CustomerID"` values from the table. Do not remove any other records.

---

## Project 2 of 7: Bike Tours
**File:** `Project_2_BikeTours.xlsx`
*You are summarizing trail rides that have been booked for the next six months.*

- **Task 1:** On the `"Summer Bookings"` worksheet, enter a formula in cell `M9` that calculates the number of groups that have `12` or more people. The formula should automatically update if the table row order changes.
- **Task 2:** On the `"Summer Bookings"` worksheet, enter a formula in cell `M10` that sums the `"Total"` sales for groups that have `12` or more people. The formula should automatically update if the row order changes.
- **Task 3:** On the `"Summer Bookings"` worksheet, enter a formula in cell `C8` that displays the `"Lastname"` and `"Firstname"` fields separated by a comma and space. *(Example: `Campbell, David`)*
- **Task 4:** On the `"Spring Bookings"` worksheet, remove the table functionality from the table. Retain the cell formatting and location of the data.
- **Task 5:** On the `"Spring Bookings"` worksheet, insert the page number in the center of the footer, using the format `Page 1 of ?` (`Page [Page Number] of [Number of Pages]`).

---

## Project 3 of 7: Farmers Market
**File:** `Project_3_FarmersMarket.xlsx`
*You are creating a report which shows the products sold during the season.*

- **Task 1:** On the `"Summer Sales"` worksheet, use the data in the `"Products"` and `"Total"` columns only to create a **3-D Pie** chart. Position the new chart to the right of the column charts.
- **Task 2:** On the `"Summer Sales"` worksheet, add the `"Total"` values for the three product groups to the `"Top Sellers"` chart. Do not change the chart type.
- **Task 3:** On the `"Spring Sales"` worksheet, add the title `"New Products"` to the column chart. Label the vertical axis `"Gross Sales"` and the horizontal axis `"Months"`.
- **Task 4:** On the `"Spring Sales"` worksheet, apply **Style 3** and **Monochromatic Palette 2** *(the second palette in the Monochromatic section)* to the 3-D Pie chart.
- **Task 5:** On the `"Summer Sales"` worksheet, switch the rows with the columns on the first column chart.

---

## Project 4 of 7: Tree Inventory
**File:** `Project_4_TreeInventory.xlsx`
*You are updating the inventory worksheet for a local tree farm.*

- **Task 1:** Change the margins to `1.0"` (`2.54 cm`) on the top and bottom, `0.75"` (`1.90 cm`) on the left and right, with a `0.5"` (`1.27 cm`) header and footer.
- **Task 2:** On the `"Tree Inventory"` worksheet, hide row `8`.
- **Task 3:** Configure the worksheet so that row `9` and the WordArt/banner remain visible as you scroll vertically.
- **Task 4:** Check the spreadsheet for accessibility problems. Correct the error that is reported in the **Warnings** section.

---

## Project 5 of 7: City Sports
**File:** `Project_5_CitySports.xlsx`
*You are analyzing enrollment data.*

- **Task 1:** On the `"Adult Program"` worksheet, in cell `H11`, insert a **Column** sparkline that charts the `"Basketball"` enrollment for Years 1–5.
- **Task 2:** On the `"Youth Program"` worksheet, create a table from the cell range `A9:G19`. Include row `9` as headers.
- **Task 3:** Unhide the `"Summary"` worksheet.
- **Task 4:** On the `"Adult Program"` worksheet, add the Alternative Text Title `"Adult Enrollment"` to the table.

---

## Project 6 of 7: Donor List
**File:** `Project_6_DonorList.xlsx` *(sumber import: `Contributors.txt` di folder yang sama)*
*You are updating a workbook containing lists of donors.*

- **Task 1:** Beginning at cell `A5` of the `"$5,000 Donors"` worksheet, import the data from the tab-delimited source file, `Contributors.txt`, located in this folder. *(Accept all defaults.)*
- **Task 2:** Navigate to the range named `"Oregon"`, and remove the contents of the selected cells.
- **Task 3:** Add a new worksheet named `"$1,000 Donors"` to the workbook.
- **Task 4:** On the `"$5,000 Donors"` worksheet, hyperlink cell `C3` to the email address `"john@bellowscollege.com"`.
- **Task 5:** Arrange the worksheets so that `"$5,000 Donors"` is first.

---

## Project 7 of 7: Car Inventory
**File:** `Project_7_CarInventory.xlsx`
*You are preparing an inventory list for a big annual sale.*

- **Task 1:** Configure the `"Car Inventory"` worksheet so the column headings in row `9` appear on all printed pages.
- **Task 2:** Simultaneously replace all instances of the text `"Pickup"` with the text `"Truck"`.
- **Task 3:** The `"Discounted Price"` is `95` percent of the `"Price"`. Enter a formula in cells `J10:J40` that calculates the `"Discounted Price"` for each car.
- **Task 4:** Modify the cell formatting of cell `J9` to display the text on two lines.
- **Task 5:** Apply the **Rose, Table Style Light 17** (`Table Style Light 17`) table style to the `"Inventory"` table.
