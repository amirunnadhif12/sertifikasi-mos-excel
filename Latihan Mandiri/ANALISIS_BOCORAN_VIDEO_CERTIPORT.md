# Analisis Lengkap Video Bocoran Ujian Asli Certiport MOS Excel (7 Project / 35 Task)

Sumber video: `https://youtu.be/HXFZuVYsBdY` (*Cara Mengerjakan Soal Sertifikasi MOS* — durasi 50 menit 38 detik).

> **Temuan Penting:**
> 1. Video ini adalah **rekaman layar ujian resmi Certiport MOS Excel** (50 menit, **7 Project**, total **35 Task**).
> 2. Kabar baiknya: **file latihan `.xlsx` di folder `Part 1/` Anda ternyata berasal dari paket soal ujian ini!** Namun di `Part 1/Overview-1 sd 10.pdf` ada beberapa soal yang kurang lengkap atau sedikit berbeda nama kolom/selnya dibanding ujian asli di video. Dokumen ini merangkum **100% teks soal asli kata demi kata** dari video.
> 3. **HATI-HATI SAAT MENONTON VIDEONYA:** Orang yang mengerjakan di video tersebut melakukan **beberapa kesalahan fatal** (salah klik sheet, salah rumus sehingga muncul `Lastname,Toby` dan `$380,000.00`, serta kehabisan waktu di detik terakhir). Ikuti **Kunci Jawaban yang Benar** di dokumen ini, jangan meniru mentah-mentah klik di video.

---

## Bagian 1 — Checklist Materi yang WAJIB Anda Pelajari (Berdasarkan 35 Soal Video)

Jika waktu belajar Anda terbatas, kuasai **7 kelompok fitur Excel** ini karena **100% dari 35 soal** di video hanya berputar di materi berikut:

### Prioritas 1: Excel Table (`Format as Table` & `Table Design`) — *Muncul di 6 dari 7 Project!*
- [ ] **Membuat Table dari range tertentu:** blok range (misal `A9:G19`) → `Ctrl + T` → pastikan *My table has headers* tercentang.
- [ ] **Banded Rows (*"every other row is shaded"*):** klik tabel → `Table Design` → centang **`Banded Rows`**.
- [ ] **Mengganti Table Style:** klik tabel → `Table Design > Table Styles` → cari nama persis di tooltip (contoh: *Rose, Table Style Light 17*).
- [ ] **Ubah Table kembali ke Range biasa (*"remove table functionality, retain formatting"*):** klik tabel → `Table Design > Convert to Range` → *Yes*.
- [ ] **Menghapus data ganda (*Remove Duplicates*):** klik tabel → `Data > Remove Duplicates` → klik **`Unselect All`** dulu → centang **hanya kolom yang diminta** (contoh: `CustomerID`).
- [ ] **Multi-level Sort (3 tingkat):** `Data > Sort` → atur Level 1 (hati-hati jebakan urutan negara: *United States* dulu baru *Canada* berarti **`Z to A`**!) → klik **`Add Level`** untuk Level 2 dan Level 3.
- [ ] **Alt Text pada Table:** klik kanan tabel → `Table > Alternative Text...` → perhatikan apakah diminta mengisi kotak **`Title`** atau *Description*.

### Prioritas 2: Rumus & Fungsi Wajib — *Muncul di Project 1, 2, dan 7 (7 Soal)*
Anda **tidak perlu** menghafal ratusan rumus Excel. Di paket ujian ini yang keluar hanya **6 rumus** berikut:
- [ ] **Rata-rata:** `=AVERAGE(range)`
- [ ] **Nilai tertinggi:** `=MAX(range)`
- [ ] **Hitung jumlah baris dengan syarat (*"...12 or more..."*):** `=COUNTIF(range_kriteria, ">=12")`
- [ ] **Jumlahkan angka dengan syarat (*"sums Total for groups that have 12 or more"*):** `=SUMIF(range_kriteria, ">=12", range_yang_dijumlah)`
- [ ] **Gabung teks dengan koma & spasi (*"Campbell, David"*):** `=CONCAT(sel_lastname, ", ", sel_firstname)` *(atau pakai `&`: `=E8&", "&D8` — jangan lupa spasi setelah koma!)*.
- [ ] **Perkalian persentase (*"95 percent of the Price"*):** `=G10*95%` atau `=G10*0.95` *(lalu tarik AutoFill ke bawah)*.

### Prioritas 3: Chart & Sparklines — *Muncul di Project 3 dan 5 (6 Soal)*
- [ ] **Membuat 3-D Pie Chart dari 2 kolom terpisah:** blok kolom pertama (`Products`), tahan tombol **`Ctrl`**, blok kolom kedua (`Total`) → `Insert > Pie > 3-D Pie` → geser posisinya sesuai instruksi.
- [ ] **Menambah data series ke chart tertentu (*Select Data*):** klik chart → `Chart Design > Select Data > Add` → pilih *Series name* dan blok *Series values* **hanya untuk baris yang sedang dipakai chart tersebut** (contoh: hanya 3 baris produk di chart *Top Sellers*).
- [ ] **Chart Title & Axis Titles:** klik chart → tombol **`+`** → centang `Chart Title` & `Axis Titles` → ubah teks judul utama, sumbu vertikal (kiri), dan sumbu horizontal (bawah).
- [ ] **Chart Style & Monochromatic Color:** klik chart → `Chart Design` → pilih `Style 3` dan `Change Colors > Monochromatic Palette 2`.
- [ ] **Switch Row/Column:** klik chart → `Chart Design > Switch Row/Column`.
- [ ] **Column Sparkline di 1 sel:** klik sel tujuan (`H11`) → `Insert > Sparklines > Column` → blok data *Year 1–5* (`B11:F11`, jangan ikutkan kolom *Total*!).

### Prioritas 4: Page Setup, Print & Header/Footer — *Muncul di Project 2, 4, dan 7 (3 Soal)*
- [ ] **Custom Margins:** `Page Layout > Margins > Custom Margins` → isi angka Top, Bottom, Left, Right, Header, Footer.
- [ ] **Print Titles (*"row 9 appear on all printed pages"*):** `Page Layout > Print Titles` → klik kotak *Rows to repeat at top:* → klik baris `9` (`$9:$9`) → OK.
- [ ] **Nomor Halaman Footer `Page 1 of ?`:** `Page Layout > panah kecil sudut Page Setup > tab Header/Footer` → di dropdown *Footer:* langsung pilih **`Page 1 of ?`** (atau *Custom Footer > Center section:* `Page &[Page] of &[Pages]`) → OK.

### Prioritas 5: Mengelola Worksheet, Baris, View & Navigasi — *Muncul di Project 4, 5, 6 (6 Soal)*
- [ ] **Tambah Sheet Baru & Ganti Nama:** klik `+` → ubah nama persis sesuai soal.
- [ ] **Ubah Urutan Sheet (*"...is first"*):** drag tab sheet ke paling kiri.
- [ ] **Unhide Worksheet:** klik kanan tab sheet bawah → `Unhide...` → pilih sheet.
- [ ] **Hide Row:** klik kanan nomor baris (misal baris `8`) → `Hide`.
- [ ] **Freeze Panes (*"row 9 and WordArt remain visible as you scroll vertically"*):** klik nomor baris **tepat di bawahnya** (yaitu baris **`10`**) → `View > Freeze Panes > Freeze Panes`.
- [ ] **Lompat ke Named Range & Hapus Isi:** klik dropdown **Name Box** (kiri atas) → pilih nama range (`Oregon`) → tekan tombol **`Delete`** di keyboard (*Clear Contents*, jangan hapus barisnya!).

### Prioritas 6: Format Sel, Conditional Formatting & Find/Replace — *Muncul di Project 1 dan 7 (4 Soal)*
- [ ] **Format Angka 3 Desimal:** blok angka di kolom → `Home > Number` → atur 3 angka di belakang koma (`Ctrl + 1 > Number > Decimal places: 3`).
- [ ] **Wrap Text (*"display text on two lines"*):** klik sel (`J9`) → `Home > Wrap Text`.
- [ ] **Conditional Formatting (*Above Average*):** blok angka kolom → `Home > Conditional Formatting > Top/Bottom Rules > Above Average` → pilih warna **`Green Fill with Dark Green Text`**.
- [ ] **Find & Replace (`Ctrl + H`):** isi *Find what* (`Pickup`) dan *Replace with* (`Truck`) → klik **`Replace All`**.

### Prioritas 7: Import File Teks, Hyperlink Email & Accessibility Checker — *Muncul di Project 4 dan 6 (3 Soal)*
- [ ] **Import file `.txt` mulai di sel tertentu (`A5`):** klik `A5` → `Data > From Text/CSV` → pilih file di folder `Documents` → klik **panah kecil di tombol `Load` > `Load To...`** → pilih **`Existing worksheet`** (`=$A$5`) → OK. *(Jangan klik Load biasa karena akan masuk ke sheet baru!).*
- [ ] **Hyperlink Email:** klik sel (`C3`) → `Ctrl + K` → pilih **`E-mail Address`** di kiri → masukkan alamat email → OK.
- [ ] **Check Accessibility (Memperbaiki *Warnings*):** `Review > Check Accessibility` → buka bagian **`Warnings`** di panel kanan → klik item `Merged Cells` (`A8:F8`) → klik panah kecilnya → pilih **`Unmerge`**.

> **Trik Emas Ujian Certiport:** Semua teks bergaris bawah titik-titik di dalam soal (seperti `"john@bellowscollege.com"`, `"New Products"`, `"$1,000 Donors"`) **bisa diklik 1 kali untuk otomatis Copy**, lalu tinggal tekan **`Ctrl + V`** di Excel agar 100% bebas salah ketik!

---

## Bagian 2 — Peta File Latihan di Folder `Part 1/` Anda

Anda bisa langsung berlatih soal bocoran ini menggunakan file Excel yang **sudah ada** di folder `Part 1/` Anda:

| Urutan di Video Ujian | Nama Project di Certiport | Jumlah Task | File Latihan yang Cocok di Folder `Part 1/` Anda |
| :--- | :--- | :---: | :--- |
| **Project 1 of 7** | **Tailspin Toys** | 7 Task | `Part 1/Overview 1/Overview1.xlsx` |
| **Project 2 of 7** | **Bike Tours** | 5 Task | `Part 1/Overview 6/Overview 6.xlsx` |
| **Project 3 of 7** | **Farmers Market** | 5 Task | `Part 1/Overview 7/Overview 7.xlsx` *(2 task baru belum ada di PDF lama!)* |
| **Project 4 of 7** | **Tree Inventory** | 4 Task | Mirip `Overview 3` di `Overview-1 sd 10.pdf` *(beda detail baris & Accessibility Warning)* |
| **Project 5 of 7** | **City Sports** | 4 Task | `Part 1/Overview 5/Overview 5.xlsx` |
| **Project 6 of 7** | **Donor List** | 5 Task | `Part 1/Overview 2/Overview 2.xlsx` + `contributors.txt` |
| **Project 7 of 7** | **Car Inventory** | 5 Task | Mirip `Overview 4` di `Overview-1 sd 10.pdf` *(tema tabel Used Car Sale)* |

---

## Bagian 3 — Transkrip Lengkap 35 Soal Asli di Video + Kunci Jawaban Benar

### Project 1 of 7: Tailspin Toys (7 Task)
*Konteks: You are evaluating customer data and order data for your online toy store.*

1. **Task 1:** *On the "Customers" worksheet, format the table so that every other row is shaded. Use a technique that automatically updates the formatting if you insert a new row.*
   - **Solusi:** Klik di dalam tabel pada sheet `Customers` → tab **`Table Design`** → centang **`Banded Rows`**.
2. **Task 2:** *On the "Customers" worksheet, sort the table to order the records by the "CountryOrRegion" field, with customers in the United States first and customers in Canada second. Then sort the customers in each country alphabetically (from A to Z) by the "StateOrProvince" field. Finally, sort the customers in each state or province in ascending order by the "PostalCode" field.*
   - **Solusi:** Klik dalam tabel → **`Data > Sort`**:
     - Level 1: `CountryOrRegion` → Order: **`Z to A`** *(agar United States di atas Canada)*
     - Klik *Add Level* → Level 2: `StateOrProvince` → Order: **`A to Z`**
     - Klik *Add Level* → Level 3: `PostalCode` → Order: **`Smallest to Largest`** (atau `A to Z`) → **OK**.
3. **Task 3:** *On the "Customers" worksheet, enter a formula in cell N2 that uses an Excel function to return the average age of the customers based on the values in the "CurrentAge" column.*
   - **Solusi:** Di sel **`N2`**, ketik **`=AVERAGE(CustomersTable[CurrentAge])`** (atau blok angka di kolom `CurrentAge`, `K2:K117`).
4. **Task 4:** *On the "Products" worksheet, apply a number format to display the numbers in the "Weight" column to three decimal places.*
   - **Solusi:** Buka sheet `Products` → blok seluruh angka di kolom **`Weight`** → `Ctrl + 1 > Number > Decimal places: 3` → **OK**.
5. **Task 5:** *On the "Orders" worksheet, use an automatic formatting method to format cells in the "OrderTotal" column that contain above-average values by applying Green Fill with Dark Green Text. Use a technique that automatically updates the formatting if the column values change.*
   - **Solusi:** Buka sheet `Orders` → blok seluruh angka di kolom **`OrderTotal`** → `Home > Conditional Formatting > Top/Bottom Rules > Above Average...` → pilih **`Green Fill with Dark Green Text`** → **OK**.
6. **Task 6:** *On the "Orders" worksheet, enter a formula in cell J2 that uses an Excel function to return the "OrderTotal" value of the individual order that has the highest "OrderTotal" value.*
   - **Solusi:** Di sel **`J2`**, ketik **`=MAX(Orders[OrderTotal])`** (atau blok seluruh angka di kolom `OrderTotal`).
7. **Task 7:** *On the "Customers by Order" worksheet, use an Excel data tool to remove all records with duplicate "CustomerID" values from the table. Do not remove any other records.*
   - **Solusi:** Buka sheet `Customers by Order` → klik dalam tabel → `Data > Remove Duplicates` → klik **`Unselect All`** → centang **`CustomerID`** saja → **OK**.

---

### Project 2 of 7: Bike Tours (5 Task)
*Konteks: You are summarizing trail rides that have been booked for the next six months.*

> **Peringatan Kesalahan di Video:** Di video, peserta awalnya salah mengerjakan Task 1–3 di sheet `Spring Bookings`, memakai `=SUM` (bukan `=SUMIF`), dan salah klik judul kolom sehingga tertulis `Lastname,Toby` tanpa spasi. Jangan ditiru!

1. **Task 1:** *On the "Summer Bookings" worksheet, enter a formula in cell M9 that calculates the number of groups that have 12 or more people. The formula should automatically update if the table row order changes.*
   - **Solusi:** Pindah ke sheet **`Summer Bookings`** → klik sel **`M9`** → ketik **`=COUNTIF(Summer[Group Size], ">=12")`** (atau `=COUNTIF(G8:G25, ">=12")`).
2. **Task 2:** *On the "Summer Bookings" worksheet, enter a formula in cell M10 that sums the "Total" sales for groups that have 12 or more people. The formula should automatically update if the row order changes.*
   - **Solusi:** Di sheet **`Summer Bookings`**, klik sel **`M10`** → ketik **`=SUMIF(Summer[Group Size], ">=12", Summer[Total])`** (atau `=SUMIF(G8:G25, ">=12", I8:I25)`).
3. **Task 3:** *On the "Summer Bookings" worksheet, enter a formula in cell C8 that displays the "Lastname" and "Firstname" fields separated by a comma and space. (Example: Campbell, David)*
   - **Solusi:** Di sheet **`Summer Bookings`**, klik sel **`C8`** → ketik **`=CONCAT(E8, ", ", D8)`** atau **`=CONCAT([@Lastname], ", ", [@Firstname])`** → `Enter`. *(Pastikan hasilnya `Nixon, Toby` dengan spasi sesudah koma!).*
4. **Task 4:** *On the "Spring Bookings" worksheet, remove the table functionality from the table. Retain the cell formatting and location of the data.*
   - **Solusi:** Pindah ke sheet **`Spring Bookings`** → klik dalam tabel → `Table Design > Convert to Range` → **Yes**.
5. **Task 5:** *On the "Spring Bookings" worksheet, insert the page number in the center of the footer, using the format Page 1 of ? (Page [Page Number] of [Number of Pages]).*
   - **Solusi:** Di sheet **`Spring Bookings`** → `Page Layout > panah kecil grup Page Setup > tab Header/Footer` → pada dropdown *Footer:* pilih **`Page 1 of ?`** → **OK**.

---

### Project 3 of 7: Farmers Market (5 Task)
*Konteks: You are creating a report which shows the products sold during the season.*

1. **Task 1:** *On the "Summer Sales" worksheet, use the data in the "Products" and "Total" columns only to create a 3-D Pie chart. Position the new chart to the right of the column charts.*
   - **Solusi:** Buka sheet `Summer Sales` → blok `B8:B14` (`Products`), tahan **`Ctrl`**, blok `F8:F14` (`Total`) → `Insert > Pie > 3-D Pie` → geser chart baru ke sebelah kanan grafik batang yang sudah ada.
2. **Task 2 *(Soal Baru)*:** *On the "Summer Sales" worksheet, add the "Total" values for the three product groups to the "Top Sellers" chart. Do not change the chart type.*
   - **Solusi:** Klik chart **`Top Sellers`** (perhatikan chart ini hanya memakai 3 baris produk terbawah: `B12:E14`!) → `Chart Design > Select Data > Add`:
     - *Series name:* klik **`F8`** (`"Total"`)
     - *Series values:* blok **`F12:F14`** *(hanya 3 baris produk tersebut!)* → **OK** → **OK**.
3. **Task 3:** *On the "Spring Sales" worksheet, add the title "New Products" to the column chart. Label the vertical axis "Gross Sales" and the horizontal axis "Months".*
   - **Solusi:** Buka sheet `Spring Sales` → klik column chart → ganti judul chart menjadi **`New Products`**. Klik ikon **`+`** → centang **`Axis Titles`** → ganti judul sumbu vertikal menjadi **`Gross Sales`** dan sumbu horizontal menjadi **`Months`**.
4. **Task 4:** *On the "Spring Sales" worksheet, apply Style 3 and Monochromatic Palette 2 (the second palette in the Monochromatic section) to the 3-D Pie chart.*
   - **Solusi:** Di sheet `Spring Sales`, klik 3-D Pie chart → `Chart Design` → pilih **`Style 3`**, lalu klik **`Change Colors`** → pilih baris ke-2 di bagian Monochromatic (**`Monochromatic Palette 2`**).
5. **Task 5 *(Soal Baru)*:** *On the "Summer Sales" worksheet, switch the rows with the columns on the first column chart.*
   - **Solusi:** Kembali ke sheet `Summer Sales` → klik column chart pertama (paling kiri) → `Chart Design > Switch Row/Column`.

---

### Project 4 of 7: Tree Inventory (4 Task)
*Konteks: You are updating the inventory worksheet for a local tree farm.*

1. **Task 1:** *Change the margins to 1.0" (2.54 cm) on the top and bottom, 0.75" (1.90 cm) on the left and right, with a 0.5" (1.27 cm) header and footer.*
   - **Solusi:** `Page Layout > Margins > Custom Margins...` → Top `1`, Bottom `1`, Left `0.75`, Right `0.75`, Header `0.5`, Footer `0.5` → **OK**.
2. **Task 2:** *On the "Tree Inventory" worksheet, hide row 8.*
   - **Solusi:** Klik kanan angka baris **`8`** → **`Hide`**.
3. **Task 3:** *Configure the worksheet so that row 9 and the WordArt remain visible as you scroll vertically.*
   - **Solusi:** Klik angka baris **`10`** (tepat di bawah baris 9) → `View > Freeze Panes > Freeze Panes`.
4. **Task 4:** *Check the spreadsheet for accessibility problems. Correct the error that is reported in the Warnings section.*
   - **Solusi:** `Review > Check Accessibility` → di panel kanan bagian **`Warnings`**, buka **`Merged Cells`** → klik panah di sebelah **`A8:F8 (Tree Inventory)`** → klik **`Unmerge`**.

---

### Project 5 of 7: City Sports (4 Task)
*Konteks: You are analyzing enrollment data.*

1. **Task 1:** *On the "Adult Program" worksheet, in cell H11, insert a Column sparkline that charts the "Basketball" enrollment for Years 1-5.*
   - **Solusi:** Buka sheet `Adult Program` → klik sel **`H11`** → `Insert > Sparklines > Column` → *Data Range:* **`B11:F11`** *(Years 1–5 saja, jangan ikutkan Total)* → **OK**.
2. **Task 2:** *On the "Youth Program" worksheet, create a table from the cell range A9:G19. Include row 9 as headers.*
   - **Solusi:** Buka sheet `Youth Program` → blok **`A9:G19`** → tekan **`Ctrl + T`** → pastikan *My table has headers* aktif → **OK**.
3. **Task 3:** *Unhide the "Summary" worksheet.*
   - **Solusi:** Klik kanan tab sheet di bawah → **`Unhide...`** → pilih **`Summary`** → **OK**.
4. **Task 4:** *On the "Adult Program" worksheet, add the Alternative Text Title "Adult Enrollment" to the table.*
   - **Solusi:** Buka sheet `Adult Program` → klik kanan di dalam tabel → `Table > Alternative Text...` → isi kotak **`Title:`** dengan **`Adult Enrollment`** → **OK**.

---

### Project 6 of 7: Donor List (5 Task)
*Konteks: You are updating a workbook containing lists of donors.*

1. **Task 1:** *Beginning at cell A5 of the "$5,000 Donors" worksheet, import the data from the tab-delimited source file, Contributors.txt, located in the Documents folder. (Accept all defaults.)*
   - **Solusi:** Buka sheet `$5,000 Donors`, klik sel **`A5`** → `Data > From Text/CSV` → buka folder `Documents`, pilih `Contributors.txt` → klik panah kecil pada tombol **`Load > Load To...`** → pilih **`Existing worksheet`** (`=$A$5`) → **OK**.
2. **Task 2:** *Navigate to the range named "Oregon", and remove the contents of the selected cells.*
   - **Solusi:** Klik dropdown **Name Box** (pojok kiri atas) → pilih **`Oregon`** → tekan tombol **`Delete`** di keyboard (`Clear Contents`).
3. **Task 3:** *Add a new worksheet named "$1,000 Donors" to the workbook.*
   - **Solusi:** Klik tombol **`+`** di tab bawah → ganti namanya menjadi **`$1,000 Donors`**.
4. **Task 4:** *On the "$5,000 Donors" worksheet, hyperlink cell C3 to the email address "john@bellowscollege.com".*
   - **Solusi:** Di sheet `$5,000 Donors`, klik sel **`C3`** → tekan **`Ctrl + K`** → pilih **`E-mail Address`** → masukkan **`john@bellowscollege.com`** → **OK**.
5. **Task 5:** *Arrange the worksheets so that "$5,000 Donors" is first.*
   - **Solusi:** Geser (drag) tab **`$5,000 Donors`** ke urutan paling kiri.

---

### Project 7 of 7: Car Inventory (5 Task)
*Konteks: You are preparing an inventory list for a big annual sale.*

> **Peringatan Kesalahan di Video:** Pada Task 3, pembuat video mengetik `=G10*95` (lupa tanda `%`), sehingga harga diskon mobil `$4,000` malah melonjak jadi `$380,000`!

1. **Task 1:** *Configure the "Car Inventory" worksheet so the column headings in row 9 appear on all printed pages.*
   - **Solusi:** `Page Layout > Print Titles` → isi *Rows to repeat at top:* dengan **`$9:$9`** → **OK**.
2. **Task 2:** *Simultaneously replace all instances of the text "Pickup" with the text "Truck".*
   - **Solusi:** Tekan **`Ctrl + H`** → *Find what:* **`Pickup`**, *Replace with:* **`Truck`** → klik **`Replace All`** → **OK** → **Close**.
3. **Task 3:** *The "Discounted Price" is 95 percent of the "Price". Enter a formula in cells J10:J40 that calculates the "Discounted Price" for each car.*
   - **Solusi:** Klik sel **`J10`** → ketik **`=G10*95%`** (atau **`=G10*0.95`**) → `Enter` → AutoFill tarik ke bawah sampai **`J40`** *(pastikan baris pertama bernilai `$3,800.00`)*.
4. **Task 4:** *Modify the cell formatting of cell J9 to display the text on two lines.*
   - **Solusi:** Klik sel **`J9`** → `Home > Wrap Text`.
5. **Task 5:** *Apply the Rose, Table Style Light 17 (Table Style Light 17) table style to the "Inventory" table.*
   - **Solusi:** Klik di dalam tabel `Inventory` (`A9:H40`) → `Table Design > Table Styles` → bagian **Light**, pilih **`Rose, Table Style Light 17`**.
