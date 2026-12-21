# Tutorial Lengkap Step-by-Step: 7 Project Simulasi Certiport MOS Excel

Gunakan panduan ini jika Anda masih bingung letak menu atau cara kliknya di Microsoft Excel. Kerjakan satu file satu per satu, tekan **`Ctrl + S`** setelah selesai 1 file, lalu tutup Excel sebelum lanjut ke file berikutnya.

---

## Project 1 of 7: `Project_1_TailspinToys.xlsx` (7 Task)

### Task 1 — Membuat baris tabel berwarna selang-seling (*Banded Rows*)
1. Pastikan Anda berada di sheet **`Customers`**.
2. Klik **sembarang 1 sel** di dalam tabel (misalnya sel `A2`).
3. Di bagian paling atas Excel, akan muncul tab hijau/tambahan bernama **`Table Design`** (atau *Design* di bawah *Table Tools*). Klik tab tersebut.
4. Di grup **Table Style Options**, centang kotak **`Banded Rows`**.
5. *Hasil:* Baris tabel langsung berwarna selang-seling otomatis.

### Task 2 — Mengurutkan data 3 tingkat (*Multi-level Sort*)
1. Masih di sheet **`Customers`**, klik **1 sel** di dalam tabel.
2. Buka tab **`Data`** → klik tombol **`Sort`** (ikon `A-Z` dengan kotak dialog, di grup *Sort & Filter*).
3. Atur **Level 1**:
   - *Sort by:* **`CountryOrRegion`**
   - *Sort On:* `Cell Values`
   - *Order:* **`Z to A`** *(kenapa Z to A? Karena kita mau **United States** di atas dan **Canada** di bawah!)*
4. Klik tombol **`Add Level`** di kiri atas dialog Sort, lalu atur **Level 2**:
   - *Then by:* **`StateOrProvince`**
   - *Order:* **`A to Z`**
5. Klik **`Add Level`** lagi, lalu atur **Level 3**:
   - *Then by:* **`PostalCode`**
   - *Order:* **`A to Z`** *(atau `Smallest to Largest`)*
6. Klik **`OK`**.

### Task 3 — Menghitung rata-rata usia di sel `N2`
1. Masih di sheet **`Customers`**, klik sel **`N2`**.
2. Ketik **`=AVERAGE(`**
3. Arahkan mouse ke kolom `K` (`CurrentAge`), blok dari **`K2`** sampai baris terakhir **`K31`** (atau klik judul kolomnya jika pakai nama tabel, sehingga muncul `=AVERAGE(CustomersTable[CurrentAge])`).
4. Tutup kurung **`)`** lalu tekan **`Enter`**.

### Task 4 — Format kolom `Weight` menjadi 3 angka di belakang koma
1. Pindah ke sheet **`Products`** (klik tab di bawah).
2. Blok semua angka di kolom **`Weight`**, yaitu **`E2:E15`**.
3. Tekan **`Ctrl + 1`** di keyboard untuk membuka *Format Cells*.
4. Di tab *Number*, pilih kategori **`Number`**.
5. Pada kotak **`Decimal places:`**, ubah menjadi **`3`**.
6. Klik **`OK`**.

### Task 5 — Warnai otomatis nilai di atas rata-rata (*Above Average*)
1. Pindah ke sheet **`Orders`**.
2. Blok semua angka di kolom **`OrderTotal`**, yaitu **`G2:G25`**.
3. Buka tab **`Home`** → klik **`Conditional Formatting`** → arahkan ke **`Top/Bottom Rules`** → klik **`Above Average...`**.
4. Pada kotak pilihan warna (*with*), pastikan terpilih **`Green Fill with Dark Green Text`**.
5. Klik **`OK`**.

### Task 6 — Cari nilai `OrderTotal` tertinggi di sel `J2`
1. Masih di sheet **`Orders`**, klik sel **`J2`**.
2. Ketik **`=MAX(G2:G25)`** (atau `=MAX(Orders[OrderTotal])`) lalu tekan **`Enter`**.

### Task 7 — Hapus data ganda berdasarkan `CustomerID` saja
1. Pindah ke sheet **`Customers by Order`**.
2. Klik **1 sel** di dalam tabel.
3. Buka tab **`Data`** → klik **`Remove Duplicates`** (di grup *Data Tools*).
4. **PENTING:** Klik tombol **`Unselect All`** terlebih dahulu agar semua centang hilang.
5. Centang **HANYA** kotak **`CustomerID`**.
6. Klik **`OK`** → muncul info jumlah duplikat yang dihapus → klik **`OK`**.

> Tekan **`Ctrl + S`** lalu tutup `Project_1_TailspinToys.xlsx`.

---

## Project 2 of 7: `Project_2_BikeTours.xlsx` (5 Task)

> **Ingat:** Task 1–3 dikerjakan di sheet **`Summer Bookings`**, sedangkan Task 4–5 di sheet **`Spring Bookings`**. Jangan tertukar!

### Task 1 — Hitung jumlah grup yang pesertanya 12 orang atau lebih (`M9`)
1. Buka sheet **`Summer Bookings`**.
2. Klik sel **`M9`**.
3. Ketik: **`=COUNTIF(G8:G25, ">=12")`** *(atau klik kolom Group Size sehingga jadi `=COUNTIF(Summer[Group Size], ">=12")`)*
4. Tekan **`Enter`**. *(Jika pemisah rumus di laptop Anda pakai titik koma `;`, ganti `,` menjadi `;`).*

### Task 2 — Jumlahkan `Total` penjualan untuk grup ≥ 12 orang (`M10`)
1. Masih di sheet **`Summer Bookings`**, klik sel **`M10`**.
2. Ketik: **`=SUMIF(G8:G25, ">=12", I8:I25)`** *(atau `=SUMIF(Summer[Group Size], ">=12", Summer[Total])`)*.
3. Tekan **`Enter`**.

### Task 3 — Gabung `Lastname` dan `Firstname` di kolom `Customer` (`C8`)
1. Masih di sheet **`Summer Bookings`**, klik sel **`C8`**.
2. Ketik: **`=CONCAT(E8, ", ", D8)`** *(atau `=CONCAT([@Lastname], ", ", [@Firstname])`)*.
   - **Wajib teliti:** Pastikan ada tanda koma **dan spasi** di dalam tanda kutip `", "` agar hasilnya **`Nixon, Toby`** (bukan `Nixon,Toby`).
3. Tekan **`Enter`**. Karena ini berbentuk Table, Excel biasanya otomatis mengisi ke bawah sampai `C25` (jika belum otomatis, tarik kotak kecil di pojok kanan bawah `C8` ke `C25`).

### Task 4 — Ubah Table kembali jadi Range biasa di `Spring Bookings`
1. Pindah ke sheet **`Spring Bookings`**.
2. Klik **1 sel** di dalam tabel (misal `A8`).
3. Buka tab **`Table Design`** → di grup *Tools* (sebelah kiri), klik **`Convert to Range`**.
4. Saat muncul konfirmasi *"Do you want to convert the table to a normal range?"*, klik **`Yes`**.

### Task 5 — Tambahkan nomor halaman `Page 1 of ?` di Footer tengah
1. Masih di sheet **`Spring Bookings`**.
2. Buka tab **`Page Layout`**.
3. Klik **panah kecil di pojok kanan bawah grup `Page Setup`** untuk membuka kotak dialog *Page Setup*.
4. Klik tab **`Header/Footer`**.
5. Pada dropdown **`Footer:`**, klik lalu pilih **`Page 1 of ?`**.
6. Klik **`OK`**.

> Tekan **`Ctrl + S`** lalu tutup `Project_2_BikeTours.xlsx`.

---

## Project 3 of 7: `Project_3_FarmersMarket.xlsx` (5 Task)

### Task 1 — Buat 3-D Pie Chart (`Products` & `Total`) di `Summer Sales`
1. Buka sheet **`Summer Sales`**.
2. Blok sel **`B8:B14`** (`Products`).
3. **Tahan tombol `Ctrl`** di keyboard, lalu blok sel **`F8:F14`** (`Total`). Lepas tombol `Ctrl`.
4. Buka tab **`Insert`** → klik ikon **Pie Chart** → pilih **`3-D Pie`**.
5. Klik pinggiran kotak chart yang baru muncul, lalu geser (*drag*) ke sebelah kanan kedua grafik batang (sekitar kolom **`O16`**).

### Task 2 — Tambahkan nilai `Total` 3 produk ke chart `Top Sellers`
1. Masih di sheet **`Summer Sales`**, klik chart yang berjudul **`Top Sellers`**.
2. Buka tab **`Chart Design`** → klik **`Select Data`**.
3. Di kotak kiri (*Legend Entries (Series)*), klik tombol **`Add`**.
4. Pada kotak *Series name:*, klik sel **`F8`** (tulisan `Total`).
5. Hapus isi kotak *Series values:* (jangan sampai ada sisa `={1}`), lalu blok **`F12:F14`** *(hanya 3 baris produk terbawah: Fruits, Vegetables, Jams & Honey)*.
6. Klik **`OK`** → klik **`OK`** lagi.

### Task 3 — Ubah judul dan label sumbu pada Column Chart di `Spring Sales`
1. Pindah ke sheet **`Spring Sales`**.
2. Klik **Column Chart** (grafik batang di sebelah kiri).
3. Klik tombol **`+`** (*Chart Elements*) di pojok kanan atas chart:
   - Centang **`Chart Title`** (jika belum ada), lalu klik teks judulnya dan ketik persis: **`New Products`**
   - Centang **`Axis Titles`**.
4. Klik kotak judul sumbu kiri (vertikal) dan ketik: **`Gross Sales`**
5. Klik kotak judul sumbu bawah (horizontal) dan ketik: **`Months`**

### Task 4 — Terapkan Style 3 dan Monochromatic Palette 2 pada 3-D Pie Chart
1. Masih di sheet **`Spring Sales`**, klik **3-D Pie Chart** (di sebelah kanan).
2. Buka tab **`Chart Design`**.
3. Di galeri **Chart Styles**, arahkan kursor untuk melihat nama, lalu klik **`Style 3`**.
4. Klik tombol **`Change Colors`** → lihat bagian **Monochromatic**, pilih baris kedua (**`Monochromatic Palette 2`**).

### Task 5 — Tukar baris dan kolom (*Switch Row/Column*) di `Summer Sales`
1. Pindah lagi ke sheet **`Summer Sales`**.
2. Klik **Column Chart pertama** (yang paling kiri, berjudul *Summer Monthly Sales*).
3. Buka tab **`Chart Design`** → klik tombol **`Switch Row/Column`**.

> Tekan **`Ctrl + S`** lalu tutup `Project_3_FarmersMarket.xlsx`.

---

## Project 4 of 7: `Project_4_TreeInventory.xlsx` (4 Task)

### Task 1 — Atur Custom Margins
1. Di sheet **`Tree Inventory`**, buka tab **`Page Layout`**.
2. Klik **`Margins`** → pilih **`Custom Margins...`** di paling bawah.
3. Isi angka berikut:
   - **Top:** `1` &nbsp;|&nbsp; **Bottom:** `1`
   - **Left:** `0.75` &nbsp;|&nbsp; **Right:** `0.75`
   - **Header:** `0.5` &nbsp;|&nbsp; **Footer:** `0.5`
4. Klik **`OK`**. *(Catatan: jika Excel di laptop Anda memakai koma `,` untuk desimal, ketik `0,75` dan `0,5`).*

### Task 2 — Sembunyikan baris 8 (*Hide Row*)
1. Klik kanan pada **angka `8`** di paling kiri lembar kerja.
2. Pilih **`Hide`**.

### Task 3 — Kunci baris 1–9 saat scroll (*Freeze Panes*)
1. Agar baris 9 dan banner di atasnya tetap terlihat, klik **angka baris `10`** (tepat di bawah baris 9).
2. Buka tab **`View`** → klik **`Freeze Panes`** → pilih **`Freeze Panes`**.

### Task 4 — Perbaiki masalah Accessibility di bagian Warnings
1. Buka tab **`Review`** → klik **`Check Accessibility`**.
2. Di panel kanan (*Accessibility*), klik panah pada bagian **`Warnings`** → klik **`Merged Cells`**.
3. Klik **`A8:F8 (Tree Inventory)`**, lalu klik panah kecil di sebelah kanannya → pilih **`Unmerge`**.
4. Warning akan hilang dan panel menunjukkan *No accessibility issues found* (atau Warnings kosong).

> Tekan **`Ctrl + S`** lalu tutup `Project_4_TreeInventory.xlsx`.

---

## Project 5 of 7: `Project_5_CitySports.xlsx` (4 Task)

### Task 1 — Buat Column Sparkline di `Adult Program!H11`
1. Di sheet **`Adult Program`**, klik sel **`H11`** (sejajar dengan baris `Basketball`).
2. Buka tab **`Insert`** → di grup *Sparklines*, klik **`Column`**.
3. Pada kotak *Data Range:*, blok **`B11:F11`** *(Years 1–5 saja, **jangan** ikutkan kolom Total `G11`!)*.
4. Pastikan *Location Range:* adalah `$H$11`, lalu klik **`OK`**.

### Task 2 — Ubah range `A9:G19` di `Youth Program` menjadi Table
1. Pindah ke sheet **`Youth Program`**.
2. Blok sel **`A9:G19`**.
3. Tekan **`Ctrl + T`** (atau `Insert > Table`).
4. Pastikan kotak **`My table has headers`** tercentang → klik **`OK`**.

### Task 3 — Munculkan sheet `Summary` (*Unhide*)
1. Klik kanan pada salah satu **nama tab sheet** di bagian bawah (misalnya `Adult Program`).
2. Pilih **`Unhide...`**.
3. Pilih **`Summary`** → klik **`OK`**.

### Task 4 — Tambahkan Alt Text Title `"Adult Enrollment"` pada tabel
1. Kembali ke sheet **`Adult Program`**.
2. Klik **kanan** di sembarang sel di dalam tabel `A9:H19`.
3. Arahkan ke **`Table`** → klik **`Alternative Text...`**.
4. Pada kotak **`Title:`**, ketik persis: **`Adult Enrollment`**
5. Klik **`OK`**.

> Tekan **`Ctrl + S`** lalu tutup `Project_5_CitySports.xlsx`.

---

## Project 6 of 7: `Project_6_DonorList.xlsx` (5 Task)

### Task 1 — Import `Contributors.txt` mulai di sel `A5` sheet `$5,000 Donors`
1. Buka sheet **`$5,000 Donors`**, klik sel **`A5`**.
2. Buka tab **`Data`** → klik **`From Text/CSV`** (di grup *Get & Transform Data*).
3. Arahkan ke folder `Simulasi_7_Project_Certiport` lalu pilih **`Contributors.txt`** → klik **`Import`**.
4. Di jendela pratinjau yang muncul, **JANGAN langsung klik Load**! Klik **panah kecil di sebelah tombol `Load`** → pilih **`Load To...`**.
5. Pilih **`Existing worksheet`**, pastikan tertulis **`=$A$5`**, lalu klik **`OK`**.

### Task 2 — Lompat ke Named Range `Oregon` dan hapus isinya
1. Klik **Name Box** (kotak alamat sel di pojok kiri atas, di sebelah kiri formula bar).
2. Pilih **`Oregon`** → Excel otomatis memblok baris 27–28 di sheet `$2,500 Donors`.
3. Tekan tombol **`Delete`** di keyboard *(ini akan menghapus isinya tanpa menghapus baris)*.

### Task 3 — Tambah sheet baru bernama `"$1,000 Donors"`
1. Klik ikon **`+`** (*New sheet*) di sebelah kanan tab sheet bawah.
2. Klik 2× nama sheet baru tersebut, ketik **`$1,000 Donors`**, lalu tekan **`Enter`**.

### Task 4 — Buat Hyperlink Email di `$5,000 Donors!C3`
1. Buka sheet **`$5,000 Donors`**, klik sel **`C3`** (`John Arthur`).
2. Tekan **`Ctrl + K`** (atau `Insert > Link`).
3. Di menu sebelah kiri kotak dialog, pilih **`E-mail Address`**.
4. Di kotak *E-mail address:*, ketik **`john@bellowscollege.com`** (Excel otomatis menambah `mailto:`).
5. Klik **`OK`**.

### Task 5 — Pindahkan sheet `$5,000 Donors` ke urutan pertama
1. Klik dan tahan (*drag*) tab **`$5,000 Donors`** di bagian bawah, geser ke **paling kiri** (sebelum `$2,500 Donors`), lalu lepas.

> Tekan **`Ctrl + S`** lalu tutup `Project_6_DonorList.xlsx`.

---

## Project 7 of 7: `Project_7_CarInventory.xlsx` (5 Task)

### Task 1 — Ulangi baris 9 di setiap halaman cetak (*Print Titles*)
1. Di sheet **`Car Inventory`**, buka tab **`Page Layout`**.
2. Klik **`Print Titles`**.
3. Klik di dalam kotak **`Rows to repeat at top:`**, lalu klik angka **baris `9`** di sebelah kiri layar (sehingga muncul **`$9:$9`**).
4. Klik **`OK`**.

### Task 2 — Ganti semua kata `"Pickup"` menjadi `"Truck"`
1. Tekan **`Ctrl + H`** untuk membuka *Find and Replace*.
2. *Find what:* ketik **`Pickup`**
3. *Replace with:* ketik **`Truck`**
4. Klik **`Replace All`** → klik **`OK`** → klik **`Close`**.

### Task 3 — Hitung harga diskon 95% di `J10:J40`
1. Klik sel **`J10`**.
2. Ketik **`=G10*95%`** *(atau `=G10*0.95` — **jangan** lupa `%` atau `0.`!)* lalu tekan **`Enter`**.
3. Klik lagi sel `J10`, lalu klik **2× kotak kecil hijau** di pojok kanan bawah sel `J10` (atau tarik ke bawah) hingga terisi sampai **`J40`**. Pastikan `J10` tampil `$3,800.00`.

### Task 4 — Buat teks `J9` tampil 2 baris (*Wrap Text*)
1. Klik sel **`J9`** (`Discounted Price`).
2. Buka tab **`Home`** → klik **`Wrap Text`** (di grup *Alignment*).

### Task 5 — Terapkan `Rose, Table Style Light 17` pada tabel `Inventory`
1. Klik **1 sel** di dalam tabel `A9:H40` (misal `A10`).
2. Buka tab **`Table Design`**.
3. Buka galeri **`Table Styles`** → di kelompok **Light**, cari dan klik **`Rose, Table Style Light 17`** (arahkan kursor sebentar untuk membaca nama style-nya).

> Tekan **`Ctrl + S`** lalu tutup `Project_7_CarInventory.xlsx`.

---

## Cek Skor Akhir
Setelah semua file ditutup, klik 2× **`CEK_SKOR.bat`** di folder `Simulasi_7_Project_Certiport` untuk melihat nilai Anda (target: **1000 / 1000**)!
