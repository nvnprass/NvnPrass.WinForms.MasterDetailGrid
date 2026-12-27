<img width="1280" height="652" alt="Form1 2026-12-26 00-40-23 (1)" src="https://github.com/user-attachments/assets/d1fb460c-0cc1-4f93-915f-8828a8bb142d" />

# NvnPrass.WinForms.MasterDetailGrid

> Reusable, schema-independent collapsible master-detail `DataGridView` control for WinForms (.NET / VB.NET) with inline per-column filtering, card-style detail rendering, sorting, column hiding, custom alignments, and clipboard helpers.

[Bahasa Indonesia](#bahasa-indonesia) · [English](#english)

---

## Bahasa Indonesia

### Tentang Kontrol Ini

`NvnPrass.WinForms.MasterDetailGrid` adalah kontrol `UserControl` WinForms untuk menampilkan data **Header–Detail** dalam satu `DataGridView`. Cocok untuk aplikasi desktop berbasis transaksi (misalnya faktur, PO, atau penjualan) tanpa harus menumpuk banyak grid di satu form.

Data tidak di-bind lewat `DataSource` bawaan, melainkan melalui method `SetData(headerTable, detailTable)` yang menghubungkan kedua `DataTable` berdasarkan kolom kunci (`HeaderKeyColumn` dan `DetailKeyColumn`). Kolom kunci relasi (seperti `TransaksiId` atau `DetailId`) tetap bisa dipakai untuk pencocokan data sambil disembunyikan dari tampilan UI.

### Fitur Utama

- **Expand / Collapse di tempat:** Klik tombol `+`/`-` di kolom paling kiri, tekan `Space`/`Enter`, atau lewat klik kanan pada baris.
- **Tampilan Detail Model Kartu:** Menampilkan header kolom detail, daftar item, serta footer jumlah baris lengkap dengan badge total.
- **Sembunyikan Kolom Relasi/ID:** `HiddenHeaderColumns` dan `HiddenDetailColumns` menyembunyikan kolom ID/FK dari grid, filter, dan kartu detail tanpa memutus lookup relasi.
- **Alignment Fleksibel:** Atur perataan isi kolom Header (`HeaderValueAlignments` & `DefaultHeaderValueAlignment`) dan header kolom Detail (`DetailHeaderAlignments` & `DefaultDetailHeaderAlignment`) dengan enum `ColumnAlign` (`Left`, `Center`, `Right`).
- **Filter per Kolom (Inline):** Bisa dimunculkan atau disembunyikan lewat klik kanan pada header kolom. Mendukung pencarian hingga ke data detail, tombol reset cepat, dan indikator jumlah data (`visible / total`).
- **Sorting Kolom:** Klik header kolom utama untuk mengurutkan data naik/turun (ASC/DESC).
- **Format Otomatis (`id-ID`):** Format otomatis untuk kolom tanggal (`dd/MM/yyyy`), nominal/mata uang (`N0`), dan angka bulat (`Qty`).
- **Menu Klik Kanan (Clipboard):** Salin nilai satu sel atau satu baris penuh (Header maupun Detail) dalam format tab-delimited.

### Instalasi

Install paket lewat NuGet Package Manager di Visual Studio atau jalankan di terminal:

```powershell
dotnet add package NvnPrass.WinForms.MasterDetailGrid
```

### Cara Penggunaan (Step-by-Step)

1. **Tambahkan kontrol ke Form**  
   Drag `MasterDetailGridControl` ke form (atau buat lewat kode), misalnya dengan nama `MasterDetailGridControl1`.
2. **Siapkan `DataTable` Header dan Detail**  
   Pastikan kedua tabel punya kolom kunci relasi yang cocok (misalnya `TransaksiId`).
3. **Sembunyikan kolom ID & atur alignment**  
   Isi `HiddenHeaderColumns`, `HiddenDetailColumns`, serta dictionary alignment bila diperlukan.
4. **Panggil `SetData`**  
   Kirimkan `DataTable` Header dan Detail ke kontrol untuk menampilkan data.

### Contoh Implementasi (VB.NET + SQL Server)

```vb
Option Strict On
Imports System.Data
Imports System.Data.SqlClient
Imports NvnPrass.WinForms.MasterDetailGrid

Public Class Form1
    Private Const ConnStr As String =
        "Server=.\SQLEXPRESS;Database=MasterDetailDemo;Trusted_Connection=True;TrustServerCertificate=True;"

    Private Sub Form1_Load(sender As Object, e As EventArgs) Handles MyBase.Load
        Dim ds As New DataSet("TransaksiDs")

        Using conn As New SqlConnection(ConnStr)
            Using daHeader As New SqlDataAdapter(
                "SELECT " &
                "    TransaksiId, " &
                "    NoInvoice, " &
                "    TanggalTransaksi, " &
                "    Kasir, " &
                "    MetodeBayar, " &
                "    Subtotal, " &
                "    Diskon, " &
                "    Pajak, " &
                "    TotalBayar, " &
                "    StatusTransaksi " &
                "FROM dbo.TransaksiHeader " &
                "ORDER BY TanggalTransaksi DESC", conn)
                daHeader.Fill(ds, "Header")
            End Using

            Using daDetail As New SqlDataAdapter(
                "SELECT " &
                "    DetailId, " &
                "    TransaksiId, " &
                "    ProdukId, " &
                "    Qty, " &
                "    HargaSatuan, " &
                "    DiskonItem, " &
                "    SubtotalItem " &
                "FROM dbo.TransaksiDetail " &
                "ORDER BY DetailId", conn)
                daDetail.Fill(ds, "Detail")
            End Using
        End Using

        With MasterDetailGridControl1
            .HeaderKeyColumn = "TransaksiId"
            .DetailKeyColumn = "TransaksiId"

            .HiddenHeaderColumns.Clear()
            .HiddenHeaderColumns.Add("TransaksiId")

            .HiddenDetailColumns.Clear()
            .HiddenDetailColumns.UnionWith({"TransaksiId", "DetailId"})

            .DefaultHeaderValueAlignment = MasterDetailGridControl.ColumnAlign.Left
            .DefaultDetailHeaderAlignment = MasterDetailGridControl.ColumnAlign.Left
            .HeaderValueAlignments("TanggalTransaksi") = MasterDetailGridControl.ColumnAlign.Center
            .HeaderValueAlignments("TotalBayar") = MasterDetailGridControl.ColumnAlign.Right
            .DetailHeaderAlignments("Qty") = MasterDetailGridControl.ColumnAlign.Right
            .DetailHeaderAlignments("SubtotalItem") = MasterDetailGridControl.ColumnAlign.Right

            .DateColumns.Add("TanggalTransaksi")
            .CurrencyColumns.UnionWith({
                "Subtotal", "Diskon", "Pajak", "TotalBayar",
                "HargaSatuan", "DiskonItem", "SubtotalItem"
            })
            .IntegerColumns.Add("Qty")

            .FilterVisibleByDefault = False
            .DetailFooterFormat = "{0} baris rincian"
            .EmptyDetailText = "Tidak ada data rincian."
            .SetData(ds.Tables("Header"), ds.Tables("Detail"))
        End With
    End Sub
End Class
```

### Referensi Properti

| Properti                       | Tipe                                 | Default                                                                   | Fungsi                                                                                        |
| :----------------------------- | :----------------------------------- | :------------------------------------------------------------------------ | :-------------------------------------------------------------------------------------------- |
| `HeaderKeyColumn`              | `String`                             | `"Transaksi_No"`                                                          | Nama kolom kunci utama pada tabel Header.                                                     |
| `DetailKeyColumn`              | `String`                             | `"Transaksi_No"`                                                          | Nama kolom relasi pada tabel Detail untuk dicocokkan dengan Header.                           |
| `HiddenHeaderColumns`          | `HashSet(Of String)`                 | Kosong                                                                    | Daftar kolom Header yang disembunyikan dari UI (tetap dipakai untuk lookup relasi).           |
| `HiddenDetailColumns`          | `HashSet(Of String)`                 | Kosong                                                                    | Daftar kolom Detail yang disembunyikan dari kartu Detail (tetap dipakai untuk lookup relasi). |
| `DefaultHeaderValueAlignment`  | `ColumnAlign`                        | `Left`                                                                    | Alignment default isi data Header (`Left`, `Center`, `Right`).                                |
| `DefaultDetailHeaderAlignment` | `ColumnAlign`                        | `Left`                                                                    | Alignment default header kolom Detail (`Left`, `Center`, `Right`).                            |
| `HeaderValueAlignments`        | `Dictionary(Of String, ColumnAlign)` | Kosong                                                                    | Override alignment isi data Header per nama kolom.                                            |
| `DetailHeaderAlignments`       | `Dictionary(Of String, ColumnAlign)` | Kosong                                                                    | Override alignment header kolom Detail per nama kolom.                                        |
| `ColumnHeaderForeColor`        | `Color`                              | Warna tema                                                                | Warna teks pada header kolom utama.                                                           |
| `HeaderValueForeColor`         | `Color`                              | `Color.FromArgb(30, 41, 59)`                                              | Warna teks pada baris data Header.                                                            |
| `DetailHeaderForeColor`        | `Color`                              | `Color.FromArgb(55, 48, 163)`                                             | Warna teks header kolom pada kartu Detail.                                                    |
| `DetailCardBackColor`          | `Color`                              | `Color.White`                                                             | Warna background kartu Detail.                                                                |
| `DetailFooterFormat`           | `String`                             | `"{0} baris rincian"`                                                     | Format teks footer jumlah baris pada kartu Detail.                                            |
| `EmptyDetailText`              | `String`                             | `"Tidak ada data rincian."`                                               | Teks yang tampil jika baris Header tidak punya data Detail.                                   |
| `FilterVisibleByDefault`       | `Boolean`                            | `False`                                                                   | Menampilkan bar filter secara otomatis saat form pertama kali dibuka.                         |
| `DateColumns`                  | `HashSet(Of String)`                 | `{"Transaksi_Date"}`                                                      | Daftar nama kolom yang diformat sebagai tanggal (`dd/MM/yyyy`).                               |
| `CurrencyColumns`              | `HashSet(Of String)`                 | `{"Amount", "PPN", "Total_Amount", "Harga_Satuan", "Diskon", "Subtotal"}` | Daftar nama kolom yang diformat rata kanan sebagai nominal (`N0`).                            |
| `IntegerColumns`               | `HashSet(Of String)`                 | `{"Qty"}`                                                                 | Daftar nama kolom yang diformat rata kanan sebagai angka bulat (`N0`).                        |

---

## English

### Overview

`NvnPrass.WinForms.MasterDetailGrid` is a WinForms `UserControl` for displaying **Header–Detail** data inside a single `DataGridView`. It is designed for transactional desktop apps (e.g., invoices, purchase orders, sales) without stacking multiple child grids on a form.

Instead of binding via `DataSource`, pass both tables to `SetData(headerTable, detailTable)` and link them with `HeaderKeyColumn` and `DetailKeyColumn`. Relationship keys (such as `TransaksiId` or `DetailId`) can remain in the tables for lookups while being hidden from the UI.

### Key Features

- **In-place Expand / Collapse:** Click the `+`/`-` button in the first column, press `Space`/`Enter`, or use the row context menu.
- **Card-style Detail View:** Renders detail column headers, item rows, and a footer bar with an item count badge.
- **Column Hiding:** `HiddenHeaderColumns` and `HiddenDetailColumns` hide key/ID columns from the grid, filters, and detail cards without breaking lookups.
- **Flexible Alignment:** Configure Header cell alignment (`HeaderValueAlignments` & `DefaultHeaderValueAlignment`) and Detail header alignment (`DetailHeaderAlignments` & `DefaultDetailHeaderAlignment`) using `ColumnAlign` (`Left`, `Center`, `Right`).
- **Inline Per-column Filtering:** Toggle visibility via the header context menu. Supports optional search across detail rows, quick clear button, and a `visible / total` summary badge.
- **Programmatic Sorting:** Click any header column to sort ascending or descending.
- **Automatic Formatting (`id-ID`):** Built-in formatting for dates (`dd/MM/yyyy`), currency (`N0`), and integer quantities.
- **Clipboard Context Menu:** Copy a single cell or an entire row (Header or Detail) as tab-delimited text.

### Installation

Install via Visual Studio **Manage NuGet Packages** or CLI:

```powershell
dotnet add package NvnPrass.WinForms.MasterDetailGrid
```

### Quick Start

1. **Add the control to your Form**  
   Drop `MasterDetailGridControl` onto your form (e.g., `MasterDetailGridControl1`).
2. **Prepare Header and Detail `DataTable`s**  
   Ensure both tables share a matching key column (e.g., `TransaksiId`).
3. **Hide ID columns & configure alignment**  
   Populate `HiddenHeaderColumns`, `HiddenDetailColumns`, and alignment dictionaries as needed.
4. **Call `SetData`**  
   Pass both `DataTable`s into `SetData(headerTable, detailTable)`.

### Example (VB.NET + SQL Server)

```vb
Option Strict On
Imports System.Data
Imports System.Data.SqlClient
Imports NvnPrass.WinForms.MasterDetailGrid

Public Class Form1
    Private Const ConnStr As String =
        "Server=.\SQLEXPRESS;Database=MasterDetailDemo;Trusted_Connection=True;TrustServerCertificate=True;"

    Private Sub Form1_Load(sender As Object, e As EventArgs) Handles MyBase.Load
        Dim ds As New DataSet("TransaksiDs")

        Using conn As New SqlConnection(ConnStr)
            Using daHeader As New SqlDataAdapter(
                "SELECT " &
                "    TransaksiId, " &
                "    NoInvoice, " &
                "    TanggalTransaksi, " &
                "    Kasir, " &
                "    MetodeBayar, " &
                "    Subtotal, " &
                "    Diskon, " &
                "    Pajak, " &
                "    TotalBayar, " &
                "    StatusTransaksi " &
                "FROM dbo.TransaksiHeader " &
                "ORDER BY TanggalTransaksi DESC", conn)
                daHeader.Fill(ds, "Header")
            End Using

            Using daDetail As New SqlDataAdapter(
                "SELECT " &
                "    DetailId, " &
                "    TransaksiId, " &
                "    ProdukId, " &
                "    Qty, " &
                "    HargaSatuan, " &
                "    DiskonItem, " &
                "    SubtotalItem " &
                "FROM dbo.TransaksiDetail " &
                "ORDER BY DetailId", conn)
                daDetail.Fill(ds, "Detail")
            End Using
        End Using

        With MasterDetailGridControl1
            .HeaderKeyColumn = "TransaksiId"
            .DetailKeyColumn = "TransaksiId"

            .HiddenHeaderColumns.Clear()
            .HiddenHeaderColumns.Add("TransaksiId")

            .HiddenDetailColumns.Clear()
            .HiddenDetailColumns.UnionWith({"TransaksiId", "DetailId"})

            .DefaultHeaderValueAlignment = MasterDetailGridControl.ColumnAlign.Left
            .DefaultDetailHeaderAlignment = MasterDetailGridControl.ColumnAlign.Left
            .HeaderValueAlignments("TanggalTransaksi") = MasterDetailGridControl.ColumnAlign.Center
            .HeaderValueAlignments("TotalBayar") = MasterDetailGridControl.ColumnAlign.Right
            .DetailHeaderAlignments("Qty") = MasterDetailGridControl.ColumnAlign.Right
            .DetailHeaderAlignments("SubtotalItem") = MasterDetailGridControl.ColumnAlign.Right

            .DateColumns.Add("TanggalTransaksi")
            .CurrencyColumns.UnionWith({
                "Subtotal", "Diskon", "Pajak", "TotalBayar",
                "HargaSatuan", "DiskonItem", "SubtotalItem"
            })
            .IntegerColumns.Add("Qty")

            .FilterVisibleByDefault = False
            .DetailFooterFormat = "{0} detail row(s)"
            .EmptyDetailText = "No detail records found."
            .SetData(ds.Tables("Header"), ds.Tables("Detail"))
        End With
    End Sub
End Class
```

### Property Reference

| Property                       | Type                                 | Default                                                                   | Description                                                                    |
| :----------------------------- | :----------------------------------- | :------------------------------------------------------------------------ | :----------------------------------------------------------------------------- |
| `HeaderKeyColumn`              | `String`                             | `"Transaksi_No"`                                                          | Primary key column name in the Header table.                                   |
| `DetailKeyColumn`              | `String`                             | `"Transaksi_No"`                                                          | Foreign key column name in the Detail table used to match Header rows.         |
| `HiddenHeaderColumns`          | `HashSet(Of String)`                 | Empty                                                                     | Header columns hidden from the UI (still used for relationship lookups).       |
| `HiddenDetailColumns`          | `HashSet(Of String)`                 | Empty                                                                     | Detail columns hidden from Detail cards (still used for relationship lookups). |
| `DefaultHeaderValueAlignment`  | `ColumnAlign`                        | `Left`                                                                    | Default alignment for Header values (`Left`, `Center`, `Right`).               |
| `DefaultDetailHeaderAlignment` | `ColumnAlign`                        | `Left`                                                                    | Default alignment for Detail column headers (`Left`, `Center`, `Right`).       |
| `HeaderValueAlignments`        | `Dictionary(Of String, ColumnAlign)` | Empty                                                                     | Per-column alignment override for Header values.                               |
| `DetailHeaderAlignments`       | `Dictionary(Of String, ColumnAlign)` | Empty                                                                     | Per-column alignment override for Detail column headers.                       |
| `ColumnHeaderForeColor`        | `Color`                              | Theme color                                                               | Text color for the main column headers.                                        |
| `HeaderValueForeColor`         | `Color`                              | `Color.FromArgb(30, 41, 59)`                                              | Text color for Header row values.                                              |
| `DetailHeaderForeColor`        | `Color`                              | `Color.FromArgb(55, 48, 163)`                                             | Text color for Detail card column headers.                                     |
| `DetailCardBackColor`          | `Color`                              | `Color.White`                                                             | Background color for Detail cards.                                             |
| `DetailFooterFormat`           | `String`                             | `"{0} baris rincian"`                                                     | Format string for the Detail card footer count.                                |
| `EmptyDetailText`              | `String`                             | `"Tidak ada data rincian."`                                               | Text shown when a Header row has no Detail records.                            |
| `FilterVisibleByDefault`       | `Boolean`                            | `False`                                                                   | Shows the inline filter bar automatically when the form loads.                 |
| `DateColumns`                  | `HashSet(Of String)`                 | `{"Transaksi_Date"}`                                                      | Columns formatted as dates (`dd/MM/yyyy`).                                     |
| `CurrencyColumns`              | `HashSet(Of String)`                 | `{"Amount", "PPN", "Total_Amount", "Harga_Satuan", "Diskon", "Subtotal"}` | Right-aligned columns formatted as currency/numbers (`N0`).                    |
| `IntegerColumns`               | `HashSet(Of String)`                 | `{"Qty"}`                                                                 | Right-aligned columns formatted as integers (`N0`).                            |

## License

Released under the MIT License.
