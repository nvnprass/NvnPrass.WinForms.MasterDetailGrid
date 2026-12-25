
<img width="1280" height="652" alt="Form1 2026-12-26 00-40-23 (1)" src="https://github.com/user-attachments/assets/d1fb460c-0cc1-4f93-915f-8828a8bb142d" />

# NvnPrass.WinForms.MasterDetailGrid

> Reusable, schema-independent collapsible master-detail `DataGridView` control for WinForms (.NET / VB.NET) with inline per-column filtering, card-style detail rendering, sorting, and clipboard helpers.

[Bahasa Indonesia](#dokumentasi-bahasa-indonesia) · [English](#english-documentation)

---

## Dokumentasi Bahasa Indonesia

### Pendahuluan

`NvnPrass.WinForms.MasterDetailGrid` adalah kontrol `UserControl` WinForms untuk menampilkan data bertingkat (**Master–Detail**) di dalam satu `DataGridView` tanpa perlu menumpuk kontrol anak secara manual. Kontrol ini dirancang ringan, mudah dipakai ulang antar-form, dan mendukung format angka, mata uang, serta tanggal dengan kultur Indonesia (`id-ID`).

Alih-alih menggunakan properti `DataSource` standar, binding data dilakukan melalui metode `SetData(headerTable, detailTable)` dengan relasi berbasis kunci (`HeaderKeyColumn` dan `DetailKeyColumn`) serta _lookup_ `Dictionary` internal.

### Fitur Utama

- **Expand / Collapse di tempat:** Klik tombol `+`/`-` pada kolom pertama, tekan `Space`/`Enter`, atau gunakan menu klik kanan baris.
- **Kartu detail terintegrasi:** Menampilkan header rincian, baris item dengan lebar proporsional mengikuti kolom utama, serta footer jumlah baris dan _badge_ total.
- **Filter inline per kolom:** Dapat ditampilkan atau disembunyikan lewat menu klik kanan header, mendukung pencarian opsional hingga ke data detail, tombol reset cepat, dan ringkasan jumlah baris (`visible / total`).
- **Sorting terprogram:** Klik header kolom utama untuk mengurutkan naik/turun beserta indikator arah sort.
- **Aksi cepat clipboard:** Salin nilai sel atau seluruh baris (Header maupun Detail) dalam format _tab-delimited_.

### Persyaratan

- Windows Forms (`.NET` / `VB.NET` dengan `Option Strict On`).
- SQL Server (opsional, untuk skenario database seperti pada contoh implementasi).

### Instalasi

Pasang paket NuGet melalui **Manage NuGet Packages** di Visual Studio atau melalui .NET CLI:

```powershell
dotnet add package NvnPrass.WinForms.MasterDetailGrid
```

---

### Panduan Penggunaan Step-by-Step

#### 1. Tambahkan Kontrol ke Form

Tambahkan `MasterDetailGridControl` ke form (melalui Designer atau kode) dan beri nama misalnya `MasterDetailGridControl1`.

#### 2. Siapkan `DataTable` Header dan Detail

Pastikan kedua `DataTable` memiliki kolom relasi dengan nilai yang cocok (secara default `Transaksi_No`).

#### 3. Atur Properti Kunci & Format (Opsional)

Sesuaikan `HeaderKeyColumn`, `DetailKeyColumn`, serta daftar kolom format (`DateColumns`, `CurrencyColumns`, `IntegerColumns`) jika nama kolom di query/tabel Anda berbeda dari bawaan.

#### 4. Bind Data dengan `SetData`

Panggil `SetData(headerTable, detailTable)` untuk membangun kolom, filter box, dan baris secara otomatis.

---

### Contoh Implementasi (SQL Server + VB.NET)

```vb
Option Strict On
Imports System.Data
Imports Microsoft.Data.SqlClient
Imports NvnPrass.WinForms.MasterDetailGrid

Public Class Form1
    Private Const ConnStr As String =
        "Server=.\SQLEXPRESS;Database=MasterDetailTestDb;Trusted_Connection=True;TrustServerCertificate=True;"

    Private Sub Form1_Load(sender As Object, e As EventArgs) Handles MyBase.Load
        Dim ds As New DataSet("TransaksiDs")

        Using conn As New SqlConnection(ConnStr)
            Using daHeader As New SqlDataAdapter(
                "SELECT " &
                "    NoTransaksi AS Transaksi_No, " &
                "    Tanggal     AS Transaksi_Date, " &
                "    Pelanggan, " &
                "    Total       AS Total_Amount, " &
                "    Status " &
                "FROM dbo.TransaksiHeader " &
                "ORDER BY Tanggal DESC", conn)
                daHeader.Fill(ds, "Header")
            End Using

            Using daDetail As New SqlDataAdapter(
                "SELECT " &
                "    DetailId, " &
                "    NoTransaksi AS Transaksi_No, " &
                "    KodeBarang, " &
                "    NamaBarang, " &
                "    Qty, " &
                "    Harga       AS Harga_Satuan, " &
                "    Subtotal " &
                "FROM dbo.TransaksiDetail", conn)
                daDetail.Fill(ds, "Detail")
            End Using
        End Using

        With MasterDetailGridControl1
            .HeaderKeyColumn = "Transaksi_No"
            .DetailKeyColumn = "Transaksi_No"
            .FilterVisibleByDefault = False
            .DetailFooterFormat = "{0} baris rincian"
            .EmptyDetailText = "Tidak ada data rincian."
            .SetData(ds.Tables("Header"), ds.Tables("Detail"))
        End With
    End Sub
End Class
```

---

### Referensi Atribut & Properti

#### Properti Data, Perilaku & Tampilan

| Nama                     | Tipe      | Default                       | Kategori            | Penjelasan                                                                                         |
| :----------------------- | :-------- | :---------------------------- | :------------------ | :------------------------------------------------------------------------------------------------- |
| `HeaderKeyColumn`        | `String`  | `"Transaksi_No"`              | Data                | Nama kolom kunci utama pada tabel Header. Jika kosong/spasi, otomatis kembali ke `"Transaksi_No"`. |
| `DetailKeyColumn`        | `String`  | `"Transaksi_No"`              | Data                | Nama kolom relasi kunci pada tabel Detail untuk mencocokkan baris rincian ke Header.               |
| `ColumnHeaderForeColor`  | `Color`   | Warna tema header             | Appearance - Header | Warna font teks pada header kolom utama.                                                           |
| `HeaderValueForeColor`   | `Color`   | `Color.FromArgb(30, 41, 59)`  | Appearance - Header | Warna font nilai pada baris header (normal, _alternate_, dan _expanded_).                          |
| `DetailHeaderForeColor`  | `Color`   | `Color.FromArgb(55, 48, 163)` | Appearance - Detail | Warna font header kolom pada kartu detail.                                                         |
| `DetailCardBackColor`    | `Color`   | `Color.White`                 | Appearance - Detail | Warna latar belakang kartu detail.                                                                 |
| `DetailFooterFormat`     | `String`  | `"{0} baris rincian"`         | Appearance - Detail | Format teks footer jumlah baris rincian (placeholder `{0}` diganti jumlah baris).                  |
| `EmptyDetailText`        | `String`  | `"Tidak ada data rincian."`   | Appearance - Detail | Teks yang tampil pada kartu detail jika baris Header tidak memiliki rincian.                       |
| `FilterVisibleByDefault` | `Boolean` | `False`                       | Behavior            | Menentukan apakah bar filter langsung tampil (`True`) atau disembunyikan (`False`) saat awal.      |

#### Properti Format Kolom (`HashSet(Of String)`)

Semua koleksi bersifat _case-insensitive_ (`StringComparer.OrdinalIgnoreCase`).

| Nama              | Nilai Default                                                             | Efek Format & Perataan                                                       |
| :---------------- | :------------------------------------------------------------------------ | :--------------------------------------------------------------------------- |
| `DateColumns`     | `{"Transaksi_Date"}`                                                      | Format tanggal `dd/MM/yyyy` (`id-ID`), perataan **tengah** (_MiddleCenter_). |
| `CurrencyColumns` | `{"Amount", "PPN", "Total_Amount", "Harga_Satuan", "Diskon", "Subtotal"}` | Format angka ribuan `N0` (`id-ID`), perataan **kanan** (_MiddleRight_).      |
| `IntegerColumns`  | `{"Qty"}`                                                                 | Format bilangan bulat `N0` (`id-ID`), perataan **kanan** (_MiddleRight_).    |

#### Metode Utama

| Metode                                                        | Penjelasan                                                                                                      |
| :------------------------------------------------------------ | :-------------------------------------------------------------------------------------------------------------- |
| `SetData(headerTable As DataTable, detailTable As DataTable)` | Mengikat data Header dan Detail, membangun ulang kolom, _lookup_ relasi, kotak filter, dan merender baris grid. |

---

## English Documentation

### Introduction

`NvnPrass.WinForms.MasterDetailGrid` is a reusable WinForms `UserControl` designed to display hierarchical (**Master–Detail**) records inside a single `DataGridView` without manually stacking child grids. It is lightweight, schema-independent, and comes with built-in Indonesian (`id-ID`) number, currency, and date formatting.

Instead of relying on a standard `DataSource` property, data binding is handled via `SetData(headerTable, detailTable)` using key-based relations (`HeaderKeyColumn` and `DetailKeyColumn`) backed by an internal `Dictionary` lookup.

### Key Features

- **In-place Expand / Collapse:** Click the `+`/`-` toggle in the first column, press `Space`/`Enter`, or use the row context menu.
- **Integrated Detail Cards:** Renders detail headers, item rows proportionally aligned to main columns, and a footer displaying the row count badge.
- **Inline Per-Column Filtering:** Toggle visibility via the header context menu, with optional searching across detail rows, quick clear button, and a `visible / total` summary counter.
- **Programmatic Sorting:** Click any header column to sort ascending/descending with directional glyphs.
- **Clipboard Helpers:** Copy individual cell values or entire rows (Header or Detail) as tab-delimited text.

### Requirements

- Windows Forms (`.NET` / `VB.NET` with `Option Strict On`).
- SQL Server (optional, used in the example below).

### Installation

Install the package from NuGet via Visual Studio **Manage NuGet Packages** or the .NET CLI:

```powershell
dotnet add package NvnPrass.WinForms.MasterDetailGrid
```

---

### Step-by-Step Usage Guide

#### 1. Add the Control to a Form

Drop `MasterDetailGridControl` onto your WinForms Form (via Designer or code) and name it, for example, `MasterDetailGridControl1`.

#### 2. Prepare Header and Detail `DataTable`s

Ensure both `DataTable` instances share a matching relational key column (defaults to `Transaksi_No`).

#### 3. Configure Key & Formatting Properties (Optional)

Set `HeaderKeyColumn`, `DetailKeyColumn`, and update `DateColumns`, `CurrencyColumns`, or `IntegerColumns` if your schema uses different column names.

#### 4. Bind Data with `SetData`

Call `SetData(headerTable, detailTable)` to automatically generate columns, filter inputs, and master-detail rows.

---

### Implementation Example (SQL Server + VB.NET)

```vb
Option Strict On
Imports System.Data
Imports Microsoft.Data.SqlClient
Imports NvnPrass.WinForms.MasterDetailGrid

Public Class Form1
    Private Const ConnStr As String =
        "Server=.\SQLEXPRESS;Database=MasterDetailTestDb;Trusted_Connection=True;TrustServerCertificate=True;"

    Private Sub Form1_Load(sender As Object, e As EventArgs) Handles MyBase.Load
        Dim ds As New DataSet("TransaksiDs")

        Using conn As New SqlConnection(ConnStr)
            Using daHeader As New SqlDataAdapter(
                "SELECT " &
                "    NoTransaksi AS Transaksi_No, " &
                "    Tanggal     AS Transaksi_Date, " &
                "    Pelanggan, " &
                "    Total       AS Total_Amount, " &
                "    Status " &
                "FROM dbo.TransaksiHeader " &
                "ORDER BY Tanggal DESC", conn)
                daHeader.Fill(ds, "Header")
            End Using

            Using daDetail As New SqlDataAdapter(
                "SELECT " &
                "    DetailId, " &
                "    NoTransaksi AS Transaksi_No, " &
                "    KodeBarang, " &
                "    NamaBarang, " &
                "    Qty, " &
                "    Harga       AS Harga_Satuan, " &
                "    Subtotal " &
                "FROM dbo.TransaksiDetail", conn)
                daDetail.Fill(ds, "Detail")
            End Using
        End Using

        With MasterDetailGridControl1
            .HeaderKeyColumn = "Transaksi_No"
            .DetailKeyColumn = "Transaksi_No"
            .FilterVisibleByDefault = False
            .DetailFooterFormat = "{0} detail row(s)"
            .EmptyDetailText = "No detail records available."
            .SetData(ds.Tables("Header"), ds.Tables("Detail"))
        End With
    End Sub
End Class
```

---

### Properties & Attributes Reference

#### Data, Behavior & Appearance Properties

| Name                     | Type      | Default                       | Category            | Description                                                                                         |
| :----------------------- | :-------- | :---------------------------- | :------------------ | :-------------------------------------------------------------------------------------------------- |
| `HeaderKeyColumn`        | `String`  | `"Transaksi_No"`              | Data                | Primary key column name on the Header table. Falls back to `"Transaksi_No"` if empty or whitespace. |
| `DetailKeyColumn`        | `String`  | `"Transaksi_No"`              | Data                | Foreign/relational key column name on the Detail table used to group child records.                 |
| `ColumnHeaderForeColor`  | `Color`   | Theme default                 | Appearance - Header | Text color for the main column headers.                                                             |
| `HeaderValueForeColor`   | `Color`   | `Color.FromArgb(30, 41, 59)`  | Appearance - Header | Text color for header row values (normal, alternate, and expanded states).                          |
| `DetailHeaderForeColor`  | `Color`   | `Color.FromArgb(55, 48, 163)` | Appearance - Detail | Header text color inside each expanded detail card.                                                 |
| `DetailCardBackColor`    | `Color`   | `Color.White`                 | Appearance - Detail | Background color of the expanded detail card.                                                       |
| `DetailFooterFormat`     | `String`  | `"{0} baris rincian"`         | Appearance - Detail | Footer text format displaying the detail row count (`{0}` is replaced with the count).              |
| `EmptyDetailText`        | `String`  | `"Tidak ada data rincian."`   | Appearance - Detail | Message displayed inside the detail footer when a Header row has no child records.                  |
| `FilterVisibleByDefault` | `Boolean` | `False`                       | Behavior            | Controls whether the inline filter bar is shown (`True`) or hidden (`False`) initially.             |

#### Column Formatting Properties (`HashSet(Of String)`)

All sets use `StringComparer.OrdinalIgnoreCase`.

| Name              | Default Values                                                            | Formatting & Alignment                                         |
| :---------------- | :------------------------------------------------------------------------ | :------------------------------------------------------------- |
| `DateColumns`     | `{"Transaksi_Date"}`                                                      | Formatted as `dd/MM/yyyy` (`id-ID`), aligned **MiddleCenter**. |
| `CurrencyColumns` | `{"Amount", "PPN", "Total_Amount", "Harga_Satuan", "Diskon", "Subtotal"}` | Formatted as `N0` (`id-ID`), aligned **MiddleRight**.          |
| `IntegerColumns`  | `{"Qty"}`                                                                 | Formatted as `N0` (`id-ID`), aligned **MiddleRight**.          |

#### Main Methods

| Method                                                        | Description                                                                                                                 |
| :------------------------------------------------------------ | :-------------------------------------------------------------------------------------------------------------------------- |
| `SetData(headerTable As DataTable, detailTable As DataTable)` | Binds Header and Detail tables, rebuilds columns, builds relational lookups, generates filter boxes, and renders grid rows. |

---

## License

Released under the MIT License.
