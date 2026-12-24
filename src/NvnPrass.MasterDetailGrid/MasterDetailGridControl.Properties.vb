Option Strict On
Imports System.ComponentModel
Imports System.Drawing

Namespace NvnPrass.WinForms.MasterDetailGrid
    Partial Public Class MasterDetailGridControl

        Private _headerKeyColumn As String = "Transaksi_No"
        <Category("Data"), Description("Nama kolom kunci utama pada tabel Header.")>
        <DefaultValue("Transaksi_No")>
        Public Property HeaderKeyColumn As String
            Get
                Return _headerKeyColumn
            End Get
            Set(value As String)
                _headerKeyColumn = If(String.IsNullOrWhiteSpace(value), "Transaksi_No", value.Trim())
            End Set
        End Property

        Private _detailKeyColumn As String = "Transaksi_No"
        <Category("Data"), Description("Nama kolom relasi kunci pada tabel Detail.")>
        <DefaultValue("Transaksi_No")>
        Public Property DetailKeyColumn As String
            Get
                Return _detailKeyColumn
            End Get
            Set(value As String)
                _detailKeyColumn = If(String.IsNullOrWhiteSpace(value), "Transaksi_No", value.Trim())
            End Set
        End Property

        <Category("Appearance - Header"), Description("Warna font teks pada header kolom utama.")>
        Public Property ColumnHeaderForeColor As Color
            Get
                Return dgvMain.ColumnHeadersDefaultCellStyle.ForeColor
            End Get
            Set(value As Color)
                dgvMain.ColumnHeadersDefaultCellStyle.ForeColor = value
                dgvMain.Invalidate()
            End Set
        End Property

        <Category("Appearance - Header"), Description("Warna font nilai pada baris header.")>
        Public Property HeaderValueForeColor As Color
            Get
                Return styleHeaderNormal.ForeColor
            End Get
            Set(value As Color)
                styleHeaderNormal.ForeColor = value
                styleHeaderAlt.ForeColor = value
                styleHeaderExpanded.ForeColor = value
                RebuildAllRows()
            End Set
        End Property

        Private _detailHeaderForeColor As Color = Color.FromArgb(55, 48, 163)
        <Category("Appearance - Detail"), Description("Warna font header kolom pada kartu detail.")>
        Public Property DetailHeaderForeColor As Color
            Get
                Return _detailHeaderForeColor
            End Get
            Set(value As Color)
                _detailHeaderForeColor = value
                dgvMain.Invalidate()
            End Set
        End Property

        Private _detailCardBackColor As Color = Color.White
        <Category("Appearance - Detail"), Description("Warna latar belakang kartu detail.")>
        Public Property DetailCardBackColor As Color
            Get
                Return _detailCardBackColor
            End Get
            Set(value As Color)
                _detailCardBackColor = value
                dgvMain.Invalidate()
            End Set
        End Property

        <Category("Appearance - Detail"), Description("Format teks footer jumlah baris rincian.")>
        <DefaultValue("{0} baris rincian")>
        Public Property DetailFooterFormat As String = "{0} baris rincian"

        <Category("Appearance - Detail"), Description("Teks yang tampil jika header tidak memiliki rincian.")>
        <DefaultValue("Tidak ada data rincian.")>
        Public Property EmptyDetailText As String = "Tidak ada data rincian."

        <Category("Behavior"), Description("Menampilkan atau menyembunyikan bar filter saat awal.")>
        <DefaultValue(False)>
        Public Property FilterVisibleByDefault As Boolean
            Get
                Return pnlFilterHost IsNot Nothing AndAlso pnlFilterHost.Visible
            End Get
            Set(value As Boolean)
                isFilterVisible = value
                If pnlFilterHost IsNot Nothing Then
                    pnlFilterHost.Visible = value
                    mnuToggleFilter.Text = If(value, "Sembunyikan Filter", "Tampilkan Filter")
                End If
            End Set
        End Property

    End Class
End Namespace