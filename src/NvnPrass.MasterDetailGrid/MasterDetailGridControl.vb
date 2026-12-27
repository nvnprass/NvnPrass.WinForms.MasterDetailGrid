Option Strict On
Imports System.Data
Imports System.Drawing
Imports System.Drawing.Drawing2D
Imports System.Globalization
Imports System.Runtime.InteropServices

Namespace NvnPrass.WinForms.MasterDetailGrid
    Partial Public Class MasterDetailGridControl
        Inherits UserControl

        Private Const WM_SETREDRAW As Integer = &HB
        Private Const EM_SETCUEBANNER As Integer = &H1501

        <DllImport("user32.dll", CharSet:=CharSet.Auto)>
        Private Shared Function SendMessage(hWnd As IntPtr, msg As Integer, wParam As IntPtr, lParam As IntPtr) As IntPtr
        End Function

        <DllImport("user32.dll", CharSet:=CharSet.Unicode)>
        Private Shared Function SendMessage(hWnd As IntPtr, msg As Integer, wParam As IntPtr, lParam As String) As IntPtr
        End Function

        Private ReadOnly pnlFilterHost As Panel
        Private ReadOnly lblFilterSummary As Label
        Private ReadOnly btnClearFilter As Button
        Private ReadOnly dgvMain As DataGridView
        Private ReadOnly toolTipMain As New ToolTip()

        Private ReadOnly ctxHeaderMenu As New ContextMenuStrip()
        Private ReadOnly mnuToggleFilter As ToolStripMenuItem
        Private ReadOnly mnuSearchInDetail As ToolStripMenuItem
        Private ReadOnly mnuExpandAll As ToolStripMenuItem
        Private ReadOnly mnuCollapseAll As ToolStripMenuItem
        Private ReadOnly mnuClearFilter As ToolStripMenuItem

        Private ReadOnly ctxRowMenu As New ContextMenuStrip()
        Private ReadOnly mnuCopyCell As ToolStripMenuItem
        Private ReadOnly mnuCopyRow As ToolStripMenuItem
        Private ReadOnly mnuToggleRowExpand As ToolStripMenuItem

        Private ReadOnly filterBoxes As New Dictionary(Of String, TextBox)(StringComparer.OrdinalIgnoreCase)
        Private ReadOnly expandedKeys As New HashSet(Of String)(StringComparer.OrdinalIgnoreCase)
        Private ReadOnly detailLookupByKey As New Dictionary(Of String, List(Of DataRow))(StringComparer.OrdinalIgnoreCase)

        Private ReadOnly rippleStates As New Dictionary(Of String, RippleState)(StringComparer.OrdinalIgnoreCase)
        Private ReadOnly rippleTimer As New Timer() With {.Interval = 16}

        Private dtHeader As DataTable
        Private dtDetail As DataTable

        Private sortColumn As String = ""
        Private sortAscending As Boolean = True
        Private isSyncingFilters As Boolean = False
        Private isFilterVisible As Boolean = False
        Private searchInDetail As Boolean = True
        Private lastHoverWasToggle As Boolean = False
        Private isClearHover As Boolean = False
        Private isClearPressed As Boolean = False
        Private redrawLockDepth As Integer = 0
        Private isApplyingColumnWidths As Boolean = False
        Private lockedColumnWidths As New Dictionary(Of String, Integer)(StringComparer.OrdinalIgnoreCase)
        Private lastLockedGridWidth As Integer = -1
        Private totalHeaderCount As Integer = 0
        Private visibleHeaderCount As Integer = 0
        Private hoverRowIndex As Integer = -1
        Private contextCellRow As Integer = -1
        Private contextCellCol As Integer = -1

        Private ReadOnly fontColumnHeader As New Font("Segoe UI", 8.5F, FontStyle.Bold)
        Private ReadOnly fontHeaderValue As New Font("Segoe UI", 8.5F, FontStyle.Regular)
        Private ReadOnly fontHeaderKey As New Font("Segoe UI", 8.5F, FontStyle.Bold)
        Private ReadOnly fontDetailHeader As New Font("Segoe UI", 8.0F, FontStyle.Bold)
        Private ReadOnly fontDetailRow As New Font("Segoe UI", 8.5F, FontStyle.Regular)
        Private ReadOnly fontDetailFooter As New Font("Segoe UI", 7.75F, FontStyle.Regular)
        Private ReadOnly fontFilter As New Font("Segoe UI", 8.5F, FontStyle.Regular)
        Private ReadOnly fontSummary As New Font("Segoe UI", 7.75F, FontStyle.Bold)
        Private ReadOnly fontEmptyState As New Font("Segoe UI", 9.5F, FontStyle.Regular)

        Private ReadOnly styleHeaderNormal As DataGridViewCellStyle
        Private ReadOnly styleHeaderAlt As DataGridViewCellStyle
        Private ReadOnly styleHeaderExpanded As DataGridViewCellStyle

        Private ReadOnly colorCanvas As Color = Color.FromArgb(226, 232, 240)
        Private ReadOnly colorHeaderNormal As Color = Color.White
        Private ReadOnly colorHeaderAlt As Color = Color.FromArgb(248, 250, 252)
        Private ReadOnly colorHeaderExpanded As Color = Color.FromArgb(238, 242, 255)
        Private ReadOnly colorHeaderHover As Color = Color.FromArgb(241, 245, 249)
        Private ReadOnly colorHeaderFore As Color = Color.FromArgb(30, 41, 59)
        Private ReadOnly colorHeaderSelect As Color = Color.FromArgb(224, 231, 255)
        Private ReadOnly colorHeaderSelectFore As Color = Color.FromArgb(15, 23, 42)
        Private ReadOnly colorAccent As Color = Color.FromArgb(79, 70, 229)

        Private ReadOnly cultureID As New CultureInfo("id-ID")

        Public Enum ColumnAlign
            [Left] = 0
            [Center] = 1
            [Right] = 2
        End Enum

        Private Enum RowKind
            HeaderRow
            DetailHeaderBar
            DetailItemRow
            DetailFooterBar
        End Enum

        Private Class RowMeta
            Public Property Kind As RowKind
            Public Property KeyValue As String
            Public Property HeaderDataRow As DataRow
            Public Property DetailRow As DataRow
            Public Property DetailCount As Integer
            Public Property IsAltHeader As Boolean
            Public Property IsLastDetailItem As Boolean
        End Class

        Private Class RippleState
            Public Property RowIndex As Integer
            Public Property Radius As Single = 1.0F
            Public Property MaxRadius As Single = 14.0F
            Public Property Alpha As Integer = 175
            Public Property Center As PointF
        End Class

        Public Property DateColumns As New HashSet(Of String)(StringComparer.OrdinalIgnoreCase) From {"Transaksi_Date"}
        Public Property CurrencyColumns As New HashSet(Of String)(StringComparer.OrdinalIgnoreCase) From {"Amount", "PPN", "Total_Amount", "Harga_Satuan", "Diskon", "Subtotal"}
        Public Property IntegerColumns As New HashSet(Of String)(StringComparer.OrdinalIgnoreCase) From {"Qty"}

        Public Property HiddenHeaderColumns As New HashSet(Of String)(StringComparer.OrdinalIgnoreCase)
        Public Property HiddenDetailColumns As New HashSet(Of String)(StringComparer.OrdinalIgnoreCase)

        ' Override alignment per kolom
        Public Property HeaderTitleAlignments As New Dictionary(Of String, ColumnAlign)(StringComparer.OrdinalIgnoreCase)
        Public Property HeaderValueAlignments As New Dictionary(Of String, ColumnAlign)(StringComparer.OrdinalIgnoreCase)
        Public Property DetailHeaderAlignments As New Dictionary(Of String, ColumnAlign)(StringComparer.OrdinalIgnoreCase)
        Public Property DetailValueAlignments As New Dictionary(Of String, ColumnAlign)(StringComparer.OrdinalIgnoreCase)

        Private _defaultHeaderTitleAlignment As ColumnAlign = ColumnAlign.Left
        Private _defaultHeaderValueAlignment As ColumnAlign = ColumnAlign.Left
        Private _defaultDetailHeaderAlignment As ColumnAlign = ColumnAlign.Left
        Private _defaultDetailValueAlignment As ColumnAlign = ColumnAlign.Left

        Private _hasCustomHeaderTitleDefault As Boolean = False
        Private _hasCustomHeaderValueDefault As Boolean = False
        Private _hasCustomDetailHeaderDefault As Boolean = False
        Private _hasCustomDetailValueDefault As Boolean = False

        Public Property DefaultHeaderTitleAlignment As ColumnAlign
            Get
                Return _defaultHeaderTitleAlignment
            End Get
            Set(value As ColumnAlign)
                _defaultHeaderTitleAlignment = value
                _hasCustomHeaderTitleDefault = True
            End Set
        End Property

        Public Property DefaultHeaderValueAlignment As ColumnAlign
            Get
                Return _defaultHeaderValueAlignment
            End Get
            Set(value As ColumnAlign)
                _defaultHeaderValueAlignment = value
                _hasCustomHeaderValueDefault = True
            End Set
        End Property

        Public Property DefaultDetailHeaderAlignment As ColumnAlign
            Get
                Return _defaultDetailHeaderAlignment
            End Get
            Set(value As ColumnAlign)
                _defaultDetailHeaderAlignment = value
                _hasCustomDetailHeaderDefault = True
            End Set
        End Property

        Public Property DefaultDetailValueAlignment As ColumnAlign
            Get
                Return _defaultDetailValueAlignment
            End Get
            Set(value As ColumnAlign)
                _defaultDetailValueAlignment = value
                _hasCustomDetailValueDefault = True
            End Set
        End Property

        ' Jika True, auto-align Currency/Integer/Date diabaikan dan semua kolom mengikuti Default* / dictionary.
        Public Property OverrideAutoAlignWithDefaults As Boolean = False

        Public Sub New()
            Me.SetStyle(ControlStyles.AllPaintingInWmPaint Or ControlStyles.UserPaint Or ControlStyles.OptimizedDoubleBuffer, False)
            Me.DoubleBuffered = True
            Me.BackColor = colorCanvas

            mnuToggleFilter = New ToolStripMenuItem("Tampilkan Filter")
            AddHandler mnuToggleFilter.Click, AddressOf mnuToggleFilter_Click

            mnuSearchInDetail = New ToolStripMenuItem("Cari Juga di Detail") With {.Checked = True, .CheckOnClick = True}
            AddHandler mnuSearchInDetail.Click, AddressOf mnuSearchInDetail_Click

            mnuExpandAll = New ToolStripMenuItem("Expand Semua")
            AddHandler mnuExpandAll.Click, AddressOf mnuExpandAll_Click

            mnuCollapseAll = New ToolStripMenuItem("Collapse Semua")
            AddHandler mnuCollapseAll.Click, AddressOf mnuCollapseAll_Click

            mnuClearFilter = New ToolStripMenuItem("Reset Semua Filter")
            AddHandler mnuClearFilter.Click, AddressOf mnuClearFilter_Click

            ctxHeaderMenu.Items.AddRange(New ToolStripItem() {
                mnuToggleFilter,
                mnuSearchInDetail,
                New ToolStripSeparator(),
                mnuExpandAll,
                mnuCollapseAll,
                New ToolStripSeparator(),
                mnuClearFilter
            })

            mnuToggleRowExpand = New ToolStripMenuItem("Expand / Collapse Detail")
            AddHandler mnuToggleRowExpand.Click, AddressOf mnuToggleRowExpand_Click

            mnuCopyCell = New ToolStripMenuItem("Salin Nilai Sel")
            AddHandler mnuCopyCell.Click, AddressOf mnuCopyCell_Click

            mnuCopyRow = New ToolStripMenuItem("Salin Baris")
            AddHandler mnuCopyRow.Click, AddressOf mnuCopyRow_Click

            ctxRowMenu.Items.AddRange(New ToolStripItem() {
                mnuToggleRowExpand,
                New ToolStripSeparator(),
                mnuCopyCell,
                mnuCopyRow
            })

            styleHeaderNormal = New DataGridViewCellStyle With {
                .Font = fontHeaderValue,
                .BackColor = colorHeaderNormal,
                .ForeColor = colorHeaderFore,
                .SelectionBackColor = colorHeaderSelect,
                .SelectionForeColor = colorHeaderSelectFore,
                .Padding = New Padding(8, 0, 8, 0)
            }

            styleHeaderAlt = New DataGridViewCellStyle(styleHeaderNormal) With {
                .BackColor = colorHeaderAlt
            }

            styleHeaderExpanded = New DataGridViewCellStyle(styleHeaderNormal) With {
                .BackColor = colorHeaderExpanded
            }

            pnlFilterHost = New Panel With {
                .Dock = DockStyle.Top,
                .Height = 46,
                .Visible = False,
                .BackColor = colorCanvas
            }
            AddHandler pnlFilterHost.Paint, AddressOf pnlFilterHost_Paint

            lblFilterSummary = New Label With {
                .Text = "0 / 0",
                .AutoSize = False,
                .Width = 76,
                .Height = 24,
                .Top = 10,
                .TextAlign = ContentAlignment.MiddleCenter,
                .Font = fontSummary,
                .ForeColor = Color.FromArgb(67, 56, 202),
                .BackColor = Color.FromArgb(224, 231, 255),
                .Anchor = AnchorStyles.Top Or AnchorStyles.Right
            }

            btnClearFilter = New Button With {
                .Text = "",
                .Width = 28,
                .Height = 24,
                .Top = 10,
                .FlatStyle = FlatStyle.Flat,
                .BackColor = Color.White,
                .Cursor = Cursors.Hand,
                .Anchor = AnchorStyles.Top Or AnchorStyles.Right
            }
            btnClearFilter.FlatAppearance.BorderSize = 0
            toolTipMain.SetToolTip(btnClearFilter, "Reset semua filter")
            AddHandler btnClearFilter.Click, AddressOf mnuClearFilter_Click
            AddHandler btnClearFilter.Paint, AddressOf btnClearFilter_Paint
            AddHandler btnClearFilter.MouseEnter, Sub()
                                                      isClearHover = True
                                                      btnClearFilter.Invalidate()
                                                  End Sub
            AddHandler btnClearFilter.MouseLeave, Sub()
                                                      isClearHover = False
                                                      isClearPressed = False
                                                      btnClearFilter.Invalidate()
                                                  End Sub
            AddHandler btnClearFilter.MouseDown, Sub()
                                                     isClearPressed = True
                                                     btnClearFilter.Invalidate()
                                                 End Sub
            AddHandler btnClearFilter.MouseUp, Sub()
                                                   isClearPressed = False
                                                   btnClearFilter.Invalidate()
                                               End Sub

            dgvMain = New DataGridView With {
                .Dock = DockStyle.Fill,
                .ReadOnly = True,
                .AllowUserToAddRows = False,
                .AllowUserToDeleteRows = False,
                .AllowUserToResizeRows = False,
                .MultiSelect = False,
                .SelectionMode = DataGridViewSelectionMode.FullRowSelect,
                .RowHeadersVisible = False,
                .BorderStyle = BorderStyle.None,
                .CellBorderStyle = DataGridViewCellBorderStyle.SingleHorizontal,
                .GridColor = Color.FromArgb(226, 232, 240),
                .BackgroundColor = colorCanvas,
                .EnableHeadersVisualStyles = False,
                .AutoGenerateColumns = False,
                .AutoSizeColumnsMode = DataGridViewAutoSizeColumnsMode.None,
                .ScrollBars = ScrollBars.Vertical
            }

            EnableGridDoubleBuffer(dgvMain)

            dgvMain.ColumnHeadersBorderStyle = DataGridViewHeaderBorderStyle.None
            dgvMain.ColumnHeadersHeight = 38
            dgvMain.ColumnHeadersDefaultCellStyle.BackColor = Color.FromArgb(15, 23, 42)
            dgvMain.ColumnHeadersDefaultCellStyle.ForeColor = Color.FromArgb(241, 245, 249)
            dgvMain.ColumnHeadersDefaultCellStyle.Font = fontColumnHeader
            dgvMain.ColumnHeadersDefaultCellStyle.Padding = New Padding(8, 0, 8, 0)

            dgvMain.RowTemplate.Height = 34
            dgvMain.DefaultCellStyle = styleHeaderNormal.Clone()

            AddHandler dgvMain.Resize, AddressOf dgvMain_Resize
            AddHandler dgvMain.Scroll, AddressOf dgvMain_Scroll
            AddHandler dgvMain.ColumnWidthChanged, AddressOf dgvMain_ColumnWidthChanged
            AddHandler dgvMain.ColumnHeaderMouseClick, AddressOf dgvMain_ColumnHeaderMouseClick
            AddHandler dgvMain.CellContentClick, AddressOf dgvMain_CellContentClick
            AddHandler dgvMain.CellMouseDown, AddressOf dgvMain_CellMouseDown
            AddHandler dgvMain.CellMouseMove, AddressOf dgvMain_CellMouseMove
            AddHandler dgvMain.CellMouseLeave, AddressOf dgvMain_CellMouseLeave
            AddHandler dgvMain.KeyDown, AddressOf dgvMain_KeyDown
            AddHandler dgvMain.CellPainting, AddressOf dgvMain_CellPainting
            AddHandler dgvMain.RowPostPaint, AddressOf dgvMain_RowPostPaint
            AddHandler dgvMain.RowPrePaint, AddressOf dgvMain_RowPrePaint
            AddHandler dgvMain.Paint, AddressOf dgvMain_PaintOverlay
            AddHandler rippleTimer.Tick, AddressOf RippleTimer_Tick

            pnlFilterHost.Controls.Add(lblFilterSummary)
            pnlFilterHost.Controls.Add(btnClearFilter)

            Me.Controls.Add(dgvMain)
            Me.Controls.Add(pnlFilterHost)
        End Sub

        Private Sub pnlFilterHost_Paint(sender As Object, e As PaintEventArgs)
            Dim r = pnlFilterHost.ClientRectangle
            Using br As New LinearGradientBrush(r, Color.FromArgb(248, 250, 252), Color.FromArgb(226, 232, 240), LinearGradientMode.Vertical)
                e.Graphics.FillRectangle(br, r)
            End Using
            Using penBot As New Pen(Color.FromArgb(148, 163, 184))
                e.Graphics.DrawLine(penBot, 0, r.Height - 1, r.Width, r.Height - 1)
            End Using
        End Sub

        Private Sub btnClearFilter_Paint(sender As Object, e As PaintEventArgs)
            Dim g = e.Graphics
            g.SmoothingMode = SmoothingMode.AntiAlias

            Dim shiftY = If(isClearPressed, 1, 0)
            Dim rect As New Rectangle(0, shiftY, btnClearFilter.Width - 1, btnClearFilter.Height - 1 - shiftY)
            Using path = CreateRoundedRectPath(rect, 6)
                Dim bgTop = If(isClearHover, Color.FromArgb(254, 226, 226), Color.White)
                Dim bgBot = If(isClearHover, Color.FromArgb(248, 113, 113), Color.FromArgb(203, 213, 225))
                Using br As New LinearGradientBrush(rect, bgTop, bgBot, LinearGradientMode.Vertical)
                    g.FillPath(br, path)
                End Using

                Using shinePen As New Pen(Color.FromArgb(180, 255, 255, 255), 1.0F)
                    g.DrawLine(shinePen, rect.Left + 4, rect.Top + 1, rect.Right - 4, rect.Top + 1)
                End Using

                Dim borderCol = If(isClearHover, Color.FromArgb(220, 38, 38), Color.FromArgb(148, 163, 184))
                Using penBorder As New Pen(borderCol, 1.0F)
                    g.DrawPath(penBorder, path)
                End Using
            End Using

            Dim cx = rect.Left + rect.Width / 2.0F
            Dim cy = rect.Top + rect.Height / 2.0F
            Dim d = 4.0F
            Dim iconCol = If(isClearHover, Color.FromArgb(153, 27, 27), Color.FromArgb(51, 65, 85))
            Using penX As New Pen(iconCol, 1.8F) With {.StartCap = LineCap.Round, .EndCap = LineCap.Round}
                g.DrawLine(penX, cx - d, cy - d, cx + d, cy + d)
                g.DrawLine(penX, cx + d, cy - d, cx - d, cy + d)
            End Using
        End Sub

        Private Shared Sub EnableGridDoubleBuffer(grid As DataGridView)
            Dim pi = GetType(DataGridView).GetProperty(
                "DoubleBuffered",
                System.Reflection.BindingFlags.NonPublic Or System.Reflection.BindingFlags.Instance
            )
            If pi IsNot Nothing Then
                pi.SetValue(grid, True, Nothing)
            End If
        End Sub

        Private Sub BeginGridUpdate()
            redrawLockDepth += 1
            If redrawLockDepth = 1 AndAlso dgvMain.IsHandleCreated Then
                SendMessage(dgvMain.Handle, WM_SETREDRAW, IntPtr.Zero, IntPtr.Zero)
            End If
            dgvMain.SuspendLayout()
        End Sub

        Private Sub EndGridUpdate(Optional forceInvalidate As Boolean = True)
            dgvMain.ResumeLayout(False)
            redrawLockDepth = Math.Max(0, redrawLockDepth - 1)
            If redrawLockDepth = 0 AndAlso dgvMain.IsHandleCreated Then
                SendMessage(dgvMain.Handle, WM_SETREDRAW, New IntPtr(1), IntPtr.Zero)
                If forceInvalidate Then
                    dgvMain.Invalidate()
                End If
            End If
        End Sub

        Public Sub SetData(headerTable As DataTable, detailTable As DataTable)
            dtHeader = headerTable
            dtDetail = detailTable
            expandedKeys.Clear()
            rippleStates.Clear()
            lockedColumnWidths.Clear()
            lastLockedGridWidth = -1
            hoverRowIndex = -1

            BuildDetailLookup()

            BeginGridUpdate()
            Try
                RebuildColumns()
                DistributeColumnWidths()
                BuildFilterBoxes()
                RebuildAllRowsInternal()
                SyncFilterPositions()
            Finally
                EndGridUpdate()
            End Try
        End Sub

        Private Sub BuildDetailLookup()
            detailLookupByKey.Clear()
            If dtDetail Is Nothing OrElse Not dtDetail.Columns.Contains(DetailKeyColumn) Then Exit Sub

            For Each r As DataRow In dtDetail.Rows
                Dim keyVal = Convert.ToString(r(DetailKeyColumn)).Trim()
                If String.IsNullOrEmpty(keyVal) Then Continue For
                Dim list As List(Of DataRow) = Nothing
                If Not detailLookupByKey.TryGetValue(keyVal, list) Then
                    list = New List(Of DataRow)()
                    detailLookupByKey(keyVal) = list
                End If
                list.Add(r)
            Next
        End Sub

        Private Function IsHeaderColumnHidden(colName As String) As Boolean
            Return HiddenHeaderColumns IsNot Nothing AndAlso HiddenHeaderColumns.Contains(colName)
        End Function

        Private Function IsDetailColumnHidden(colName As String) As Boolean
            Return HiddenDetailColumns IsNot Nothing AndAlso HiddenDetailColumns.Contains(colName)
        End Function

        Private Function GetVisibleHeaderColumns() As List(Of DataColumn)
            Dim result As New List(Of DataColumn)()
            If dtHeader Is Nothing Then Return result
            For Each c As DataColumn In dtHeader.Columns
                If Not IsHeaderColumnHidden(c.ColumnName) Then
                    result.Add(c)
                End If
            Next
            Return result
        End Function

        Private Function GetVisibleDetailColumns() As List(Of DataColumn)
            Dim result As New List(Of DataColumn)()
            If dtDetail Is Nothing Then Return result
            For Each c As DataColumn In dtDetail.Columns
                If Not IsDetailColumnHidden(c.ColumnName) Then
                    result.Add(c)
                End If
            Next
            Return result
        End Function

        Private Function GetSmartDefaultAlign(colName As String, fallback As ColumnAlign) As ColumnAlign
            If CurrencyColumns.Contains(colName) OrElse IntegerColumns.Contains(colName) Then
                Return ColumnAlign.Right
            End If
            If DateColumns.Contains(colName) Then
                Return ColumnAlign.Center
            End If
            Return fallback
        End Function

        Private Function ResolveHeaderTitleAlign(colName As String) As ColumnAlign
            Dim align As ColumnAlign
            If HeaderTitleAlignments IsNot Nothing AndAlso HeaderTitleAlignments.TryGetValue(colName, align) Then
                Return align
            End If
            If OverrideAutoAlignWithDefaults OrElse _hasCustomHeaderTitleDefault Then
                Return _defaultHeaderTitleAlignment
            End If
            Return GetSmartDefaultAlign(colName, _defaultHeaderTitleAlignment)
        End Function

        Private Function ResolveHeaderValueAlign(colName As String) As ColumnAlign
            Dim align As ColumnAlign
            If HeaderValueAlignments IsNot Nothing AndAlso HeaderValueAlignments.TryGetValue(colName, align) Then
                Return align
            End If
            If OverrideAutoAlignWithDefaults OrElse _hasCustomHeaderValueDefault Then
                Return _defaultHeaderValueAlignment
            End If
            Return GetSmartDefaultAlign(colName, _defaultHeaderValueAlignment)
        End Function

        Private Function ResolveDetailHeaderAlign(colName As String) As ColumnAlign
            Dim align As ColumnAlign
            If DetailHeaderAlignments IsNot Nothing AndAlso DetailHeaderAlignments.TryGetValue(colName, align) Then
                Return align
            End If
            If OverrideAutoAlignWithDefaults OrElse _hasCustomDetailHeaderDefault Then
                Return _defaultDetailHeaderAlignment
            End If
            Return GetSmartDefaultAlign(colName, _defaultDetailHeaderAlignment)
        End Function

        Private Function ResolveDetailValueAlign(colName As String) As ColumnAlign
            Dim align As ColumnAlign
            If DetailValueAlignments IsNot Nothing AndAlso DetailValueAlignments.TryGetValue(colName, align) Then
                Return align
            End If
            If OverrideAutoAlignWithDefaults OrElse _hasCustomDetailValueDefault Then
                Return _defaultDetailValueAlignment
            End If
            Return GetSmartDefaultAlign(colName, _defaultDetailValueAlignment)
        End Function

        Private Shared Function ToGridAlignment(align As ColumnAlign) As DataGridViewContentAlignment
            Select Case align
                Case ColumnAlign.Center
                    Return DataGridViewContentAlignment.MiddleCenter
                Case ColumnAlign.Right
                    Return DataGridViewContentAlignment.MiddleRight
                Case Else
                    Return DataGridViewContentAlignment.MiddleLeft
            End Select
        End Function

        Private Shared Function ToStringAlignment(align As ColumnAlign) As StringAlignment
            Select Case align
                Case ColumnAlign.Center
                    Return StringAlignment.Center
                Case ColumnAlign.Right
                    Return StringAlignment.Far
                Case Else
                    Return StringAlignment.Near
            End Select
        End Function

        Private Sub RebuildColumns()
            dgvMain.Columns.Clear()
            If dtHeader Is Nothing Then Exit Sub

            dgvMain.AutoSizeColumnsMode = DataGridViewAutoSizeColumnsMode.None

            Dim colToggle As New DataGridViewButtonColumn With {
                .Name = "colToggle",
                .HeaderText = " ",
                .Width = 30,
                .MinimumWidth = 30,
                .Resizable = DataGridViewTriState.False,
                .FlatStyle = FlatStyle.Flat,
                .SortMode = DataGridViewColumnSortMode.NotSortable,
                .HeaderCell = New DataGridViewColumnHeaderCell With {.ContextMenuStrip = ctxHeaderMenu}
            }
            dgvMain.Columns.Add(colToggle)

            Dim visibleCols = GetVisibleHeaderColumns()
            For Each c As DataColumn In visibleCols
                Dim titleAlign = ToGridAlignment(ResolveHeaderTitleAlign(c.ColumnName))
                Dim valueAlign = ToGridAlignment(ResolveHeaderValueAlign(c.ColumnName))
                Dim col As New DataGridViewTextBoxColumn With {
                    .Name = c.ColumnName,
                    .HeaderText = c.ColumnName,
                    .MinimumWidth = 72,
                    .SortMode = DataGridViewColumnSortMode.Programmatic
                }
                col.HeaderCell.Style.Alignment = titleAlign
                col.HeaderCell.ContextMenuStrip = ctxHeaderMenu
                col.DefaultCellStyle = styleHeaderNormal.Clone()
                col.DefaultCellStyle.Alignment = valueAlign
                If String.Equals(c.ColumnName, HeaderKeyColumn, StringComparison.OrdinalIgnoreCase) Then
                    col.DefaultCellStyle.Font = fontHeaderKey
                    col.DefaultCellStyle.ForeColor = colorAccent
                ElseIf DateColumns.Contains(c.ColumnName) Then
                    col.DefaultCellStyle.ForeColor = Color.FromArgb(100, 116, 139)
                End If
                dgvMain.Columns.Add(col)
            Next

            If visibleCols.Count > 0 Then
                If String.IsNullOrWhiteSpace(sortColumn) OrElse Not dgvMain.Columns.Contains(sortColumn) OrElse sortColumn = "colToggle" Then
                    sortColumn = If(dgvMain.Columns.Contains(HeaderKeyColumn), HeaderKeyColumn, visibleCols(0).ColumnName)
                End If
            Else
                sortColumn = ""
            End If
        End Sub

        Private Function GetTargetDataWidth() As Integer
            Dim vScrollReserve = SystemInformation.VerticalScrollBarWidth
            Return Math.Max(200, dgvMain.ClientSize.Width - dgvMain.Columns(0).Width - vScrollReserve)
        End Function

        Private Sub DistributeColumnWidths(Optional scaleFromLocked As Boolean = False)
            If dgvMain.Columns.Count <= 1 Then Exit Sub

            Dim availWidth = GetTargetDataWidth()

            If scaleFromLocked AndAlso lockedColumnWidths.Count > 0 AndAlso lastLockedGridWidth > 0 Then
                Dim totalLocked = 0
                For i As Integer = 1 To dgvMain.Columns.Count - 1
                    Dim col = dgvMain.Columns(i)
                    Dim w As Integer
                    If lockedColumnWidths.TryGetValue(col.Name, w) Then
                        totalLocked += w
                    End If
                Next

                If totalLocked > 0 Then
                    Dim ratio = CDbl(availWidth) / CDbl(totalLocked)
                    isApplyingColumnWidths = True
                    Try
                        Dim running = 0
                        For i As Integer = 1 To dgvMain.Columns.Count - 1
                            Dim col = dgvMain.Columns(i)
                            Dim baseW As Integer
                            If Not lockedColumnWidths.TryGetValue(col.Name, baseW) Then baseW = 110
                            Dim newW = If(i = dgvMain.Columns.Count - 1,
                                          Math.Max(col.MinimumWidth, availWidth - running),
                                          Math.Max(col.MinimumWidth, CInt(Math.Round(baseW * ratio))))
                            col.Width = newW
                            lockedColumnWidths(col.Name) = newW
                            running += newW
                        Next
                    Finally
                        isApplyingColumnWidths = False
                    End Try
                    lastLockedGridWidth = dgvMain.ClientSize.Width
                    Exit Sub
                End If
            End If

            Dim weights(dgvMain.Columns.Count - 1) As Double
            Dim sumWeights = 0.0
            For i As Integer = 1 To dgvMain.Columns.Count - 1
                Dim col = dgvMain.Columns(i)
                Dim fw = If(String.Equals(col.Name, HeaderKeyColumn, StringComparison.OrdinalIgnoreCase), 1.35, 1.0)
                weights(i) = fw
                sumWeights += fw
            Next

            isApplyingColumnWidths = True
            Try
                Dim running = 0
                For i As Integer = 1 To dgvMain.Columns.Count - 1
                    Dim col = dgvMain.Columns(i)
                    Dim w = If(i = dgvMain.Columns.Count - 1,
                               Math.Max(col.MinimumWidth, availWidth - running),
                               Math.Max(col.MinimumWidth, CInt(Math.Floor(availWidth * (weights(i) / sumWeights)))))
                    col.Width = w
                    lockedColumnWidths(col.Name) = w
                    running += w
                Next
            Finally
                isApplyingColumnWidths = False
            End Try
            lastLockedGridWidth = dgvMain.ClientSize.Width
        End Sub

        Private Sub BuildFilterBoxes()
            For Each tb In filterBoxes.Values
                pnlFilterHost.Controls.Remove(tb)
                tb.Dispose()
            Next
            filterBoxes.Clear()

            If dtHeader Is Nothing Then Exit Sub

            For Each c As DataColumn In GetVisibleHeaderColumns()
                Dim tb As New TextBox With {
                    .Name = "txtFilter_" & c.ColumnName,
                    .Tag = c.ColumnName,
                    .Height = 24,
                    .BorderStyle = BorderStyle.FixedSingle,
                    .Font = fontFilter,
                    .BackColor = Color.White,
                    .ForeColor = Color.FromArgb(15, 23, 42)
                }
                If tb.IsHandleCreated Then
                    SendMessage(tb.Handle, EM_SETCUEBANNER, IntPtr.Zero, "Cari...")
                Else
                    AddHandler tb.HandleCreated, Sub(s, ev)
                                                     Dim box = DirectCast(s, TextBox)
                                                     SendMessage(box.Handle, EM_SETCUEBANNER, IntPtr.Zero, "Cari...")
                                                 End Sub
                End If
                AddHandler tb.TextChanged, AddressOf FilterBox_TextChanged
                AddHandler tb.KeyDown, AddressOf FilterBox_KeyDown
                pnlFilterHost.Controls.Add(tb)
                filterBoxes(c.ColumnName) = tb
            Next
        End Sub

        Private Sub FilterBox_KeyDown(sender As Object, e As KeyEventArgs)
            Dim tb = TryCast(sender, TextBox)
            If tb Is Nothing Then Exit Sub

            If e.KeyCode = Keys.Escape Then
                tb.Clear()
                e.Handled = True
            ElseIf e.KeyCode = Keys.Down AndAlso dgvMain.Rows.Count > 0 Then
                dgvMain.Focus()
                If dgvMain.CurrentCell Is Nothing AndAlso dgvMain.Columns.Count > 1 Then
                    dgvMain.CurrentCell = dgvMain.Rows(0).Cells(1)
                End If
                e.Handled = True
            End If
        End Sub

        Private Sub SyncFilterPositions()
            If dgvMain Is Nothing OrElse dgvMain.Columns.Count = 0 OrElse pnlFilterHost Is Nothing OrElse Not isFilterVisible Then Exit Sub

            Dim verticalCenterTop = Math.Max(6, (pnlFilterHost.ClientSize.Height - 24) \ 2)

            btnClearFilter.Left = Math.Max(4, pnlFilterHost.ClientSize.Width - btnClearFilter.Width - 8)
            btnClearFilter.Top = verticalCenterTop
            btnClearFilter.Height = 24

            lblFilterSummary.Left = Math.Max(4, btnClearFilter.Left - lblFilterSummary.Width - 6)
            lblFilterSummary.Top = verticalCenterTop
            lblFilterSummary.Height = 24

            Dim rightLimit = lblFilterSummary.Left - 8

            For Each col As DataGridViewColumn In dgvMain.Columns
                If Not col.Visible OrElse col.Name = "colToggle" Then Continue For
                If Not filterBoxes.ContainsKey(col.Name) Then Continue For

                Dim colRect = dgvMain.GetColumnDisplayRectangle(col.Index, cutOverflow:=False)
                Dim tb = filterBoxes(col.Name)

                Dim leftPos = colRect.Left + 4
                Dim availableW = rightLimit - leftPos

                If colRect.Width > 16 AndAlso availableW >= 40 Then
                    tb.Visible = True
                    tb.Left = leftPos
                    tb.Top = verticalCenterTop
                    tb.Height = 24
                    tb.Width = Math.Min(colRect.Width - 8, availableW)
                Else
                    tb.Visible = False
                End If
            Next
        End Sub

        Private Sub mnuToggleFilter_Click(sender As Object, e As EventArgs)
            isFilterVisible = Not isFilterVisible
            pnlFilterHost.Visible = isFilterVisible
            mnuToggleFilter.Text = If(isFilterVisible, "Sembunyikan Filter", "Tampilkan Filter")
            If isFilterVisible Then
                Me.BeginInvoke(New MethodInvoker(AddressOf SyncFilterPositions))
            End If
        End Sub

        Private Sub mnuSearchInDetail_Click(sender As Object, e As EventArgs)
            searchInDetail = mnuSearchInDetail.Checked
            RebuildAllRows()
        End Sub

        Private Sub mnuExpandAll_Click(sender As Object, e As EventArgs)
            If dtHeader Is Nothing OrElse Not dtHeader.Columns.Contains(HeaderKeyColumn) Then Exit Sub
            expandedKeys.Clear()
            For Each r As DataRow In dtHeader.Rows
                Dim k = Convert.ToString(r(HeaderKeyColumn)).Trim()
                If Not String.IsNullOrEmpty(k) Then expandedKeys.Add(k)
            Next
            RebuildAllRows()
        End Sub

        Private Sub mnuCollapseAll_Click(sender As Object, e As EventArgs)
            expandedKeys.Clear()
            RebuildAllRows()
        End Sub

        Private Sub mnuClearFilter_Click(sender As Object, e As EventArgs)
            isSyncingFilters = True
            For Each tb In filterBoxes.Values
                tb.Clear()
            Next
            isSyncingFilters = False
            RebuildAllRows()
        End Sub

        Private Sub FilterBox_TextChanged(sender As Object, e As EventArgs)
            If isSyncingFilters Then Exit Sub
            RebuildAllRows()
        End Sub

        Private Sub dgvMain_ColumnWidthChanged(sender As Object, e As DataGridViewColumnEventArgs)
            If isApplyingColumnWidths OrElse redrawLockDepth > 0 Then Exit Sub
            If e.Column.Name = "colToggle" Then Exit Sub

            Dim lastIdx = dgvMain.Columns.Count - 1
            If lastIdx < 1 Then Exit Sub

            Dim availWidth = GetTargetDataWidth()
            Dim editedIdx = e.Column.Index

            isApplyingColumnWidths = True
            Try
                If editedIdx < lastIdx Then
                    Dim minOtherSpace = (lastIdx - editedIdx) * 72
                    Dim sumBefore = 0
                    For i As Integer = 1 To editedIdx - 1
                        sumBefore += dgvMain.Columns(i).Width
                    Next
                    Dim maxAllowed = Math.Max(e.Column.MinimumWidth, availWidth - sumBefore - minOtherSpace)
                    If e.Column.Width > maxAllowed Then
                        e.Column.Width = maxAllowed
                    End If

                    Dim sumExceptLast = 0
                    For i As Integer = 1 To lastIdx - 1
                        sumExceptLast += dgvMain.Columns(i).Width
                    Next
                    Dim lastCol = dgvMain.Columns(lastIdx)
                    lastCol.Width = Math.Max(lastCol.MinimumWidth, availWidth - sumExceptLast)
                Else
                    Dim sumExceptLast = 0
                    For i As Integer = 1 To lastIdx - 1
                        sumExceptLast += dgvMain.Columns(i).Width
                    Next
                    Dim lastCol = dgvMain.Columns(lastIdx)
                    lastCol.Width = Math.Max(lastCol.MinimumWidth, availWidth - sumExceptLast)
                End If

                For i As Integer = 1 To lastIdx
                    lockedColumnWidths(dgvMain.Columns(i).Name) = dgvMain.Columns(i).Width
                Next
            Finally
                isApplyingColumnWidths = False
            End Try

            SyncFilterPositions()
        End Sub

        Private Sub dgvMain_Resize(sender As Object, e As EventArgs)
            If redrawLockDepth > 0 Then Exit Sub
            If dgvMain.ClientSize.Width <> lastLockedGridWidth AndAlso dgvMain.ClientSize.Width > 0 Then
                DistributeColumnWidths(scaleFromLocked:=True)
            End If
            SyncFilterPositions()
            dgvMain.Invalidate()
        End Sub

        Private Sub dgvMain_Scroll(sender As Object, e As ScrollEventArgs)
            SyncFilterPositions()
            dgvMain.Invalidate()
        End Sub

        Private Sub dgvMain_ColumnHeaderMouseClick(sender As Object, e As DataGridViewCellMouseEventArgs)
            If e.Button <> MouseButtons.Left Then Exit Sub
            If e.ColumnIndex <= 0 Then Exit Sub
            Dim colName = dgvMain.Columns(e.ColumnIndex).Name

            If String.Equals(sortColumn, colName, StringComparison.OrdinalIgnoreCase) Then
                sortAscending = Not sortAscending
            Else
                sortColumn = colName
                sortAscending = True
            End If

            UpdateSortGlyphs()
            RebuildAllRows()
        End Sub

        Private Sub UpdateSortGlyphs()
            For Each col As DataGridViewColumn In dgvMain.Columns
                If col.Name = "colToggle" Then Continue For
                If String.Equals(col.Name, sortColumn, StringComparison.OrdinalIgnoreCase) Then
                    col.HeaderCell.SortGlyphDirection = If(sortAscending, SortOrder.Ascending, SortOrder.Descending)
                Else
                    col.HeaderCell.SortGlyphDirection = SortOrder.None
                End If
            Next
        End Sub

        Private Function DetailMatchesQuery(keyVal As String, query As String) As Boolean
            If Not searchInDetail OrElse dtDetail Is Nothing Then Return False
            Dim list As List(Of DataRow) = Nothing
            If Not detailLookupByKey.TryGetValue(keyVal, list) Then Return False

            For Each dRow In list
                For Each c As DataColumn In GetVisibleDetailColumns()
                    Dim txt = FormatValue(c.ColumnName, dRow(c))
                    If txt.IndexOf(query, StringComparison.OrdinalIgnoreCase) >= 0 Then
                        Return True
                    End If
                Next
            Next
            Return False
        End Function

        Private Function GetFilteredAndSortedHeaders() As DataRow()
            If dtHeader Is Nothing Then Return Array.Empty(Of DataRow)()

            totalHeaderCount = dtHeader.Rows.Count

            Dim activeFilters As New List(Of Tuple(Of DataColumn, String))()
            For Each kvp In filterBoxes
                Dim raw = kvp.Value.Text.Trim()
                If raw.Length = 0 Then Continue For
                Dim col = dtHeader.Columns(kvp.Key)
                If col IsNot Nothing Then
                    activeFilters.Add(Tuple.Create(col, raw))
                End If
            Next

            Dim dir = If(sortAscending, "ASC", "DESC")
            Dim sortExpr = If(String.IsNullOrWhiteSpace(sortColumn) OrElse Not dtHeader.Columns.Contains(sortColumn),
                              "",
                              $"[{sortColumn}] {dir}")
            Dim rows = dtHeader.Select("", sortExpr)

            If activeFilters.Count = 0 Then
                visibleHeaderCount = rows.Length
                Return rows
            End If

            Dim hasHeaderKey = dtHeader.Columns.Contains(HeaderKeyColumn)
            Dim matched As New List(Of DataRow)(rows.Length)
            For Each r In rows
                Dim keyVal = If(hasHeaderKey, Convert.ToString(r(HeaderKeyColumn)).Trim(), "")
                Dim ok = True
                For Each f In activeFilters
                    Dim formatted = FormatValue(f.Item1.ColumnName, r(f.Item1))
                    Dim rawVal = Convert.ToString(r(f.Item1))
                    Dim headerMatch = (formatted.IndexOf(f.Item2, StringComparison.OrdinalIgnoreCase) >= 0) OrElse
                                      (rawVal.IndexOf(f.Item2, StringComparison.OrdinalIgnoreCase) >= 0)
                    If Not headerMatch AndAlso Not DetailMatchesQuery(keyVal, f.Item2) Then
                        ok = False
                        Exit For
                    End If
                Next
                If ok Then matched.Add(r)
            Next

            visibleHeaderCount = matched.Count
            Return matched.ToArray()
        End Function

        Private Sub ApplyHeaderExpandedStyle(row As DataGridViewRow, isExpanded As Boolean, Optional isAlt As Boolean = False)
            Dim baseStyle = If(isExpanded, styleHeaderExpanded, If(isAlt, styleHeaderAlt, styleHeaderNormal))
            For i As Integer = 1 To row.Cells.Count - 1
                Dim st = row.Cells(i).Style
                st.BackColor = baseStyle.BackColor
                st.SelectionBackColor = baseStyle.SelectionBackColor
                st.SelectionForeColor = baseStyle.SelectionForeColor
            Next
        End Sub

        Private Function CreateHeaderGridRow(hRow As DataRow, isExpanded As Boolean, isAlt As Boolean) As DataGridViewRow
            Dim keyVal = If(dtHeader.Columns.Contains(HeaderKeyColumn), Convert.ToString(hRow(HeaderKeyColumn)).Trim(), "")
            Dim gRow As New DataGridViewRow With {.Height = 34}
            gRow.CreateCells(dgvMain)
            gRow.Tag = New RowMeta With {
                .Kind = RowKind.HeaderRow,
                .KeyValue = keyVal,
                .HeaderDataRow = hRow,
                .IsAltHeader = isAlt
            }
            gRow.Cells(0).ToolTipText = If(isExpanded, $"Collapse {keyVal}", $"Expand {keyVal}")

            For i As Integer = 1 To dgvMain.Columns.Count - 1
                Dim colName = dgvMain.Columns(i).Name
                If dtHeader.Columns.Contains(colName) Then
                    gRow.Cells(i).Value = FormatValue(colName, hRow(colName))
                End If
            Next

            ApplyHeaderExpandedStyle(gRow, isExpanded, isAlt)
            Return gRow
        End Function

        Private Function BuildDetailGridRows(keyVal As String) As List(Of DataGridViewRow)
            Dim list As New List(Of DataGridViewRow)()
            If dtDetail Is Nothing Then Return list

            Dim detailRows As List(Of DataRow) = Nothing
            If Not detailLookupByKey.TryGetValue(keyVal, detailRows) Then
                detailRows = New List(Of DataRow)()
            End If

            Dim hdrRow As New DataGridViewRow With {.Height = 29}
            hdrRow.CreateCells(dgvMain)
            hdrRow.Tag = New RowMeta With {
                .Kind = RowKind.DetailHeaderBar,
                .KeyValue = keyVal,
                .DetailCount = detailRows.Count
            }
            list.Add(hdrRow)

            For idx As Integer = 0 To detailRows.Count - 1
                Dim dRow As New DataGridViewRow With {.Height = 27}
                dRow.CreateCells(dgvMain)
                dRow.Tag = New RowMeta With {
                    .Kind = RowKind.DetailItemRow,
                    .KeyValue = keyVal,
                    .DetailRow = detailRows(idx),
                    .IsLastDetailItem = (idx = detailRows.Count - 1)
                }
                list.Add(dRow)
            Next

            Dim ftrRow As New DataGridViewRow With {.Height = 26}
            ftrRow.CreateCells(dgvMain)
            ftrRow.Tag = New RowMeta With {
                .Kind = RowKind.DetailFooterBar,
                .KeyValue = keyVal,
                .DetailCount = detailRows.Count
            }
            list.Add(ftrRow)

            Return list
        End Function

        Private Sub RestoreLockedColumnWidths()
            If dgvMain.Columns.Count <= 1 OrElse lockedColumnWidths.Count = 0 Then Exit Sub
            isApplyingColumnWidths = True
            Try
                For i As Integer = 1 To dgvMain.Columns.Count - 1
                    Dim col = dgvMain.Columns(i)
                    Dim w As Integer
                    If lockedColumnWidths.TryGetValue(col.Name, w) AndAlso col.Width <> w Then
                        col.Width = w
                    End If
                Next
            Finally
                isApplyingColumnWidths = False
            End Try
        End Sub

        Private Sub ToggleExpandInPlace(headerRowIndex As Integer, keyVal As String)
            If headerRowIndex < 0 OrElse headerRowIndex >= dgvMain.Rows.Count Then Exit Sub

            Dim isNowExpanded As Boolean
            If expandedKeys.Contains(keyVal) Then
                expandedKeys.Remove(keyVal)
                isNowExpanded = False
            Else
                expandedKeys.Add(keyVal)
                isNowExpanded = True
            End If

            Dim hRow = dgvMain.Rows(headerRowIndex)
            Dim meta = TryCast(hRow.Tag, RowMeta)
            Dim isAlt = If(meta IsNot Nothing, meta.IsAltHeader, False)
            hRow.Cells(0).ToolTipText = If(isNowExpanded, $"Collapse {keyVal}", $"Expand {keyVal}")
            ApplyHeaderExpandedStyle(hRow, isNowExpanded, isAlt)

            BeginGridUpdate()
            Try
                If isNowExpanded Then
                    Dim detailRows = BuildDetailGridRows(keyVal)
                    If detailRows.Count > 0 Then
                        dgvMain.Rows.InsertRange(headerRowIndex + 1, detailRows.ToArray())
                    End If
                Else
                    Dim i = headerRowIndex + 1
                    Dim removeCount = 0
                    While i < dgvMain.Rows.Count
                        Dim m = TryCast(dgvMain.Rows(i).Tag, RowMeta)
                        If m Is Nothing OrElse m.Kind = RowKind.HeaderRow OrElse Not String.Equals(m.KeyValue, keyVal, StringComparison.OrdinalIgnoreCase) Then
                            Exit While
                        End If
                        removeCount += 1
                        i += 1
                    End While
                    If removeCount > 0 Then
                        For k As Integer = 1 To removeCount
                            dgvMain.Rows.RemoveAt(headerRowIndex + 1)
                        Next
                    End If
                End If
                RestoreLockedColumnWidths()
            Finally
                EndGridUpdate(forceInvalidate:=False)
            End Try

            SyncFilterPositions()

            Dim firstRect = dgvMain.GetRowDisplayRectangle(headerRowIndex, cutOverflow:=False)
            Dim invalRect As New Rectangle(0, firstRect.Top, dgvMain.ClientSize.Width, Math.Max(firstRect.Height, dgvMain.ClientSize.Height - firstRect.Top))
            dgvMain.Invalidate(invalRect)
        End Sub

        Private Sub RebuildAllRows()
            BeginGridUpdate()
            Try
                RebuildAllRowsInternal()
            Finally
                EndGridUpdate()
            End Try
        End Sub

        Private Sub RebuildAllRowsInternal()
            If dtHeader Is Nothing Then Exit Sub

            Dim selectedKey As String = Nothing
            If dgvMain.CurrentRow IsNot Nothing AndAlso TypeOf dgvMain.CurrentRow.Tag Is RowMeta Then
                selectedKey = CType(dgvMain.CurrentRow.Tag, RowMeta).KeyValue
            End If

            Dim headerRows = GetFilteredAndSortedHeaders()
            lblFilterSummary.Text = $"{visibleHeaderCount} / {totalHeaderCount}"

            Dim hasHeaderKey = dtHeader.Columns.Contains(HeaderKeyColumn)
            Dim batch As New List(Of DataGridViewRow)(headerRows.Length * 4)

            For idx As Integer = 0 To headerRows.Length - 1
                Dim hRow = headerRows(idx)
                Dim keyVal = If(hasHeaderKey, Convert.ToString(hRow(HeaderKeyColumn)).Trim(), "")
                Dim isExpanded = expandedKeys.Contains(keyVal)
                Dim isAlt = ((idx Mod 2) = 1)
                batch.Add(CreateHeaderGridRow(hRow, isExpanded, isAlt))
                If isExpanded Then
                    batch.AddRange(BuildDetailGridRows(keyVal))
                End If
            Next

            dgvMain.ClearSelection()
            dgvMain.Rows.Clear()
            If batch.Count > 0 Then
                dgvMain.Rows.AddRange(batch.ToArray())
            End If

            RestoreLockedColumnWidths()
            UpdateSortGlyphs()

            If Not String.IsNullOrEmpty(selectedKey) Then
                For Each r As DataGridViewRow In dgvMain.Rows
                    Dim meta = TryCast(r.Tag, RowMeta)
                    If meta IsNot Nothing AndAlso meta.Kind = RowKind.HeaderRow AndAlso String.Equals(meta.KeyValue, selectedKey, StringComparison.OrdinalIgnoreCase) Then
                        If r.Cells.Count > 1 Then
                            dgvMain.CurrentCell = r.Cells(1)
                            r.Selected = True
                        End If
                        Exit For
                    End If
                Next
            End If
        End Sub

        Private Function FormatValue(colName As String, val As Object) As String
            If val Is Nothing OrElse IsDBNull(val) Then Return ""
            If DateColumns.Contains(colName) Then
                Dim dtVal As DateTime
                If DateTime.TryParse(val.ToString(), dtVal) Then
                    Return dtVal.ToString("dd/MM/yyyy", cultureID)
                End If
            ElseIf CurrencyColumns.Contains(colName) Then
                Dim decVal As Decimal
                If Decimal.TryParse(val.ToString(), NumberStyles.Any, CultureInfo.InvariantCulture, decVal) OrElse
                   Decimal.TryParse(val.ToString(), NumberStyles.Any, cultureID, decVal) Then
                    Return decVal.ToString("N0", cultureID)
                End If
            ElseIf IntegerColumns.Contains(colName) Then
                Dim intVal As Integer
                If Integer.TryParse(val.ToString(), intVal) Then
                    Return intVal.ToString("N0", cultureID)
                End If
            End If
            Return val.ToString()
        End Function

        Private Sub StartRipple(keyVal As String, rowIndex As Integer, cellBounds As Rectangle)
            rippleStates(keyVal) = New RippleState With {
                .RowIndex = rowIndex,
                .Radius = 2.0F,
                .MaxRadius = 12.0F,
                .Alpha = 180,
                .Center = New PointF(cellBounds.Left + cellBounds.Width / 2.0F, cellBounds.Top + cellBounds.Height / 2.0F)
            }
            If Not rippleTimer.Enabled Then
                rippleTimer.Start()
            End If
        End Sub

        Private Sub RippleTimer_Tick(sender As Object, e As EventArgs)
            If rippleStates.Count = 0 Then
                rippleTimer.Stop()
                Exit Sub
            End If

            Dim finishedKeys As New List(Of String)()
            For Each kvp In rippleStates
                Dim st = kvp.Value
                st.Radius += 1.5F
                st.Alpha -= 22
                If st.Alpha <= 0 OrElse st.Radius >= st.MaxRadius Then
                    finishedKeys.Add(kvp.Key)
                ElseIf st.RowIndex >= 0 AndAlso st.RowIndex < dgvMain.Rows.Count Then
                    Dim cellRect = dgvMain.GetCellDisplayRectangle(0, st.RowIndex, cutOverflow:=False)
                    If cellRect.Width > 0 AndAlso cellRect.Height > 0 Then
                        dgvMain.Invalidate(cellRect)
                    End If
                End If
            Next

            For Each k In finishedKeys
                rippleStates.Remove(k)
            Next

            If rippleStates.Count = 0 Then
                rippleTimer.Stop()
            End If
        End Sub

        Private Sub dgvMain_CellMouseDown(sender As Object, e As DataGridViewCellMouseEventArgs)
            If e.Button <> MouseButtons.Right OrElse e.RowIndex < 0 OrElse e.ColumnIndex < 0 Then Exit Sub
            contextCellRow = e.RowIndex
            contextCellCol = e.ColumnIndex
            dgvMain.CurrentCell = dgvMain.Rows(e.RowIndex).Cells(Math.Max(1, e.ColumnIndex))
            dgvMain.Rows(e.RowIndex).Selected = True

            Dim meta = TryCast(dgvMain.Rows(e.RowIndex).Tag, RowMeta)
            mnuToggleRowExpand.Visible = (meta IsNot Nothing AndAlso meta.Kind = RowKind.HeaderRow)
            mnuCopyCell.Visible = (meta IsNot Nothing AndAlso meta.Kind = RowKind.HeaderRow AndAlso e.ColumnIndex > 0)

            ctxRowMenu.Show(dgvMain, dgvMain.PointToClient(Cursor.Position))
        End Sub

        Private Sub mnuToggleRowExpand_Click(sender As Object, e As EventArgs)
            If contextCellRow < 0 OrElse contextCellRow >= dgvMain.Rows.Count Then Exit Sub
            Dim meta = TryCast(dgvMain.Rows(contextCellRow).Tag, RowMeta)
            If meta Is Nothing OrElse meta.Kind <> RowKind.HeaderRow Then Exit Sub
            ToggleExpandInPlace(contextCellRow, meta.KeyValue)
        End Sub

        Private Sub mnuCopyCell_Click(sender As Object, e As EventArgs)
            If contextCellRow < 0 OrElse contextCellCol <= 0 Then Exit Sub
            Dim val = Convert.ToString(dgvMain.Rows(contextCellRow).Cells(contextCellCol).Value)
            If Not String.IsNullOrEmpty(val) Then Clipboard.SetText(val)
        End Sub

        Private Sub mnuCopyRow_Click(sender As Object, e As EventArgs)
            If contextCellRow < 0 OrElse contextCellRow >= dgvMain.Rows.Count Then Exit Sub
            Dim r = dgvMain.Rows(contextCellRow)
            Dim meta = TryCast(r.Tag, RowMeta)
            If meta Is Nothing Then Exit Sub

            If meta.Kind = RowKind.HeaderRow Then
                Dim vals As New List(Of String)()
                For i As Integer = 1 To r.Cells.Count - 1
                    vals.Add(Convert.ToString(r.Cells(i).Value))
                Next
                Clipboard.SetText(String.Join(vbTab, vals))
            ElseIf meta.DetailRow IsNot Nothing AndAlso dtDetail IsNot Nothing Then
                Dim vals As New List(Of String)()
                For Each c As DataColumn In GetVisibleDetailColumns()
                    vals.Add(FormatValue(c.ColumnName, meta.DetailRow(c)))
                Next
                Clipboard.SetText(String.Join(vbTab, vals))
            End If
        End Sub

        Private Sub dgvMain_KeyDown(sender As Object, e As KeyEventArgs)
            If dgvMain.CurrentRow Is Nothing Then Exit Sub
            Dim meta = TryCast(dgvMain.CurrentRow.Tag, RowMeta)
            If meta Is Nothing OrElse meta.Kind <> RowKind.HeaderRow Then Exit Sub

            If e.KeyCode = Keys.Space OrElse e.KeyCode = Keys.Enter Then
                Dim cellRect = dgvMain.GetCellDisplayRectangle(0, dgvMain.CurrentRow.Index, cutOverflow:=False)
                StartRipple(meta.KeyValue, dgvMain.CurrentRow.Index, cellRect)
                ToggleExpandInPlace(dgvMain.CurrentRow.Index, meta.KeyValue)
                e.Handled = True
            End If
        End Sub

        Private Sub dgvMain_CellMouseMove(sender As Object, e As DataGridViewCellMouseEventArgs)
            Dim isToggle = (e.RowIndex >= 0 AndAlso e.ColumnIndex = 0)
            If isToggle Then
                Dim meta = TryCast(dgvMain.Rows(e.RowIndex).Tag, RowMeta)
                isToggle = (meta IsNot Nothing AndAlso meta.Kind = RowKind.HeaderRow)
            End If

            If isToggle <> lastHoverWasToggle Then
                lastHoverWasToggle = isToggle
                dgvMain.Cursor = If(isToggle, Cursors.Hand, Cursors.Default)
            End If

            If e.RowIndex <> hoverRowIndex Then
                Dim prev = hoverRowIndex
                hoverRowIndex = e.RowIndex
                If prev >= 0 AndAlso prev < dgvMain.Rows.Count Then
                    dgvMain.InvalidateRow(prev)
                End If
                If hoverRowIndex >= 0 AndAlso hoverRowIndex < dgvMain.Rows.Count Then
                    dgvMain.InvalidateRow(hoverRowIndex)
                End If
            End If
        End Sub

        Private Sub dgvMain_CellMouseLeave(sender As Object, e As DataGridViewCellEventArgs)
            If hoverRowIndex <> -1 Then
                Dim prev = hoverRowIndex
                hoverRowIndex = -1
                If prev >= 0 AndAlso prev < dgvMain.Rows.Count Then
                    dgvMain.InvalidateRow(prev)
                End If
            End If
        End Sub

        Private Sub dgvMain_CellContentClick(sender As Object, e As DataGridViewCellEventArgs)
            If e.RowIndex < 0 Then Exit Sub
            If dgvMain.Columns(e.ColumnIndex).Name <> "colToggle" Then Exit Sub

            Dim meta = TryCast(dgvMain.Rows(e.RowIndex).Tag, RowMeta)
            If meta Is Nothing OrElse meta.Kind <> RowKind.HeaderRow Then Exit Sub

            Dim cellRect = dgvMain.GetCellDisplayRectangle(e.ColumnIndex, e.RowIndex, cutOverflow:=False)
            StartRipple(meta.KeyValue, e.RowIndex, cellRect)
            ToggleExpandInPlace(e.RowIndex, meta.KeyValue)
        End Sub

        Private Function CreateRoundedRectPath(rect As Rectangle, radius As Integer) As GraphicsPath
            Dim path As New GraphicsPath()
            Dim r = Math.Max(1, Math.Min(radius, Math.Min(rect.Width, rect.Height) \ 2))
            Dim d = r * 2
            path.AddArc(rect.X, rect.Y, d, d, 180, 90)
            path.AddArc(rect.Right - d, rect.Y, d, d, 270, 90)
            path.AddArc(rect.Right - d, rect.Bottom - d, d, d, 0, 90)
            path.AddArc(rect.X, rect.Bottom - d, d, d, 90, 90)
            path.CloseFigure()
            Return path
        End Function

        Private Sub dgvMain_CellPainting(sender As Object, e As DataGridViewCellPaintingEventArgs)
            Dim g = e.Graphics
            Dim prevSmooth = g.SmoothingMode
            g.SmoothingMode = SmoothingMode.AntiAlias

            If e.RowIndex = -1 Then
                Using br As New LinearGradientBrush(e.CellBounds, Color.FromArgb(30, 41, 59), Color.FromArgb(15, 23, 42), LinearGradientMode.Vertical)
                    g.FillRectangle(br, e.CellBounds)
                End Using
                Using topHi As New Pen(Color.FromArgb(71, 85, 105), 1.0F)
                    g.DrawLine(topHi, e.CellBounds.Left, e.CellBounds.Top, e.CellBounds.Right, e.CellBounds.Top)
                End Using
                Using botBevel As New Pen(colorAccent, 2.0F)
                    g.DrawLine(botBevel, e.CellBounds.Left, e.CellBounds.Bottom - 1, e.CellBounds.Right, e.CellBounds.Bottom - 1)
                End Using
                Using sepPen As New Pen(Color.FromArgb(51, 65, 85), 1.0F)
                    g.DrawLine(sepPen, e.CellBounds.Right - 1, e.CellBounds.Top + 6, e.CellBounds.Right - 1, e.CellBounds.Bottom - 6)
                End Using

                If e.ColumnIndex = 0 Then
                    Dim cx = e.CellBounds.Left + e.CellBounds.Width / 2.0F
                    Dim cy = e.CellBounds.Top + e.CellBounds.Height / 2.0F
                    Using p As New Pen(Color.FromArgb(165, 180, 252), 1.5F) With {.StartCap = LineCap.Round, .EndCap = LineCap.Round}
                        g.DrawLine(p, cx - 3.5F, cy - 1.5F, cx, cy + 2.0F)
                        g.DrawLine(p, cx, cy + 2.0F, cx + 3.5F, cy - 1.5F)
                    End Using
                Else
                    Dim colName = dgvMain.Columns(e.ColumnIndex).Name
                    Dim alignEnum = ResolveHeaderTitleAlign(colName)
                    Using txtBrush As New SolidBrush(dgvMain.ColumnHeadersDefaultCellStyle.ForeColor)
                        Dim sf As New StringFormat()
                        Try
                            sf.LineAlignment = StringAlignment.Center
                            sf.Alignment = ToStringAlignment(alignEnum)
                            sf.Trimming = StringTrimming.EllipsisCharacter
                            Dim textRect As New Rectangle(e.CellBounds.Left + 8, e.CellBounds.Top, Math.Max(8, e.CellBounds.Width - 16), e.CellBounds.Height)
                            g.DrawString(dgvMain.Columns(e.ColumnIndex).HeaderText, fontColumnHeader, txtBrush, textRect, sf)
                        Finally
                            sf.Dispose()
                        End Try
                    End Using
                End If

                g.SmoothingMode = prevSmooth
                e.Handled = True
                Exit Sub
            End If

            If e.RowIndex < 0 OrElse e.ColumnIndex <> 0 Then
                g.SmoothingMode = prevSmooth
                Exit Sub
            End If

            Dim meta = TryCast(dgvMain.Rows(e.RowIndex).Tag, RowMeta)
            If meta Is Nothing OrElse meta.Kind <> RowKind.HeaderRow Then
                g.SmoothingMode = prevSmooth
                Exit Sub
            End If

            e.PaintBackground(e.CellBounds, True)

            Dim isExpanded = expandedKeys.Contains(meta.KeyValue)
            Dim diameter = 12
            Dim cxCell = e.CellBounds.Left + e.CellBounds.Width / 2.0F
            Dim cyCell = e.CellBounds.Top + e.CellBounds.Height / 2.0F
            Dim circleRect As New RectangleF(cxCell - diameter / 2.0F, cyCell - diameter / 2.0F, diameter, diameter)

            Dim ripple As RippleState = Nothing
            If rippleStates.TryGetValue(meta.KeyValue, ripple) Then
                Dim rRect As New RectangleF(
                    ripple.Center.X - ripple.Radius,
                    ripple.Center.Y - ripple.Radius,
                    ripple.Radius * 2.0F,
                    ripple.Radius * 2.0F
                )
                Using rPen As New Pen(Color.FromArgb(Math.Max(0, Math.Min(255, ripple.Alpha)), colorAccent), 1.5F)
                    g.DrawEllipse(rPen, rRect)
                End Using
            End If

            Dim shadowRect As New RectangleF(circleRect.X, circleRect.Y + 1.0F, circleRect.Width, circleRect.Height)
            Using shBrush As New SolidBrush(Color.FromArgb(55, 15, 23, 42))
                g.FillEllipse(shBrush, shadowRect)
            End Using

            Dim topColor = If(isExpanded, Color.FromArgb(129, 140, 248), Color.White)
            Dim botColor = If(isExpanded, Color.FromArgb(67, 56, 202), Color.FromArgb(203, 213, 225))
            Using gradBrush As New LinearGradientBrush(circleRect, topColor, botColor, LinearGradientMode.Vertical)
                g.FillEllipse(gradBrush, circleRect)
            End Using

            Dim borderColor = If(isExpanded, Color.FromArgb(49, 46, 129), Color.FromArgb(100, 116, 139))
            Using borderPen As New Pen(borderColor, 1.0F)
                g.DrawEllipse(borderPen, circleRect)
            End Using

            Dim signColor = If(isExpanded, Color.White, Color.FromArgb(30, 41, 59))
            Dim arm = 3.0F
            Using signPen As New Pen(signColor, 1.5F) With {.StartCap = LineCap.Round, .EndCap = LineCap.Round}
                g.DrawLine(signPen, cxCell - arm, cyCell, cxCell + arm, cyCell)
                If Not isExpanded Then
                    g.DrawLine(signPen, cxCell, cyCell - arm, cxCell, cyCell + arm)
                End If
            End Using

            g.SmoothingMode = prevSmooth
            e.Handled = True
        End Sub

        Private Sub dgvMain_RowPostPaint(sender As Object, e As DataGridViewRowPostPaintEventArgs)
            If e.RowIndex < 0 OrElse e.RowIndex >= dgvMain.Rows.Count Then Exit Sub
            Dim meta = TryCast(dgvMain.Rows(e.RowIndex).Tag, RowMeta)
            If meta Is Nothing OrElse meta.Kind <> RowKind.HeaderRow Then Exit Sub

            Dim g = e.Graphics
            Dim isSelected = dgvMain.Rows(e.RowIndex).Selected
            Dim isExpanded = expandedKeys.Contains(meta.KeyValue)

            Using topLight As New Pen(Color.FromArgb(140, 255, 255, 255), 1.0F)
                g.DrawLine(topLight, e.RowBounds.Left, e.RowBounds.Top, e.RowBounds.Right, e.RowBounds.Top)
            End Using
            Using botShade As New Pen(Color.FromArgb(70, 148, 163, 184), 1.0F)
                g.DrawLine(botShade, e.RowBounds.Left, e.RowBounds.Bottom - 1, e.RowBounds.Right, e.RowBounds.Bottom - 1)
            End Using

            If isSelected OrElse isExpanded Then
                Dim barColor = If(isSelected, colorAccent, Color.FromArgb(129, 140, 248))
                Using br As New SolidBrush(barColor)
                    g.FillRectangle(br, e.RowBounds.Left, e.RowBounds.Top, 4, e.RowBounds.Height)
                End Using
            End If
        End Sub

        Private Sub dgvMain_RowPrePaint(sender As Object, e As DataGridViewRowPrePaintEventArgs)
            If e.RowIndex < 0 OrElse dtDetail Is Nothing Then Exit Sub
            Dim meta = TryCast(dgvMain.Rows(e.RowIndex).Tag, RowMeta)
            If meta Is Nothing Then Exit Sub

            If meta.Kind = RowKind.HeaderRow Then
                If e.RowIndex = hoverRowIndex AndAlso Not dgvMain.Rows(e.RowIndex).Selected Then
                    dgvMain.Rows(e.RowIndex).DefaultCellStyle.BackColor = colorHeaderHover
                Else
                    Dim isExp = expandedKeys.Contains(meta.KeyValue)
                    dgvMain.Rows(e.RowIndex).DefaultCellStyle.BackColor = If(isExp, colorHeaderExpanded, If(meta.IsAltHeader, colorHeaderAlt, colorHeaderNormal))
                End If
                Exit Sub
            End If

            Dim rowRect As New Rectangle(
                0,
                e.RowBounds.Top,
                Math.Max(0, dgvMain.ClientSize.Width),
                e.RowBounds.Height
            )
            If rowRect.Width <= 0 OrElse rowRect.Height <= 0 Then
                e.Handled = True
                Exit Sub
            End If

            Dim g = e.Graphics
            Dim prevClip = g.ClipBounds
            Dim prevSmooth = g.SmoothingMode
            g.SetClip(rowRect)
            g.SmoothingMode = SmoothingMode.AntiAlias

            Try
                Using canvasBrush As New SolidBrush(colorCanvas)
                    g.FillRectangle(canvasBrush, rowRect)
                End Using

                Dim connectorX = rowRect.Left + 15
                Using connectorPen As New Pen(Color.FromArgb(129, 140, 248), 1.6F)
                    Dim bottomY = If(meta.Kind = RowKind.DetailFooterBar, rowRect.Top + rowRect.Height \ 2, rowRect.Bottom)
                    g.DrawLine(connectorPen, connectorX, rowRect.Top, connectorX, bottomY)
                    If meta.Kind = RowKind.DetailHeaderBar Then
                        Dim midY = rowRect.Top + rowRect.Height \ 2
                        g.DrawLine(connectorPen, connectorX, midY, connectorX + 12, midY)
                    End If
                End Using

                Dim cardLeft = rowRect.Left + 29
                Dim cardRight = rowRect.Right - 14
                If cardRight - cardLeft > 60 Then
                    Dim cardRect As New Rectangle(cardLeft, rowRect.Top, cardRight - cardLeft, rowRect.Height)
                    Dim isHeaderBar = (meta.Kind = RowKind.DetailHeaderBar)
                    Dim isFooterBar = (meta.Kind = RowKind.DetailFooterBar)
                    Dim isHover = (e.RowIndex = hoverRowIndex AndAlso meta.Kind = RowKind.DetailItemRow)

                    If isFooterBar Then
                        Dim shRect As New Rectangle(cardRect.Left + 2, cardRect.Top + 2, cardRect.Width - 2, cardRect.Height)
                        Using shBrush As New SolidBrush(Color.FromArgb(35, 15, 23, 42))
                            g.FillRectangle(shBrush, shRect)
                        End Using
                    End If

                    Dim cardFill = If(isHeaderBar, Color.FromArgb(224, 231, 255),
                                   If(isFooterBar, Color.FromArgb(241, 245, 249),
                                   If(isHover, Color.FromArgb(238, 242, 255), _detailCardBackColor)))

                    If isHeaderBar OrElse isFooterBar Then
                        Using path = CreateRoundedRectPath(cardRect, 6)
                            Using cardBrush As New LinearGradientBrush(cardRect, Color.FromArgb(248, 250, 252), cardFill, LinearGradientMode.Vertical)
                                g.FillPath(cardBrush, path)
                            End Using
                            Using cardBorder As New Pen(Color.FromArgb(165, 180, 252), 1.0F)
                                g.DrawPath(cardBorder, path)
                            End Using
                        End Using
                    Else
                        Using cardBrush As New SolidBrush(cardFill)
                            g.FillRectangle(cardBrush, cardRect)
                        End Using
                        Using cardBorder As New Pen(Color.FromArgb(148, 163, 184), 1.0F)
                            g.DrawLine(cardBorder, cardRect.Left, cardRect.Top, cardRect.Left, cardRect.Bottom)
                            g.DrawLine(cardBorder, cardRect.Right - 1, cardRect.Top, cardRect.Right - 1, cardRect.Bottom)
                        End Using
                        Using itemSep As New Pen(Color.FromArgb(226, 232, 240))
                            g.DrawLine(itemSep, cardRect.Left + 1, cardRect.Bottom - 1, cardRect.Right - 2, cardRect.Bottom - 1)
                        End Using
                    End If

                    If isFooterBar Then
                        Dim labelText = If(meta.DetailCount = 0,
                                           EmptyDetailText,
                                           String.Format(cultureID, DetailFooterFormat, meta.DetailCount))
                        Using ftrBrush As New SolidBrush(Color.FromArgb(71, 85, 105))
                            Dim sf As New StringFormat()
                            Try
                                sf.LineAlignment = StringAlignment.Center
                                sf.Alignment = StringAlignment.Near
                                g.DrawString(labelText, fontDetailFooter, ftrBrush, New Rectangle(cardRect.Left + 12, cardRect.Top, cardRect.Width - 110, cardRect.Height), sf)
                            Finally
                                sf.Dispose()
                            End Try
                        End Using

                        Dim badgeRect As New Rectangle(cardRect.Right - 66, cardRect.Top + 5, 54, cardRect.Height - 10)
                        Using bPath = CreateRoundedRectPath(badgeRect, 6)
                            Using bBrush As New LinearGradientBrush(badgeRect, Color.FromArgb(238, 242, 255), Color.FromArgb(199, 210, 254), LinearGradientMode.Vertical)
                                g.FillPath(bBrush, bPath)
                            End Using
                            Using bBorder As New Pen(Color.FromArgb(129, 140, 248), 1.0F)
                                g.DrawPath(bBorder, bPath)
                            End Using
                            Using bTxt As New SolidBrush(Color.FromArgb(55, 48, 163))
                                Dim sf As New StringFormat()
                                Try
                                    sf.Alignment = StringAlignment.Center
                                    sf.LineAlignment = StringAlignment.Center
                                    g.DrawString(meta.DetailCount.ToString("N0", cultureID), fontSummary, bTxt, badgeRect, sf)
                                Finally
                                    sf.Dispose()
                                End Try
                            End Using
                        End Using
                    Else
                        DrawDetailColumns(g, cardRect, isHeaderBar, meta.DetailRow)
                    End If
                End If
            Finally
                g.SmoothingMode = prevSmooth
                g.SetClip(prevClip)
            End Try

            e.Handled = True
        End Sub

        Private Sub DrawDetailColumns(g As Graphics, cardRect As Rectangle, isHeader As Boolean, dRow As DataRow)
            Dim visibleCols = GetVisibleDetailColumns()
            Dim colCount = visibleCols.Count
            If colCount = 0 Then Exit Sub

            Dim leftOffset = cardRect.Left + 12
            Dim usableWidth = Math.Max(120, cardRect.Width - 24)

            Dim widths(colCount - 1) As Integer
            Dim weights(colCount - 1) As Double
            Dim totalWeight = 0.0

            For i As Integer = 0 To colCount - 1
                Dim colName = visibleCols(i).ColumnName
                Dim w = 1.0
                If String.Equals(colName, DetailKeyColumn, StringComparison.OrdinalIgnoreCase) Then
                    w = 1.25
                ElseIf colName.IndexOf("Nama", StringComparison.OrdinalIgnoreCase) >= 0 OrElse colName.IndexOf("Deskripsi", StringComparison.OrdinalIgnoreCase) >= 0 Then
                    w = 1.85
                ElseIf CurrencyColumns.Contains(colName) Then
                    w = 1.2
                ElseIf IntegerColumns.Contains(colName) Then
                    w = 0.75
                Else
                    w = 0.85
                End If
                weights(i) = w
                totalWeight += w
            Next

            Dim minColWidth = If(colCount >= 6, 36, 48)
            Dim running = 0
            For i As Integer = 0 To colCount - 1
                If i = colCount - 1 Then
                    widths(i) = Math.Max(minColWidth, usableWidth - running)
                Else
                    widths(i) = Math.Max(minColWidth, CInt(Math.Floor(usableWidth * (weights(i) / totalWeight))))
                    running += widths(i)
                End If
            Next

            Dim prevClip = g.ClipBounds
            g.SetClip(cardRect)

            Dim f = If(isHeader, fontDetailHeader, fontDetailRow)
            Try
                Using textBrush As New SolidBrush(If(isHeader, _detailHeaderForeColor, Color.FromArgb(51, 65, 85)))
                    Using dividerPen As New Pen(Color.FromArgb(226, 232, 240))
                        Dim curLeft = leftOffset
                        For i As Integer = 0 To colCount - 1
                            Dim col = visibleCols(i)
                            Dim w = widths(i)

                            If i > 0 Then
                                g.DrawLine(dividerPen, curLeft - 5, cardRect.Top + 5, curLeft - 5, cardRect.Bottom - 5)
                            End If

                            Dim alignEnum = If(isHeader,
                                               ResolveDetailHeaderAlign(col.ColumnName),
                                               ResolveDetailValueAlign(col.ColumnName))

                            Dim sf As New StringFormat()
                            Try
                                sf.LineAlignment = StringAlignment.Center
                                sf.Alignment = ToStringAlignment(alignEnum)
                                sf.Trimming = StringTrimming.EllipsisCharacter
                                Dim cellRect As New Rectangle(curLeft, cardRect.Top, Math.Max(16, w - 10), cardRect.Height)
                                Dim txt = If(isHeader, col.ColumnName, If(dRow Is Nothing, "", FormatValue(col.ColumnName, dRow(col))))
                                g.DrawString(txt, f, textBrush, cellRect, sf)
                            Finally
                                sf.Dispose()
                            End Try

                            curLeft += w
                        Next
                    End Using
                End Using
            Finally
                g.SetClip(prevClip)
            End Try
        End Sub

        Private Sub dgvMain_PaintOverlay(sender As Object, e As PaintEventArgs)
            If dgvMain.Rows.Count > 0 OrElse dtHeader Is Nothing Then Exit Sub

            Dim rect As New Rectangle(0, dgvMain.ColumnHeadersHeight, dgvMain.ClientSize.Width, Math.Max(40, dgvMain.ClientSize.Height - dgvMain.ColumnHeadersHeight))
            Using brush As New SolidBrush(Color.FromArgb(100, 116, 139))
                Dim sf As New StringFormat()
                Try
                    sf.Alignment = StringAlignment.Center
                    sf.LineAlignment = StringAlignment.Center
                    e.Graphics.DrawString("Tidak ada data yang cocok dengan filter.", fontEmptyState, brush, rect, sf)
                Finally
                    sf.Dispose()
                End Try
            End Using
        End Sub

        Protected Overrides Sub Dispose(disposing As Boolean)
            If disposing Then
                rippleTimer.Stop()
                rippleTimer.Dispose()
                ctxHeaderMenu.Dispose()
                ctxRowMenu.Dispose()
                fontColumnHeader.Dispose()
                fontHeaderValue.Dispose()
                fontHeaderKey.Dispose()
                fontDetailHeader.Dispose()
                fontDetailRow.Dispose()
                fontDetailFooter.Dispose()
                fontFilter.Dispose()
                fontSummary.Dispose()
                fontEmptyState.Dispose()
                toolTipMain.Dispose()
            End If
            MyBase.Dispose(disposing)
        End Sub
    End Class
End Namespace