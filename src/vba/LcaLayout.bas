Attribute VB_Name = "LcaLayout"
Option Explicit

' The blocks of the simulator are split by video: "LCA" keeps the cover and the whole machine (P12) and
' every other block lives on the sheet of its topic, below that sheet's drawing (from row 45 down).
' Every panel keeps its own addresses relative to A1 of a 20-column block (A..T) and shifts them by its
' block origin (ROW_BASE, COL_BASE) with LcaShift / LcaCell. Columns beyond T are clamped to the block.
'
'   LCA                cover 1-26, P12 machine 28-95
'   1 Procesador       P04 CPU+detail 45-116, P04 diagram 119-160, P15 arithmetic 163-250
'   2 Buses            P05/P06 buses 45-116, P05b control word 119-166
'   3 Cache            P09 caches 45-87, P10 cache+paging 90-136
'   4 Memoria Virtual  P07 pages 45-77, P08 swap+CLOCK 80-149, P17 memory demo 152-219
'   5 Teclado y LCD    P13 keyboard 45-80, P14 LCD 83-118, P16 echo 121-175
'   6 Programas        P11 editor 45-142
' Long traces live on the separate "Logs" sheet (LcaLogs). All of them read the same engine.
Public Const LCA_SHEET As String = "LCA"
Public Const LCA_BLOCK_COLS As Long = 20

Public Const LCA_BASE_COVER As Long = 0
Public Const LCA_COL_COVER As Long = 0
Public Const LCA_BASE_MACHINE As Long = 27
Public Const LCA_COL_MACHINE As Long = 0
Public Const LCA_BASE_CPU As Long = 44
Public Const LCA_COL_CPU As Long = 0
Public Const LCA_BASE_DIAGRAM As Long = 118
Public Const LCA_COL_DIAGRAM As Long = 0
Public Const LCA_BASE_EDITOR As Long = 44
Public Const LCA_COL_EDITOR As Long = 0
Public Const LCA_BASE_CACHE_PATH As Long = 89
Public Const LCA_COL_CACHE_PATH As Long = 0
Public Const LCA_BASE_KEYBOARD As Long = 44
Public Const LCA_COL_KEYBOARD As Long = 0
Public Const LCA_BASE_LCD As Long = 82
Public Const LCA_COL_LCD As Long = 0
Public Const LCA_BASE_BUS As Long = 44
Public Const LCA_COL_BUS As Long = 0
Public Const LCA_BASE_MMU As Long = 44
Public Const LCA_COL_MMU As Long = 0
Public Const LCA_BASE_PAGER As Long = 79
Public Const LCA_COL_PAGER As Long = 0
Public Const LCA_BASE_CACHE As Long = 44
Public Const LCA_COL_CACHE As Long = 0
Public Const LCA_BASE_ARITH As Long = 162
Public Const LCA_COL_ARITH As Long = 0
Public Const LCA_BASE_ECHO As Long = 120
Public Const LCA_COL_ECHO As Long = 0
Public Const LCA_BASE_MICRO As Long = 118
Public Const LCA_COL_MICRO As Long = 0
Public Const LCA_BASE_MEM As Long = 151
Public Const LCA_COL_MEM As Long = 0

Public Const LCA_VISUAL_ROWS As Long = 43       ' rows of the drawing on top of each video sheet

Private Const GRID_LAST_ROW As Long = 262
Private Const GRID_LAST_COL As Long = 20
Private Const BG As Long = 2758415          ' RGB(15, 23, 42)

' Builds the whole dashboard. Two passes: the first settles the shared row heights of blocks that sit
' side by side, the second places every shape on its final cells. Removes the old sheets (Inicio, the
' P04 test report, the one-sheet-per-panel layout), keeps the logo, builds the Logs sheet and opens
' on the cover. The workbook ends with LCA, the eight video sheets and Logs.
Public Sub ConstruirLca()
    Dim ws As Worksheet, item As Variant, previous As Boolean, i As Long, pass As Long
    Application.ScreenUpdating = False
    Set ws = LcaSheet(True)
    For i = ws.Shapes.Count To 1 Step -1
        If ws.Shapes(i).Name <> LCA_LOGO_SHAPE Then ws.Shapes(i).Delete
    Next i
    PreserveLogo ws
    previous = Application.DisplayAlerts
    Application.DisplayAlerts = False
    For Each item In Array("CPU", "CPU Diagrama", "P05 Buses", "P09 Caches", "P07 Paginas", "P08 Swap", "P04 Tests", "Inicio")
        For Each ws In ThisWorkbook.Worksheets
            If ws.Name = CStr(item) Then
                ws.Delete
                Exit For
            End If
        Next ws
    Next item
    Application.DisplayAlerts = previous
    Set ws = LcaSheet(True)
    If ws.Index <> 1 Then ws.Move Before:=ThisWorkbook.Worksheets(1)
    For i = ws.Shapes.Count To 1 Step -1
        If ws.Shapes(i).Name <> LCA_LOGO_SHAPE Then ws.Shapes(i).Delete
    Next i
    ws.Cells.UnMerge
    ws.Cells.Clear
    ws.Cells.Validation.Delete
    ws.Rows.RowHeight = 12
    Alturas ws, 0, "24x1 30x1 24x26 34x1 24x4 23x15 46x1 23x24 20x1 23x22"
    ws.Range(ws.Cells(1, 1), ws.Cells(GRID_LAST_ROW, GRID_LAST_COL)).Interior.Color = BG
    PrepararHojasBloques
    For pass = 1 To 2
        ConstruirPortada
        ConstruirPanelEditor
        ConstruirDiagramaCpu
        ConstruirPanelCpu
        ConstruirCpuDetalle
        ConstruirPanelBuses
        ConstruirBusDetalle
        ConstruirPanelPaginas
        ConstruirMmuDetalle
        ConstruirPanelSwap
        ConstruirMemoriaDetalle
        ConstruirPanelCaches
        ConstruirPanelCachePaginacion
        ConstruirPanelTeclado
        ConstruirPanelLcd
        ConstruirPanelMaquina
        ConstruirPanelAritmetica
        ConstruirPanelEco
        ConstruirPanelMicro
        ConstruirPanelMemoria
    Next pass
    PintarHuecos
    LcaPulirBandas
    ConstruirLogs
    ConstruirHojasVideo
    MemoriaDetalleActualizar
    PanelActualizar
    ws.Activate
    Application.ScreenUpdating = True
    LcaIrPortada
End Sub

' Sheets 1 to 6 hold blocks: they start empty and dark on every build (columns past AZ are kept, there
' the sheet of programs stores what the user saved).
Private Sub PrepararHojasBloques()
    Dim n As Long, i As Long, ws As Worksheet
    For n = 1 To 6
        Set ws = LcaHomeByNumber(n, True)
        For i = ws.Shapes.Count To 1 Step -1
            ws.Shapes(i).Delete
        Next i
        With ws.Range("A1:AZ400")
            .UnMerge
            .Clear
            .Validation.Delete
        End With
        ws.Rows("1:400").RowHeight = 12
        ws.Rows("1:" & CStr(LCA_VISUAL_ROWS)).RowHeight = 15      ' final before any shape is placed
        LcaSetColumns ws
        ws.Range(ws.Cells(1, 1), ws.Cells(GRID_LAST_ROW, 52)).Interior.Color = BG
    Next n
    Alturas LcaHomeByNumber(1, True), 44, "23x1 25x1 23x2 30x1 23x10 24x2 23x34 20x1 34x1 20x1 34x2 20x13 34x1 20x2"
    Alturas LcaHomeByNumber(1, True), 118, "20x35 23x3 34x1 23x3"
    Alturas LcaHomeByNumber(1, True), 162, "34x2 20x13 34x1 20x38 23x3 34x1 23x30"
    Alturas LcaHomeByNumber(2, True), 44, "23x23 25x1 23x2 30x1 23x10 24x2 23x33"
    Alturas LcaHomeByNumber(2, True), 118, "23x3 34x1 23x44"
    Alturas LcaHomeByNumber(3, True), 44, "23x6 24x2 23x34 20x1"
    Alturas LcaHomeByNumber(3, True), 89, "23x1 30x1 23x10 24x2 23x33"
    Alturas LcaHomeByNumber(4, True), 44, "24x1 30x1 24x26 34x1 24x4"
    Alturas LcaHomeByNumber(4, True), 79, "23x14 46x1 23x24 20x1 23x23 25x1 23x2 30x1 23x3"
    Alturas LcaHomeByNumber(4, True), 151, "20x1 34x2 20x13 34x1 20x38 23x3 34x1 23x9"
    Alturas LcaHomeByNumber(5, True), 44, "24x1 30x1 24x26 34x1 24x4 23x3"
    Alturas LcaHomeByNumber(5, True), 82, "23x11 46x1 23x24"
    Alturas LcaHomeByNumber(5, True), 120, "20x1 34x1 20x1 34x2 20x13 34x1 20x36"
    Alturas LcaHomeByNumber(6, True), 44, "24x1 30x1 24x26 34x1 24x4 23x15 46x1 23x24 20x1 23x23 25x1"
End Sub

' Row heights of one block, as "heightxcount" runs. The panels were drawn for these heights.
Private Sub Alturas(ByVal ws As Worksheet, ByVal base As Long, ByVal runs As String)
    Dim run As Variant, parts As Variant, r As Long
    r = base + 1
    For Each run In Split(runs, " ")
        parts = Split(run, "x")
        ws.Rows(CStr(r) & ":" & CStr(r + CLng(parts(1)) - 1)).RowHeight = Val(parts(0))
        r = r + CLng(parts(1))
    Next run
End Sub

' Some panels clear their last column without painting it again: no white gutters.
Private Sub PintarHuecos()
    Dim n As Long, r As Long, ws As Worksheet
    For n = 1 To 6
        Set ws = LcaHomeByNumber(n, True)
        For r = LCA_VISUAL_ROWS + 1 To GRID_LAST_ROW
            If ws.Cells(r, LCA_BLOCK_COLS).Interior.ColorIndex = xlColorIndexNone Then ws.Cells(r, LCA_BLOCK_COLS).Interior.Color = BG
        Next r
    Next n
End Sub

' Number of the video sheet that holds the block of a shape name (0 = the LCA sheet).
Public Function LcaHomeNumber(ByVal marker As String) As Long
    Select Case Left$(marker, InStr(marker, "_"))
        Case "P04_", "P04D_", "D_", "P15_": LcaHomeNumber = 1
        Case "P05_", "P05D_", "P05B_": LcaHomeNumber = 2
        Case "P09_", "P10_": LcaHomeNumber = 3
        Case "P07_", "P07D_", "P08_", "P08D_", "P17_": LcaHomeNumber = 4
        Case "P13_", "P14_", "P16_": LcaHomeNumber = 5
        Case "P11_": LcaHomeNumber = 6
    End Select
End Function

Private Function LcaHomeByNumber(ByVal n As Long, ByVal create As Boolean) As Worksheet
    Dim ws As Worksheet
    If n = 0 Then
        Set LcaHomeByNumber = LcaSheet(create)
        Exit Function
    End If
    Set ws = VdSheet(n)
    If ws Is Nothing And create Then
        Set ws = ThisWorkbook.Worksheets.Add(After:=ThisWorkbook.Worksheets(ThisWorkbook.Worksheets.Count))
        ws.Name = VdName(n)
        LcaSetColumns ws
    End If
    Set LcaHomeByNumber = ws
End Function

Public Function LcaHome(ByVal marker As String, ByVal create As Boolean) As Worksheet
    Set LcaHome = LcaHomeByNumber(LcaHomeNumber(marker), create)
End Function

' Moves the team logo from the old Inicio sheet into LCA (once) so the cover can show it.
Private Sub PreserveLogo(ByVal lca As Worksheet)
    Dim inicio As Worksheet, s As Shape, p As Shape
    For Each s In lca.Shapes
        If s.Name = LCA_LOGO_SHAPE Then Exit Sub
    Next s
    For Each inicio In ThisWorkbook.Worksheets
        If inicio.Name = "Inicio" Then Exit For
    Next inicio
    If inicio Is Nothing Then Exit Sub
    Dim before As Long
    On Error Resume Next
    For Each s In inicio.Shapes
        If s.Type = msoPicture Then
            before = lca.Shapes.Count
            s.Copy
            lca.Activate
            lca.Range("B2").Select
            lca.Paste
            If lca.Shapes.Count = before + 1 Then
                Set p = lca.Shapes(lca.Shapes.Count)
                If p.Type = msoPicture Then p.Name = LCA_LOGO_SHAPE Else p.Delete
            End If
            Exit For
        End If
    Next s
    Application.CutCopyMode = False
    On Error GoTo 0
End Sub

' Visual polish shared by the older text-only blocks (P05/P06, P07, P08, P09): centred tables, section
' titles in the common style and, on every block header, buttons to the machine and to the drawing.
Public Sub LcaPulirBandas()
    Dim blocks As Variant, i As Long, area As Range, ws As Worksheet, item As Variant
    For Each item In Array(Array("P07_", LCA_BASE_MMU, "B12:H28"), Array("P08_", LCA_BASE_PAGER, "B12:H28"), _
                           Array("P09_", LCA_BASE_CACHE, "B10:G13"), Array("P09_", LCA_BASE_CACHE, "B16:J28"))
        With LcaHome(CStr(item(0)), True).Range(LcaShift(CStr(item(2)), CLng(item(1)), 0))
            .HorizontalAlignment = xlCenter
            .Borders.Color = RGB(51, 65, 85)
            .Borders.Weight = xlThin
        End With
    Next item
    For Each item In Array(Array("P05_", LCA_BASE_BUS, "B9"), Array("P05_", LCA_BASE_BUS, "B13"), _
                           Array("P05_", LCA_BASE_BUS, "B19"), Array("P07_", LCA_BASE_MMU, "J12"), _
                           Array("P07_", LCA_BASE_MMU, "J18"), Array("P08_", LCA_BASE_PAGER, "J12"), _
                           Array("P09_", LCA_BASE_CACHE, "B9"), Array("P09_", LCA_BASE_CACHE, "B15"), _
                           Array("P09_", LCA_BASE_CACHE, "B30"))
        With LcaHome(CStr(item(0)), True).Range(LcaShift(CStr(item(2)), CLng(item(1)), 0))
            .Font.Name = "Segoe UI"
            .Font.Bold = True
            .Font.Size = 11
            .Font.Color = RGB(125, 211, 252)
        End With
    Next item
    With LcaHome("P05_", True).Range(LcaShift("B10:R29", LCA_BASE_BUS, LCA_COL_BUS))
        .Font.Name = "Consolas"
        .Font.Size = 11
        .IndentLevel = 1
    End With
    blocks = Array(Array("P04_", LCA_BASE_CPU), Array("D_", LCA_BASE_DIAGRAM), Array("P05_", LCA_BASE_BUS), _
                   Array("P07_", LCA_BASE_MMU), Array("P08_", LCA_BASE_PAGER), Array("P09_", LCA_BASE_CACHE), _
                   Array("P10_", LCA_BASE_CACHE_PATH), Array("P11_", LCA_BASE_EDITOR), Array("P13_", LCA_BASE_KEYBOARD), _
                   Array("P14_", LCA_BASE_LCD), Array("P15_", LCA_BASE_ARITH), Array("P16_", LCA_BASE_ECHO), _
                   Array("P17_", LCA_BASE_MEM), Array("P05B_", LCA_BASE_MICRO))
    For i = 0 To UBound(blocks)
        Set ws = LcaHome(CStr(blocks(i)(0)), True)
        Set area = ws.Cells(CLng(blocks(i)(1)) + 1, 19)
        BotonBloque ws, "NAVM_" & CStr(i), area, "< MAQUINA", "LcaIrMaquina", RGB(250, 204, 37)
        Set area = ws.Cells(CLng(blocks(i)(1)) + 1, 18)
        BotonBloque ws, "NAVV_" & CStr(i), area, "^ DIBUJO", "VdIr" & CStr(LcaHomeNumber(CStr(blocks(i)(0)))), RGB(56, 189, 248)
    Next i
End Sub

Private Sub BotonBloque(ByVal ws As Worksheet, ByVal name As String, ByVal area As Range, ByVal text As String, _
                        ByVal macro As String, ByVal fill As Long)
    Dim s As Shape, i As Long
    For i = ws.Shapes.Count To 1 Step -1
        If ws.Shapes(i).Name = name Then ws.Shapes(i).Delete
    Next i
    Set s = ws.Shapes.AddShape(msoShapeRoundedRectangle, area.Left + 2, area.Top + 1, area.Width - 4, 14)
    s.Name = name
    s.Fill.ForeColor.RGB = fill
    s.Line.Visible = msoFalse
    With s.TextFrame2
        .MarginTop = 0
        .MarginBottom = 0
        .TextRange.Text = text
        .TextRange.Font.Name = "Segoe UI"
        .TextRange.Font.Size = 8
        .TextRange.Font.Bold = msoTrue
        .TextRange.Font.Fill.ForeColor.RGB = BG
        .TextRange.ParagraphFormat.Alignment = msoAlignCenter
        .VerticalAnchor = msoAnchorMiddle
    End With
    s.OnAction = "'" & Replace(ThisWorkbook.Name, "'", "''") & "'!" & macro
End Sub

Public Function LcaSheet(ByVal create As Boolean) As Worksheet
    Dim ws As Worksheet
    For Each ws In ThisWorkbook.Worksheets
        If ws.Name = LCA_SHEET Then
            Set LcaSheet = ws
            Exit Function
        End If
    Next ws
    If create Then
        Set ws = ThisWorkbook.Worksheets.Add(Before:=ThisWorkbook.Worksheets(1))
        ws.Name = LCA_SHEET
        LcaSetColumns ws
        Set LcaSheet = ws
    End If
End Function

' Returns the sheet of a block only when it is already built (its marker shape exists), or on create.
Public Function LcaBand(ByVal marker As String, ByVal create As Boolean) As Worksheet
    Dim ws As Worksheet, item As Shape
    Set ws = LcaHome(marker, create)
    If ws Is Nothing Then Exit Function
    If create Then
        Set LcaBand = ws
        Exit Function
    End If
    For Each item In ws.Shapes
        If item.Name = marker Then
            Set LcaBand = ws
            Exit Function
        End If
    Next item
End Function

' Column widths of one 20-column block: margin, 18 content columns, gutter.
Public Sub LcaSetColumns(ByVal ws As Worksheet, Optional ByVal colBase As Long = 0)
    ws.Columns(colBase + 1).ColumnWidth = 3
    ws.Range(ws.Columns(colBase + 2), ws.Columns(colBase + 19)).ColumnWidth = 14
    ws.Columns(colBase + 20).ColumnWidth = 3
End Sub

' Shifts an A1 address of a block ("B2:R3", "1:40", "B7", "A1:AZ43") by its origin: rows + rowBase,
' columns + colBase (columns past T are clamped to T so a block never paints its neighbour).
' Addresses containing "$" are already absolute (Range.Address) and are returned unchanged.
Public Function LcaShift(ByVal address As String, ByVal rowBase As Long, ByVal colBase As Long) As String
    Dim i As Long, ch As String, digits As String, letters As String, result As String
    If InStr(address, "$") > 0 Then
        LcaShift = address
        Exit Function
    End If
    For i = 1 To Len(address) + 1
        If i <= Len(address) Then ch = UCase$(Mid$(address, i, 1)) Else ch = vbNullString
        If ch >= "A" And ch <= "Z" And Len(ch) = 1 Then
            If Len(digits) > 0 Then
                result = result & CStr(CLng(digits) + rowBase)
                digits = vbNullString
            End If
            letters = letters & ch
        ElseIf ch >= "0" And ch <= "9" And Len(ch) = 1 Then
            If Len(letters) > 0 Then
                result = result & ShiftedColumn(letters, colBase)
                letters = vbNullString
            End If
            digits = digits & ch
        Else
            If Len(letters) > 0 Then result = result & ShiftedColumn(letters, colBase)
            If Len(digits) > 0 Then result = result & CStr(CLng(digits) + rowBase)
            letters = vbNullString
            digits = vbNullString
            result = result & ch
        End If
    Next i
    LcaShift = result
End Function

' Row-only shift kept for older callers (no column change, no clamping).
Public Function LcaRows(ByVal address As String, ByVal base As Long) As String
    Dim i As Long, ch As String, digits As String, result As String
    If InStr(address, "$") > 0 Then
        LcaRows = address
        Exit Function
    End If
    For i = 1 To Len(address)
        ch = Mid$(address, i, 1)
        If ch >= "0" And ch <= "9" Then
            digits = digits & ch
        Else
            If Len(digits) > 0 Then
                result = result & CStr(CLng(digits) + base)
                digits = vbNullString
            End If
            result = result & ch
        End If
    Next i
    If Len(digits) > 0 Then result = result & CStr(CLng(digits) + base)
    LcaRows = result
End Function

Private Function ShiftedColumn(ByVal letters As String, ByVal colBase As Long) As String
    Dim n As Long, i As Long
    For i = 1 To Len(letters)
        n = n * 26 + (Asc(Mid$(letters, i, 1)) - 64)
    Next i
    If n > LCA_BLOCK_COLS Then n = LCA_BLOCK_COLS
    ShiftedColumn = ColumnName(n + colBase)
End Function

Private Function ColumnName(ByVal n As Long) As String
    Do While n > 0
        ColumnName = Chr$(65 + ((n - 1) Mod 26)) & ColumnName
        n = (n - 1) \ 26
    Loop
End Function

' Rows shared by blocks side by side keep the tallest height any block asks for.
Public Sub LcaRowHeight(ByVal rowsRange As Range, ByVal height As Double)
    Dim r As Range
    For Each r In rowsRange.Rows
        If r.RowHeight < height Then r.RowHeight = height
    Next r
End Sub

' Clears one block (cells, merges) and its shapes; the other blocks are untouched.
Public Sub LcaPrepareBand(ByVal ws As Worksheet, ByVal base As Long, ByVal lastRow As Long, _
                          ByVal shapePrefix As String, Optional ByVal colBase As Long = 0)
    Dim i As Long, band As Range
    Set band = ws.Range(LcaShift("A1:T" & CStr(lastRow), base, colBase))
    band.UnMerge
    band.Clear
    For i = ws.Shapes.Count To 1 Step -1
        If Left$(ws.Shapes(i).Name, Len(shapePrefix)) = shapePrefix Then ws.Shapes(i).Delete
    Next i
    LcaSetColumns ws, colBase
End Sub

Public Sub LcaGoto(ByVal ws As Worksheet, ByVal base As Long, Optional ByVal colBase As Long = 0)
    ws.Activate
    ActiveWindow.DisplayGridlines = False
    ActiveWindow.DisplayHeadings = False
    ActiveWindow.Zoom = 80
    ActiveWindow.ScrollRow = base + 1
    ActiveWindow.ScrollColumn = colBase + 1
    ws.Cells(base + 1, colBase + 1).Select
End Sub

' Navigation entry points used by the buttons of every block.
Public Sub LcaIrCpu()
    LcaGoto LcaHome("P04_", True), LCA_BASE_CPU, LCA_COL_CPU
End Sub

Public Sub LcaIrDiagrama()
    LcaGoto LcaHome("D_", True), LCA_BASE_DIAGRAM, LCA_COL_DIAGRAM
End Sub

Public Sub LcaIrBuses()
    LcaGoto LcaHome("P05_", True), LCA_BASE_BUS, LCA_COL_BUS
End Sub

Public Sub LcaIrCaches()
    LcaGoto LcaHome("P09_", True), LCA_BASE_CACHE, LCA_COL_CACHE
End Sub

Public Sub LcaIrPaginas()
    LcaGoto LcaHome("P07_", True), LCA_BASE_MMU, LCA_COL_MMU
End Sub

Public Sub LcaIrSwap()
    LcaGoto LcaHome("P08_", True), LCA_BASE_PAGER, LCA_COL_PAGER
End Sub

Public Sub LcaIrCachePaginacion()
    LcaGoto LcaHome("P10_", True), LCA_BASE_CACHE_PATH, LCA_COL_CACHE_PATH
End Sub

Public Sub LcaIrEditor()
    LcaGoto LcaHome("P11_", True), LCA_BASE_EDITOR, LCA_COL_EDITOR
End Sub

Public Sub LcaIrTeclado()
    LcaGoto LcaHome("P13_", True), LCA_BASE_KEYBOARD, LCA_COL_KEYBOARD
End Sub

Public Sub LcaIrAritmetica()
    LcaGoto LcaHome("P15_", True), LCA_BASE_ARITH, LCA_COL_ARITH
    ArithPanelRefrescar
End Sub

Public Sub LcaIrEco()
    LcaGoto LcaHome("P16_", True), LCA_BASE_ECHO, LCA_COL_ECHO
    EcoPanelRefrescar
End Sub

Public Sub LcaIrMemoria()
    LcaGoto LcaHome("P17_", True), LCA_BASE_MEM, LCA_COL_MEM
    MemPanelRefrescar
End Sub

Public Sub LcaIrMicro()
    LcaGoto LcaHome("P05B_", True), LCA_BASE_MICRO, LCA_COL_MICRO
    MicroPanelRefrescar
End Sub

Public Sub LcaIrLcd()
    LcaGoto LcaHome("P14_", True), LCA_BASE_LCD, LCA_COL_LCD
End Sub

Public Sub LcaIrMaquina()
    LcaGoto LcaSheet(True), LCA_BASE_MACHINE, LCA_COL_MACHINE
    MaquinaRefrescar
End Sub

' Zoomed-out view of the cover and the machine.
Public Sub LcaVistaGeneral()
    Dim ws As Worksheet
    Set ws = LcaSheet(True)
    ws.Activate
    ActiveWindow.Zoom = 50
    ActiveWindow.ScrollRow = 1
    ActiveWindow.ScrollColumn = 1
End Sub
