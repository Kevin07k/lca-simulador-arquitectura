Attribute VB_Name = "LcaVideoUi"
Option Explicit

' Eight visual sheets, one per video pair of the final exam. They are VIEWS of the same machine as the
' LCA sheet: every action goes through the engine modules and then LcaSincronizar, so what is done on one
' sheet shows on all the others. Each sheet also has its own example program.
' This module: palette, drawing helpers, common frame (navigation, buttons, shared-state footer),
' load / step / run shared by the sheets and the refresh dispatcher (VideoActualizar).
Public Const VD_SHEETS As Long = 8
Public Const VD_ERR As Long = vbObjectError + 2231

Public Const VC_BG As Long = 1970440        ' RGB(8, 17, 30)
Public Const VC_PANEL As Long = 4793364     ' RGB(20, 36, 73)
Public Const VC_OFF As Long = 3877150       ' RGB(30, 41, 59)
Public Const VC_LINE As Long = 9194799      ' RGB(47, 77, 140)
Public Const VC_INK As Long = 16773866      ' RGB(234, 242, 255)
Public Const VC_MUTED As Long = 14201501    ' RGB(157, 178, 216)
Public Const VC_CY As Long = 16766517       ' RGB(53, 214, 255)
Public Const VC_GR As Long = 10150718       ' RGB(62, 227, 154)
Public Const VC_AM As Long = 4702975        ' RGB(255, 194, 71)
Public Const VC_RD As Long = 8219647        ' RGB(255, 107, 125)
Public Const VC_VI As Long = 16747433       ' RGB(169, 139, 255)
Public Const VC_PK As Long = 14252799       ' RGB(255, 122, 217)
Public Const VC_PCB As Long = 3295762       ' RGB(18, 74, 50)
Public Const VC_GOLD As Long = 4895961      ' RGB(217, 180, 74)

Private mAnimOff As Boolean
Private mName As String
Private mLoadId As Long

' --- Sheet names and lookup ----------------------------------------------------------------------

Public Function VdName(ByVal n As Long) As String
    If n < 1 Or n > VD_SHEETS Then Err.Raise VD_ERR, "LcaVideoUi", "SHEET_INDEX"
    VdName = Choose(n, "1 Procesador", "2 Buses", "3 Cache", "4 Memoria Virtual", "5 Teclado y LCD", _
                    "6 Programas", "7 Kanban y Git", "8 Cuantica")
End Function

Public Function VdSheet(ByVal n As Long) As Worksheet
    Dim ws As Worksheet
    For Each ws In ThisWorkbook.Worksheets
        If ws.Name = VdName(n) Then
            Set VdSheet = ws
            Exit Function
        End If
    Next ws
End Function

Public Function VdMacro(ByVal name As String) As String
    VdMacro = "'" & Replace(ThisWorkbook.Name, "'", "''") & "'!" & name
End Function

' --- Animation switch (tests turn it off) --------------------------------------------------------

Public Sub VdAnimacion(ByVal enabled As Boolean)
    mAnimOff = Not enabled
End Sub

Public Function VdAnimar() As Boolean
    VdAnimar = Not mAnimOff
End Function

Public Sub VdEsperar(ByVal seconds As Double)
    Dim t As Double
    If mAnimOff Then Exit Sub
    t = Timer
    Do While Timer < t + seconds And Timer >= t
        DoEvents
    Loop
End Sub

' --- Drawing helpers -----------------------------------------------------------------------------

Public Function VdBox(ByVal ws As Worksheet, ByVal name As String, ByVal x As Double, ByVal y As Double, _
                      ByVal w As Double, ByVal h As Double, ByVal text As String, ByVal fill As Long, _
                      Optional ByVal fontColor As Long = VC_INK, Optional ByVal size As Double = 10, _
                      Optional ByVal action As String = "", Optional ByVal kind As Long = 5, _
                      Optional ByVal border As Long = VC_LINE) As Shape
    Dim s As Shape
    Set s = ws.Shapes.AddShape(kind, x, y, w, h)
    s.Name = name
    s.Fill.ForeColor.RGB = fill
    s.Line.ForeColor.RGB = border
    s.Line.Weight = 1
    s.Shadow.Visible = msoFalse
    If kind = msoShapeRoundedRectangle Then s.Adjustments.Item(1) = IIf(w < h, 7 / w, 7 / h)
    With s.TextFrame2
        .MarginLeft = 2
        .MarginRight = 2
        .MarginTop = 1
        .MarginBottom = 1
        .WordWrap = msoTrue
        .VerticalAnchor = msoAnchorMiddle
        .TextRange.Text = IIf(Len(text) = 0, " ", text)
        .TextRange.ParagraphFormat.Alignment = msoAlignCenter
        .TextRange.Font.Name = "Consolas"
        .TextRange.Font.Size = size
        .TextRange.Font.Bold = msoTrue
        .TextRange.Font.Fill.ForeColor.RGB = fontColor
    End With
    If Len(action) > 0 Then s.OnAction = VdMacro(action)
    Set VdBox = s
End Function

' Raised 3-D look for the hardware blocks.
Public Sub VdRelieve(ByVal s As Shape)
    On Error Resume Next
    s.ThreeD.BevelTopType = msoBevelCircle
    s.ThreeD.BevelTopInset = 4
    s.ThreeD.BevelTopDepth = 3
    s.Shadow.Visible = msoTrue
    s.Shadow.OffsetX = 3
    s.Shadow.OffsetY = 4
    s.Shadow.Blur = 6
    s.Shadow.Transparency = 0.45
    On Error GoTo 0
End Sub

' Updates an existing shape; only touches what changed so redraws stay fast.
Public Sub VdSet(ByVal ws As Worksheet, ByVal name As String, ByVal text As String, ByVal fill As Long, _
                 Optional ByVal fontColor As Long = -1)
    Dim s As Shape
    Set s = ws.Shapes(name)
    If s.Fill.ForeColor.RGB <> fill Then s.Fill.ForeColor.RGB = fill
    If Len(text) = 0 Then text = " "
    If s.TextFrame2.TextRange.Text <> text Then s.TextFrame2.TextRange.Text = text
    If fontColor >= 0 Then
        If s.TextFrame2.TextRange.Font.Fill.ForeColor.RGB <> fontColor Then s.TextFrame2.TextRange.Font.Fill.ForeColor.RGB = fontColor
    End If
End Sub

' A highlighted block: coloured fill with dark text; otherwise the idle panel colour.
Public Sub VdLit(ByVal ws As Worksheet, ByVal name As String, ByVal text As String, ByVal lit As Boolean, _
                 ByVal litColor As Long, Optional ByVal idleColor As Long = VC_PANEL)
    VdSet ws, name, text, IIf(lit, litColor, idleColor), IIf(lit, VC_BG, VC_INK)
End Sub

Public Function VdText(ByVal ws As Worksheet, ByVal name As String) As String
    VdText = ws.Shapes(name).TextFrame2.TextRange.Text
End Function

' Moves the data packet along a list of x,y points.
Public Sub VdVolar(ByVal ws As Worksheet, ByVal label As String, ByVal points As Variant)
    Dim s As Shape, i As Long, k As Long, x0 As Double, y0 As Double, x1 As Double, y1 As Double
    If mAnimOff Then Exit Sub
    If Not ActiveSheet Is ws Then Exit Sub
    Set s = ws.Shapes("V_pk")
    VdSet ws, "V_pk", label, VC_PK, VC_BG
    s.Visible = msoTrue
    s.ZOrder msoBringToFront
    For i = 0 To UBound(points) - 3 Step 2
        x0 = points(i): y0 = points(i + 1): x1 = points(i + 2): y1 = points(i + 3)
        For k = 0 To 8
            s.Left = x0 + (x1 - x0) * k / 8 - s.Width / 2
            s.Top = y0 + (y1 - y0) * k / 8 - s.Height / 2
            VdEsperar 0.015
        Next k
    Next i
    s.Visible = msoFalse
End Sub

' --- Common frame ---------------------------------------------------------------------------------

' Creates (or clears) sheet n and draws header, navigation, action buttons, info line and footer.
' actions = Array(caption1, macro1, caption2, macro2, ...).
Public Function VdMarco(ByVal n As Long, ByVal title As String, ByVal actions As Variant) As Worksheet
    Dim ws As Worksheet, i As Long, s As Shape, x As Double
    Set ws = VdSheet(n)
    If ws Is Nothing Then
        Set ws = ThisWorkbook.Worksheets.Add(After:=ThisWorkbook.Worksheets(ThisWorkbook.Worksheets.Count))
        ws.Name = VdName(n)
    End If
    For i = ws.Shapes.Count To 1 Step -1
        If Left$(ws.Shapes(i).Name, 2) = "V_" Then ws.Shapes(i).Delete
    Next i
    ws.Range("A1:AZ" & CStr(LCA_VISUAL_ROWS)).Interior.Color = VC_BG
    ws.Rows("1:" & CStr(LCA_VISUAL_ROWS)).RowHeight = 15
    If n > 6 Then ws.Range("A44:AZ60").Interior.Color = VC_BG

    Set s = VdBox(ws, "V_title", 12, 6, 700, 28, title, VC_BG, VC_CY, 18, "", 1, VC_BG)
    s.TextFrame2.TextRange.ParagraphFormat.Alignment = msoAlignLeft
    Call VdBox(ws, "V_team", 740, 8, 336, 24, "Equipo LCA  |  SIS-131", VC_BG, VC_MUTED, 11, "", 1, VC_BG)
    Call VdBox(ws, "V_nav0", 12, 40, 108, 22, "MAQUINA", VC_GOLD, VC_BG, 9, "LcaIrMaquina")
    For i = 1 To VD_SHEETS
        Call VdBox(ws, "V_nav" & CStr(i), 12 + i * 118.5, 40, 114, 22, UCase$(VdName(i)), _
                   IIf(i = n, VC_CY, VC_OFF), IIf(i = n, VC_BG, VC_INK), 8, "VdIr" & CStr(i))
    Next i
    x = 12
    For i = 0 To UBound(actions) Step 2
        Set s = VdBox(ws, "V_act" & CStr(i \ 2), x, 68, 128, 26, CStr(actions(i)), VC_LINE, VC_INK, 10, CStr(actions(i + 1)))
        x = x + 132
    Next i
    If n <= 6 Then Call VdBox(ws, "V_det", 940, 68, 136, 26, "DETALLE  v", VC_GOLD, VC_BG, 10, "VdDetalle")
    Set s = VdBox(ws, "V_info", 12, 562, 1064, 26, "", VC_PANEL, VC_INK, 10)
    Set s = VdBox(ws, "V_foot", 12, 592, 1064, 34, "", VC_OFF, VC_GR, 10, "", 5, VC_GR)
    Set s = VdBox(ws, "V_pk", 0, 0, 74, 18, "", VC_PK, VC_BG, 9, "", 5, VC_PK)
    s.Visible = msoFalse
    Set VdMarco = ws
End Function

Public Sub VdInfo(ByVal ws As Worksheet, ByVal text As String)
    VdSet ws, "V_info", text, VC_PANEL, VC_INK
End Sub

' --- Shared machine state -------------------------------------------------------------------------

' A freshly opened workbook (or one whose VBA was stopped) has an unpowered machine: the engine modules
' raise *_RESET_REQUIRED until reset. Every sheet powers it on before reading it.
Public Sub VdIniciar()
    If CachePathReady() And KeyboardReady() And LcdReady() Then Exit Sub
    If LoaderLoaded() Then
        LoaderResetExecution
    Else
        CpuReset
        CachePathReset
        KeyboardReset
        LcdReset
        ExecClearState
    End If
End Sub

Public Function VdProgramName() As String
    If Not LoaderLoaded() Then
        VdProgramName = "(ninguno)"
    ElseIf mLoadId = LoaderLoadCount() And Len(mName) > 0 Then
        VdProgramName = mName
    Else
        VdProgramName = "cargado en MAQUINA"
    End If
End Function

Public Function VdEstado() As String
    If Not LoaderLoaded() Then
        VdEstado = "SIN PROGRAMA"
        Exit Function
    End If
    Select Case ExecStatus()
        Case EXEC_HALTED: VdEstado = "HLT (terminado)"
        Case EXEC_WAIT: VdEstado = "ESPERANDO TECLA (IN)"
        Case EXEC_ERROR: VdEstado = "ERROR " & ExecErrorText()
        Case Else: VdEstado = "LISTO"
    End Select
End Function

Public Function VdPie() As String
    Dim cpu As LcaCpuState
    cpu = CpuSnapshot()
    VdPie = "MAQUINA COMPARTIDA | " & VdProgramName() & " | " & VdEstado() & " | PC " & AsmHex3(cpu.PC) & vbCr & _
            "AX " & AsmHex2(cpu.AX) & "  BX " & AsmHex2(cpu.BX) & "  CX " & AsmHex2(cpu.CX) & "  DX " & AsmHex2(cpu.DX) & _
            "  ZF" & CStr(Abs(CLng(CpuFlagIsSet(LCA_FLAG_ZF)))) & " CF" & CStr(Abs(CLng(CpuFlagIsSet(LCA_FLAG_CF)))) & _
            " SF" & CStr(Abs(CLng(CpuFlagIsSet(LCA_FLAG_SF)))) & " | LCD [" & VdLcd() & "] | teclado " & CStr(VdKbdCount()) & "/8" & _
            " | faltas " & CStr(PagerFaultCount()) & " | aciertos L1 " & CStr(CacheHits(LCA_CACHE_L1I) + CacheHits(LCA_CACHE_L1D))
End Function

Public Function VdLcd() As String
    If LcdReady() Then VdLcd = LcdText() Else VdLcd = "        "
End Function

Public Function VdKbdCount() As Long
    If KeyboardReady() Then VdKbdCount = KeyboardCount()
End Function

' --- Load / step / run shared by the sheets -------------------------------------------------------

' Loads a source into the shared machine (and shows it in the P11 editor of the LCA sheet).
Public Function VdCargarFuente(ByVal source As Variant, ByVal name As String) As Boolean
    If Not LoaderLoadSource(source) Then Exit Function
    mName = name
    mLoadId = LoaderLoadCount()
    On Error Resume Next
    EditorWrite source
    EditorRefresh
    On Error GoTo 0
    VdCargarFuente = True
End Function

' Loads an entry of the P18 catalogue.
Public Function VdCargarCatalogo(ByVal i As Long) As Boolean
    If Not LcaCargarPrograma(i) Then Exit Function
    mName = LcaProgramaNombre(i)
    mLoadId = LoaderLoadCount()
    VdCargarCatalogo = True
End Function

' Example program of sheet n.
Public Function VdEjemplo(ByVal n As Long) As Variant
    Select Case n
        Case 2
            VdEjemplo = Array("MOV AX, #41h      ; 'A'", "MOV BX, #01h", "ADD AX, BX        ; AX = 'B'", _
                              "ST [100h], AX", "LD DX, [100h]", "OUT AX            ; muestra B en el LCD", "HLT")
        Case 3
            VdEjemplo = Array("MOV CX, #04h      ; cuatro vueltas", "MOV AX, #09h", "ST [100h], AX", _
                              "rep: LD BX, [100h] ; 1a falla, luego acierta", "DEC CX", "JNZ rep", "LD DX, [120h]     ; otra pagina", "HLT")
        Case 4
            VdEjemplo = MemDemoSource()
        Case 5
            VdEjemplo = EchoSource()
        Case Else
            VdEjemplo = LoaderSampleProgram()
    End Select
End Function

Public Sub VdCargarEjemplo(ByVal n As Long)
    Dim ok As Boolean
    Select Case n
        Case 4: ok = VdCargarCatalogo(8)
        Case 5: ok = VdCargarCatalogo(7)
        Case 2: ok = VdCargarFuente(VdEjemplo(2), "EJEMPLO BUSES")
        Case 3: ok = VdCargarFuente(VdEjemplo(3), "EJEMPLO CACHE")
        Case Else: ok = VdCargarCatalogo(1)
    End Select
    If ok Then VdKanbanMarcar n, 1
    Call LcaSincronizar
End Sub

' One instruction of the shared machine, started from sheet n.
Public Function VdPasoMaquina(ByVal n As Long) As Boolean
    Dim faultsBefore As Long, missBefore As Long
    VdIniciar
    If Not LoaderLoaded() Then VdCargarEjemplo n
    If ExecStatus() = EXEC_HALTED Or ExecStatus() = EXEC_ERROR Then Exit Function
    faultsBefore = PagerFaultCount()
    missBefore = CacheMisses(LCA_CACHE_L1I) + CacheMisses(LCA_CACHE_L1D)
    Call ExecStep
    VdAnimarPaso n, PagerFaultCount() > faultsBefore, CacheMisses(LCA_CACHE_L1I) + CacheMisses(LCA_CACHE_L1D) > missBefore
    If ExecStatus() = EXEC_HALTED Then VdKanbanMarcar n, 2
    VdPasoMaquina = True
End Function

Public Sub VdPasoHoja(ByVal n As Long)
    Call VdPasoMaquina(n)
    Call LcaSincronizar
End Sub

Public Sub VdEjecutarHoja(ByVal n As Long)
    Dim i As Long, ws As Worksheet
    Set ws = VdSheet(n)
    If Not LoaderLoaded() Then VdCargarEjemplo n
    For i = 1 To 400
        If Not VdPasoMaquina(n) Then Exit For
        If VdAnimar() And Not ws Is Nothing Then VdRefrescarHoja n
        If ExecStatus() <> EXEC_READY Then Exit For
        If VdAnimar() Then DoEvents
        LcaEsperar
    Next i
    Call LcaSincronizar
End Sub

Public Sub VdResetHoja(ByVal n As Long)
    If LoaderLoaded() Then
        LoaderResetExecution
        mLoadId = LoaderLoadCount()
    End If
    Call LcaSincronizar
End Sub

' --- Refresh dispatcher ---------------------------------------------------------------------------

Public Sub VdRefrescarHoja(ByVal n As Long)
    Dim ws As Worksheet
    Set ws = VdSheet(n)
    If ws Is Nothing Then Exit Sub
    If Not VdDibujada(ws) Then Exit Sub
    VdIniciar
    Select Case n
        Case 1: VdRefrescar1 ws
        Case 2: VdRefrescar2 ws
        Case 3: VdRefrescar3 ws
        Case 4: VdRefrescar4 ws
        Case 5: VdRefrescar5 ws
        Case 6: VdRefrescar6 ws
        Case 7: VdRefrescar7 ws
        Case 8: VdRefrescar8 ws
    End Select
    VdSet ws, "V_foot", VdPie(), VC_OFF, VC_GR
End Sub

' False while the build has made the sheet (for its blocks) but not drawn it yet.
Public Function VdDibujada(ByVal ws As Worksheet) As Boolean
    Dim s As Shape
    For Each s In ws.Shapes
        If s.Name = "V_foot" Then
            VdDibujada = True
            Exit Function
        End If
    Next s
End Function

' Called by LcaSincronizar after every action anywhere in the workbook.
Public Sub VideoActualizar()
    Dim n As Long, prev As Boolean
    prev = Application.ScreenUpdating
    Application.ScreenUpdating = False
    For n = 1 To VD_SHEETS
        VdRefrescarHoja n
    Next n
    Application.ScreenUpdating = prev
End Sub

' --- Construction and navigation ------------------------------------------------------------------

Public Sub ConstruirHojasVideo()
    Dim prev As Boolean, n As Long, logs As Worksheet
    prev = Application.ScreenUpdating
    Application.ScreenUpdating = False
    VdConstruir1
    VdConstruir2
    VdConstruir3
    VdConstruir4
    VdConstruir5
    VdConstruir6
    VdConstruir7
    VdConstruir8
    For n = 1 To VD_SHEETS
        VdSheet(n).Move After:=ThisWorkbook.Worksheets(ThisWorkbook.Worksheets.Count)
    Next n
    Set logs = LogsSheet(False)
    If Not logs Is Nothing Then logs.Move After:=ThisWorkbook.Worksheets(ThisWorkbook.Worksheets.Count)
    VideoActualizar
    BotonPortada
    Application.ScreenUpdating = prev
End Sub

' Button on the cover of the LCA sheet that opens the video sheets.
Private Sub BotonPortada()
    Dim ws As Worksheet, i As Long, cell As Range
    Set ws = LcaSheet(False)
    If ws Is Nothing Then Exit Sub
    For i = ws.Shapes.Count To 1 Step -1
        If ws.Shapes(i).Name = "P00_videos" Then ws.Shapes(i).Delete
    Next i
    Set cell = ws.Cells(2, 15)
    VdRelieve VdBox(ws, "P00_videos", cell.Left, cell.Top, 230, 26, "HOJAS POR VIDEO  >", VC_CY, VC_BG, 12, "VdIr1")
End Sub

' Scrolls a video sheet down to its detail blocks (rows 45 and below).
Public Sub VdDetalle()
    ActiveWindow.Zoom = 80
    ActiveWindow.ScrollRow = LCA_VISUAL_ROWS + 2
    ActiveWindow.ScrollColumn = 1
End Sub

Private Sub Ir(ByVal n As Long)
    Dim ws As Worksheet, last As Long
    last = 1
    Set ws = VdSheet(n)
    If ws Is Nothing Then Exit Sub
    VdRefrescarHoja n
    ws.Activate
    ActiveWindow.DisplayGridlines = False
    ActiveWindow.DisplayHeadings = False
    ActiveWindow.ScrollRow = 1
    ActiveWindow.ScrollColumn = 1
    Do While ws.Cells(1, last).Left + ws.Cells(1, last).Width < 1088
        last = last + 1
    Loop
    ws.Range(ws.Cells(1, 1), ws.Cells(42, last)).Select
    ActiveWindow.Zoom = True
    ws.Range("A1").Select
End Sub

Public Sub VdIr1()
    Ir 1
End Sub

Public Sub VdIr2()
    Ir 2
End Sub

Public Sub VdIr3()
    Ir 3
End Sub

Public Sub VdIr4()
    Ir 4
End Sub

Public Sub VdIr5()
    Ir 5
End Sub

Public Sub VdIr6()
    Ir 6
End Sub

Public Sub VdIr7()
    Ir 7
End Sub

Public Sub VdIr8()
    Ir 8
End Sub
