Attribute VB_Name = "LcaVideoIo"
Option Explicit

' Video sheets 5 and 6: keyboard / LCD and the program manager (create, save, edit, delete, run).
' User programs persist in two hidden columns of sheet 6, so they are kept when the workbook is saved.
Public Const VD_MAX_PROGRAMS As Long = 16
Private Const STORE_COL As Long = 200
Private Const KEY_ROWS As String = "1234567890|QWERTYUIOP|ASDFGHJKL|ZXCVBNM."

Private mSelected As String
Private mMessage As String

' --- Sheet 5: keyboard and LCD --------------------------------------------------------------------

Public Sub VdConstruir5()
    Dim ws As Worksheet, i As Long, r As Long, c As Long, rows As Variant, a As Double
    Set ws = VdMarco(5, "5. ENTRADA / SALIDA: teclado, cola circular y LCD 8x1", _
                     Array("CARGAR ECO", "Vd5Cargar", "PASO", "Vd5Paso", "EJECUTAR", "Vd5Ejecutar", "TECLEAR HOLA", "Vd5Hola", "TECLEAR PUNTO", "Vd5Punto", "RESET", "Vd5Reset"))
    Call VdBox(ws, "V_ringt", 130, 252, 200, 70, "", VC_PANEL, VC_GR, 11)
    For i = 0 To 7
        a = (i * 45 - 90) * 3.14159265 / 180
        VdRelieve VdBox(ws, "V_slot" & CStr(i), 196 + 158 * Cos(a), 262 + 142 * Sin(a), 68, 50, "", VC_OFF, VC_INK, 10, "", 5, VC_GR)
    Next i
    Call VdBox(ws, "V_lcdt", 470, 104, 606, 22, "LCD 8x1 = bytes E8h-EFh de la RAM", VC_LINE, VC_INK, 10)
    VdRelieve VdBox(ws, "V_frame", 470, 130, 606, 128, "", VC_OFF, VC_INK, 9)
    For i = 0 To 7
        Call VdBox(ws, "V_cell" & CStr(i), 486 + i * 73, 142, 68, 82, "", RGB(143, 206, 85), RGB(18, 41, 10), 36, "", 1, VC_GR)
        Call VdBox(ws, "V_byte" & CStr(i), 486 + i * 73, 228, 68, 24, "", VC_BG, VC_MUTED, 9, "", 1, VC_BG)
    Next i
    rows = Split(KEY_ROWS, "|")
    For r = 0 To UBound(rows)
        For c = 1 To Len(rows(r))
            VdRelieve VdBox(ws, "V_key_" & CStr(Asc(Mid$(rows(r), c, 1))), 486 + (c - 1) * 57 + r * 14, 278 + r * 46, 50, 40, _
                            Mid$(rows(r), c, 1), VC_PANEL, VC_INK, 15, "Vd5Tecla")
        Next c
    Next r
    VdRelieve VdBox(ws, "V_key_32", 620, 462, 290, 34, "ESPACIO", VC_PANEL, VC_INK, 11, "Vd5Tecla")
    VdRelieve VdBox(ws, "V_ax", 24, 478, 200, 76, "", VC_PANEL, VC_CY, 12, "VdIr1")
    Call VdBox(ws, "V_msg", 236, 478, 220, 76, "", VC_PANEL, VC_AM, 10)
    Call VdBox(ws, "V_code", 470, 504, 606, 50, "", VC_BG, VC_MUTED, 9, "", 1, VC_LINE)
End Sub

Public Sub VdRefrescar5(ByVal ws As Worksheet)
    Dim i As Long, ready As Boolean, queued As Boolean, v As Long, mark As String, text As String
    ready = KeyboardReady()
    For i = 0 To 7
        queued = False
        v = 0
        mark = ""
        If ready Then
            queued = KeyboardSlotQueued(i)
            v = KeyboardSlot(i)
            If i = KeyboardHead() Then mark = " head"
            If i = KeyboardTail() Then mark = mark & " tail"
        End If
        text = AsmHex2(&HE0 + i) & mark & vbCr & IIf(queued, "'" & LcdDisplayChar(v) & "'", "-")
        VdSet ws, "V_slot" & CStr(i), text, IIf(queued, VC_GR, VC_OFF), IIf(queued, VC_BG, VC_INK)
    Next i
    VdSet ws, "V_ringt", "COLA CIRCULAR" & vbCr & CStr(VdKbdCount()) & " de 8 bytes" & vbCr & IIf(ready, "rechazadas: " & CStr(KeyboardRejected()), ""), VC_PANEL, VC_GR
    For i = 0 To 7
        If LcdReady() Then
            VdSet ws, "V_cell" & CStr(i), LcdChar(i), IIf(i = LcdCursor(), RGB(214, 255, 150), RGB(143, 206, 85)), RGB(18, 41, 10)
            VdSet ws, "V_byte" & CStr(i), AsmHex2(&HE8 + i) & ": " & AsmHex2(LcdCell(i)), VC_BG, VC_MUTED
        Else
            VdSet ws, "V_cell" & CStr(i), "", RGB(143, 206, 85), RGB(18, 41, 10)
            VdSet ws, "V_byte" & CStr(i), AsmHex2(&HE8 + i), VC_BG, VC_MUTED
        End If
    Next i
    VdSet ws, "V_ax", "AX = " & AsmHex2(CpuReadRegister(0)) & vbCr & "'" & LcdDisplayChar(CpuReadRegister(0)) & "'" & vbCr & "(clic: ver CPU)", VC_PANEL, VC_CY
    VdSet ws, "V_msg", VdEstado() & vbCr & IIf(ready, KeyboardLastStatus(), ""), VC_PANEL, VC_AM
    VdSet ws, "V_code", "ECO:  IN AX  ->  CMP AX, BX  ->  JZ fin  ->  OUT AX  ->  INC CX  ->  JMP eco" & vbCr & _
          "IN usa IO=1, Mem_R, En_KBD   |   OUT usa IO=1, Mem_W, Ld_LCD", VC_BG, VC_MUTED
    VdInfo ws, "Pulsa teclas: entran a la cola. EJECUTAR las pasa por AX hasta el LCD. Con la cola vacia la CPU espera; el punto termina."
End Sub

Public Function Vd5Teclear(ByVal text As String) As Long
    Dim i As Long
    If Not KeyboardReady() Or Not LoaderLoaded() Then VdCargarEjemplo 5
    For i = 1 To Len(text)
        If KeyboardPush(Asc(Mid$(text, i, 1))) Then Vd5Teclear = Vd5Teclear + 1
    Next i
    Call LcaSincronizar
End Function

Public Sub Vd5Tecla()
    Call Vd5Teclear(Chr$(CLng(Mid$(CStr(Application.Caller), 7))))
End Sub

Public Sub Vd5Hola()
    Call Vd5Teclear("HOLA")
End Sub

Public Sub Vd5Punto()
    Call Vd5Teclear(".")
End Sub

Public Sub Vd5Cargar()
    VdCargarEjemplo 5
End Sub

Public Sub Vd5Paso()
    VdPasoHoja 5
End Sub

Public Sub Vd5Ejecutar()
    VdEjecutarHoja 5
End Sub

Public Sub Vd5Reset()
    VdResetHoja 5
End Sub

' --- Program store (CRUD) --------------------------------------------------------------------------

Private Function StoreCell(ByVal i As Long, ByVal part As Long) As Range
    Dim ws As Worksheet
    Set ws = VdSheet(6)
    If ws Is Nothing Then Err.Raise VD_ERR, "LcaVideoIo", "SHEET_NOT_BUILT"
    Set StoreCell = ws.Cells(1 + i, STORE_COL + part)
End Function

' Position (1..max) of a saved program, 0 when it does not exist.
Public Function VdProgIndice(ByVal name As String) As Long
    Dim i As Long
    For i = 1 To VD_MAX_PROGRAMS
        If StrComp(CStr(StoreCell(i, 0).Value), Trim$(name), vbTextCompare) = 0 And Len(Trim$(name)) > 0 Then
            VdProgIndice = i
            Exit Function
        End If
    Next i
End Function

Public Function VdProgNombre(ByVal i As Long) As String
    VdProgNombre = CStr(StoreCell(i, 0).Value)
End Function

Public Function VdProgFuente(ByVal name As String) As String
    Dim i As Long
    i = VdProgIndice(name)
    If i > 0 Then VdProgFuente = CStr(StoreCell(i, 1).Value)
End Function

Public Function VdProgCuenta() As Long
    Dim i As Long
    For i = 1 To VD_MAX_PROGRAMS
        If Len(CStr(StoreCell(i, 0).Value)) > 0 Then VdProgCuenta = VdProgCuenta + 1
    Next i
End Function

' CREATE or UPDATE. False when the name is empty or the directory is full.
Public Function VdProgGuardar(ByVal name As String, ByVal source As String) As Boolean
    Dim i As Long
    name = Trim$(name)
    If Len(name) = 0 Or Len(name) > 24 Then Exit Function
    i = VdProgIndice(name)
    If i = 0 Then
        For i = 1 To VD_MAX_PROGRAMS
            If Len(CStr(StoreCell(i, 0).Value)) = 0 Then Exit For
        Next i
        If i > VD_MAX_PROGRAMS Then Exit Function
    End If
    StoreCell(i, 0).NumberFormat = "@"
    StoreCell(i, 1).NumberFormat = "@"
    StoreCell(i, 0).Value = name
    StoreCell(i, 1).Value = VdNormalizar(source)
    VdProgGuardar = True
End Function

' Adds every catalogue program that is missing by name. Never overwrites an edited one.
Public Function VdSembrarCatalogo() As Long
    Dim i As Long, k As Long, source As Variant, text As String, name As String
    For i = 1 To LCA_PROGRAM_COUNT - 1
        name = Left$(LcaProgramaNombre(i), 24)
        If VdProgIndice(name) = 0 Then
            source = LcaProgramaFuente(i)
            text = vbNullString
            For k = LBound(source) To UBound(source)
                text = text & IIf(k > LBound(source), vbLf, vbNullString) & CStr(source(k))
            Next k
            If VdProgGuardar(name, text) Then VdSembrarCatalogo = VdSembrarCatalogo + 1
        End If
    Next i
End Function

' DELETE.
Public Function VdProgBorrar(ByVal name As String) As Boolean
    Dim i As Long
    i = VdProgIndice(name)
    If i = 0 Then Exit Function
    StoreCell(i, 0).ClearContents
    StoreCell(i, 1).ClearContents
    VdProgBorrar = True
End Function

Public Function VdNormalizar(ByVal text As String) As String
    text = Replace(text, vbCrLf, vbLf)
    text = Replace(text, vbCr, vbLf)
    VdNormalizar = Replace(text, Chr$(11), vbLf)
End Function

Public Function VdLineas(ByVal text As String) As Variant
    VdLineas = Split(VdNormalizar(text), vbLf)
End Function

' --- Sheet 6: program manager ----------------------------------------------------------------------

Public Sub VdConstruir6()
    Dim ws As Worksheet, i As Long, s As Shape
    Set ws = VdMarco(6, "6. PROGRAMAS: crear, guardar, editar, borrar y ejecutar", _
                     Array("NUEVO", "Vd6Nuevo", "GUARDAR", "Vd6Guardar", "BORRAR", "Vd6Borrar", "RESTAURAR", "Vd6Restaurar", _
                           "ENSAMBLAR+CARGAR", "Vd6Cargar", "PASO", "Vd6Paso", "EJECUTAR", "Vd6Ejecutar", "RESET", "Vd6Reset"))
    Call VdBox(ws, "V_dirt", 24, 104, 210, 22, "MIS PROGRAMAS", VC_LINE, VC_INK, 10)
    For i = 1 To VD_MAX_PROGRAMS
        VdRelieve VdBox(ws, "V_prog" & CStr(i), 24, 130 + (i - 1) * 26.7, 210, 24, "", VC_OFF, VC_MUTED, 9, "Vd6Abrir")
    Next i
    Call VdBox(ws, "V_namet", 250, 104, 80, 26, "NOMBRE:", VC_LINE, VC_INK, 10)
    Call VdBox(ws, "V_nombre", 334, 104, 256, 26, "MI PROGRAMA", VC_PANEL, VC_AM, 12, "", 1, VC_AM)
    Set s = VdBox(ws, "V_editor", 250, 134, 340, 422, "", VC_PANEL, VC_INK, 11, "", 1, VC_CY)
    s.TextFrame2.VerticalAnchor = msoAnchorTop
    s.TextFrame2.TextRange.ParagraphFormat.Alignment = msoAlignLeft
    s.TextFrame2.MarginLeft = 8
    s.TextFrame2.TextRange.Text = "MOV AX, #06h" & vbCr & "MOV BX, #07h" & vbCr & "ADD AX, BX" & vbCr & "ST [101h], AX" & vbCr & "HLT"
    Call VdBox(ws, "V_listt", 606, 104, 306, 26, "CODIGO MAQUINA  [opcode R X H]", VC_LINE, VC_INK, 10)
    Set s = VdBox(ws, "V_list", 606, 134, 306, 422, "", VC_OFF, VC_INK, 10, "", 1, VC_LINE)
    s.TextFrame2.VerticalAnchor = msoAnchorTop
    s.TextFrame2.TextRange.ParagraphFormat.Alignment = msoAlignLeft
    s.TextFrame2.MarginLeft = 8
    VdRelieve VdBox(ws, "V_cpu", 928, 134, 148, 260, "", VC_PCB, VC_INK, 11, "VdIr1", 5, VC_GOLD)
    Call VdBox(ws, "V_msg", 928, 404, 148, 152, "", VC_PANEL, VC_AM, 10)
    ws.Range(ws.Columns(STORE_COL), ws.Columns(STORE_COL + 1)).Hidden = True
    ' First build only: the catalogue programs become ordinary entries, so they can be edited and deleted.
    ' The mark in row 1 keeps a later rebuild from bringing back what the user removed.
    If CStr(StoreCell(0, 0).Value) <> "SEMBRADO" Then
        VdSembrarCatalogo
        StoreCell(0, 0).Value = "SEMBRADO"
    End If
End Sub

Public Sub VdRefrescar6(ByVal ws As Worksheet)
    Dim i As Long, name As String, selected As Boolean
    For i = 1 To VD_MAX_PROGRAMS
        name = VdProgNombre(i)
        selected = Len(name) > 0 And StrComp(name, mSelected, vbTextCompare) = 0
        If Len(name) = 0 Then
            VdSet ws, "V_prog" & CStr(i), "(libre)", VC_OFF, VC_MUTED
        Else
            VdSet ws, "V_prog" & CStr(i), name, IIf(selected, VC_CY, VC_PANEL), IIf(selected, VC_BG, VC_INK)
        End If
    Next i
    VdSet ws, "V_cpu", "CPU" & vbCr & vbCr & "PC " & AsmHex3(CpuSnapshot().PC) & vbCr & "AX " & AsmHex2(CpuReadRegister(0)) & vbCr & _
          "BX " & AsmHex2(CpuReadRegister(1)) & vbCr & "CX " & AsmHex2(CpuReadRegister(2)) & vbCr & "DX " & AsmHex2(CpuReadRegister(3)) & _
          vbCr & vbCr & "LCD [" & VdLcd() & "]", VC_PCB, VC_INK
    VdSet ws, "V_msg", VdEstado() & vbCr & vbCr & mMessage, VC_PANEL, VC_AM
    VdInfo ws, "Escribe en el cuadro del editor (clic dentro). GUARDAR crea o actualiza; los programas quedan guardados en el libro."
End Sub

Private Sub SetEditor(ByVal name As String, ByVal source As String)
    Dim ws As Worksheet
    Set ws = VdSheet(6)
    ws.Shapes("V_nombre").TextFrame2.TextRange.Text = IIf(Len(name) = 0, " ", name)
    ws.Shapes("V_editor").TextFrame2.TextRange.Text = IIf(Len(source) = 0, " ", Replace(VdNormalizar(source), vbLf, vbCr))
End Sub

' Assembles the editor, shows the listing or the located errors and loads it into the shared machine.
Public Function Vd6Ensamblar() As Boolean
    Dim ws As Worksheet, lines As Variant, i As Long, out As String, a As Long, name As String
    Set ws = VdSheet(6)
    lines = VdLineas(VdText(ws, "V_editor"))
    name = Trim$(VdText(ws, "V_nombre"))
    If Not AsmAssemble(lines) Then
        For i = 0 To AsmErrorCount() - 1
            If i < 18 Then out = out & AsmErrorSummary(i) & vbCr
        Next i
        VdSet ws, "V_list", "NO SE CARGO (" & CStr(AsmErrorCount()) & " errores)" & vbCr & vbCr & out, VC_OFF, VC_RD
        mMessage = "Corrige los errores"
        VdRefrescarHoja 6
        Exit Function
    End If
    For i = 0 To AsmInstructionCount() - 1
        a = i * 4
        If i < 26 Then out = out & AsmHex3(a) & "  " & AsmHex2(AsmByte(a)) & " " & AsmHex2(AsmByte(a + 1)) & " " & AsmHex2(AsmByte(a + 2)) & " " & _
            AsmHex2(AsmByte(a + 3)) & "  " & AsmDisassemble(AsmByte(a), AsmByte(a + 1), AsmByte(a + 2), AsmByte(a + 3)) & vbCr
    Next i
    VdSet ws, "V_list", out, VC_OFF, VC_INK
    Vd6Ensamblar = VdCargarFuente(lines, name)
    mMessage = "Cargado en memoria"
    VdKanbanMarcar 6, 1
    Call LcaSincronizar
End Function

Public Sub Vd6Nuevo()
    mSelected = ""
    mMessage = "Programa nuevo"
    SetEditor "MI PROGRAMA", "MOV AX, #00h" & vbLf & "HLT"
    VdRefrescarHoja 6
End Sub

Public Sub Vd6Guardar()
    Dim ws As Worksheet, name As String
    Set ws = VdSheet(6)
    name = Trim$(VdText(ws, "V_nombre"))
    If VdProgGuardar(name, VdText(ws, "V_editor")) Then
        mSelected = name
        mMessage = "Guardado: " & name
        VdKanbanMarcar 6, 2
        GuardarLibro
    Else
        mMessage = "No se pudo guardar (nombre vacio, muy largo o directorio lleno)"
    End If
    VdRefrescarHoja 6
End Sub

Private Sub GuardarLibro()
    On Error Resume Next
    If Not ThisWorkbook.ReadOnly And Len(ThisWorkbook.Path) > 0 Then ThisWorkbook.Save
    On Error GoTo 0
End Sub

Public Sub Vd6Abrir()
    Dim i As Long
    i = CLng(Mid$(CStr(Application.Caller), 7))
    If Len(VdProgNombre(i)) = 0 Then Exit Sub
    mSelected = VdProgNombre(i)
    mMessage = "Abierto: " & mSelected
    SetEditor mSelected, VdProgFuente(mSelected)
    VdRefrescarHoja 6
End Sub

Public Sub Vd6Borrar()
    If Len(mSelected) = 0 Then
        mMessage = "Primero elige un programa de la lista"
    ElseIf MsgBox("Borrar el programa '" & mSelected & "'?", vbQuestion + vbYesNo, "LCA") = vbYes Then
        If VdProgBorrar(mSelected) Then mMessage = "Borrado: " & mSelected
        mSelected = ""
        SetEditor "MI PROGRAMA", "HLT"
        GuardarLibro
    End If
    VdRefrescarHoja 6
End Sub

' Brings back the catalogue programs that were deleted.
Public Sub Vd6Restaurar()
    Dim n As Long
    n = VdSembrarCatalogo()
    mMessage = "Catalogo: " & CStr(n) & " programa(s) restaurado(s)"
    If n > 0 Then GuardarLibro
    VdRefrescarHoja 6
End Sub

Public Sub Vd6Cargar()
    Call Vd6Ensamblar
End Sub

Public Sub Vd6Paso()
    VdPasoHoja 6
End Sub

Public Sub Vd6Ejecutar()
    VdEjecutarHoja 6
End Sub

Public Sub Vd6Reset()
    VdResetHoja 6
End Sub
