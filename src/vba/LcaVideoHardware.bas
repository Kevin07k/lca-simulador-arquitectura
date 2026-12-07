Attribute VB_Name = "LcaVideoHardware"
Option Explicit

' Video sheets 1 to 4: processor, buses / control word, cache hierarchy and virtual memory.
Private mMicro As Long
Private mMicroSerial As Long

' --- Sheet 1: processor ---------------------------------------------------------------------------

Public Sub VdConstruir1()
    Dim ws As Worksheet, i As Long, b As Long, y As Double
    Set ws = VdMarco(1, "1. PROCESADOR: Von Neumann, registros y ciclo de instruccion", _
                     Array("CARGAR EJEMPLO", "Vd1Cargar", "PASO", "Vd1Paso", "EJECUTAR", "Vd1Ejecutar", "RESET", "Vd1Reset"))
    Call VdBox(ws, "V_sub", 24, 104, 620, 450, "", VC_PCB, VC_INK, 9, "", 5, VC_GOLD)
    For i = 0 To 25
        Call VdBox(ws, "V_pinT" & CStr(i), 40 + i * 23, 100, 10, 8, "", VC_GOLD, VC_INK, 6, "", 1, VC_GOLD)
        Call VdBox(ws, "V_pinB" & CStr(i), 40 + i * 23, 551, 10, 8, "", VC_GOLD, VC_INK, 6, "", 1, VC_GOLD)
    Next i
    For i = 0 To 17
        Call VdBox(ws, "V_pinL" & CStr(i), 18, 122 + i * 23, 8, 10, "", VC_GOLD, VC_INK, 6, "", 1, VC_GOLD)
        Call VdBox(ws, "V_pinR" & CStr(i), 641, 122 + i * 23, 8, 10, "", VC_GOLD, VC_INK, 6, "", 1, VC_GOLD)
    Next i
    Call VdBox(ws, "V_die", 40, 118, 588, 422, "", VC_BG, VC_INK, 9, "", 5, VC_VI)
    VdRelieve VdBox(ws, "V_uc", 54, 130, 158, 96, "UNIDAD DE CONTROL", VC_PANEL, VC_AM, 11, "", 5, VC_AM)
    VdRelieve VdBox(ws, "V_pc", 54, 238, 158, 40, "PC", VC_PANEL, VC_INK, 12, "", 5, VC_VI)
    VdRelieve VdBox(ws, "V_ir", 54, 286, 158, 40, "IR", VC_PANEL, VC_INK, 11, "", 5, VC_VI)
    For i = 0 To 3
        Call VdBox(ws, "V_st" & CStr(i), 54, 338 + i * 30, 158, 26, Choose(i + 1, "FETCH", "DECODE", "EXECUTE", "STORE"), VC_OFF, VC_MUTED, 10)
        y = 132 + i * 64
        VdRelieve VdBox(ws, "V_reg" & CStr(i), 228, y, 62, 52, "", VC_PANEL, VC_CY, 11, "", 5, VC_CY)
        For b = 0 To 7
            Call VdBox(ws, "V_bit" & CStr(i) & "_" & CStr(7 - b), 296 + b * 20, y + 8, 17, 36, "0", VC_OFF, VC_MUTED, 11, "", 5, VC_CY)
        Next b
    Next i
    VdRelieve VdBox(ws, "V_alu", 476, 132, 140, 120, "ALU", VC_PANEL, VC_PK, 14, "", msoShapeFlowchartManualOperation, VC_PK)
    For i = 0 To 2
        Call VdBox(ws, "V_flag" & CStr(i), 476 + i * 48, 262, 44, 30, "", VC_OFF, VC_MUTED, 10, "", 9, VC_GR)
    Next i
    VdRelieve VdBox(ws, "V_mar", 476, 322, 140, 44, "MAR", VC_PANEL, VC_INK, 10, "", 5, VC_VI)
    VdRelieve VdBox(ws, "V_mdr", 476, 374, 140, 44, "MDR", VC_PANEL, VC_INK, 11, "", 5, VC_VI)
    Call VdBox(ws, "V_ibus", 228, 426, 388, 20, "BUS INTERNO (un solo emisor a la vez)", VC_AM, VC_BG, 9, "", 1, VC_AM)
    Call VdBox(ws, "V_last", 228, 458, 388, 72, "", VC_PANEL, VC_INK, 11)

    For i = 0 To 2
        Call VdBox(ws, "V_xbus" & CStr(i), 650, 180 + i * 70, 20, 14, "", Choose(i + 1, VC_AM, VC_PK, VC_GR), VC_BG, 7, "", msoShapeLeftRightArrow, VC_BG)
    Next i
    Call VdBox(ws, "V_memt", 672, 104, 226, 24, "MEMORIA: programa en bytes", VC_LINE, VC_INK, 10)
    For i = 0 To 15
        Call VdBox(ws, "V_mem" & CStr(i), 672, 130 + i * 26.5, 226, 24, "", VC_OFF, VC_MUTED, 9)
    Next i
    Call VdBox(ws, "V_lcdt", 912, 104, 164, 24, "SALIDA: LCD 8x1", VC_LINE, VC_INK, 10)
    VdRelieve VdBox(ws, "V_lcd", 912, 132, 164, 60, "", RGB(143, 206, 85), RGB(18, 41, 10), 22, "", 5, VC_GR)
    VdRelieve VdBox(ws, "V_kbd", 912, 204, 164, 60, "", VC_PANEL, VC_INK, 10, "VdIr5", 5, VC_GR)
    Call VdBox(ws, "V_stat", 912, 280, 164, 276, "", VC_PANEL, VC_INK, 10)
End Sub

Public Sub VdRefrescar1(ByVal ws As Worksheet)
    Dim cpu As LcaCpuState, i As Long, b As Long, v As Long, kind As String, text As String
    Dim base As Long, a As Long, prevReg(0 To 3) As String, running As Boolean
    cpu = CpuSnapshot()
    If LoaderLoaded() Then kind = ExecLastKind()
    running = LoaderLoaded() And ExecSteps() > 0
    VdSet ws, "V_uc", "UNIDAD DE CONTROL" & vbCr & IIf(running, ExecLastText(), "en reposo"), VC_PANEL, VC_AM
    VdSet ws, "V_pc", "PC = " & AsmHex3(cpu.PC), VC_PANEL, VC_INK
    VdSet ws, "V_ir", "IR = " & AsmHex2(cpu.IR) & IIf(running, "  " & kind, ""), VC_PANEL, VC_INK
    For i = 0 To 3
        VdLit ws, "V_st" & CStr(i), Choose(i + 1, "FETCH", "DECODE", "EXECUTE", "STORE"), running, VC_AM, VC_OFF
        v = CpuReadRegister(i)
        text = Choose(i + 1, "AX", "BX", "CX", "DX") & vbCr & AsmHex2(v)
        VdSet ws, "V_reg" & CStr(i), text, VC_PANEL, VC_CY
        For b = 0 To 7
            If (v And 2 ^ b) <> 0 Then
                VdSet ws, "V_bit" & CStr(i) & "_" & CStr(b), "1", VC_CY, VC_BG
            Else
                VdSet ws, "V_bit" & CStr(i) & "_" & CStr(b), "0", VC_OFF, VC_MUTED
            End If
        Next b
    Next i
    If kind = "ALU" Then
        VdLit ws, "V_alu", "ALU" & vbCr & Choose(cpu.IR - &H1F, "ADD", "SUB", "CMP", "INC", "DEC"), True, VC_PK
    Else
        VdSet ws, "V_alu", "ALU", VC_PANEL, VC_PK
    End If
    VdLit ws, "V_flag0", "ZF " & CStr(Abs(CLng(CpuFlagIsSet(LCA_FLAG_ZF)))), CpuFlagIsSet(LCA_FLAG_ZF), VC_GR, VC_OFF
    VdLit ws, "V_flag1", "CF " & CStr(Abs(CLng(CpuFlagIsSet(LCA_FLAG_CF)))), CpuFlagIsSet(LCA_FLAG_CF), VC_GR, VC_OFF
    VdLit ws, "V_flag2", "SF " & CStr(Abs(CLng(CpuFlagIsSet(LCA_FLAG_SF)))), CpuFlagIsSet(LCA_FLAG_SF), VC_GR, VC_OFF
    VdSet ws, "V_mar", "MAR virtual " & AsmHex3(cpu.MAR_V) & vbCr & "MAR fisico " & AsmHex2(cpu.MAR_P), VC_PANEL, VC_INK
    VdSet ws, "V_mdr", "MDR = " & AsmHex2(cpu.MDR), VC_PANEL, VC_INK
    VdSet ws, "V_last", IIf(running, "Ultima instruccion:" & vbCr & ExecLastText() & vbCr & "en " & AsmHex3(ExecLastPC()), _
                            "Pulsa CARGAR EJEMPLO y luego PASO"), VC_PANEL, VC_INK

    base = 0
    If LoaderLoaded() Then
        base = (cpu.PC \ 4) - 7
        If base > LoaderInstructionCount() - 16 Then base = LoaderInstructionCount() - 16
        If base < 0 Then base = 0
    End If
    For i = 0 To 15
        a = (base + i) * 4
        If LoaderLoaded() And a <= 252 Then
            text = AsmHex3(a) & "  " & AsmDisassemble(LoaderImageByte(a), LoaderImageByte(a + 1), LoaderImageByte(a + 2), LoaderImageByte(a + 3))
            VdLit ws, "V_mem" & CStr(i), text, a = cpu.PC, VC_CY, VC_OFF
        Else
            VdSet ws, "V_mem" & CStr(i), "", VC_OFF, VC_MUTED
        End If
    Next i
    VdSet ws, "V_lcd", VdLcd(), RGB(143, 206, 85), RGB(18, 41, 10)
    VdSet ws, "V_kbd", "ENTRADA: teclado" & vbCr & CStr(VdKbdCount()) & " de 8 en cola" & vbCr & "(clic para teclear)", VC_PANEL, VC_INK
    VdSet ws, "V_stat", "ESTADO" & vbCr & VdEstado() & vbCr & vbCr & "instrucciones: " & CStr(IIf(LoaderLoaded(), ExecSteps(), 0)) & vbCr & _
          "faltas de pagina: " & CStr(PagerFaultCount()) & vbCr & vbCr & "Von Neumann: codigo y datos en la misma memoria", VC_PANEL, VC_INK
    VdInfo ws, "PASO ejecuta una instruccion: FETCH, DECODE, EXECUTE, STORE. Los registros, el LCD y las otras hojas cambian a la vez."
End Sub

Public Sub Vd1Cargar()
    VdCargarEjemplo 1
End Sub

Public Sub Vd1Paso()
    VdPasoHoja 1
End Sub

Public Sub Vd1Ejecutar()
    VdEjecutarHoja 1
End Sub

Public Sub Vd1Reset()
    VdResetHoja 1
End Sub

' --- Animation of one instruction (called by VdPasoMaquina) ----------------------------------------

Public Sub VdAnimarPaso(ByVal n As Long, ByVal pageFault As Boolean, ByVal cacheMiss As Boolean)
    Dim ws As Worksheet, kind As String, i As Long
    If Not VdAnimar() Then Exit Sub
    Set ws = VdSheet(n)
    If ws Is Nothing Then Exit Sub
    If Not ActiveSheet Is ws Then Exit Sub
    VdRefrescarHoja n
    kind = ExecLastKind()
    Select Case n
        Case 1
            VdVolar ws, "PC " & AsmHex3(ExecLastPC()), Array(133, 258, 546, 344, 785, 150)
            VdVolar ws, "instr", Array(785, 150, 546, 396, 133, 306)
            For i = 0 To 3
                VdSet ws, "V_st" & CStr(i), Choose(i + 1, "FETCH", "DECODE", "EXECUTE", "STORE"), VC_OFF, VC_MUTED
            Next i
            For i = 0 To 3
                VdLit ws, "V_st" & CStr(i), Choose(i + 1, "FETCH", "DECODE", "EXECUTE", "STORE"), True, VC_AM, VC_OFF
                VdEsperar 0.12
            Next i
            Select Case kind
                Case "ALU"
                    VdVolar ws, "ALU", Array(350, 160, 546, 190, 350, 160)
                Case "LD", "ST"
                    VdVolar ws, kind, Array(350, 160, 546, 396, 785, 300)
                Case "IN"
                    VdVolar ws, "tecla", Array(994, 234, 350, 160)
                Case "OUT"
                    VdVolar ws, "LCD", Array(350, 160, 994, 162)
            End Select
        Case 3
            VdVolar ws, "PC", Array(100, 300, 310, 170)
            If cacheMiss Then VdVolar ws, "MISS", Array(310, 170, 600, 220, 807, 220, 310, 170) Else VdVolar ws, "HIT", Array(310, 170, 100, 300)
        Case 4
            If pageFault Then VdVolar ws, "PAGE FAULT", Array(180, 200, 794, 180, 530, 200)
        Case 5
            If kind = "IN" And ExecStatus() <> EXEC_WAIT Then VdVolar ws, "IN", Array(230, 320, 110, 520)
            If kind = "OUT" Then VdVolar ws, "OUT", Array(110, 520, 770, 190)
    End Select
End Sub

' --- Sheet 2: buses, tri-state buffers and control word -------------------------------------------

Public Sub VdConstruir2()
    Dim ws As Worksheet, i As Long, s As Shape
    Set ws = VdMarco(2, "2. BUSES: buffers tri-estado y micro-palabra de control", _
                     Array("CARGAR EJEMPLO", "Vd2Cargar", "PASO", "Vd2Paso", "< MICRO-PASO", "Vd2Antes", "MICRO-PASO >", "Vd2Siguiente", "ANIMAR", "Vd2Animar", "RESET", "Vd2Reset"))
    For i = 0 To 9
        VdRelieve VdBox(ws, "V_dev" & CStr(i), 18 + i * 106, 106, 94, 58, MicroDeviceName(i), VC_PANEL, VC_INK, 12)
        Set s = VdBox(ws, "V_buf" & CStr(i), 45 + i * 106, 172, 40, 36, "", VC_OFF, VC_INK, 8, "", msoShapeIsoscelesTriangle, VC_MUTED)
        s.Flip msoFlipVertical
        Call VdBox(ws, "V_hz" & CStr(i), 18 + i * 106, 212, 94, 18, "High-Z", VC_BG, VC_MUTED, 9, "", 1, VC_BG)
        Call VdBox(ws, "V_stem" & CStr(i), 62 + i * 106, 232, 6, 46, "", VC_OFF, VC_INK, 6, "", 1, VC_OFF)
    Next i
    Call VdBox(ws, "V_bus", 18, 280, 1058, 26, "BUS DE DATOS", VC_OFF, VC_INK, 11, "", 1, VC_AM)
    Call VdBox(ws, "V_sigt", 18, 314, 1058, 18, "MICRO-PALABRA: 25 senales (verde = Enable, ambar = Load, celeste = control)", VC_BG, VC_MUTED, 9, "", 1, VC_BG)
    For i = 0 To MIC_SIGNALS - 1
        Call VdBox(ws, "V_sig" & CStr(i), 18 + i * 42.4, 334, 40.4, 42, Replace(MicroSignalName(i), "_", vbCr), VC_OFF, VC_MUTED, 7)
    Next i
    For i = 0 To MIC_MAX_STEPS - 1
        Call VdBox(ws, "V_step" & CStr(i), 18, 384 + i * 12.5, 1058, 12, "", VC_BG, VC_MUTED, 8, "Vd2Elegir", 1, VC_BG)
        ws.Shapes("V_step" & CStr(i)).TextFrame2.TextRange.ParagraphFormat.Alignment = msoAlignLeft
        ws.Shapes("V_step" & CStr(i)).TextFrame2.MarginTop = 0
        ws.Shapes("V_step" & CStr(i)).TextFrame2.MarginBottom = 0
    Next i
End Sub

Public Function VdMicroActual() As Long
    VdMicroActual = mMicro
End Function

Public Sub VdRefrescar2(ByVal ws As Worksheet)
    Dim i As Long, n As Long, d As Long, onNow As Boolean, c As Long, value As String
    n = MicroCount()
    If MicroSerial() <> mMicroSerial Then
        mMicroSerial = MicroSerial()
        mMicro = 0
    End If
    If mMicro >= n Then mMicro = n - 1
    If mMicro < 0 Then mMicro = 0
    For d = 0 To 9
        onNow = False
        If n > 0 Then onNow = MicroSignal(mMicro, d)
        value = ""
        Select Case d
            Case 0: value = AsmHex3(CpuSnapshot().PC)
            Case 1: value = AsmHex2(CpuSnapshot().MDR)
            Case 2: value = AsmHex2(CpuSnapshot().IR)
            Case 3 To 6: value = AsmHex2(CpuReadRegister(d - 3))
        End Select
        VdLit ws, "V_dev" & CStr(d), MicroDeviceName(d) & IIf(Len(value) > 0, vbCr & value, ""), onNow, VC_GR
        VdSet ws, "V_buf" & CStr(d), "", IIf(onNow, VC_GR, VC_OFF)
        VdSet ws, "V_hz" & CStr(d), IIf(onNow, "CONDUCE", "High-Z"), VC_BG, IIf(onNow, VC_GR, VC_MUTED)
        VdSet ws, "V_stem" & CStr(d), "", IIf(onNow, VC_GR, VC_OFF)
    Next d
    If n > 0 Then
        VdSet ws, "V_bus", "BUS: " & MicroBusData(mMicro) & "     emisor: " & MicroDriver(mMicro) & "  ->  " & MicroReceivers(mMicro), _
              IIf(MicroEnableCount(mMicro) > 0, VC_AM, VC_OFF), IIf(MicroEnableCount(mMicro) > 0, VC_BG, VC_INK)
    Else
        VdSet ws, "V_bus", "BUS EN HIGH-Z (todavia no hay instruccion)", VC_OFF, VC_INK
    End If
    For i = 0 To MIC_SIGNALS - 1
        onNow = False
        If n > 0 Then onNow = MicroSignal(mMicro, i)
        If i < MIC_ENABLES Then
            c = VC_GR
        ElseIf i < MIC_MEM_R Then
            c = VC_AM
        Else
            c = VC_CY
        End If
        VdSet ws, "V_sig" & CStr(i), Replace(MicroSignalName(i), "_", vbCr), IIf(onNow, c, VC_OFF), IIf(onNow, VC_BG, VC_MUTED)
    Next i
    For i = 0 To MIC_MAX_STEPS - 1
        If i < n Then
            VdSet ws, "V_step" & CStr(i), "  " & MicroLabel(i) & "    [" & MicroSignalsOn(i) & "]", IIf(i = mMicro, VC_LINE, VC_BG), IIf(i = mMicro, VC_INK, VC_MUTED)
        Else
            VdSet ws, "V_step" & CStr(i), "", VC_BG, VC_MUTED
        End If
    Next i
    If n > 0 Then
        VdInfo ws, MicroInstruction() & "  |  micro-paso " & CStr(mMicro + 1) & " de " & CStr(n) & "  |  regla: un solo buffer conduce, los demas en High-Z"
    Else
        VdInfo ws, "CARGAR EJEMPLO y PASO: despues recorre los micro-pasos de la instruccion."
    End If
End Sub

Public Sub Vd2Cargar()
    VdCargarEjemplo 2
End Sub

Public Sub Vd2Paso()
    mMicro = 0
    VdPasoHoja 2
End Sub

Public Sub Vd2Antes()
    mMicro = mMicro - 1
    VdRefrescarHoja 2
End Sub

Public Sub Vd2Siguiente()
    mMicro = mMicro + 1
    VdRefrescarHoja 2
End Sub

Public Sub Vd2Animar()
    Dim i As Long
    If MicroCount() = 0 Then VdPasoHoja 2
    For i = 0 To MicroCount() - 1
        mMicro = i
        VdRefrescarHoja 2
        VdEsperar 0.8
    Next i
End Sub

Public Sub Vd2Elegir()
    Dim i As Long
    i = CLng(Mid$(CStr(Application.Caller), 7))
    If i < MicroCount() Then mMicro = i
    VdRefrescarHoja 2
End Sub

Public Sub Vd2Reset()
    mMicro = 0
    VdResetHoja 2
End Sub

' --- Sheet 3: cache hierarchy ----------------------------------------------------------------------

Public Sub VdConstruir3()
    Dim ws As Worksheet, i As Long
    Set ws = VdMarco(3, "3. CACHE: L1 de instrucciones, L1 de datos y L2", _
                     Array("CARGAR EJEMPLO", "Vd3Cargar", "PASO A PASO >", "Vd3Paso", "< ATRAS", "Vd3Atras", "EJECUTAR", "Vd3Ejecutar", "RESET", "Vd3Reset"))
    VdRelieve VdBox(ws, "V_cpu", 24, 210, 140, 180, "CPU", VC_PCB, VC_INK, 12, "VdIr1", 5, VC_GOLD)
    Call VdBox(ws, "V_h0", 196, 106, 236, 22, "L1I  instrucciones (8 B)", VC_LINE, VC_INK, 10)
    Call VdBox(ws, "V_h1", 196, 320, 236, 22, "L1D  datos (8 B)", VC_LINE, VC_INK, 10)
    Call VdBox(ws, "V_h2", 468, 106, 270, 22, "L2  unificada (32 B)", VC_LINE, VC_INK, 10)
    Call VdBox(ws, "V_h3", 748, 106, 118, 22, "RAM 8 marcos", VC_LINE, VC_INK, 10, "VdIr4")
    For i = 0 To 1
        VdRelieve VdBox(ws, "V_l0_" & CStr(i), 196, 134 + i * 54, 236, 48, "", VC_PANEL, VC_INK, 10)
        VdRelieve VdBox(ws, "V_l1_" & CStr(i), 196, 348 + i * 54, 236, 48, "", VC_PANEL, VC_INK, 10)
    Next i
    For i = 0 To 7
        Call VdBox(ws, "V_l2_" & CStr(i), 468, 134 + i * 46, 270, 42, "", VC_PANEL, VC_INK, 9)
        Call VdBox(ws, "V_fr" & CStr(i), 748, 134 + i * 46, 118, 42, "", VC_PANEL, VC_INK, 9)
    Next i
    For i = 0 To 2
        Call VdBox(ws, "V_bar" & CStr(i), 196, 462 + i * 32, 2, 24, "", VC_GR, VC_BG, 8, "", 1, VC_GR)
        Call VdBox(ws, "V_cnt" & CStr(i), 24, 462 + i * 32, 164, 24, "", VC_PANEL, VC_INK, 10)
    Next i
    Call VdBox(ws, "V_event", 468, 508, 608, 46, "", VC_PANEL, VC_AM, 10)
    VdGuiaConstruir ws, 874, 106, 202, 47, 8
End Sub

Private Function CacheText(ByVal level As Long, ByVal idx As Long) As String
    Dim n As Long, base As Long, k As Long, bytes As String
    If Not CacheLineValid(level, idx) Then
        CacheText = "linea " & CStr(idx) & ": vacia"
        Exit Function
    End If
    n = CacheLineCount(level)
    base = (CacheLineTag(level, idx) * n + idx) * LCA_CACHE_LINE_BYTES
    For k = 0 To 3
        bytes = bytes & " " & AsmHex2(CacheLineByte(level, idx, k))
    Next k
    CacheText = "linea " & CStr(idx) & ": PA " & AsmHex2(base) & vbCr & bytes
End Function

Public Sub VdRefrescar3(ByVal ws As Worksheet)
    Dim i As Long, level As Long, total As Long, rate As Double, owner As Long, text As String
    VdSet ws, "V_cpu", "CPU" & vbCr & "PC " & AsmHex3(CpuSnapshot().PC) & vbCr & "AX " & AsmHex2(CpuReadRegister(0)) & vbCr & _
          "BX " & AsmHex2(CpuReadRegister(1)) & vbCr & "CX " & AsmHex2(CpuReadRegister(2)), VC_PCB, VC_INK
    For i = 0 To 1
        VdSet ws, "V_l0_" & CStr(i), CacheText(LCA_CACHE_L1I, i), IIf(CacheLineValid(LCA_CACHE_L1I, i), VC_LINE, VC_PANEL), VC_INK
        VdSet ws, "V_l1_" & CStr(i), CacheText(LCA_CACHE_L1D, i), IIf(CacheLineValid(LCA_CACHE_L1D, i), VC_LINE, VC_PANEL), VC_INK
    Next i
    For i = 0 To 7
        VdSet ws, "V_l2_" & CStr(i), CacheText(LCA_CACHE_L2, i), IIf(CacheLineValid(LCA_CACHE_L2, i), VC_LINE, VC_PANEL), VC_INK
        If i = 7 Then
            text = "PFN 7: E/S" & vbCr & "teclado y LCD"
        Else
            owner = PagerFrameOwner(i)
            If owner < 0 Then text = "PFN " & CStr(i) & ": libre" Else text = "PFN " & CStr(i) & vbCr & "pagina " & CStr(owner)
        End If
        VdSet ws, "V_fr" & CStr(i), text, IIf(i = 7, VC_OFF, VC_PANEL), VC_INK
    Next i
    For level = 0 To 2
        total = CacheHits(level) + CacheMisses(level)
        If total > 0 Then rate = CacheHits(level) / total Else rate = 0
        ws.Shapes("V_bar" & CStr(level)).Width = 2 + 236 * rate
        VdSet ws, "V_cnt" & CStr(level), CacheLevelName(level) & "  " & Format$(rate * 100, "0") & "%  " & CStr(CacheHits(level)) & "H " & CStr(CacheMisses(level)) & "M", VC_PANEL, VC_INK
    Next level
    VdSet ws, "V_event", "Ultimo evento: " & CacheLastEvent(), VC_PANEL, VC_AM
    For i = 0 To 7
        If i < 2 Then
            VdGuiaMarcar ws, "V_l0_" & CStr(i), i = VdGuiaLinea(LCA_CACHE_L1I)
            VdGuiaMarcar ws, "V_l1_" & CStr(i), i = VdGuiaLinea(LCA_CACHE_L1D)
        End If
        VdGuiaMarcar ws, "V_l2_" & CStr(i), i = VdGuiaLinea(LCA_CACHE_L2)
        VdGuiaMarcar ws, "V_fr" & CStr(i), i = VdGuiaPfn()
    Next i
    VdGuiaPintar ws
    VdInfo ws, "La primera lectura falla (MISS) y trae una linea de 4 bytes; las siguientes aciertan (HIT): localidad temporal y espacial."
End Sub

Public Sub Vd3Cargar()
    VdCargarEjemplo 3
End Sub

Public Sub Vd3Paso()
    VdGuiaSiguiente 3
End Sub

Public Sub Vd3Atras()
    VdGuiaAtras 3
End Sub

Public Sub Vd3Ejecutar()
    VdEjecutarHoja 3
End Sub

Public Sub Vd3Reset()
    VdResetHoja 3
End Sub

' --- Sheet 4: virtual memory and page faults -------------------------------------------------------

Public Sub VdConstruir4()
    Dim ws As Worksheet, i As Long
    Set ws = VdMarco(4, "4. MEMORIA VIRTUAL: tabla de paginas, fallo de pagina y swap", _
                     Array("CARGAR EJEMPLO", "Vd4Cargar", "PASO A PASO >", "Vd4Paso", "< ATRAS", "Vd4Atras", "EJECUTAR", "Vd4Ejecutar", "RESET", "Vd4Reset"))
    Call VdBox(ws, "V_pth", 24, 104, 320, 22, "TABLA DE PAGINAS (16)  VPN  P  PFN  D  R", VC_LINE, VC_INK, 10)
    For i = 0 To 15
        Call VdBox(ws, "V_pte" & CStr(i), 24, 130 + i * 26.8, 320, 25, "", VC_OFF, VC_MUTED, 10)
    Next i
    Call VdBox(ws, "V_frh", 396, 104, 300, 22, "RAM FISICA: 8 marcos", VC_LINE, VC_INK, 10)
    For i = 0 To 7
        VdRelieve VdBox(ws, "V_fr" & CStr(i), 396, 130 + i * 53.5, 300, 48, "", VC_PANEL, VC_INK, 10)
    Next i
    Call VdBox(ws, "V_hand", 352, 140, 40, 28, "", VC_AM, VC_BG, 8, "", msoShapeRightArrow, VC_AM)
    VdRelieve VdBox(ws, "V_disk", 724, 104, 140, 150, "", VC_OFF, VC_INK, 10, "", msoShapeCan, VC_CY)
    Call VdBox(ws, "V_cnt", 872, 104, 204, 150, "", VC_PANEL, VC_INK, 9)
    VdGuiaConstruir ws, 724, 262, 352, 34.5, 9
End Sub

Public Sub VdRefrescar4(ByVal ws As Worksheet)
    Dim i As Long, p As LcaPageEntry, owner As Long, text As String, faultVpn As Long, inSwap As String
    faultVpn = PagerLastFaultVPN()
    For i = 0 To 15
        p = MmuPage(i)
        text = "VPN " & Right$(" " & CStr(i), 2) & "   P=" & CStr(Abs(CLng(p.Present))) & "   PFN " & IIf(p.PFN < 0, "-", CStr(p.PFN)) & _
               "   D=" & CStr(Abs(CLng(p.Dirty))) & "   R=" & CStr(Abs(CLng(p.Referenced))) & IIf(p.Reserved, "  E/S", "")
        If p.Reserved Then
            VdSet ws, "V_pte" & CStr(i), text, VC_OFF, VC_RD
        ElseIf i = faultVpn And PagerFaultCount() > 0 Then
            VdSet ws, "V_pte" & CStr(i), text, VC_AM, VC_BG
        ElseIf p.Present Then
            VdSet ws, "V_pte" & CStr(i), text, IIf(i < 8, VC_VI, VC_CY), VC_BG
        Else
            VdSet ws, "V_pte" & CStr(i), text, VC_OFF, VC_MUTED
        End If
    Next i
    For i = 0 To 7
        If i = 7 Then
            VdSet ws, "V_fr7", "PFN 7: teclado E0-E7h y LCD E8-EFh", VC_OFF, VC_RD
        Else
            owner = PagerFrameOwner(i)
            If owner < 0 Then
                VdSet ws, "V_fr" & CStr(i), "PFN " & CStr(i) & ": libre", VC_PANEL, VC_MUTED
            Else
                p = MmuPage(owner)
                VdSet ws, "V_fr" & CStr(i), "PFN " & CStr(i) & ": pagina " & CStr(owner) & IIf(owner < 8, " (codigo)", " (datos)") & vbCr & _
                      IIf(p.Dirty, "modificada (dirty)", "sin cambios") & IIf(p.Referenced, ", usada", ""), IIf(owner < 8, VC_VI, VC_CY), VC_BG
            End If
        End If
    Next i
    ws.Shapes("V_hand").Top = 140 + PagerHand() * 53.5
    VdSet ws, "V_disk", "SWAP (disco)" & vbCr & vbCr & "paginas guardadas" & vbCr & "al desalojar: " & CStr(PagerWritebackCount()), VC_OFF, VC_INK
    VdSet ws, "V_cnt", "Fallos de pagina: " & CStr(PagerFaultCount()) & vbCr & "Desalojos: " & CStr(PagerEvictionCount()) & vbCr & _
          "Escrituras a disco: " & CStr(PagerWritebackCount()) & vbCr & "Ultima falta: " & IIf(PagerFaultCount() > 0, "pagina " & CStr(faultVpn), "-") & vbCr & _
          "Victima: " & IIf(PagerEvictionCount() > 0, "pagina " & CStr(PagerLastVictimVPN()), "-"), VC_PANEL, VC_INK
    For i = 0 To 15
        VdGuiaMarcar ws, "V_pte" & CStr(i), i = VdGuiaVpn()
        If i < 8 Then VdGuiaMarcar ws, "V_fr" & CStr(i), i = VdGuiaPfn()
    Next i
    VdGuiaMarcar ws, "V_disk", VdGuiaDisco()
    VdGuiaPintar ws
    VdInfo ws, "Virtual 512 B (16 paginas) en 8 marcos fisicos. Si P=0 hay fallo de pagina; la politica CLOCK (flecha) elige la victima."
End Sub

Public Sub Vd4Cargar()
    VdCargarEjemplo 4
End Sub

Public Sub Vd4Paso()
    VdGuiaSiguiente 4
End Sub

Public Sub Vd4Atras()
    VdGuiaAtras 4
End Sub

Public Sub Vd4Ejecutar()
    VdEjecutarHoja 4
End Sub

Public Sub Vd4Reset()
    VdResetHoja 4
End Sub
