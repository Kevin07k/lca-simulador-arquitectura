Attribute VB_Name = "LcaVideoGuia"
Option Explicit

' Guided walk of one instruction through memory, one click per stage (sheets 3 and 4). The instruction runs
' on the first click; the stages are then explained from what changed in the page table, the swap and the
' caches, and the part of the drawing each stage talks about gets a pink frame.
Public Const VD_GUIA_ROWS As Long = 8

Private mText(0 To VD_GUIA_ROWS - 1) As String
Private mVpn(0 To VD_GUIA_ROWS - 1) As Long       ' page table row to mark (-1 = none)
Private mPfn(0 To VD_GUIA_ROWS - 1) As Long       ' frame to mark
Private mPa(0 To VD_GUIA_ROWS - 1) As Long        ' physical address, to mark cache lines
Private mCacheKind(0 To VD_GUIA_ROWS - 1) As Long ' 0 none, 1 instructions, 2 data
Private mDisk(0 To VD_GUIA_ROWS - 1) As Boolean
Private mCount As Long
Private mIndex As Long
Private mSteps As Long
Private mLoadId As Long

Public Function VdGuiaTotal() As Long
    If Vigente() Then VdGuiaTotal = mCount
End Function

Public Function VdGuiaIndice() As Long
    VdGuiaIndice = mIndex
End Function

Public Function VdGuiaTexto(ByVal i As Long) As String
    If i >= 0 And i < VdGuiaTotal() Then VdGuiaTexto = mText(i)
End Function

' A walk is only valid while the machine is where the walk left it.
Private Function Vigente() As Boolean
    If mCount = 0 Or Not LoaderLoaded() Then Exit Function
    Vigente = (mLoadId = LoaderLoadCount() And mSteps = ExecSteps())
End Function

' --- Buttons -------------------------------------------------------------------------------------

Public Sub VdGuiaSiguiente(ByVal n As Long)
    VdIniciar
    If Not LoaderLoaded() Then VdCargarEjemplo n
    If Vigente() And mIndex < mCount - 1 Then
        mIndex = mIndex + 1
        VdRefrescarHoja n
    Else
        Ejecutar n
    End If
End Sub

Public Sub VdGuiaAtras(ByVal n As Long)
    If Vigente() And mIndex > 0 Then mIndex = mIndex - 1
    VdRefrescarHoja n
End Sub

' --- Run one instruction and describe it ---------------------------------------------------------

Private Sub Ejecutar(ByVal n As Long)
    Dim before(0 To 15) As LcaPageEntry, i As Long, hitI As Long, missI As Long, hitD As Long, missD As Long
    Dim wasAnimated As Boolean, ran As Boolean, pc As Long, va As Long, kind As String

    VdIniciar
    For i = 0 To 15
        before(i) = MmuPage(i)
    Next i
    hitI = CacheHits(LCA_CACHE_L1I): missI = CacheMisses(LCA_CACHE_L1I)
    hitD = CacheHits(LCA_CACHE_L1D): missD = CacheMisses(LCA_CACHE_L1D)

    wasAnimated = VdAnimar()
    VdAnimacion False
    ran = VdPasoMaquina(n)
    VdAnimacion wasAnimated
    If Not ran Then
        VdRefrescarHoja n
        VdInfo VdSheet(n), "El programa ya termino. Pulsa RESET para repetirlo paso a paso."
        Exit Sub
    End If
    If ExecStatus() = EXEC_WAIT Or ExecStatus() = EXEC_ERROR Then
        mCount = 0
        Call LcaSincronizar
        VdInfo VdSheet(n), "Sin pasos que mostrar: " & VdEstado()
        Exit Sub
    End If

    mCount = 0
    mIndex = 0
    mSteps = ExecSteps()
    mLoadId = LoaderLoadCount()
    pc = ExecLastPC()
    va = ExecLastDataVA()
    kind = ExecLastKind()

    Agregar "BUSCAR: PC = " & AsmHex3(pc) & " es la pagina " & CStr(MmuVpnOf(pc)) & ", desplazamiento " & AsmHex2(MmuOffsetOf(pc)), _
            MmuVpnOf(pc), -1, -1, 0, False
    Traducir before, pc, "instruccion"
    Agregar "CACHE L1I: " & IIf(CacheMisses(LCA_CACHE_L1I) > missI, "FALLO, la linea de 4 bytes se trae de L2 o de RAM", "ACIERTO, la instruccion ya estaba en L1I"), _
            -1, -1, Fisica(before, pc), 1, False
    If va >= 0 Then
        Traducir before, va, "dato"
        If kind = "ST" Then
            Agregar "ESCRIBIR en " & AsmHex3(va) & ": va a la cache y a RAM (write-through); la pagina queda modificada (D=1)", _
                    MmuVpnOf(va), Marco(before, va), Fisica(before, va), 2, False
        Else
            Agregar "LEER " & AsmHex3(va) & ": " & IIf(CacheMisses(LCA_CACHE_L1D) > missD, "FALLO en L1D, se trae la linea", "ACIERTO en L1D"), _
                    MmuVpnOf(va), Marco(before, va), Fisica(before, va), 2, False
        End If
    End If
    Agregar "RESULTADO: " & Mid$(ExecLastText(), 6) & IIf(ExecStatus() = EXEC_HALTED, "", ". Siguiente PC = " & AsmHex3(CpuSnapshot().PC)), _
            -1, -1, -1, 0, False
    Call LcaSincronizar
End Sub

' Page table lookup of one address: one stage when the page is resident, two when it faults.
Private Sub Traducir(ByRef before() As LcaPageEntry, ByVal va As Long, ByVal what As String)
    Dim vpn As Long, pfn As Long, i As Long, victim As Long, p As LcaPageEntry, text As String
    vpn = MmuVpnOf(va)
    pfn = Marco(before, va)
    If before(vpn).Present Then
        Agregar "TABLA (" & what & "): pagina " & CStr(vpn) & " presente (P=1) en el marco " & CStr(pfn) & ". Direccion fisica " & AsmHex2(Fisica(before, va)), _
                vpn, pfn, -1, 0, False
        Exit Sub
    End If
    Agregar "FALLO DE PAGINA (" & what & "): pagina " & CStr(vpn) & " tiene P=0, esta en el disco", vpn, -1, -1, 0, True
    victim = -1
    For i = 0 To 15
        p = MmuPage(i)
        If before(i).Present And Not p.Present And before(i).PFN = pfn Then victim = i
    Next i
    If victim < 0 Then
        text = "CARGA: el marco " & CStr(pfn) & " estaba libre; la pagina " & CStr(vpn) & " entra desde el disco"
    Else
        text = "CLOCK saca la pagina " & CStr(victim) & IIf(before(victim).Dirty, " (modificada: se guarda en swap)", " (sin cambios)") & _
               " y la pagina " & CStr(vpn) & " entra al marco " & CStr(pfn)
    End If
    Agregar text, vpn, pfn, -1, 0, True
End Sub

Private Function Marco(ByRef before() As LcaPageEntry, ByVal va As Long) As Long
    Dim p As LcaPageEntry, vpn As Long
    vpn = MmuVpnOf(va)
    p = MmuPage(vpn)
    If p.Present Then Marco = p.PFN Else Marco = before(vpn).PFN
End Function

Private Function Fisica(ByRef before() As LcaPageEntry, ByVal va As Long) As Long
    Fisica = Marco(before, va) * 32 + MmuOffsetOf(va)
    If Fisica < 0 Then Fisica = -1
End Function

Private Sub Agregar(ByVal text As String, ByVal vpn As Long, ByVal pfn As Long, ByVal pa As Long, _
                    ByVal cacheKind As Long, ByVal disk As Boolean)
    If mCount >= VD_GUIA_ROWS Then Exit Sub
    mText(mCount) = CStr(mCount + 1) & ". " & text
    mVpn(mCount) = vpn
    mPfn(mCount) = pfn
    mPa(mCount) = pa
    mCacheKind(mCount) = cacheKind
    mDisk(mCount) = disk
    mCount = mCount + 1
End Sub

' --- Drawing -------------------------------------------------------------------------------------

Public Sub VdGuiaConstruir(ByVal ws As Worksheet, ByVal x As Double, ByVal y As Double, ByVal w As Double, _
                           ByVal rowHeight As Double, ByVal size As Double)
    Dim i As Long, s As Shape
    Call VdBox(ws, "V_gh", x, y, w, 20, "PASO A PASO EN MEMORIA", VC_LINE, VC_INK, 10)
    For i = 0 To VD_GUIA_ROWS - 1
        Set s = VdBox(ws, "V_g" & CStr(i), x, y + 22 + i * rowHeight, w, rowHeight - 2, "", VC_OFF, VC_MUTED, size)
        s.TextFrame2.TextRange.ParagraphFormat.Alignment = msoAlignLeft
    Next i
End Sub

' Called at the end of the refresh of sheets 3 and 4: stages so far, current one in amber.
Public Sub VdGuiaPintar(ByVal ws As Worksheet)
    Dim i As Long, total As Long
    total = VdGuiaTotal()
    VdSet ws, "V_gh", "PASO A PASO EN MEMORIA" & IIf(total > 0, "  " & CStr(mIndex + 1) & "/" & CStr(total), ""), VC_LINE, VC_INK
    For i = 0 To VD_GUIA_ROWS - 1
        If total > 0 And i <= mIndex Then
            VdSet ws, "V_g" & CStr(i), mText(i), IIf(i = mIndex, VC_AM, VC_PANEL), IIf(i = mIndex, VC_BG, VC_INK)
        ElseIf total = 0 And i = 0 Then
            VdSet ws, "V_g0", "Pulsa PASO A PASO para ver la instruccion etapa por etapa", VC_PANEL, VC_INK
        Else
            VdSet ws, "V_g" & CStr(i), "", VC_OFF, VC_MUTED
        End If
    Next i
End Sub

' Pink frame on one shape, or back to its normal outline.
Public Sub VdGuiaMarcar(ByVal ws As Worksheet, ByVal name As String, ByVal marked As Boolean)
    With ws.Shapes(name).Line
        .ForeColor.RGB = IIf(marked, VC_PK, VC_LINE)
        .Weight = IIf(marked, 3.5, 1)
    End With
End Sub

' What the current stage talks about (-1 / False when nothing).
Public Function VdGuiaVpn() As Long
    VdGuiaVpn = -1
    If VdGuiaTotal() > 0 Then VdGuiaVpn = mVpn(mIndex)
End Function

Public Function VdGuiaPfn() As Long
    VdGuiaPfn = -1
    If VdGuiaTotal() > 0 Then VdGuiaPfn = mPfn(mIndex)
End Function

Public Function VdGuiaDisco() As Boolean
    If VdGuiaTotal() > 0 Then VdGuiaDisco = mDisk(mIndex)
End Function

' Cache line index of the current stage in a level, -1 when that level is not involved.
Public Function VdGuiaLinea(ByVal level As Long) As Long
    VdGuiaLinea = -1
    If VdGuiaTotal() = 0 Then Exit Function
    If mCacheKind(mIndex) = 0 Or mPa(mIndex) < 0 Then Exit Function
    If level = LCA_CACHE_L1I And mCacheKind(mIndex) <> 1 Then Exit Function
    If level = LCA_CACHE_L1D And mCacheKind(mIndex) <> 2 Then Exit Function
    VdGuiaLinea = (mPa(mIndex) \ LCA_CACHE_LINE_BYTES) Mod CacheLineCount(level)
End Function
