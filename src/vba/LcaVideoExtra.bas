Attribute VB_Name = "LcaVideoExtra"
Option Explicit

' Video sheets 7 and 8: Kanban / Gitflow teaching board and a two-qubit (Bell state) simulation.
' The Kanban cards follow what happens on the other sheets; the quantum result can be sent to the LCD
' of the shared machine (classic host showing the result of the quantum unit).
Private mCard(1 To 8) As Long
Private mGit As Long
Private mAmp(0 To 3) As Double
Private mCount(0 To 3) As Long
Private mQInit As Boolean
Private mKMessage As String
Private mQMessage As String

Private Const GIT_STEPS As Long = 8
Public Const VD_WIP As Long = 3
Public Const VD_SHOTS As Long = 1024

' --- Kanban state ---------------------------------------------------------------------------------

' Cards only move forward when an example is used on its sheet (1 = in progress, 2 = done).
Public Sub VdKanbanMarcar(ByVal n As Long, ByVal state As Long)
    Dim i As Long, doing As Long
    If n < 1 Or n > 8 Then Exit Sub
    If state <= mCard(n) Then Exit Sub
    For i = 1 To 8
        If mCard(i) = 1 Then doing = doing + 1
    Next i
    If state = 1 And doing >= VD_WIP Then Exit Sub       ' WIP limit: the card waits in Backlog
    mCard(n) = state
End Sub

Public Function VdKanbanEstado(ByVal n As Long) As Long
    VdKanbanEstado = mCard(n)
End Function

Public Sub VdKanbanReset()
    Dim i As Long
    For i = 1 To 8
        mCard(i) = 0
    Next i
    mKMessage = ""
End Sub

' --- Sheet 7 --------------------------------------------------------------------------------------

Public Sub VdConstruir7()
    Dim ws As Worksheet, i As Long, s As Shape
    Set ws = VdMarco(7, "7. KANBAN Y GITFLOW: como organizamos el trabajo", _
                     Array("SIGUIENTE COMMIT", "Vd7Git", "REINICIAR GIT", "Vd7GitReset", "REINICIAR TABLERO", "Vd7Reset"))
    For i = 0 To 2
        Call VdBox(ws, "V_col" & CStr(i), 24 + i * 206, 104, 198, 450, "", VC_PANEL, VC_INK, 9)
        Call VdBox(ws, "V_colh" & CStr(i), 24 + i * 206, 104, 198, 26, "", Choose(i + 1, VC_VI, VC_AM, VC_GR), VC_BG, 11)
    Next i
    For i = 1 To 8
        VdRelieve VdBox(ws, "V_card" & CStr(i), 32, 136 + (i - 1) * 50, 182, 44, Mid$(VdName(i), 3), VC_OFF, VC_INK, 10, "Vd7Tarjeta")
    Next i
    Call VdBox(ws, "V_git", 650, 104, 426, 450, "", VC_PANEL, VC_INK, 9)
    For i = 0 To 2
        Call VdBox(ws, "V_lane" & CStr(i), 738, 180 + i * 110, 326, 4, "", Choose(i + 1, VC_GR, VC_CY, VC_VI), VC_INK, 6, "", 1, VC_BG)
        Call VdBox(ws, "V_lname" & CStr(i), 656, 170 + i * 110, 76, 24, Choose(i + 1, "main", "develop", "feature"), VC_BG, Choose(i + 1, VC_GR, VC_CY, VC_VI), 10, "", 1, VC_BG)
    Next i
    For i = 1 To GIT_STEPS
        Set s = VdBox(ws, "V_c" & CStr(i), 744 + (i - 1) * 40, GitY(i), 30, 30, CStr(i), VC_OFF, VC_BG, 10, "", msoShapeOval, VC_INK)
        VdRelieve s
    Next i
    Call VdBox(ws, "V_gmsg", 660, 460, 406, 86, "", VC_BG, VC_INK, 11)
End Sub

Private Function GitY(ByVal i As Long) As Double
    GitY = 167 + 110 * Choose(i, 0, 1, 2, 2, 2, 1, 1, 0)
End Function

Public Sub VdRefrescar7(ByVal ws As Worksheet)
    Dim i As Long, col As Long, slot(0 To 2) As Long, s As Shape, doing As Long
    For i = 1 To 8
        col = mCard(i)
        Set s = ws.Shapes("V_card" & CStr(i))
        s.Left = 32 + col * 206
        s.Top = 136 + slot(col) * 50
        slot(col) = slot(col) + 1
        VdSet ws, "V_card" & CStr(i), CStr(i) & ". " & Mid$(VdName(i), 3), Choose(col + 1, VC_OFF, VC_LINE, VC_PCB), VC_INK
        s.ZOrder msoBringToFront
    Next i
    doing = slot(1)
    VdSet ws, "V_colh0", "Backlog (" & CStr(slot(0)) & ")", VC_VI, VC_BG
    VdSet ws, "V_colh1", "In Progress (" & CStr(doing) & " / WIP " & CStr(VD_WIP) & ")", IIf(doing > VD_WIP, VC_RD, VC_AM), VC_BG
    VdSet ws, "V_colh2", "Done (" & CStr(slot(2)) & ")", VC_GR, VC_BG
    For i = 1 To GIT_STEPS
        VdSet ws, "V_c" & CStr(i), CStr(i), IIf(i <= mGit, Choose(i, VC_GR, VC_CY, VC_VI, VC_VI, VC_VI, VC_CY, VC_CY, VC_GR), VC_OFF), VC_BG
    Next i
    If mGit = 0 Then
        VdSet ws, "V_gmsg", "Pulsa SIGUIENTE COMMIT", VC_BG, VC_INK
    Else
        VdSet ws, "V_gmsg", Choose(mGit, "main: version estable inicial", "develop: rama de integracion", _
              "feature/...: commit  feat:", "commit  test:", "commit  docs:", "Pull Request revisado por el companero", _
              "merge commit a develop", "release: develop pasa a main (v1.0)"), VC_BG, VC_INK
    End If
    VdInfo ws, "Las tarjetas avanzan solas al usar el ejemplo de cada hoja. Clic en una tarjeta para moverla. " & mKMessage
End Sub

Public Sub Vd7Tarjeta()
    Call Vd7Mover(CLng(Mid$(CStr(Application.Caller), 7)))
End Sub

' Manual move of a card: Backlog -> In Progress -> Done -> Backlog, respecting the WIP limit.
Public Function Vd7Mover(ByVal n As Long) As Boolean
    Dim i As Long, doing As Long
    For i = 1 To 8
        If mCard(i) = 1 Then doing = doing + 1
    Next i
    If mCard(n) = 0 And doing >= VD_WIP Then
        mKMessage = "LIMITE WIP: termina una tarea antes de empezar otra."
    Else
        mCard(n) = (mCard(n) + 1) Mod 3
        mKMessage = ""
        Vd7Mover = True
    End If
    VdRefrescarHoja 7
End Function

Public Sub Vd7Git()
    If mGit < GIT_STEPS Then mGit = mGit + 1
    VdKanbanMarcar 7, IIf(mGit = GIT_STEPS, 2, 1)
    VdRefrescarHoja 7
End Sub

Public Sub Vd7GitReset()
    mGit = 0
    VdRefrescarHoja 7
End Sub

Public Sub Vd7Reset()
    VdKanbanReset
    mGit = 0
    VdRefrescarHoja 7
End Sub

' --- Quantum: two qubits, basis order 00 01 10 11 (q0 is the first digit) --------------------------

Public Sub VdQReset()
    Dim i As Long
    For i = 0 To 3
        mAmp(i) = 0
        mCount(i) = 0
    Next i
    mAmp(0) = 1
    mQInit = True
    mQMessage = "Estado |00>"
End Sub

' Hadamard on q0.
Public Sub VdQHadamard()
    Dim a As Double, b As Double, i As Long
    If Not mQInit Then VdQReset
    For i = 0 To 1
        a = mAmp(i): b = mAmp(i + 2)
        mAmp(i) = (a + b) / Sqr(2)
        mAmp(i + 2) = (a - b) / Sqr(2)
    Next i
    mQMessage = "H en q0: superposicion"
End Sub

' CNOT with control q0 and target q1: swaps |10> and |11>.
Public Sub VdQCnot()
    Dim t As Double
    If Not mQInit Then VdQReset
    t = mAmp(2)
    mAmp(2) = mAmp(3)
    mAmp(3) = t
    mQMessage = "CNOT: q1 cambia si q0 es 1"
End Sub

Public Function VdQProbabilidad(ByVal i As Long) As Double
    If Not mQInit Then VdQReset
    VdQProbabilidad = mAmp(i) * mAmp(i)
End Function

Public Function VdQCuenta(ByVal i As Long) As Long
    VdQCuenta = mCount(i)
End Function

Public Sub VdQMedir(Optional ByVal shots As Long = VD_SHOTS)
    Dim s As Long, i As Long, r As Double, acc As Double
    If Not mQInit Then VdQReset
    For i = 0 To 3
        mCount(i) = 0
    Next i
    Randomize
    For s = 1 To shots
        r = Rnd()
        acc = 0
        For i = 0 To 3
            acc = acc + mAmp(i) * mAmp(i)
            If r < acc Or i = 3 Then Exit For
        Next i
        ' rounding guard: never count a state with probability zero
        Do While mAmp(i) * mAmp(i) < 0.000000001
            i = i - 1
        Loop
        mCount(i) = mCount(i) + 1
    Next s
    mQMessage = CStr(shots) & " mediciones"
End Sub

' The classic CPU shows the counts of 00 and 11 on its LCD (4 digits each), through AX and OUT.
Public Function VdQEnviarLcd() As Boolean
    Dim text As String, i As Long
    If Not LoaderLoaded() Then
        If Not VdCargarCatalogo(1) Then Exit Function
    End If
    text = Format$(mCount(0), "0000") & Format$(mCount(3), "0000")
    LoaderResetExecution
    For i = 1 To 8
        CpuWriteRegister 0, Asc(Mid$(text, i, 1))
        Call LcdOut(0)
    Next i
    mQMessage = "Enviado al LCD: " & text
    VdQEnviarLcd = True
End Function

' --- Sheet 8 --------------------------------------------------------------------------------------

Public Sub VdConstruir8()
    Dim ws As Worksheet, i As Long
    Set ws = VdMarco(8, "8. COMPUTACION CUANTICA: estado de Bell (H + CNOT)", _
                     Array("H en q0", "Vd8H", "CNOT", "Vd8Cnot", "MEDIR 1024", "Vd8Medir", "VER EN EL LCD", "Vd8Lcd", "RESET", "Vd8Reset"))
    For i = 0 To 1
        Call VdBox(ws, "V_q" & CStr(i), 24, 134 + i * 90, 70, 30, "q" & CStr(i) & " |0>", VC_PANEL, VC_CY, 11)
        Call VdBox(ws, "V_wire" & CStr(i), 100, 148 + i * 90, 420, 3, "", VC_MUTED, VC_INK, 6, "", 1, VC_MUTED)
        VdRelieve VdBox(ws, "V_m" & CStr(i), 450, 128 + i * 90, 56, 42, "M", VC_OFF, VC_INK, 14)
    Next i
    VdRelieve VdBox(ws, "V_gateH", 160, 128, 56, 42, "H", VC_PANEL, VC_AM, 18, "Vd8H", 5, VC_AM)
    Call VdBox(ws, "V_ctrl", 310, 139, 20, 20, "", VC_PK, VC_BG, 8, "Vd8Cnot", msoShapeOval, VC_PK)
    Call VdBox(ws, "V_cline", 318, 156, 4, 72, "", VC_PK, VC_BG, 6, "", 1, VC_PK)
    VdRelieve VdBox(ws, "V_tgt", 300, 220, 40, 40, "+", VC_PANEL, VC_PK, 22, "Vd8Cnot", msoShapeOval, VC_PK)
    Call VdBox(ws, "V_ampt", 560, 104, 516, 22, "ESTADO: probabilidad de cada resultado", VC_LINE, VC_INK, 10)
    Call VdBox(ws, "V_hist", 24, 292, 1052, 22, "HISTOGRAMA DE MEDICIONES", VC_LINE, VC_INK, 10)
    For i = 0 To 3
        Call VdBox(ws, "V_pl" & CStr(i), 560, 134 + i * 36, 70, 30, "|" & Choose(i + 1, "00", "01", "10", "11") & ">", VC_PANEL, VC_INK, 11)
        Call VdBox(ws, "V_p" & CStr(i), 636, 136 + i * 36, 3, 26, "", VC_CY, VC_BG, 9, "", 1, VC_CY)
        Call VdBox(ws, "V_pv" & CStr(i), 1006, 134 + i * 36, 70, 30, "", VC_BG, VC_INK, 11, "", 1, VC_BG)
        VdRelieve VdBox(ws, "V_h" & CStr(i), 80 + i * 190, 500, 120, 4, "", Choose(i + 1, VC_CY, VC_RD, VC_RD, VC_PK), VC_BG, 9)
        Call VdBox(ws, "V_hl" & CStr(i), 80 + i * 190, 510, 120, 40, "", VC_PANEL, VC_INK, 11)
    Next i
    Call VdBox(ws, "V_msg", 848, 330, 228, 220, "", VC_PANEL, VC_AM, 11)
End Sub

Public Sub VdRefrescar8(ByVal ws As Worksheet)
    Dim i As Long, p As Double, maxC As Long, h As Double
    If Not mQInit Then VdQReset
    For i = 0 To 3
        p = mAmp(i) * mAmp(i)
        ws.Shapes("V_p" & CStr(i)).Width = 3 + 360 * p
        VdSet ws, "V_pv" & CStr(i), Format$(p * 100, "0") & "%", VC_BG, VC_INK
        If mCount(i) > maxC Then maxC = mCount(i)
    Next i
    For i = 0 To 3
        If maxC > 0 Then h = 4 + 160 * mCount(i) / maxC Else h = 4
        With ws.Shapes("V_h" & CStr(i))
            .Height = h
            .Top = 504 - h
        End With
        VdSet ws, "V_hl" & CStr(i), "|" & Choose(i + 1, "00", "01", "10", "11") & ">" & vbCr & CStr(mCount(i)), VC_PANEL, VC_INK
    Next i
    VdSet ws, "V_msg", mQMessage & vbCr & vbCr & "Simulacion educativa en VBA." & vbCr & "El codigo del examen va en Python con Qiskit.", VC_PANEL, VC_AM
    VdInfo ws, "H y luego CNOT crean (|00> + |11>)/raiz(2): al medir salen 00 o 11 en partes parecidas, nunca 01 ni 10."
End Sub

Public Sub Vd8H()
    VdQHadamard
    VdKanbanMarcar 8, 1
    VdRefrescarHoja 8
End Sub

Public Sub Vd8Cnot()
    VdQCnot
    VdKanbanMarcar 8, 1
    VdRefrescarHoja 8
End Sub

Public Sub Vd8Medir()
    VdQMedir
    VdKanbanMarcar 8, 2
    VdRefrescarHoja 8
End Sub

Public Sub Vd8Lcd()
    Call VdQEnviarLcd
    Call LcaSincronizar
End Sub

Public Sub Vd8Reset()
    VdQReset
    VdRefrescarHoja 8
End Sub
