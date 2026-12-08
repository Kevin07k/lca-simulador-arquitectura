Attribute VB_Name = "LcaVideoTests"
Option Explicit

Private mChecks As Long

' Regression of the eight video sheets: each example works, an action on one sheet shows on the others,
' the program manager creates / updates / deletes, and the Bell state never measures 01 or 10.
Public Sub VerificarHojasVideo()
    Dim n As Long, ws As Worksheet, before As Long, d As Long, conducting As Long, source As String
    Dim s As Shape, misplaced As String
    On Error GoTo failed
    mChecks = 0
    If VdSheet(1) Is Nothing Then
        LcaReport "VIDEO PASS: 0 comprobaciones (hojas de video no construidas).", True
        Exit Sub
    End If
    VdAnimacion False
    VdKanbanReset

    For n = 1 To VD_SHEETS
        Set ws = VdSheet(n)
        Check Not ws Is Nothing, "A: sheet " & VdName(n) & " exists"
        Check InStr(VdText(ws, "V_title"), CStr(n) & ".") = 1, "A: sheet " & CStr(n) & " has its title"
    Next n

    ' --- every original block lives on the sheet of its topic ---------------------------------------
    If Not LcaBand("P12_btn_MaquinaPaso", False) Is Nothing Then
        For Each ws In ThisWorkbook.Worksheets
            For Each s In ws.Shapes
                If s.Name Like "P##_*" Or s.Name Like "P##?_*" Then
                    If LcaHome(s.Name, False).Name <> ws.Name Then misplaced = misplaced & s.Name & " "
                End If
            Next s
        Next ws
        Check Len(misplaced) = 0, "A: blocks on a wrong sheet: " & Left$(misplaced, 120)
    End If

    ' --- processor example, seen from other sheets ------------------------------------------------
    VdCargarEjemplo 1
    VdEjecutarHoja 1
    Check ExecStatus() = EXEC_HALTED And CpuReadRegister(0) = 15, "B: sheet 1 runs the sum to AX = 0Fh"
    Check InStr(VdText(VdSheet(5), "V_foot"), "AX 0Fh") > 0 And InStr(VdText(VdSheet(8), "V_foot"), "AX 0Fh") > 0, _
          "B: the shared footer of other sheets shows the same AX"
    Check VdText(VdSheet(1), "V_bit0_0") = "1" And VdText(VdSheet(1), "V_bit0_4") = "0", "B: AX drawn as bits"
    Check VdKanbanEstado(1) = 2, "B: the Kanban card of sheet 1 reached Done"

    ' --- buses ------------------------------------------------------------------------------------
    VdCargarEjemplo 2
    VdPasoHoja 2
    Check MicroCount() > 3, "C: micro-steps recorded"
    For d = 0 To 9
        If VdText(VdSheet(2), "V_hz" & CStr(d)) = "CONDUCE" Then conducting = conducting + 1
    Next d
    Check conducting <= 1, "C: at most one buffer drawn conducting"
    VdEjecutarHoja 2
    Check LcdChar(0) = "B" And Left$(VdText(VdSheet(5), "V_cell0"), 1) = "B", "C: OUT on sheet 2 appears on the LCD of sheet 5"

    ' --- cache and virtual memory -----------------------------------------------------------------
    VdCargarEjemplo 3
    VdEjecutarHoja 3
    Check ExecStatus() = EXEC_HALTED And CacheHits(LCA_CACHE_L1D) > 0, "D: repeated reads hit in L1D"
    VdCargarEjemplo 4
    VdEjecutarHoja 4
    Check PagerFaultCount() = 11 And PagerEvictionCount() = 4, "D: memory demo faults and evictions as documented"
    Check InStr(VdText(VdSheet(4), "V_cnt"), "Fallos de pagina: 11") = 1, "D: sheet 4 shows the counters"

    ' --- guided walk through memory ----------------------------------------------------------------
    VdCargarEjemplo 4
    Vd4Paso
    Check ExecSteps() = 1 And VdGuiaTotal() >= 4 And VdGuiaIndice() = 0, "J: the first click runs one instruction and shows stage 1"
    Check InStr(VdGuiaTexto(1), "FALLO DE PAGINA") > 0 And InStr(VdGuiaTexto(2), "CARGA") > 0, "J: a first access faults and then loads"
    Vd4Paso
    Check ExecSteps() = 1 And VdGuiaIndice() = 1, "J: the next click only advances the stage"
    Check Left$(VdText(VdSheet(4), "V_g1"), 2) = "2." And Len(Trim$(VdText(VdSheet(4), "V_g2"))) = 0, "J: stages appear one at a time"
    Vd4Atras
    Check VdGuiaIndice() = 0, "J: back returns to the previous stage"
    For n = 1 To 600
        If ExecStatus() = EXEC_HALTED And VdGuiaIndice() >= VdGuiaTotal() - 1 Then Exit For
        Vd4Paso
    Next n
    Check ExecStatus() = EXEC_HALTED And PagerFaultCount() = 11, "J: walking stage by stage ends like a full run"
    VdResetHoja 4
    Check VdGuiaTotal() = 0, "J: reset clears the walk"

    ' --- keyboard to LCD --------------------------------------------------------------------------
    VdCargarEjemplo 5
    VdEjecutarHoja 5
    Check ExecStatus() = EXEC_WAIT, "E: ECO waits on an empty queue"
    Check Vd5Teclear("HI.") = 3, "E: three keys queued"
    VdEjecutarHoja 5
    Check ExecStatus() = EXEC_HALTED And Left$(LcdText(), 2) = "HI", "E: keys reach the LCD"
    Check InStr(VdText(VdSheet(1), "V_lcd"), "HI") = 1, "E: sheet 1 shows the same LCD"

    ' --- program manager (CRUD) -------------------------------------------------------------------
    If VdProgIndice("PRUEBA_LCA") > 0 Then Call VdProgBorrar("PRUEBA_LCA")
    before = VdProgCuenta()
    If before < VD_MAX_PROGRAMS Then
        Check VdProgGuardar("PRUEBA_LCA", "MOV AX, #06h" & vbCr & "HLT"), "F: create"
        Check VdProgCuenta() = before + 1, "F: one program more"
        Check VdProgGuardar("prueba_lca", "MOV AX, #07h" & vbCr & "HLT"), "F: update by name"
        Check VdProgCuenta() = before + 1, "F: update does not duplicate"
        source = VdProgFuente("PRUEBA_LCA")
        Check InStr(source, "#07h") > 0, "F: updated source is stored"
        Check VdCargarFuente(VdLineas(source), "PRUEBA_LCA"), "F: stored program assembles and loads"
        VdEjecutarHoja 6
        Check CpuReadRegister(0) = 7, "F: stored program runs"
        Check VdProgBorrar("PRUEBA_LCA") And VdProgCuenta() = before, "F: delete"
    End If
    Check Not VdProgGuardar("   ", "HLT"), "F: empty name rejected"
    ' the catalogue programs are ordinary entries: edit, delete and restore
    Call VdSembrarCatalogo
    source = VdProgFuente(LcaProgramaNombre(1))
    Check Len(source) > 0, "F: catalogue program is stored in the directory"
    Check VdProgGuardar(LcaProgramaNombre(1), "HLT") And VdProgFuente(LcaProgramaNombre(1)) = "HLT", "F: catalogue program can be edited"
    Check VdProgBorrar(LcaProgramaNombre(1)) And VdProgIndice(LcaProgramaNombre(1)) = 0, "F: catalogue program can be deleted"
    Check VdSembrarCatalogo() = 1 And VdProgFuente(LcaProgramaNombre(1)) <> "HLT", "F: restore brings back only the missing one"
    Check VdProgGuardar(LcaProgramaNombre(1), CStr(source)), "F: previous text put back"

    ' --- Kanban and quantum -----------------------------------------------------------------------
    VdKanbanReset
    Check Vd7Mover(1) And Vd7Mover(2) And Vd7Mover(3), "G: three cards in progress"
    Check Not Vd7Mover(4), "G: WIP limit blocks the fourth"
    VdQReset
    VdQHadamard
    VdQCnot
    Check Abs(VdQProbabilidad(0) - 0.5) < 0.000001 And Abs(VdQProbabilidad(3) - 0.5) < 0.000001, "H: Bell state probabilities"
    VdQMedir
    Check VdQCuenta(1) = 0 And VdQCuenta(2) = 0, "H: 01 and 10 never measured"
    Check VdQCuenta(0) + VdQCuenta(3) = VD_SHOTS, "H: 1024 shots"
    Check VdQEnviarLcd(), "H: result sent to the LCD"
    Check LcdText() = Format$(VdQCuenta(0), "0000") & Format$(VdQCuenta(3), "0000"), "H: LCD shows the counts"

    Check LcaSincronizar() = 0, "I: every view refreshes without errors"
    VdKanbanReset
    VdQReset
    LoaderResetExecution
    Call LcaSincronizar
    VdAnimacion True
    LcaReport "VIDEO PASS: " & CStr(mChecks) & " comprobaciones / assertions." & vbCrLf & _
              "Ocho hojas por video conectadas a la misma maquina, CRUD de programas y estado de Bell.", True
    Exit Sub
failed:
    VdAnimacion True
    LcaReport "VIDEO FAIL after " & CStr(mChecks) & " checks: " & Err.Description, False
End Sub

Private Sub Check(ByVal condition As Boolean, ByVal message As String)
    mChecks = mChecks + 1
    If Not condition Then Err.Raise vbObjectError + 2232, "LcaVideoTests", message
End Sub
