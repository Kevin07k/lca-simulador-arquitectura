Attribute VB_Name = "LcaInicio"
Option Explicit

Public Const LCA_VERSION As String = "P03"

Private mSilent As Boolean
Private mLastPassed As Boolean
Private mLastReport As String

' Installation check: writes "VBA OK - P03" in the status line of the cover (LCA sheet).
Public Sub VerificarInstalacion()
    PortadaEstado "VBA OK - " & LCA_VERSION & "   |   macros habilitadas   " & Format$(Now, "yyyy-mm-dd hh:nn")
End Sub

' Every Verificar* macro reports here: a MsgBox for a person, silent inside VerificarTodo/scripts.
Public Sub LcaReport(ByVal text As String, ByVal passed As Boolean)
    mLastPassed = passed
    mLastReport = text
    Debug.Print text
    If mSilent Then Exit Sub
    If passed Then
        MsgBox text, vbInformation, "LCA"
    Else
        MsgBox text, vbCritical, "LCA"
    End If
End Sub

' Result of the last suite that reported (used by panel buttons).
Public Function LcaLastPassed() As Boolean
    LcaLastPassed = mLastPassed
End Function

Public Function LcaLastReport() As String
    LcaLastReport = mLastReport
End Function

' Runs every engine regression (P04..P18, P05b) without dialogs and returns one line per suite.
' First line is "ALL PASS" or "SOME FAIL". Used by VerificarTodo and scripts/Test-Workbook.ps1.
Public Function LcaVerificarTodoTexto() As String
    Dim suites As Variant, i As Long, out As String, allOk As Boolean
    suites = Array("VerificarCpuAlu", "VerificarBusesP05", "VerificarMicropalabraP05B", "VerificarRamP06", "VerificarMmuP07", _
                   "VerificarPagerP08", "VerificarCachesP09", "VerificarCachePaginacionP10", _
                   "VerificarEnsambladorP11", "VerificarCicloP12", "VerificarTecladoP13", "VerificarLcdP14", _
                   "VerificarDemoAritmeticaP15", "VerificarEcoP16", "VerificarMemoriaP17", "VerificarControlesP18", "VerificarInterfazUI", "VerificarHojasVideo")
    allOk = True
    mSilent = True
    For i = LBound(suites) To UBound(suites)
        mLastPassed = False
        mLastReport = CStr(suites(i)) & ": sin reporte / no report"
        On Error Resume Next
        Application.Run "'" & Replace(ThisWorkbook.name, "'", "''") & "'!" & CStr(suites(i))
        If Err.Number <> 0 Then
            mLastPassed = False
            mLastReport = CStr(suites(i)) & " ERROR: " & Err.Description
        End If
        Err.Clear
        On Error GoTo 0
        out = out & IIf(mLastPassed, "PASS  ", "FAIL  ") & mLastReport & vbCrLf
        If Not mLastPassed Then allOk = False
    Next i
    mSilent = False
    LcaVerificarTodoTexto = IIf(allOk, "ALL PASS", "SOME FAIL") & vbCrLf & out
    ' Keep the report on the Logs sheet and a one-line summary on the cover.
    On Error Resume Next
    LogsGuardarPruebas LcaVerificarTodoTexto
    PortadaEstado IIf(allOk, "VerificarTodo: ALL PASS", "VerificarTodo: SOME FAIL") & "  (" & CStr(UBound(suites) + 1) & _
                  " suites, P04-P18)   " & Format$(Now, "yyyy-mm-dd hh:nn")
    On Error GoTo 0
End Function

Public Sub VerificarTodo()
    Dim text As String
    text = LcaVerificarTodoTexto()
    If Left$(text, 8) = "ALL PASS" Then
        MsgBox text, vbInformation, "LCA - P04..P18"
    Else
        MsgBox text, vbCritical, "LCA - P04..P18"
    End If
End Sub

