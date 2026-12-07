# Shared list: import order of the LCA VBA modules (src/vba). Add new modules here.
$script:LcaModules = @(
    'LcaInicio', 'LcaCpu', 'LcaAlu', 'LcaBus', 'LcaControl', 'LcaMicro',
    'LcaRam', 'LcaMemoryPath', 'LcaCache', 'LcaMmu', 'LcaMmuPath', 'LcaSwap', 'LcaPager', 'LcaCachePath', 'LcaAssembler', 'LcaLoader', 'LcaKeyboard', 'LcaLcd', 'LcaExecutor', 'LcaLogs', 'LcaFlow', 'LcaArith', 'LcaEcho', 'LcaControls', 'LcaMemDemo', 'LcaLayout',
    'LcaPanel', 'LcaDiagrama', 'LcaBusPanel', 'LcaMmuPanel', 'LcaPagerPanel', 'LcaCachePanel', 'LcaCachePathPanel', 'LcaEditorPanel', 'LcaKeyboardPanel', 'LcaLcdPanel', 'LcaMachinePanel', 'LcaCoverPanel', 'LcaCpuDetail', 'LcaMemoryDetail', 'LcaBusDetail', 'LcaMicroPanel', 'LcaMmuDetail', 'LcaArithPanel', 'LcaEchoPanel', 'LcaMemPanel', 'LcaVideoUi', 'LcaVideoGuia', 'LcaVideoHardware', 'LcaVideoIo', 'LcaVideoExtra',
    'LcaCpuTests', 'LcaBusTests', 'LcaMicroTests', 'LcaRamTests', 'LcaMmuTests', 'LcaPagerTests', 'LcaCacheTests', 'LcaCachePathTests', 'LcaAssemblerTests', 'LcaKeyboardTests', 'LcaLcdTests', 'LcaExecutorTests', 'LcaArithTests', 'LcaEchoTests', 'LcaMemTests', 'LcaControlsTests', 'LcaUiTests', 'LcaVideoTests'
)

function Get-RepoRoot { (Resolve-Path (Join-Path $PSScriptRoot '..')).Path }

# Opens Excel and returns it; fails with a clear message if VBA project access is off.
function Start-LcaExcel {
    $excel = New-Object -ComObject Excel.Application
    $excel.Visible = $false
    $excel.DisplayAlerts = $false
    return $excel
}

function Assert-VbaAccess($workbook) {
    $ok = $false
    try { $ok = $null -ne $workbook.VBProject -and $null -ne $workbook.VBProject.VBComponents } catch { $ok = $false }
    if (-not $ok) {
        throw ("Excel bloquea el acceso al proyecto VBA / Excel blocks VBA project access.`n" +
               "Activar manualmente / Enable manually: Excel > Archivo > Opciones > Centro de confianza > " +
               "Configuracion del Centro de confianza > Configuracion de macros > " +
               "'Confiar en el acceso al modelo de objetos de proyectos de VBA' / 'Trust access to the VBA project object model'.")
    }
}
