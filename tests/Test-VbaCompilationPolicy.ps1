# Regression: development saves incomplete VBA; strict compilation remains opt-in.
# Requires Windows PowerShell and desktop Excel. Uses only a temporary workbook.
$ErrorActionPreference = 'Stop'
Import-Module (Join-Path $PSScriptRoot '..\tools\VbaDev.psm1') -Force
& (Get-Module VbaDev) {
    function Assert($Condition, [string] $Message) {
        if (-not $Condition) { throw "FAIL: $Message" }
        Write-Host "PASS: $Message"
    }
    Assert (-not (Should-CloseVbaOnExit $false $false)) 'initial dev failure leaves Excel open'
    Assert (-not (Should-CloseVbaOnExit $true $false)) 'initial Once failure leaves Excel open'
    Assert (Should-CloseVbaOnExit $false $true) 'successful dev session still closes on exit'
    Assert (Should-CloseVbaOnExit $true $true) 'successful Once session still closes on exit'
    $temp = New-VbaTemp
    $connection = $null
    try {
        $root = New-VbaProject (Join-Path $temp 'CompilationPolicy')
        & powershell.exe -NoProfile -ExecutionPolicy Bypass -File (Join-Path $PSScriptRoot '..\vba.ps1') dev $root -Once
        if ($LASTEXITCODE -ne 0) { throw 'CLI initial extraction failed.' }
        $bookPath = Join-Path $root 'excel\CompilationPolicy.xlsm'
        $source = Join-Path $root 'src'
        $statePath = Join-Path $root '.vba\state.json'
        $main = Join-Path $source 'modules\Main.bas'
        $incomplete = @'
Attribute VB_Name = "Main"
Option Explicit
Public Sub WorkInProgress()
    Call MissingProcedureForCompilationPolicy
End Sub
'@
        Write-VbaText $main $incomplete
        # Exercise the same startup sync as the CLI, not just the watcher path.
        & powershell.exe -NoProfile -ExecutionPolicy Bypass -File (Join-Path $PSScriptRoot '..\vba.ps1') dev $root -Once
        if ($LASTEXITCODE -ne 0) { throw 'CLI startup with incomplete VBA failed.' }
        $connection = Connect-VbaWorkbook $bookPath
        $code = $connection.Project.VBComponents.Item('Main').CodeModule
        Assert ($code.Lines(1, $code.CountOfLines).Contains('Call MissingProcedureForCompilationPolicy')) 'default startup saves incomplete VBA and workbook reopens'
        $state = Read-VbaState $statePath
        Assert ($state.Source['Main'].Hash -eq (Get-VbaSnapshot $source)['Main'].Hash) 'incomplete VBA advances sync state'
        Assert ($connection.Excel.EnableEvents) 'Excel events are restored after sync'
        $valid = @'
Attribute VB_Name = "Main"
Option Explicit
Public Function ProbeValue() As Long
    ProbeValue = 42
End Function
'@
        Write-VbaText $main $valid
        Sync-VbaProject $connection $source $statePath -Compilar
        Assert ($connection.Book.Saved) 'opt-in compilation saves corrected VBA'
        $result = $connection.Excel.Run("'$($connection.Book.Name)'!Main.ProbeValue")
        Assert ($result -eq 42) 'corrected macro compiles and executes'
        # Simulate a strict compile failure without opening a modal VBE dialog.
        function Complete-VbaProjectCompilation { throw 'simulated compilation failure' }
        Write-VbaText $main $incomplete
        $failed = $false
        try { Sync-VbaProject $connection $source $statePath -Compilar }
        catch {
            if ($_.Exception.Message -notlike '*simulated compilation failure*') { throw }
            $failed = $true
        }
        Assert $failed 'opt-in compilation errors still fail sync'
        $code = $connection.Project.VBComponents.Item('Main').CodeModule
        Assert ($code.Lines(1, $code.CountOfLines).Contains('ProbeValue = 42')) 'strict failure restores previous VBA in memory'
        Assert ((Read-VbaState $statePath).Source['Main'].Hash -ne (Get-VbaSnapshot $source)['Main'].Hash) 'strict failure does not advance sync state'
        # Default sync must never invoke the compiler, even during live updates.
        Sync-VbaProject $connection $source $statePath -Bidirectional
        Assert ($connection.Book.Saved) 'default live sync saves despite compiler failure'
        Assert ((Read-VbaState $statePath).Source['Main'].Hash -eq (Get-VbaSnapshot $source)['Main'].Hash) 'default live sync advances state after strict failure'
    } finally {
        Disconnect-VbaWorkbook $connection -Close
        Remove-VbaTemp $temp
    }
}
