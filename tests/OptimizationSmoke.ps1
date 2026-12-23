param(
    [string]$BinDir = (Join-Path $PSScriptRoot '..\src\DataShuttle\bin\Release\net48')
)

$ErrorActionPreference = 'Stop'
$bin = (Resolve-Path $BinDir).Path
$root = Split-Path $PSScriptRoot -Parent
$tmp = Join-Path $PSScriptRoot 'tmp'
$cacheWorkbook = Join-Path $tmp 'cache-test.xlsx'
$docPath = Join-Path $tmp 'optimization-smoke.docx'

foreach ($dll in @('OFFICE.DLL', 'Microsoft.Office.Interop.Word.dll', 'Microsoft.Office.Interop.Excel.dll', 'DataShuttle.dll')) {
    [void][Reflection.Assembly]::LoadFrom((Join-Path $bin $dll))
}
[void][Reflection.Assembly]::LoadFrom((Join-Path $tmp 'WordTestIo.dll'))

$script:Failures = New-Object System.Collections.Generic.List[string]
function Check([bool]$Condition, [string]$Message) {
    if ($Condition) { Write-Host "PASS  $Message" } else { Write-Host "FAIL  $Message"; $script:Failures.Add($Message) }
}
function HiddenExcelCount {
    return @(Get-Process EXCEL -ErrorAction SilentlyContinue | Where-Object { [string]::IsNullOrEmpty($_.MainWindowTitle) }).Count
}
function Elapsed([System.Diagnostics.Stopwatch]$Watch) {
    $Watch.Stop()
    return [Math]::Round($Watch.Elapsed.TotalMilliseconds)
}

Copy-Item -LiteralPath (Join-Path $tmp 'data_original.xlsx') -Destination $cacheWorkbook -Force
# Give a hidden Excel from a previous test/Word session time to finish exiting
# before recording the baseline process count.
for ($i = 0; $i -lt 40; $i++) {
    if ((HiddenExcelCount) -eq 0) { break }
    Start-Sleep -Milliseconds 250
}
$hiddenBefore = HiddenExcelCount
$word = $null
$doc = $null
$engine = $null
try {
    $word = New-Object -ComObject Word.Application
    $word.Visible = $false
    $word.DisplayAlerts = 0
    $engine = [DataShuttle.ShuttleEngine]::new($word)
    $doc = $word.Documents.Add()
    $word.Selection.TypeText('性能验证：')

    $watch = [System.Diagnostics.Stopwatch]::StartNew()
    $names = $engine.GetSheetNames($cacheWorkbook)
    $msNames = Elapsed $watch
    Check ($names -contains '引用数据' -and $names -contains '原始数据') 'xlsx worksheet names are read correctly'
    Check ((HiddenExcelCount) -eq $hiddenBefore) "reading xlsx sheet names does not start hidden Excel (hidden before=$hiddenBefore, after=$(HiddenExcelCount))"
    Write-Host "INFO  GetSheetNames (OpenXML) = $msNames ms"

    $watch = [System.Diagnostics.Stopwatch]::StartNew()
    $r1 = $engine.UpdateData($doc, $cacheWorkbook, '引用数据')
    $msFirst = Elapsed $watch
    Check (-not $r1.UsedCache) 'first update reads Excel and populates current-sheet cache'
    $hiddenAfterFirst = HiddenExcelCount
    Check ($hiddenAfterFirst -ge ($hiddenBefore + 1)) 'first update starts one hidden Excel instance'
    Write-Host "INFO  first update = $msFirst ms, hidden Excel count=$hiddenAfterFirst"

    $state = $engine.LoadState($doc)
    Check (-not [string]::IsNullOrEmpty($state.SourceStamp)) 'document state stores the workbook fingerprint'
    $paid = $state.Items | Where-Object { $_.Name -ceq '实付' } | Select-Object -First 1
    Check ($paid.Value -match '900\.00') "original paid value imported (actual '$($paid.Value)')"
    $word.Selection.TypeText('本次实付：')
    $null = $engine.InsertAtSelection($doc, $paid.Id)

    $watch = [System.Diagnostics.Stopwatch]::StartNew()
    $r2 = $engine.UpdateData($doc, $cacheWorkbook, '引用数据')
    $msCached = Elapsed $watch
    Check ($r2.UsedCache) 'unchanged workbook and sheet use the current-sheet cache'
    Check ((HiddenExcelCount) -eq $hiddenAfterFirst) 'cache hit reuses the existing hidden Excel without another start'
    Check ($r2.Record.Changes.Count -eq 0) 'cache hit reports no Excel-data changes'
    Write-Host "INFO  unchanged update = $msCached ms"

    $cc = $doc.ContentControls.Item(1)
    $cc.Range.Text = '999999'
    Check ($cc.Range.Text -eq '999999') 'manually edited reference can be prepared for restore test'
    $watch = [System.Diagnostics.Stopwatch]::StartNew()
    $r3 = $engine.UpdateData($doc, $cacheWorkbook, '引用数据')
    $msRestore = Elapsed $watch
    Check ($r3.UsedCache) 'manual Word edit restore also skips Excel when workbook is unchanged'
    Check ($r3.Record.ReferencesUpdated -ge 1) 'cache restore reports repaired references'
    $cc = $doc.ContentControls.Item(1)
    Check ($cc.Range.Text -match '900\.00') "cache restore rewrites the manually edited reference (actual '$($cc.Range.Text)')"
    Write-Host "INFO  manual-edit restore from cache = $msRestore ms"

    # Same path, new saved content: the fingerprint must invalidate the cache.
    Copy-Item -LiteralPath (Join-Path $tmp 'data_updated.xlsx') -Destination $cacheWorkbook -Force
    $watch = [System.Diagnostics.Stopwatch]::StartNew()
    $r4 = $engine.UpdateData($doc, $cacheWorkbook, '引用数据')
    $msChanged = Elapsed $watch
    Check (-not $r4.UsedCache) 'changed saved workbook invalidates the cache'
    $changedNames = @($r4.Record.Changes | ForEach-Object { $_.Name })
    Check ($changedNames -contains '实付' -and $changedNames -contains '数量') 're-read after save detects changed dependency values'
    Check ((HiddenExcelCount) -eq $hiddenAfterFirst) 'changed workbook reuses the same hidden Excel process'
    $cc = $doc.ContentControls.Item(1)
    Check ($cc.Range.Text -match '1,080\.00') "updated value restored from re-read workbook (actual '$($cc.Range.Text)')"
    Write-Host "INFO  changed-workbook update = $msChanged ms"

    # A different sheet of the same unchanged workbook reuses the already-open copy.
    $watch = [System.Diagnostics.Stopwatch]::StartNew()
    $r5 = $engine.UpdateData($doc, $cacheWorkbook, '原始数据')
    $msSwitch = Elapsed $watch
    Check (-not $r5.UsedCache) 'switching to a different sheet reads that sheet on demand'
    Check ((HiddenExcelCount) -eq $hiddenAfterFirst) 'sheet switch reuses the same hidden Excel and open copy'
    Write-Host "INFO  first read of another sheet in same workbook = $msSwitch ms"

    $engine.Dispose()
    $engine = $null
    Start-Sleep -Seconds 3
    Check ((HiddenExcelCount) -eq $hiddenBefore) "hidden Excel exits after engine disposal (hidden before=$hiddenBefore, after=$(HiddenExcelCount))"
    Write-Host "INFO  timings(ms): names=$msNames first=$msFirst cached=$msCached restore=$msRestore changed=$msChanged switch=$msSwitch"
    Write-Host "OPTIMIZATION SUMMARY: $($script:Failures.Count) failure(s)"
} catch {
    Write-Host "UNEXPECTED: $($_.Exception.Message)"
    Write-Host $_.ScriptStackTrace
    $script:Failures.Add($_.Exception.Message)
} finally {
    if ($engine) { try { $engine.Dispose() } catch {} }
    if ($doc) { try { [WordTestIo]::Close($doc, 0) } catch {} }
    if ($word) { try { $word.Quit() } catch {} }
}
if ($script:Failures.Count -gt 0) { exit 1 }
exit 0
