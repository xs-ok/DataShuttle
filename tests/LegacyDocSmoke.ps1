param(
    [string]$BinDir = (Join-Path $PSScriptRoot '..\src\DataShuttle\bin\Release\net48')
)

$ErrorActionPreference = 'Stop'
$bin = (Resolve-Path $BinDir).Path
$tmp = Join-Path $PSScriptRoot 'tmp'
$docPath = Join-Path $tmp 'legacy-smoke.doc'
$original = Join-Path $tmp 'data_original.xlsx'
$updated = Join-Path $tmp 'data_updated.xlsx'
New-Item -ItemType Directory -Force -Path $tmp | Out-Null
Remove-Item -LiteralPath $docPath -Force -ErrorAction SilentlyContinue
foreach ($required in @($original, $updated, (Join-Path $tmp 'WordTestIo.dll'))) {
    if (-not (Test-Path -LiteralPath $required)) { throw "缺少测试文件：$required" }
}

foreach ($dll in @('OFFICE.DLL', 'Microsoft.Office.Interop.Word.dll', 'Microsoft.Office.Interop.Excel.dll', 'DataShuttle.dll')) {
    [void][Reflection.Assembly]::LoadFrom((Join-Path $bin $dll))
}
[void][Reflection.Assembly]::LoadFrom((Join-Path $tmp 'WordTestIo.dll'))
Add-Type -AssemblyName System.Drawing

$script:Failures = New-Object System.Collections.Generic.List[string]
$progressFile = Join-Path $tmp 'legacy-progress.log'
Remove-Item -LiteralPath $progressFile -Force -ErrorAction SilentlyContinue
function Trace([string]$Message) {
    [IO.File]::AppendAllText($progressFile, ((Get-Date).ToString('HH:mm:ss.fff') + ' ' + $Message + [Environment]::NewLine))
}
function Check([bool]$Condition, [string]$Message) {
    if ($Condition) { Write-Host "PASS  $Message" }
    else { Write-Host "FAIL  $Message"; $script:Failures.Add($Message) }
}
function Get-Ref([object]$Refs, [string]$DataId) {
    return ($Refs | Where-Object { $_.DataId -ceq $DataId } | Select-Object -First 1)
}

$word = $null
$doc = $null
$engine = $null
try {
    $word = New-Object -ComObject Word.Application
    $word.Visible = $false
    $word.DisplayAlerts = 0
    $engine = [DataShuttle.ShuttleEngine]::new($word)
    Trace 'engine created'
    $doc = $word.Documents.Add()
    Trace ("document added: path=" + $docPath + ", type=" + $docPath.GetType().FullName + ", format=" + [int]$doc.SaveFormat)
    $doc.SaveAs2([string]$docPath, [int]0)
    Trace 'legacy doc saved'
    Check ([int]$doc.SaveFormat -eq 0) 'legacy test document is real binary .doc (SaveFormat=0)'

    $first = $engine.UpdateData($doc, $original, '引用数据')
    Trace 'initial update done'
    $state = $first.State
    $qty = $state.Items | Where-Object { $_.Name -ceq '数量' } | Select-Object -First 1
    $amount = $state.Items | Where-Object { $_.Name -ceq '金额' } | Select-Object -First 1

    $word.Selection.TypeText('前：')
    [void]$engine.InsertAtSelection($doc, $qty.Id)
    $word.Selection.TypeText(' 后；')
    [void]$engine.InsertAtSelection($doc, $amount.Id)
    $word.Selection.TypeText(' 结束')
    Trace 'both fields inserted'
    Check ($doc.Fields.Count -eq 2 -and $doc.ContentControls.Count -eq 0) 'legacy path creates native fields and no content controls'
    Check ($doc.Content.Text -match [regex]::Escape('前：' + $qty.Value + ' 后；' + $amount.Value + ' 结束')) 'inserted field results preserve surrounding text and position'

    $refs = @($engine.CollectReferences($doc))
    Check ($refs.Count -eq 2 -and $refs[0].Field -ne $null -and $refs[1].Field -ne $null) 'CollectReferences reads DOCVARIABLE fields'
    Check ((Get-Ref $refs $qty.Id).Field.Result.Text -eq $qty.Value -and (Get-Ref $refs $amount.Id).Field.Result.Text -eq $amount.Value) 'field results match cached Excel display values'

    $counts = $engine.GetUsageCounts($doc, $state)
    Check ($counts[$qty.Id] -eq 1 -and $counts[$amount.Id] -eq 1) 'legacy fields contribute to usage statistics'

    $fixed = [System.Drawing.Color]::FromArgb(192, 18, 52)
    $fixedOle = [System.Drawing.ColorTranslator]::ToOle($fixed)
    [void]$engine.SetFixedColor($doc, $qty.Id, $fixed)
    $refs = @($engine.CollectReferences($doc))
    Check ((Get-Ref $refs $qty.Id).Field.Result.Font.Color -eq $fixedOle) 'fixed colour applies to a field result'
    $amountRef = Get-Ref $refs $amount.Id
    $amountRef.Field.Result.Font.Bold = -1
    $amountRef.Field.Result.Font.Size = 16
    $amountRef.Field.Result.Font.Underline = 1

    [WordTestIo]::Save($doc)
    Trace 'first save done'
    [WordTestIo]::Close($doc, 0)
    $doc = $null
    $doc = $word.Documents.Open($docPath, $false, $false)
    Trace 'first reopen done'
    Check ([int]$doc.SaveFormat -eq 0 -and $doc.Fields.Count -eq 2) 'saving and reopening keeps binary .doc format and its two fields'
    $state = $engine.LoadState($doc)
    $refs = @($engine.CollectReferences($doc))
    $counts = $engine.GetUsageCounts($doc, $state)
    Check ($state.Items.Count -eq 12 -and $refs.Count -eq 2) 'document variables and legacy fields survive reopen'
    Check ($counts[$qty.Id] -eq 1 -and $counts[$amount.Id] -eq 1) 'usage counts survive reopen'
    $colors = $null
    [void]$engine.GetUsageCounts($doc, $state, [ref]$colors)
    Check ($colors[$qty.Id].ToArgb() -eq $fixed.ToArgb()) 'actual field colour (fixed) is reported after reopen'

    $second = $engine.UpdateData($doc, $updated, '引用数据')
    Trace 'second update done'
    $state = $second.State
    $qtyNow = $state.FindById($qty.Id)
    $amountNow = $state.FindById($amount.Id)
    $refs = @($engine.CollectReferences($doc))
    $qtyRef = Get-Ref $refs $qty.Id
    $amountRef = Get-Ref $refs $amount.Id
    Check ($qtyRef.Field.Result.Text -eq $qtyNow.Value -and $amountRef.Field.Result.Text -eq $amountNow.Value) 'UpdateData refreshes both legacy field results'
    Check ($qtyNow.Value -ne $qty.Value -and $amountNow.Value -ne $amount.Value) 'test workbook produced changed values for both references'
    Check ($qtyRef.Field.Result.Font.Color -eq $fixedOle) 'custom fixed colour survives field refresh'
    Check ($amountRef.Field.Result.Font.Bold -eq -1 -and $amountRef.Field.Result.Font.Size -eq 16 -and $amountRef.Field.Result.Font.Underline -eq 1) 'bold, size and underline survive field refresh'
    Check ($doc.Variables.Item('DSV_' + $qty.Id).Value -eq $qtyNow.Value) 'per-data field variable is synchronized with the new display value'
    Check ($doc.Fields.Count -eq 2) 'refresh keeps the same number of legacy fields'

    [void]$engine.Highlight($doc)
    Trace 'highlight done'
    $refs = @($engine.CollectReferences($doc))
    $highlightOle = [System.Drawing.ColorTranslator]::ToOle([DataShuttle.ShuttleEngine]::HighlightColor)
    Check ((Get-Ref $refs $qty.Id).Field.Result.Font.Color -eq $fixedOle) 'highlight leaves fixed-colour field unchanged'
    Check ((Get-Ref $refs $amount.Id).Field.Result.Font.Color -eq $highlightOle) 'highlight recolours ordinary legacy field'
    [void]$engine.MakeBlack($doc)
    Trace 'black done'
    $refs = @($engine.CollectReferences($doc))
    Check ((Get-Ref $refs $qty.Id).Field.Result.Font.Color -eq $fixedOle) 'one-click black leaves fixed-colour field unchanged'
    Check ((Get-Ref $refs $amount.Id).Field.Result.Font.Color -eq 0) 'one-click black restores ordinary legacy field to black'

    [void]$engine.SetFixedColor($doc, $qty.Id, $null)
    Trace 'fixed cleared'
    [void]$engine.Highlight($doc)
    Trace 'second highlight done'
    $refs = @($engine.CollectReferences($doc))
    Check ((Get-Ref $refs $qty.Id).Field.Result.Font.Color -eq $highlightOle) 'clearing fixed colour returns field to ordinary highlight behaviour'
    [void]$engine.MakeBlack($doc)
    Trace 'second black done'

    [WordTestIo]::Save($doc)
    Trace 'final save done'
    [WordTestIo]::Close($doc, 0)
    $doc = $null
    $doc = $word.Documents.Open($docPath, $false, $false)
    Trace 'final reopen done'
    $refs = @($engine.CollectReferences($doc))
    $state = $engine.LoadState($doc)
    Check ([int]$doc.SaveFormat -eq 0 -and $refs.Count -eq 2) 'final reopen still keeps legacy field references'
    Check ((Get-Ref $refs $qty.Id).Field.Result.Text -eq $qtyNow.Value -and (Get-Ref $refs $amount.Id).Field.Result.Text -eq $amountNow.Value) 'final reopen displays updated values'
    Check ($state.History.Count -eq 2 -and $state.Items.Count -eq 12) 'final reopen keeps document state and history'
    Write-Host "LEGACY DOC SUMMARY: $($script:Failures.Count) failure(s)"
    Trace 'complete'
} catch {
    Write-Host "UNEXPECTED: $($_.Exception.Message)"
    Write-Host $_.ScriptStackTrace
    $script:Failures.Add($_.Exception.Message)
} finally {
    if ($doc) { try { [WordTestIo]::Close($doc, 0) } catch { } }
    if ($engine) { try { $engine.Dispose() } catch { } }
    if ($word) { try { $word.Quit() } catch { } }
}
if ($script:Failures.Count -gt 0) { exit 1 }
exit 0
