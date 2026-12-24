param(
    [string]$BinDir = (Join-Path $PSScriptRoot '..\src\DataShuttle\bin\Release\net48')
)

$ErrorActionPreference = 'Stop'
$bin = (Resolve-Path $BinDir).Path
$tmp = Join-Path $PSScriptRoot 'tmp'
$docPath = Join-Path $tmp 'upgrade-source.doc'
$docxPath = Join-Path $tmp 'upgrade-target.docx'
$original = Join-Path $tmp 'data_original.xlsx'
$updated = Join-Path $tmp 'data_updated.xlsx'
New-Item -ItemType Directory -Force -Path $tmp | Out-Null
foreach ($file in @($docPath, $docxPath)) {
    if (Test-Path -LiteralPath $file) { Remove-Item -LiteralPath $file -Force }
}
foreach ($required in @($original, $updated, (Join-Path $tmp 'WordTestIo.dll'))) {
    if (-not (Test-Path -LiteralPath $required)) { throw "缺少测试文件：$required" }
}
foreach ($dll in @('OFFICE.DLL', 'Microsoft.Office.Interop.Word.dll', 'Microsoft.Office.Interop.Excel.dll', 'DataShuttle.dll')) {
    [void][Reflection.Assembly]::LoadFrom((Join-Path $bin $dll))
}
[void][Reflection.Assembly]::LoadFrom((Join-Path $tmp 'WordTestIo.dll'))
Add-Type -AssemblyName System.Drawing

$script:Failures = New-Object System.Collections.Generic.List[string]
function Check([bool]$Condition, [string]$Message) {
    if ($Condition) { Write-Host "PASS  $Message" }
    else { Write-Host "FAIL  $Message"; $script:Failures.Add($Message) }
}
function Get-Ref([object]$Refs, [string]$DataId) {
    return ($Refs | Where-Object { $_.DataId -ceq $DataId } | Select-Object -First 1)
}
function Select-DocumentEnd([object]$Document) {
    $position = [int]$Document.Content.End - 1
    $Document.Range($position, $position).Select()
}

$word = $null
$doc = $null
$engine = $null
try {
    $word = New-Object -ComObject Word.Application
    $word.Visible = $false
    $word.DisplayAlerts = 0
    $engine = [DataShuttle.ShuttleEngine]::new($word)

    # 1. A real .doc gets one field reference, then is Saved As .docx.
    $doc = $word.Documents.Add()
    $doc.SaveAs2([string]$docPath, [int]0)
    $r1 = $engine.UpdateData($doc, $original, '引用数据')
    $state = $r1.State
    $qty = $state.Items | Where-Object { $_.Name -ceq '数量' } | Select-Object -First 1
    $amount = $state.Items | Where-Object { $_.Name -ceq '金额' } | Select-Object -First 1
    $unitPrice = $state.Items | Where-Object { $_.Name -ceq '单价' } | Select-Object -First 1
    $word.Selection.TypeText('旧文档：')
    [void]$engine.InsertAtSelection($doc, $qty.Id)
    $word.Selection.TypeText(' 旧结束')
    [WordTestIo]::Save($doc)
    Check ($doc.Fields.Count -eq 1 -and $doc.ContentControls.Count -eq 0) 'source .doc contains one plugin field and no content controls'

    $doc.SaveAs2([string]$docxPath, [int]12)
    Check ([int]$doc.SaveFormat -ne 0 -and $doc.Name -like '*.docx') 'Word converted the referenced .doc to a real OOXML .docx'
    Check ($doc.Fields.Count -eq 1 -and $doc.ContentControls.Count -eq 0) 'the existing field survives .doc-to-.docx conversion'
    $state = $engine.LoadState($doc)
    $counts = $engine.GetUsageCounts($doc, $state)
    $refs = @($engine.CollectReferences($doc))
    Check ($counts[$qty.Id] -eq 1 -and $refs.Count -eq 1 -and (Get-Ref $refs $qty.Id).Field -ne $null) 'docx path recognizes the converted legacy reference'

    # 2. Word keeps a Saved-As .docx in Word 2003 compatibility mode; content
    #    controls are unavailable there, so insertion must fall back to a field.
    Check ([int]$doc.CompatibilityMode -lt 12) 'Saved-As docx remains in legacy compatibility mode'
    Select-DocumentEnd $doc
    $word.Selection.TypeText('；转换后新增：')
    [void]$engine.InsertAtSelection($doc, $amount.Id)
    $word.Selection.TypeText(' 结束')
    Check ($doc.Fields.Count -eq 2 -and $doc.ContentControls.Count -eq 0) 'insertion in a compatibility-mode docx uses a compatible field instead of failing'
    $refs = @($engine.CollectReferences($doc))
    Check ($refs.Count -eq 2 -and (Get-Ref $refs $qty.Id).Field -ne $null -and (Get-Ref $refs $amount.Id).Field -ne $null) 'both converted and newly inserted fields are recognized in docx'
    $counts = $engine.GetUsageCounts($doc, $state)
    Check ($counts[$qty.Id] -eq 1 -and $counts[$amount.Id] -eq 1) 'usage counts include both field references in converted docx'

    $fixed = [System.Drawing.Color]::FromArgb(192, 18, 52)
    $fixedOle = [System.Drawing.ColorTranslator]::ToOle($fixed)
    [void]$engine.SetFixedColor($doc, $qty.Id, $fixed)
    $refs = @($engine.CollectReferences($doc))
    $amountRef = Get-Ref $refs $amount.Id
    $amountRef.Field.Result.Font.Bold = -1
    $amountRef.Field.Result.Font.Size = 16
    $amountRef.Field.Result.Font.Underline = 1

    [WordTestIo]::Save($doc)
    [WordTestIo]::Close($doc, 0)
    $doc = $null
    $doc = $word.Documents.Open($docxPath, $false, $false)
    $refs = @($engine.CollectReferences($doc))
    $state = $engine.LoadState($doc)
    Check ($refs.Count -eq 2 -and (Get-Ref $refs $qty.Id).Field -ne $null -and (Get-Ref $refs $amount.Id).Field -ne $null) 'converted docx reopens with both field references'
    $counts = $engine.GetUsageCounts($doc, $state)
    Check ($counts[$qty.Id] -eq 1 -and $counts[$amount.Id] -eq 1) 'converted docx usage counts survive reopen'

    $r2 = $engine.UpdateData($doc, $updated, '引用数据')
    $state = $r2.State
    $qtyNow = $state.FindById($qty.Id)
    $amountNow = $state.FindById($amount.Id)
    $refs = @($engine.CollectReferences($doc))
    $qtyRef = Get-Ref $refs $qty.Id
    $amountRef = Get-Ref $refs $amount.Id
    Check ($qtyRef.Field.Result.Text -eq $qtyNow.Value -and $amountRef.Field.Result.Text -eq $amountNow.Value) 'UpdateData refreshes field references inside the converted docx'
    Check ($qtyNow.Value -ne $qty.Value -and $amountNow.Value -ne $amount.Value) 'the updated workbook changes both tested values'
    Check ($qtyRef.Field.Result.Font.Color -eq $fixedOle) 'fixed colour survives field refresh in converted docx'
    Check ($amountRef.Field.Result.Font.Bold -eq -1 -and $amountRef.Field.Result.Font.Size -eq 16 -and $amountRef.Field.Result.Font.Underline -eq 1) 'field formatting survives refresh in converted docx'

    # 3. After the document is upgraded out of compatibility mode, the same docx
    #    can hold old fields and newly inserted content controls together.
    [WordTestIo]::SetCompatibilityMode($doc, 15)
    Check ([int]$doc.CompatibilityMode -ge 15) 'upgraded docx leaves legacy compatibility mode'
    Select-DocumentEnd $doc
    $word.Selection.TypeText('；升级后新增：')
    [void]$engine.InsertAtSelection($doc, $unitPrice.Id)
    $word.Selection.TypeText(' 结束')
    Check ($doc.Fields.Count -eq 2 -and $doc.ContentControls.Count -eq 1) 'upgraded docx keeps old fields and inserts a new content control'
    $refs = @($engine.CollectReferences($doc))
    Check ($refs.Count -eq 3 -and (Get-Ref $refs $qty.Id).Field -ne $null -and (Get-Ref $refs $amount.Id).Field -ne $null -and (Get-Ref $refs $unitPrice.Id).Control -ne $null) 'CollectReferences reads a mixed field/content-control docx in one pass'
    $state = $engine.LoadState($doc)
    $counts = $engine.GetUsageCounts($doc, $state)
    Check ($counts[$qty.Id] -eq 1 -and $counts[$amount.Id] -eq 1 -and $counts[$unitPrice.Id] -eq 1) 'usage counts include both carriers in the mixed docx'

    $unitPriceRef = Get-Ref $refs $unitPrice.Id
    $unitPriceRef.Control.Range.Font.Bold = -1
    $unitPriceRef.Control.Range.Font.Size = 15
    [WordTestIo]::Save($doc)
    [WordTestIo]::Close($doc, 0)
    $doc = $null
    $doc = $word.Documents.Open($docxPath, $false, $false)
    $refs = @($engine.CollectReferences($doc))
    Check ($refs.Count -eq 3 -and $doc.Fields.Count -eq 2 -and $doc.ContentControls.Count -eq 1) 'mixed docx reopens with both carriers intact'

    $r3 = $engine.UpdateData($doc, $original, '引用数据')
    $state = $r3.State
    $qtyBack = $state.FindById($qty.Id)
    $amountBack = $state.FindById($amount.Id)
    $unitPriceBack = $state.FindById($unitPrice.Id)
    $refs = @($engine.CollectReferences($doc))
    $qtyRef = Get-Ref $refs $qty.Id
    $amountRef = Get-Ref $refs $amount.Id
    $unitPriceRef = Get-Ref $refs $unitPrice.Id
    Check ($qtyRef.Field.Result.Text -eq $qtyBack.Value -and $amountRef.Field.Result.Text -eq $amountBack.Value -and $unitPriceRef.Control.Range.Text -eq $unitPriceBack.Value) 'UpdateData refreshes both legacy fields and the new content control in one mixed pass'
    Check ($qtyRef.Field.Result.Font.Color -eq $fixedOle) 'mixed update keeps the field fixed colour'
    Check ($amountRef.Field.Result.Font.Bold -eq -1 -and $amountRef.Field.Result.Font.Size -eq 16 -and $amountRef.Field.Result.Font.Underline -eq 1) 'mixed update keeps field formatting'
    Check ($unitPriceRef.Control.Range.Font.Bold -eq -1 -and $unitPriceRef.Control.Range.Font.Size -eq 15) 'mixed update keeps content-control formatting'

    [void]$engine.Highlight($doc)
    $refs = @($engine.CollectReferences($doc))
    $highlightOle = [System.Drawing.ColorTranslator]::ToOle([DataShuttle.ShuttleEngine]::HighlightColor)
    Check ((Get-Ref $refs $qty.Id).Field.Result.Font.Color -eq $fixedOle) 'mixed highlight leaves the fixed field unchanged'
    Check ((Get-Ref $refs $amount.Id).Field.Result.Font.Color -eq $highlightOle -and (Get-Ref $refs $unitPrice.Id).Control.Range.Font.Color -eq $highlightOle) 'mixed highlight updates the ordinary field and content control'
    [void]$engine.MakeBlack($doc)
    $refs = @($engine.CollectReferences($doc))
    Check ((Get-Ref $refs $qty.Id).Field.Result.Font.Color -eq $fixedOle -and (Get-Ref $refs $amount.Id).Field.Result.Font.Color -eq 0 -and (Get-Ref $refs $unitPrice.Id).Control.Range.Font.Color -eq 0) 'mixed one-click black handles both carriers according to fixed colour'

    [WordTestIo]::Save($doc)
    [WordTestIo]::Close($doc, 0)
    $doc = $null
    $doc = $word.Documents.Open($docxPath, $false, $false)
    $refs = @($engine.CollectReferences($doc))
    $state = $engine.LoadState($doc)
    Check ($refs.Count -eq 3 -and (Get-Ref $refs $qty.Id).Field.Result.Text -eq $qtyBack.Value -and (Get-Ref $refs $amount.Id).Field.Result.Text -eq $amountBack.Value -and (Get-Ref $refs $unitPrice.Id).Control.Range.Text -eq $unitPriceBack.Value) 'final mixed docx reopen retains both refreshed carriers'
    Check ($state.History.Count -eq 3 -and $state.Items.Count -eq 12) 'mixed docx retains its document state and history'
    Write-Host "LEGACY-UPGRADE SUMMARY: $($script:Failures.Count) failure(s)"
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
