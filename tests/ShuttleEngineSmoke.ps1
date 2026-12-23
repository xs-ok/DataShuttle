param(
    [string]$BinDir = (Join-Path $PSScriptRoot '..\src\DataShuttle\bin\Release\net48')
)

$ErrorActionPreference = 'Stop'
$bin = (Resolve-Path $BinDir).Path
$root = Split-Path $PSScriptRoot -Parent
$tmp = Join-Path $PSScriptRoot 'tmp'
New-Item -ItemType Directory -Force -Path $tmp | Out-Null

foreach ($dll in @('OFFICE.DLL', 'Microsoft.Office.Interop.Word.dll', 'Microsoft.Office.Interop.Excel.dll', 'DataShuttle.dll')) {
    [void][Reflection.Assembly]::LoadFrom((Join-Path $bin $dll))
}
[void][Reflection.Assembly]::LoadFrom((Join-Path $tmp 'WordTestIo.dll'))

$script:Failures = New-Object System.Collections.Generic.List[string]
$progressFile = Join-Path $tmp 'progress.log'
function Trace([string]$Message) {
    [IO.File]::AppendAllText($progressFile, ((Get-Date).ToString('HH:mm:ss.fff') + ' ' + $Message + [Environment]::NewLine))
}
function Check([bool]$Condition, [string]$Message) {
    if ($Condition) {
        Write-Host "PASS  $Message"
    } else {
        Write-Host "FAIL  $Message"
        $script:Failures.Add($Message)
    }
}
function Get-ItemByName([DataShuttle.DocumentState]$State, [string]$Name) {
    return ($State.Items | Where-Object { $_.Name -ceq $Name } | Select-Object -First 1)
}
function Get-ControlsByTag([object]$Doc, [string]$Tag) {
    $list = @()
    for ($i = 1; $i -le $Doc.ContentControls.Count; $i++) {
        $cc = $Doc.ContentControls.Item($i)
        if ($cc.Tag -eq $Tag) { $list += $cc }
    }
    return $list
}
function Get-ColorInt([object]$Control) {
    return [int]$Control.Range.Font.Color
}

$word = $null
$doc = $null
$engine = $null
$docPath = Join-Path $tmp 'engine-smoke.docx'
$orig = Join-Path $tmp 'data_original.xlsx'
$updated = Join-Path $tmp 'data_updated.xlsx'
$deleted = Join-Path $tmp 'data_deleted.xlsx'

try {
    $word = New-Object -ComObject Word.Application
    Trace 'word created'
    $word.Visible = $false
    $word.DisplayAlerts = 0
    $engine = [DataShuttle.ShuttleEngine]::new($word)
    Check ($null -ne $engine) 'create ShuttleEngine'

    $doc = $word.Documents.Add()
    $word.Selection.TypeText('数据穿梭引擎自动化测试')
    $word.Selection.TypeParagraph()
    $word.Selection.TypeText('本次实付 ')

    $sheets = $engine.GetSheetNames($orig)
    Check ($sheets -contains '引用数据') 'read worksheet names through Excel'

    $r1 = $engine.UpdateData($doc, $orig, '引用数据')
    Check ($r1.RowCount -eq 12) "first import has 12 rows (actual $($r1.RowCount))"
    $state = $engine.LoadState($doc)
    $paid = Get-ItemByName $state '实付'
    $qty = Get-ItemByName $state '数量'
    $amount = Get-ItemByName $state '金额'
    $discountRate = Get-ItemByName $state '折扣率'
    $dateItem = Get-ItemByName $state '开票日期'
    $product = Get-ItemByName $state '商品名称'
    Check ($null -ne $paid -and $paid.Value -match '900\.00') "formatted 实付 imported (actual '$($paid.Value)')"
    Check ($qty.Value -eq '10') "数量 imported as text '10' (actual '$($qty.Value)')"
    Check ($amount.Value -match '1,000\.00') "currency thousands separator preserved (actual '$($amount.Value)')"
    Check ($discountRate.Value -eq '10%') "Excel percentage format preserved (actual '$($discountRate.Value)')"
    Check ($dateItem.Value -eq '2026年10月15日') "Excel date format preserved (actual '$($dateItem.Value)')"
    Check ($product.Value -eq '打印纸（10箱装）') "text value imported (actual '$($product.Value)')"

    $null = $engine.InsertAtSelection($doc, $paid.Id)
    $word.Selection.TypeText(' 元。')
    $word.Selection.TypeParagraph()
    $word.Selection.TypeText('手填金额 900.00 元，仅为手工记录。')
    $word.Selection.TypeParagraph()
    $word.Selection.TypeText('表格中的实付：')
    $table = $doc.Tables.Add($word.Selection.Range, 2, 2)
    $table.Cell(1,1).Range.Text = '项目'
    $table.Cell(1,2).Range.Text = '金额'
    $table.Cell(2,1).Range.Text = '实付'
    $table.Cell(2,2).Range.Text = ''
    $word.Selection.SetRange($table.Cell(2,2).Range.Start, $table.Cell(2,2).Range.Start)
    $null = $engine.InsertAtSelection($doc, $paid.Id)
    $word.Selection.EndKey(6) | Out-Null
    $word.Selection.TypeParagraph()
    $word.Selection.TypeText('第三处实付 ')
    $null = $engine.InsertAtSelection($doc, $paid.Id)
    $word.Selection.TypeText('。')

    $state = $engine.LoadState($doc)
    $counts = $engine.GetUsageCounts($doc, $state)
    Check ($counts[$paid.Id] -eq 3) "paid reference counted 3 times including table (actual $($counts[$paid.Id]))"
    $paidCcs = @(Get-ControlsByTag $doc $paid.Tag)
    Check ($paidCcs.Count -eq 3) 'three paid content controls found'
    Check ($paidCcs[0].Range.Text -match '900\.00') "inserted value appears in first paragraph"
    Check ($doc.Content.Text -match '本次实付\s+.*900\.00\s+元。') 'caret moved after inserted reference'
    Check ($doc.Content.Text -match '本次实付.*900\.00.*元。') 'surrounding text preserved'
    Check ($table.Cell(2,2).Range.Text -match '900\.00') 'reference inserted inside table cell'
    Check ($doc.Content.Text -match '手填金额 900\.00 元') 'manual text present before update'

    $paidCcs[0].Range.Font.Bold = $true
    $paidCcs[0].Range.Font.Color = 255
    $r2 = $engine.UpdateData($doc, $updated, '引用数据')
    Trace 'second update done'
    $changedNames = @($r2.Record.Changes | ForEach-Object { $_.Name })
    Check ($changedNames -contains '实付' -and $changedNames -contains '数量' -and $changedNames -contains '金额') "changed dependency values detected: $($changedNames -join ', ')"
    Check ($changedNames.Count -eq 6) "six dependent values changed (actual $($changedNames.Count))"
    $state = $engine.LoadState($doc)
    $paid = Get-ItemByName $state '实付'
    Check ($paid.Value -match '1,080\.00') "paid updated via Excel formula (actual '$($paid.Value)')"
    $paidCcs = @(Get-ControlsByTag $doc $paid.Tag)
    $allNew = $true
    foreach ($cc in $paidCcs) { if ($cc.Range.Text -notmatch '1,080\.00') { $allNew = $false } }
    Check $allNew 'all three paid references updated together'
    Check ($r2.Record.ReferencesUpdated -eq 3) "three references reported updated (actual $($r2.Record.ReferencesUpdated))"
    Check ([int]$paidCcs[0].Range.Font.Bold -eq -1) 'bold formatting retained after update'
    Check ((Get-ColorInt $paidCcs[0]) -eq 255) "existing color retained after update (actual $(Get-ColorInt $paidCcs[0]))"
    Check ($doc.Content.Text -match '手填金额 900\.00 元') 'manual number equal to old value left untouched'
    Check ($doc.Content.Text -match '手填金额 900\.00 元' -and $doc.Content.Text -notmatch '手填金额 1,080\.00') 'manual text is not treated as a reference'
    $paidChange = @($r2.Record.Changes | Where-Object { $_.Name -eq '实付' -and $_.OldValue -match '900\.00' -and $_.NewValue -match '1,080\.00' })
    Check ($paidChange.Count -eq 1) 'history holds old and new paid values'
    Check ($state.History.Count -eq 2) "history contains import and update (actual $($state.History.Count))"

    Trace 'about to save first time'
    [WordTestIo]::SaveAs2($doc, $docPath)
    Trace 'first save done'
    [WordTestIo]::Close($doc, 0)
    $doc = $null
    Trace 'closed first session'
    $doc = [WordTestIo]::Open($word, $docPath)
    Trace 'reopened first session'
    $reopenedState = $engine.LoadState($doc)
    $paid = Get-ItemByName $reopenedState '实付'
    $reopenedCounts = $engine.GetUsageCounts($doc, $reopenedState)
    Check ($reopenedState.Items.Count -eq 12) 'catalogue survives save and reopen'
    Check ($reopenedState.History.Count -eq 2) 'history survives save and reopen'
    Check ($reopenedCounts[$paid.Id] -eq 3) 'references survive save and reopen'
    $paidCcs = @(Get-ControlsByTag $doc $paid.Tag)
    Check ($paidCcs[0].Range.Text -match '1,080\.00') 'linked value survives save and reopen'

    $r3 = $engine.UpdateData($doc, $deleted, '引用数据')
    $state = $engine.LoadState($doc)
    $paid = Get-ItemByName $state '实付'
    Check ($paid.Missing) 'deleted Excel row marked as missing'
    $deletedChange = @($r3.Record.Changes | Where-Object { $_.Name -eq '实付' -and $_.Kind -eq 'deleted' })
    Check ($deletedChange.Count -eq 1) 'deletion recorded in history'
    $paidCcs = @(Get-ControlsByTag $doc $paid.Tag)
    Check ($paidCcs.Count -eq 3 -and $paidCcs[0].Range.Text -match '1,080\.00') 'deleted data keeps existing references and last value'
    [WordTestIo]::Save($doc)
    Trace 'saved after deletion update'
    [WordTestIo]::Close($doc, 0)
    $doc = $null
    Trace 'closed second session'
    $doc = [WordTestIo]::Open($word, $docPath)
    Trace 'reopened second session'
    $state = $engine.LoadState($doc)
    $paid = Get-ItemByName $state '实付'
    Check ($paid.Missing) 'missing state survives save and reopen'

    $r4 = $engine.UpdateData($doc, $updated, '引用数据')
    Trace 'restore update done'
    $state = $engine.LoadState($doc)
    $paid = Get-ItemByName $state '实付'
    Check (-not $paid.Missing) 'restored row becomes active again'
    $restoredChange = @($r4.Record.Changes | Where-Object { $_.Name -eq '实付' -and $_.Kind -eq 'restored' })
    Check ($restoredChange.Count -eq 1) 'restoration recorded in history'
    $paidCcs = @(Get-ControlsByTag $doc $paid.Tag)
    Check ($paidCcs[0].Range.Text -match '1,080\.00') 'restored data still updates references'

    # Fixed colour should override highlight/black while other references obey both commands.
    $word.Selection.EndKey(6) | Out-Null
    $word.Selection.TypeParagraph()
    $word.Selection.TypeText('数量复述：')
    $null = $engine.InsertAtSelection($doc, $qty.Id)
    $word.Selection.TypeText('。')
    $qtyCcs = @(Get-ControlsByTag $doc $qty.Tag)
    Check ($qtyCcs.Count -eq 1) 'quantity reference inserted for colour test'
    $fixed = [System.Drawing.Color]::FromArgb(192, 0, 0)
    $null = $engine.SetFixedColor($doc, $paid.Id, $fixed)
    $state = $engine.LoadState($doc)
    $paid = Get-ItemByName $state '实付'
    $paidCcs = @(Get-ControlsByTag $doc $paid.Tag)
    $expectedFixed = [System.Drawing.ColorTranslator]::ToOle($fixed)
    Check ((Get-ColorInt $paidCcs[0]) -eq $expectedFixed) "fixed colour applied (expected $expectedFixed, actual $(Get-ColorInt $paidCcs[0]))"
    $null = $engine.Highlight($doc)
    $qtyCcs = @(Get-ControlsByTag $doc $qty.Tag)
    $expectedHighlight = [System.Drawing.ColorTranslator]::ToOle([DataShuttle.ShuttleEngine]::HighlightColor)
    Check ((Get-ColorInt $qtyCcs[0]) -eq $expectedHighlight) 'highlight applies to ordinary references'
    Check ((Get-ColorInt $paidCcs[0]) -eq $expectedFixed) 'highlight leaves fixed-colour references unchanged'
    $null = $engine.MakeBlack($doc)
    $qtyCcs = @(Get-ControlsByTag $doc $qty.Tag)
    Check ((Get-ColorInt $qtyCcs[0]) -eq 0) 'one-click black restores ordinary references to black'
    Check ((Get-ColorInt $paidCcs[0]) -eq $expectedFixed) 'one-click black leaves fixed-colour references unchanged'
    $null = $engine.SetFixedColor($doc, $paid.Id, $null)
    $paidCcs = @(Get-ControlsByTag $doc $paid.Tag)
    Check ((Get-ColorInt $paidCcs[0]) -eq 0) 'clearing fixed colour returns references to black'
    $null = $engine.Highlight($doc)
    $paidCcs = @(Get-ControlsByTag $doc $paid.Tag)
    Check ((Get-ColorInt $paidCcs[0]) -eq $expectedHighlight) 'highlight works again after clearing fixed colour'
    $null = $engine.MakeBlack($doc)
    $paidCcs = @(Get-ControlsByTag $doc $paid.Tag)
    Check ((Get-ColorInt $paidCcs[0]) -eq 0) 'black works again after clearing fixed colour'

    [WordTestIo]::Save($doc)
    Trace 'final save done'
    Write-Host "SMOKE TEST SUMMARY: $($script:Failures.Count) failure(s)"
    if ($script:Failures.Count -gt 0) { $script:Failures | ForEach-Object { Write-Host "  - $_" } }
} catch {
    Write-Host "UNEXPECTED: $($_.Exception.Message)"
    Write-Host $_.ScriptStackTrace
    $script:Failures.Add($_.Exception.Message)
} finally {
    if ($doc) { try { [WordTestIo]::Close($doc, 0) } catch {} }
    if ($engine) { try { $engine.Dispose() } catch {} }
    if ($word) { try { $word.Quit() } catch {} }
}
if ($script:Failures.Count -gt 0) { exit 1 }
exit 0
