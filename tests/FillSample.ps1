$ErrorActionPreference = 'Stop'
$root = Split-Path $PSScriptRoot -Parent
$bin = Join-Path $root 'src\DataShuttle\bin\Release\net48'
$tmp = Join-Path $PSScriptRoot 'tmp'
New-Item -ItemType Directory -Force -Path $tmp | Out-Null

foreach ($dll in @('OFFICE.DLL', 'Microsoft.Office.Interop.Word.dll', 'Microsoft.Office.Interop.Excel.dll', 'DataShuttle.dll')) {
    [void][Reflection.Assembly]::LoadFrom((Join-Path $bin $dll))
}
if (-not (Test-Path (Join-Path $tmp 'WordTestIo.dll'))) {
    throw '请先编译 tests\WordTestIo.cs 为 tests\tmp\WordTestIo.dll。'
}
[void][Reflection.Assembly]::LoadFrom((Join-Path $tmp 'WordTestIo.dll'))

$source = Join-Path $root 'samples\示例报告（待插入）.docx'
$output = Join-Path $root 'samples\示例报告（已填充）.docx'
$workbook = Join-Path $root 'samples\示例数据.xlsx'
$word = $null
$doc = $null
$engine = $null
try {
    $word = New-Object -ComObject Word.Application
    $word.Visible = $false
    $word.DisplayAlerts = 0
    $engine = [DataShuttle.ShuttleEngine]::new($word)
    $doc = [WordTestIo]::Open($word, $source)
    [WordTestIo]::SaveAs2($doc, $output)
    $result = $engine.UpdateData($doc, $workbook, '引用数据')
    $state = $engine.LoadState($doc)
    $names = @(
        '商品名称','数量','单价','金额','折扣率','优惠','实付','税率','税额','价税合计','开票日期',
        '商品名称','数量','单价','金额','折扣率','优惠','实付','税率','税额','价税合计','开票日期','报告期间',
        '报告期间','实付','实付','价税合计'
    )
    $filled = 0
    foreach ($name in $names) {
        $item = $state.Items | Where-Object { $_.Name -ceq $name } | Select-Object -First 1
        if (-not $item) { throw "找不到示例数据：$name" }
        $search = $doc.Content
        $find = $search.Find
        $find.ClearFormatting()
        $find.Text = '______'
        $find.Forward = $true
        $find.Wrap = 0
        if (-not $find.Execute()) { throw "文档中没有更多可填写的位置（已填写 $filled 处）。" }
        $search.Select()
        $null = $engine.InsertAtSelection($doc, $item.Id)
        $filled++
    }
    $state = $engine.LoadState($doc)
    $counts = $engine.GetUsageCounts($doc, $state)
    $paid = $state.Items | Where-Object { $_.Name -eq '实付' } | Select-Object -First 1
    if ($counts[$paid.Id] -ne 4) { throw "示例引用数量不正确。实付应为 4 处，实际为 $($counts[$paid.Id]) 处。" }
    [WordTestIo]::Save($doc)
    Write-Host "示例报告已填充 $filled 处引用并保存：$output"
} finally {
    if ($doc) { try { [WordTestIo]::Close($doc, 0) } catch { } }
    if ($engine) { try { $engine.Dispose() } catch { } }
    if ($word) { try { $word.Quit() } catch { } }
}
