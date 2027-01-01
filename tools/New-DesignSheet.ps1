# 項目定義（lib\Schema.ps1）から、空の様式と記入例のブックを作る。Excelが必要（様式を変えるときだけ使う）。
param([string]$OutDir)
if (-not $OutDir) { $OutDir = Split-Path $PSScriptRoot }
$ErrorActionPreference = 'Stop'
. "$PSScriptRoot\..\lib\Schema.ps1"
. "$PSScriptRoot\Samples.ps1"
$OutDir = (Resolve-Path $OutDir).Path
New-Item -ItemType Directory "$OutDir\samples" -Force | Out-Null
function Rgb($r, $g, $b) { $r + $g * 256 + $b * 65536 }
$Navy = Rgb 31 56 100; $Blue = Rgb 68 114 196; $Grey = Rgb 242 242 242; $Input_ = Rgb 255 252 235; $Line = Rgb 191 191 191; $White = Rgb 255 255 255; $Sub = Rgb 89 89 89
$Blank = 100   # 記入行の数

function Set-Values($ws, [int]$Row, [int]$Col, $Table) {
    $h = $Table.Count; $w = ($Table | ForEach-Object { $_.Count } | Measure-Object -Maximum).Maximum
    $a = New-Object 'object[,]' $h, $w
    for ($i = 0; $i -lt $h; $i++) { for ($j = 0; $j -lt $Table[$i].Count; $j++) { if ($null -ne $Table[$i][$j]) { $a[$i, $j] = [string]$Table[$i][$j] } } }
    $ws.Range($ws.Cells.Item($Row, $Col), $ws.Cells.Item($Row + $h - 1, $Col + $w - 1)).Value2 = $a
}
function Set-Header($r) { $r.Interior.Color = $Blue; $r.Font.Color = $White; $r.Font.Bold = $true; $r.VerticalAlignment = -4108 }
function Set-Choice($r, $ch) { [void]$r.Validation.Add(3, 1, 1, ($ch -join ',')); $r.Validation.IgnoreBlank = $true; $r.Validation.ErrorMessage = '一覧から選んでください' }

$Help = @(
    'このブックの使い方', ''
    '1. サーバー1台につき、このブックを1つコピーして使います。'
    '2. 「基本情報」と、使うシートだけに記入します。使わないシートは空のままにします。'
    '3. 生成.cmd にブックをドラッグすると、入力チェックのあとに構築スクリプトができます。'
    '4. できたフォルダーを対象サーバーに置き、「1_確認.cmd」「2_適用.cmd」の順に管理者として実行します。', ''
    '記入の決まり', ''
    '・見出しの * は必須項目です。説明に「空欄なら」とある項目は省略できます。'
    '・複数の値は ; で区切ります。空欄と「-」は同じ扱いです。'
    '・パスワードは書きません。PW_ で始まるキー名（例: PW_DSRM）だけを書き、実際の値は適用時に入力します。'
    '・同じパスワードを使う項目には、同じキー名を書けます。'
    '・シート名、見出し、項目名は変えないでください。行の追加はできます。'
)

$xl = New-Object -ComObject Excel.Application
try {
    $xl.Visible = $false; $xl.DisplayAlerts = $false
    $books = [ordered]@{ "$OutDir\デザインシート_様式.xlsx" = @{} }
    foreach ($k in $Samples.Keys) { $books["$OutDir\samples\$k.xlsx"] = $Samples[$k] }
    foreach ($file in $books.Keys) {
        $data = $books[$file]
        $wb = $xl.Workbooks.Add(-4167)
        $wb.Styles.Item('Normal').Font.Name = 'Yu Gothic UI'; $wb.Styles.Item('Normal').Font.Size = 10
        $ws = $wb.Worksheets.Item(1); $ws.Name = '使い方'
        Set-Values $ws 1 1 @($Help | ForEach-Object { , @($_) })
        $ws.Columns.Item(1).ColumnWidth = 110
        foreach ($r in 1, 8) { $ws.Cells.Item($r, 1).Font.Bold = $true; $ws.Cells.Item($r, 1).Font.Size = 14; $ws.Cells.Item($r, 1).Font.Color = $Navy }
        $xl.ActiveWindow.DisplayGridlines = $false

        foreach ($name in $Schema.Keys) {
            $def = $Schema[$name]
            $ws = $wb.Worksheets.Add([Type]::Missing, $wb.Worksheets.Item($wb.Worksheets.Count)); $ws.Name = $name
            $ws.Cells.Item(1, 1).Value2 = $name; $ws.Cells.Item(1, 1).Font.Size = 14; $ws.Cells.Item(1, 1).Font.Bold = $true; $ws.Cells.Item(1, 1).Font.Color = $Navy
            $ws.Cells.Item(2, 1).Value2 = $def.D; $ws.Cells.Item(2, 1).Font.Color = $Sub
            $mine = $data[$name]
            if ($def.Kind -eq 'kv') {
                $n = $def.Cols.Count; $last = 4 + $n
                $ws.Range("C5:C$last").NumberFormat = '@'
                Set-Values $ws 4 1 (@(, @('分類', '項目', '値', '必須', '説明')) + @($def.Cols | ForEach-Object {
                    $v = if ($mine -and $mine[$_.N]) { $mine[$_.N] } else { $_.Def }
                    , @($_.Cat, $_.N, $v, $(if ($_.R) { '*' } else { '' }), $_.D) }))
                Set-Header $ws.Range('A4:E4')
                $ws.Range("A5:B$last").Interior.Color = $Grey; $ws.Range("C5:C$last").Interior.Color = $Input_
                $i = 5; foreach ($c in $def.Cols) { if ($c.T -eq 'choice') { Set-Choice $ws.Cells.Item($i, 3) $c.Ch }; $i++ }
                $w = 14, 30, 44, 7, 74; for ($i = 0; $i -lt 5; $i++) { $ws.Columns.Item($i + 1).ColumnWidth = $w[$i] }
                $ws.Range("D4:D$last").HorizontalAlignment = -4108
                $all = $ws.Range("A4:E$last"); $freeze = 'A5'
            }
            else {
                $n = $def.Cols.Count; $last = 5 + $Blank
                $area = $ws.Range($ws.Cells.Item(6, 1), $ws.Cells.Item($last, $n))
                $area.NumberFormat = '@'; $area.Interior.Color = $Input_; $area.VerticalAlignment = -4160
                $note = @($def.Cols | ForEach-Object {
                    $t = @(); if ($_.R) { $t += '* 必須' }; if ($_.D) { $t += $_.D }
                    if ($_.T -eq 'pwkey') { $t += 'PW_… のキー名（パスワードは書かない）' }
                    if ($_.Def) { $t += "空欄なら「$($_.Def)」" }
                    $t -join "`n" })
                Set-Values $ws 4 1 @((, @($def.Cols.N)) + (, $note))
                Set-Header $ws.Range($ws.Cells.Item(4, 1), $ws.Cells.Item(4, $n))
                $nr = $ws.Range($ws.Cells.Item(5, 1), $ws.Cells.Item(5, $n)); $nr.Interior.Color = $Grey; $nr.Font.Color = $Sub; $nr.Font.Size = 9; $nr.WrapText = $true; $nr.VerticalAlignment = -4160
                for ($i = 0; $i -lt $n; $i++) {
                    $c = $def.Cols[$i]; $ws.Columns.Item($i + 1).ColumnWidth = $c.W
                    if ($c.T -eq 'choice') { Set-Choice $ws.Range($ws.Cells.Item(6, $i + 1), $ws.Cells.Item($last, $i + 1)) $c.Ch }
                }
                if ($mine) { Set-Values $ws 6 1 @(foreach ($m in $mine) { , @($def.Cols | ForEach-Object { $m[$_.N] }) }) }
                $nr.EntireRow.AutoFit() | Out-Null
                $all = $ws.Range($ws.Cells.Item(4, 1), $ws.Cells.Item($last, $n)); $freeze = 'B6'
            }
            $all.Borders.LineStyle = 1; $all.Borders.Color = $Line
            $ws.Rows.Item(4).RowHeight = 22
            $ws.Activate(); $xl.ActiveWindow.DisplayGridlines = $false
            [void]$ws.Range($freeze).Select(); $xl.ActiveWindow.FreezePanes = $true
            if ($mine) { $ws.Tab.Color = $Blue }
        }
        $wb.Worksheets.Item('基本情報').Activate()
        $wb.RemovePersonalInformation = $true   # 作成者名をファイルに残さない
        $wb.SaveAs($file, 51); $wb.Close($false)
        Write-Host "作成: $file"
    }
}
finally { $xl.Quit(); [void][Runtime.InteropServices.Marshal]::ReleaseComObject($xl); [GC]::Collect() }
