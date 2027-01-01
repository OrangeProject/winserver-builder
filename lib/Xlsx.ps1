# Excelを使わずに xlsx を読む。戻り値: シート名 → (行番号 → (列文字 → 文字列))
function Read-ZipXml($Zip, [string]$Name) {
    $entry = $Zip.GetEntry($Name)
    if (-not $entry) { return $null }
    $reader = New-Object IO.StreamReader($entry.Open(), [Text.Encoding]::UTF8)
    try { $doc = New-Object Xml.XmlDocument; $doc.PreserveWhitespace = $true; $doc.LoadXml($reader.ReadToEnd()); return , $doc }
    finally { $reader.Dispose() }
}

function Get-RichText($Node) {
    # ふりがな（rPh）を除いて文字をつなぐ
    $sb = New-Object Text.StringBuilder
    foreach ($t in $Node.SelectNodes('.//*[local-name()="t"][not(ancestor::*[local-name()="rPh"])]')) { [void]$sb.Append($t.InnerText) }
    $sb.ToString()
}

function Read-Xlsx([string]$Path) {
    Add-Type -AssemblyName System.IO.Compression
    $inv = [Globalization.CultureInfo]::InvariantCulture
    $fs = [IO.File]::Open($Path, 'Open', 'Read', 'ReadWrite')   # Excelで開いたままでも読める
    try {
        try { $zip = New-Object IO.Compression.ZipArchive($fs, [IO.Compression.ZipArchiveMode]::Read) }
        catch { throw "xlsxとして読めません（パスワード付き、または別形式の可能性）: $Path" }

        $strings = @()
        $ss = Read-ZipXml $zip 'xl/sharedStrings.xml'
        if ($ss) { $strings = @(foreach ($si in $ss.DocumentElement.SelectNodes('*[local-name()="si"]')) { Get-RichText $si }) }

        $targets = @{}
        $rels = Read-ZipXml $zip 'xl/_rels/workbook.xml.rels'
        if (-not $rels) { throw "xlsxの中身が正しくありません: $Path" }
        foreach ($r in $rels.DocumentElement.SelectNodes('*[local-name()="Relationship"]')) {
            $t = $r.GetAttribute('Target')
            $targets[$r.GetAttribute('Id')] = if ($t.StartsWith('/')) { $t.TrimStart('/') } else { "xl/$t" }
        }

        $book = [ordered]@{}
        foreach ($s in (Read-ZipXml $zip 'xl/workbook.xml').SelectNodes('//*[local-name()="sheets"]/*[local-name()="sheet"]')) {
            $rid = ($s.Attributes | Where-Object { $_.LocalName -eq 'id' -and $_.Prefix }).Value
            $doc = Read-ZipXml $zip $targets[$rid]
            $rows = New-Object 'Collections.Generic.SortedDictionary[int,object]'
            foreach ($c in $doc.SelectNodes('//*[local-name()="sheetData"]/*[local-name()="row"]/*[local-name()="c"][*]')) {
                if ($c.GetAttribute('r') -notmatch '^([A-Z]+)(\d+)$') { continue }
                $col = $Matches[1]; $row = [int]$Matches[2]
                $type = $c.GetAttribute('t')
                $vNode = $c.SelectSingleNode('*[local-name()="v"]')
                $v = if ($vNode) { $vNode.InnerText } else { '' }
                switch ($type) {
                    's' { $v = $strings[[int]$v] }
                    'inlineStr' { $v = Get-RichText $c }
                    'b' { $v = if ($v -eq '1') { 'TRUE' } else { 'FALSE' } }
                    { $_ -in '', 'n' } {
                        $d = 0.0
                        if ($v -and [double]::TryParse($v, 'Float', $inv, [ref]$d)) { $v = ([decimal]$d).ToString($inv) }
                    }
                }
                $v = ([string]$v).Trim()
                if ($v -eq '') { continue }
                if (-not $rows.ContainsKey($row)) { $rows[$row] = @{} }
                $rows[$row][$col] = $v
            }
            $book[$s.GetAttribute('name')] = $rows
        }
        return $book
    }
    finally { if ($zip) { $zip.Dispose() }; $fs.Dispose() }
}
