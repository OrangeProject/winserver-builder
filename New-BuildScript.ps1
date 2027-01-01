<#
.SYNOPSIS
  デザインシート（xlsx）から、Windows Server 2022 の構築用PowerShellスクリプトを生成する。
.EXAMPLE
  .\New-BuildScript.ps1 .\SV01.xlsx
.EXAMPLE
  .\New-BuildScript.ps1 (Get-ChildItem .\sheets\*.xlsx).FullName -OutDir .\output
#>
param(
    [Parameter(Mandatory, Position = 0, ValueFromRemainingArguments)][string[]]$Path,
    [string]$OutDir
)
$ErrorActionPreference = 'Stop'
if (-not $OutDir) { $OutDir = Join-Path $PSScriptRoot 'output' }
. "$PSScriptRoot\lib\Schema.ps1"
. "$PSScriptRoot\lib\Xlsx.ps1"

$HeaderRow = 4      # 表の見出し行（様式と共通）
$FirstRow = 6       # 記入の開始行
$ValueMap = @{
    '有効' = $true; '無効' = $false; 'はい' = $true; 'いいえ' = $false; '許可' = $true; '不可' = $false; '拒否' = $false
    '必須' = $true; '不要' = $false; '含む' = $true; '含まない' = $false
}
function B([string]$v) { $ValueMap[$v] }

# ---- 読み取りと入力チェック ----
function Add-Issue([string]$Level, [string]$Where, [string]$Text) { [void]$script:Issues.Add([pscustomobject]@{ Level = $Level; Where = $Where; Text = $Text }) }
function Add-Err([string]$Where, [string]$Text) { Add-Issue 'エラー' $Where $Text }
function Add-Warn([string]$Where, [string]$Text) { Add-Issue '注意' $Where $Text }

function Test-Ipv4([string]$v) {
    if ($v -notmatch '^(\d{1,3})\.(\d{1,3})\.(\d{1,3})\.(\d{1,3})$') { return $false }
    -not (1..4 | Where-Object { [int]$Matches[$_] -gt 255 })
}
function Test-Fqdn([string]$v) { $v.Length -le 253 -and $v -match '^(\*\.)?[A-Za-z0-9_]([A-Za-z0-9\-_]*[A-Za-z0-9_])?(\.[A-Za-z0-9_]([A-Za-z0-9\-_]*[A-Za-z0-9_])?)*$' }

function Convert-Cell($Col, [string]$Raw, [string]$Where) {
    $v = $Raw
    if ($v -in '-', '－', 'ー', '―') { $v = '' }
    if ($v -match '^#(REF|N/A|VALUE|NAME|DIV/0|NUM|NULL)') { Add-Err $Where "$($Col.N): 数式エラーです（$v）"; return $null }
    if ($Col.T -notin 'text', 'list', 'choice') { $v = $v.Normalize('FormKC').Trim() }   # 全角の数字・英字を半角にそろえる
    if ($v -eq '') {
        if ($Col.R) { Add-Err $Where "$($Col.N): 必須です"; return $null }
        $v = $Col.Def
        if ($v -eq '') { if ($Col.T -eq 'list') { return , @() } else { return $null } }
    }
    switch ($Col.T) {
        'choice' { if ($Col.Ch -cnotcontains $v) { Add-Err $Where "$($Col.N): 「$v」は選べません（$($Col.Ch -join '、')）"; return $null } }
        'int' {
            $n = 0
            if (-not [int]::TryParse($v, [ref]$n)) { Add-Err $Where "$($Col.N): 整数で書いてください（$v）"; return $null }
            if ($n -lt $Col.Min -or $n -gt $Col.Max) { Add-Err $Where "$($Col.N): $($Col.Min)～$($Col.Max) の範囲で書いてください（$v）"; return $null }
            return $n
        }
        'ip' { if (-not (Test-Ipv4 $v)) { Add-Err $Where "$($Col.N): IPv4アドレスではありません（$v）"; return $null } }
        'path' { if ($v -notmatch '^[A-Za-z]:\\[^<>"|?*/:]*$') { Add-Err $Where "$($Col.N): C:\… の形で書いてください（$v）"; return $null }; if ($v.Length -gt 3) { $v = $v.TrimEnd('\') } }
        'pwkey' { if ($v -cnotmatch '^PW_[A-Z0-9_]+$') { Add-Err $Where "$($Col.N): PW_ で始まる半角大文字・数字のキー名を書いてください。パスワードそのものは書かないでください"; return $null } }
        'host' { if ($v -notmatch '^(?!\d+$)[A-Za-z0-9]([A-Za-z0-9\-]{0,13}[A-Za-z0-9])?$') { Add-Err $Where "$($Col.N): 半角英数字とハイフンで15文字以内（数字だけは不可）です（$v）"; return $null } }
        'fqdn' { if (-not (Test-Fqdn $v)) { Add-Err $Where "$($Col.N): ドメイン名の形ではありません（$v）"; return $null } }
        'list' { return , @($v -split '[;；\r\n]+' | ForEach-Object { $_.Trim() } | Where-Object { $_ } | Select-Object -Unique) }
    }
    if ($Col.P -and $v -notmatch $Col.P) { Add-Err $Where "$($Col.N): 使えない文字、または形式の誤りです（$v）"; return $null }
    return $v
}

function Read-Design([string]$File) {
    $book = Read-Xlsx $File
    $d = @{}
    foreach ($name in $Schema.Keys) {
        $def = $Schema[$name]
        $rows = $book[$name]
        if ($null -eq $rows) {
            if ($def.Kind -eq 'kv') { throw "シート「$name」がありません。様式から作ったブックか確認してください" }
            Add-Warn $name 'シートがないため、記入なしとして扱います'; $d[$name] = @(); continue
        }
        if ($def.Kind -eq 'kv') {
            # 列は 分類 / 項目 / 値 / 必須 / 説明
            $at = @{}
            foreach ($r in $rows.Keys) { if ($r -gt $HeaderRow -and $rows[$r]['B']) { $at[$rows[$r]['B']] = $r } }
            $v = @{}
            foreach ($c in $def.Cols) {
                if (-not $at.ContainsKey($c.N)) { Add-Err $name "項目「$($c.N)」の行がありません"; continue }
                $v[$c.N] = Convert-Cell $c ([string]$rows[$at[$c.N]]['C']) "$name!C$($at[$c.N])"
            }
            $d[$name] = $v; continue
        }
        $pos = @{}
        if ($rows.ContainsKey($HeaderRow)) { foreach ($k in $rows[$HeaderRow].Keys) { $pos[$rows[$HeaderRow][$k]] = $k } }
        $missing = @($def.Cols | Where-Object { -not $pos.ContainsKey($_.N) })
        if ($missing) { Add-Err "$name!$HeaderRow" "見出しがありません: $($missing.N -join '、')"; $d[$name] = @(); continue }
        $seen = @{}
        $d[$name] = @(foreach ($r in $rows.Keys) {
            if ($r -lt $FirstRow -or -not ($def.Cols | Where-Object { $rows[$r][$pos[$_.N]] })) { continue }
            $v = @{ _at = "$name!$r" }
            foreach ($c in $def.Cols) { $v[$c.N] = Convert-Cell $c ([string]$rows[$r][$pos[$c.N]]) "$name!$($pos[$c.N])$r" }
            $key = ($def.Key | ForEach-Object { "$($v[$_])" }) -join ' | '
            if ($seen[$key]) { Add-Err $v._at "$($def.Key -join '・')が $($seen[$key]) と重複しています（$key）" } else { $seen[$key] = $v._at }
            $v
        })
    }
    $d
}

function ConvertTo-UInt32Ip([string]$Ip) { $b = [Net.IPAddress]::Parse($Ip).GetAddressBytes(); [Array]::Reverse($b); [BitConverter]::ToUInt32($b, 0) }

function Get-ReverseZone([string]$Id) {
    if ($Id -notmatch '^([\d.]+)/(8|16|24)$' -or -not (Test-Ipv4 $Matches[1])) { return $null }
    $o = $Id.Split('/')[0].Split('.'); $n = [int]$Id.Split('/')[1] / 8
    if ($o[$n..3] | Where-Object { $_ -ne '0' }) { return $null }
    (@($o[($n - 1)..0]) + 'in-addr.arpa') -join '.'
}

function ConvertTo-OuDn([string]$OuPath, [string]$DomainDn) {
    if (-not $OuPath) { return "CN=Users,$DomainDn" }
    $p = @($OuPath.Split('/') | ForEach-Object { $_.Trim() }); [Array]::Reverse($p)
    (($p | ForEach-Object { "OU=$_" }) -join ',') + ",$DomainDn"
}

function Test-Design($d) {
    # シートやセルをまたぐ整合性
    $b = $d['基本情報']
    $mode = $b['構成']
    $isDc = $mode -in '新規フォレスト', '既存ドメインへのDC追加'
    $need = { param($names, $why) foreach ($n in $names) { if (-not $b[$n]) { Add-Err '基本情報' "${n}: 構成が「$why」のとき必須です" } } }
    switch ($mode) {
        'ドメイン参加' { & $need @('ドメイン名', '参加用アカウント', '参加用パスワードキー') $mode }
        '新規フォレスト' { & $need @('ドメイン名', 'NetBIOS名', 'DSRMパスワードキー') $mode }
        '既存ドメインへのDC追加' { & $need @('ドメイン名', '参加用アカウント', '参加用パスワードキー', 'DSRMパスワードキー') $mode }
    }
    if ($b['ドメイン名'] -and $b['ドメイン名'] -notmatch '\.') { Add-Err '基本情報' 'ドメイン名: corp.example.local のように2階層以上で書いてください' }
    if ($mode -eq '新規フォレスト' -and $b['NetBIOS名'] -and $b['NetBIOS名'] -eq $b['ホスト名']) { Add-Err '基本情報' 'NetBIOS名とホスト名は同じにできません' }
    foreach ($ip in $b['DNSフォワーダー']) { if (-not (Test-Ipv4 $ip)) { Add-Err '基本情報' "DNSフォワーダー: IPv4アドレスではありません（$ip）" } }
    foreach ($n in $b['NTPサーバー']) { if (-not (Test-Fqdn $n)) { Add-Err '基本情報' "NTPサーバー: 形式の誤りです（$n）" } }

    # ネットワーク
    $allIp = @{}
    foreach ($r in $d['ネットワーク']) {
        if ($r['IP設定'] -eq 'DHCP') {
            if ($r['IPアドレス']) { Add-Warn $r._at 'DHCPのため、IPアドレスなどの記入は使いません' }
            if ($isDc) { Add-Err $r._at 'ドメインコントローラーは固定IPにしてください' }
            continue
        }
        if (-not $r['IPアドレス'] -or -not $r['プレフィックス長']) { Add-Err $r._at '固定のときは IPアドレス と プレフィックス長 が必須です'; continue }
        if ($allIp[$r['IPアドレス']]) { Add-Err $r._at "IPアドレスが重複しています（$($r['IPアドレス'])）" }
        $allIp[$r['IPアドレス']] = $true
        if ($r['ゲートウェイ']) {
            $div = [math]::Pow(2, 32 - $r['プレフィックス長'])
            if ([math]::Floor((ConvertTo-UInt32Ip $r['IPアドレス']) / $div) -ne [math]::Floor((ConvertTo-UInt32Ip $r['ゲートウェイ']) / $div)) { Add-Err $r._at 'ゲートウェイがIPアドレスと同じネットワークにありません' }
        }
        if ($r['代替DNS'] -and -not $r['優先DNS']) { Add-Err $r._at '代替DNSだけが書かれています' }
    }
    if (@($d['ネットワーク'] | Where-Object { $_['ゲートウェイ'] }).Count -gt 1) { Add-Warn 'ネットワーク' 'ゲートウェイが複数あります。通常は1つです' }
    if ($isDc -and -not $d['ネットワーク']) { Add-Err 'ネットワーク' 'ドメインコントローラーでは固定IPの記入が必要です' }
    if ($mode -in 'ドメイン参加', '既存ドメインへのDC追加' -and -not ($d['ネットワーク'] | Where-Object { $_['優先DNS'] })) { Add-Warn 'ネットワーク' '優先DNSがありません。既存DCを参照できないとドメインに参加できません' }

    # ディスク: 「残り全部」の後に同じディスクの行があると作れない
    $full = @{}
    foreach ($r in $d['ディスク']) {
        if ($full[$r['ディスク番号']]) { Add-Err $r._at "ディスク$($r['ディスク番号'])は前の行で残り全部を使っています" }
        if (-not $r['サイズGB']) { $full[$r['ディスク番号']] = $true }
    }
    $letters = @('C') + @($d['ディスク'] | ForEach-Object { "$($_['ドライブ文字'])".ToUpper() })
    if ($b['DVDドライブ文字'] -and $letters -contains $b['DVDドライブ文字']) { Add-Err '基本情報' 'DVDドライブ文字がデータ用のドライブ文字と重複しています' }
    $paths = @()
    if ($isDc) { foreach ($n in 'データベースのパス', 'ログのパス', 'SYSVOLのパス') { $paths += , @('基本情報', $b[$n]) } }
    foreach ($x in @(@('共有', 'パス'), @('NTFS権限', 'パス'), @('IIS_サイト', '物理パス'))) { foreach ($r in $d[$x[0]]) { $paths += , @($r._at, $r[$x[1]]) } }
    foreach ($p in $paths) { if ($p[1] -and $letters -notcontains $p[1].Substring(0, 1)) { Add-Warn $p[0] "$($p[1]): このドライブはディスクのシートにありません。構築時に存在している必要があります" } }

    # DCだけ・DC以外だけのシート
    if ($isDc) { foreach ($s in 'ローカルユーザー', 'ローカルグループ') { if ($d[$s]) { Add-Err $s 'ドメインコントローラーではローカルユーザー・グループを使えません' } } }
    else { foreach ($s in 'AD_OU', 'AD_グループ', 'AD_ユーザー') { if ($d[$s]) { Add-Err $s 'このシートは構成がドメインコントローラーのときだけ使えます' } } }
    $hasDns = $isDc -or ($d['役割と機能'] | Where-Object { $_['機能名'] -eq 'DNS' -and $_['状態'] -eq 'インストール' })
    if (-not $hasDns -and ($d['DNS_ゾーン'] -or $d['DNS_レコード'] -or $b['DNSフォワーダー'])) { Add-Err 'DNS' 'DNSの設定がありますが、DNSサーバーの役割がありません。役割と機能に「DNS」を追加してください' }
    $builtin = 'AD-Domain-Services', 'DNS', 'FS-FileServer', 'Web-Server'
    foreach ($r in $d['役割と機能']) { if ($r['状態'] -eq '削除' -and $r['機能名'] -in $builtin) { Add-Warn $r._at "$($r['機能名']) を削除する指定です。他のシートの内容と矛盾しないか確認してください" } }

    # ファイアウォール
    foreach ($r in $d['ファイアウォール']) {
        foreach ($p in $r['プロファイル']) { if ($p -notin 'ドメイン', 'プライベート', 'パブリック') { Add-Err $r._at "プロファイル「$p」は選べません" } }
        if ($r['プロトコル'] -in 'ICMPv4', 'Any' -and $r['ポート']) { Add-Err $r._at 'ポートを書けるのはTCPとUDPだけです' }
        foreach ($p in $r['ポート']) { if ($p -notmatch '^\d{1,5}(-\d{1,5})?$' -or ($p -split '-' | Where-Object { [int]$_ -lt 1 -or [int]$_ -gt 65535 })) { Add-Err $r._at "ポートの形式の誤りです（$p）" } }
        foreach ($p in $r['リモートアドレス']) {
            $ok = if ($p -match '^([\d.]+)(/(\d+))?$') { (Test-Ipv4 $Matches[1]) -and (-not $Matches[3] -or [int]$Matches[3] -le 32) } elseif ($p -match '^([\d.]+)-([\d.]+)$') { $e = $Matches[2]; (Test-Ipv4 $Matches[1]) -and (Test-Ipv4 $e) } else { $p -eq 'LocalSubnet' }
            if (-not $ok) { Add-Err $r._at "リモートアドレスの形式の誤りです（$p）" }
        }
    }
    foreach ($r in $d['サービス']) { if ($r['スタートアップ'] -eq '無効' -and $r['状態'] -eq '実行中') { Add-Err $r._at '「無効」と「実行中」は両立しません' } }

    # レジストリのデータを型に変換
    foreach ($r in $d['レジストリ']) {
        $v = [string]$r['データ']
        try {
            switch ($r['種類']) {
                { $_ -in 'DWord', 'QWord' } {
                    $t = if ($_ -eq 'DWord') { [uint32] } else { [uint64] }
                    $r._data = if ($v -match '^0x([0-9A-Fa-f]+)$') { $t::Parse($Matches[1], 'AllowHexSpecifier') } else { $t::Parse($v) }
                }
                'Binary' { if ($v -notmatch '^([0-9A-Fa-f]{2}[ ,]*)+$') { throw 'x' }; $r._data = @([regex]::Matches($v, '[0-9A-Fa-f]{2}') | ForEach-Object { [Convert]::ToInt32($_.Value, 16) }) }
                'MultiString' { $r._data = @($v -split '[;\r\n]+' | ForEach-Object { $_.Trim() } | Where-Object { $_ }) }
                default { $r._data = $v }
            }
        } catch { Add-Err $r._at "データが種類 $($r['種類']) に合いません（$v）" }
    }

    # AD
    $ous = @{}
    foreach ($r in $d['AD_OU']) {
        if (-not $r['OUパス']) { continue }
        $parts = @($r['OUパス'].Split('/') | ForEach-Object { $_.Trim() })
        if ($parts -contains '') { Add-Err $r._at 'OUパスの区切りの間が空です'; continue }
        $parent = ($parts | Select-Object -SkipLast 1) -join '/'
        if ($parent -and -not $ous[$parent]) { $t = "親のOU「$parent」が、これより前の行にありません"; if ($mode -eq '新規フォレスト') { Add-Err $r._at $t } else { Add-Warn $r._at "$t。既存のOUなら問題ありません" } }
        $ous[($parts -join '/')] = $true
    }
    $groups = @($d['AD_グループ'] | ForEach-Object { $_['グループ名'] })
    $known = $groups + 'Domain Admins', 'Domain Users', 'Domain Guests', 'Domain Computers', 'Enterprise Admins', 'Schema Admins', 'Administrators', 'Users', 'Remote Desktop Users', 'Group Policy Creator Owners', 'Protected Users', 'DnsAdmins', 'Server Operators', 'Account Operators', 'Backup Operators', 'Print Operators'
    foreach ($s in 'AD_グループ', 'AD_ユーザー') {
        foreach ($r in $d[$s]) {
            if ($r['OUパス'] -and -not $ous[(($r['OUパス'].Split('/') | ForEach-Object { $_.Trim() }) -join '/')]) {
                $t = "OU「$($r['OUパス'])」がAD_OUにありません"; if ($mode -eq '新規フォレスト') { Add-Err $r._at $t } else { Add-Warn $r._at "$t。既存のOUなら問題ありません" }
            }
            foreach ($g in @($r['所属グループ']) + @($r['所属先グループ'])) { if ($g -and $known -notcontains $g) { Add-Warn $r._at "グループ「$g」がAD_グループにありません。既存のグループなら問題ありません" } }
        }
    }
    foreach ($r in $d['AD_ユーザー']) {
        if ($groups -contains $r['ログオン名']) { Add-Err $r._at "同じ名前のADグループがあります（$($r['ログオン名'])）" }
        if ($r['初回ログオン時に変更'] -eq 'はい' -and $r['パスワード無期限'] -eq 'はい') { Add-Err $r._at '「初回ログオン時に変更」と「パスワード無期限」は両立しません' }
    }
    foreach ($g in ($d['AD_ユーザー'] | Group-Object { "$($_['OUパス'])|$($_['表示名'])" } | Where-Object Count -gt 1)) { Add-Err $g.Group[1]._at "同じOUに同じ表示名のユーザーがいます（$($g.Group[1]['表示名'])）" }

    # DNS
    $zones = @($b['ドメイン名'])
    foreach ($r in $d['DNS_ゾーン']) {
        if (-not $r['ゾーン']) { continue }
        if ($r['種類'] -eq '逆引き') {
            $r._zone = Get-ReverseZone $r['ゾーン']
            if (-not $r._zone) { Add-Err $r._at "逆引きは 192.168.10.0/24 の形で書いてください（/8 /16 /24 のみ）: $($r['ゾーン'])"; continue }
        }
        elseif (-not (Test-Fqdn $r['ゾーン'])) { Add-Err $r._at "ゾーン名の形式の誤りです（$($r['ゾーン'])）"; continue }
        else { $r._zone = $r['ゾーン'] }
        $zones += $r._zone
    }
    foreach ($r in $d['DNS_レコード']) {
        if ($r['ゾーン'] -and $zones -notcontains $r['ゾーン']) { Add-Warn $r._at "ゾーン「$($r['ゾーン'])」がシートにありません。既存のゾーンなら問題ありません" }
        $r._value = [string]$r['値']; $r._pref = $null
        $ok = switch ($r['種類']) {
            'A' { Test-Ipv4 $r._value }
            { $_ -in 'CNAME', 'PTR' } { $r._value = $r._value.TrimEnd('.'); Test-Fqdn $r._value }
            'MX' { if ($r._value -match '^(\d{1,5})\s+(\S+)$') { $r._pref = [int]$Matches[1]; $r._value = $Matches[2].TrimEnd('.'); Test-Fqdn $r._value } else { $false } }
            default { $true }
        }
        if (-not $ok) { Add-Err $r._at "値が種類 $($r['種類']) の形ではありません（$($r['値'])）" }
    }

    # 共有とNTFS
    foreach ($r in $d['共有']) {
        $all = @($r['フルコントロール']) + @($r['変更']) + @($r['読み取り']) | Where-Object { $_ }
        if (-not $all) { Add-Err $r._at 'アクセス許可を1つ以上書いてください' }
        foreach ($g in ($all | Group-Object | Where-Object Count -gt 1)) { Add-Err $r._at "「$($g.Name)」が複数の許可の列にあります" }
    }
    foreach ($g in ($d['NTFS権限'] | Group-Object { "$($_['パス'])" })) {
        if (@($g.Group | ForEach-Object { $_['継承'] } | Select-Object -Unique).Count -gt 1) { Add-Err $g.Group[0]._at "$($g.Name): 継承の指定が行によって違います" }
        if ($g.Group[0]['継承'] -eq '切断') {
            $fc = @($g.Group | Where-Object { $_['権限'] -eq 'フルコントロール' -and $_['許可/拒否'] -eq '許可' -and $_['適用先'] -eq 'フォルダーと配下すべて' } | ForEach-Object { "$($_['アカウント'])" -replace '^.*\\', '' })
            foreach ($a in 'SYSTEM', 'Administrators') { if ($fc -notcontains $a) { Add-Err $g.Group[0]._at "$($g.Name): 継承を切断するため、$a のフルコントロール（配下すべて）が必要です" } }
        }
    }

    # IIS
    $pools = @('DefaultAppPool') + @($d['IIS_アプリプール'] | ForEach-Object { $_['プール名'] })
    foreach ($r in $d['IIS_アプリプール']) { if ([bool]$r['実行アカウント'] -ne [bool]$r['パスワードキー']) { Add-Err $r._at '実行アカウントとパスワードキーは両方書いてください' } }
    $bind = @{}
    foreach ($r in $d['IIS_サイト']) {
        if ($r['プール名'] -and $pools -notcontains $r['プール名']) { Add-Err $r._at "プール「$($r['プール名'])」がIIS_アプリプールにありません" }
        if ($r['プロトコル'] -eq 'https') {
            $r._thumb = "$($r['証明書の拇印'])" -replace ' ', ''
            if ($r._thumb.Length -ne 40) { Add-Err $r._at 'httpsには証明書の拇印（40桁）が必要です' }
        }
        $k = "$($r['IPアドレス']):$($r['ポート']):$($r['ホスト名'])"
        if ($bind[$k]) { Add-Err $r._at "バインド（$k）が $($bind[$k]) と重複しています" } else { $bind[$k] = $r._at }
        if ($r['サイト名'] -eq 'Default Web Site' -and $b['既定のWebサイト'] -ne 'そのまま') { Add-Err $r._at '既定のWebサイトの停止・削除と矛盾しています' }
        if ($b['既定のWebサイト'] -eq 'そのまま' -and $r['プロトコル'] -eq 'http' -and $r['ポート'] -eq 80 -and -not $r['ホスト名'] -and -not $r['IPアドレス'] -and $r['サイト名'] -ne 'Default Web Site') { Add-Err $r._at 'Default Web Site とポート80が競合します。既定のWebサイトを「停止」か「削除」にしてください' }
    }
    foreach ($g in ($d['IIS_サイト'] | Group-Object { "$($_['サイト名'])" })) {
        foreach ($n in '物理パス', 'プール名') { if (@($g.Group | ForEach-Object { $_[$n] } | Select-Object -Unique).Count -gt 1) { Add-Err $g.Group[0]._at "$($g.Name): 同じサイトの行で${n}が違います" } }
    }
}

# ---- 生成 ----
function ConvertTo-Literal($v) {
    if ($v -is [bool]) { return $(if ($v) { '$true' } else { '$false' }) }
    if ($v -is [int] -or $v -is [uint32] -or $v -is [uint64]) { return "$v" }
    if ($v -is [array]) {
        $x = @(foreach ($i in $v) { ConvertTo-Literal $i }) -join ', '
        return $(if ($v.Count -eq 1) { "@(, $x)" } else { "@($x)" })
    }
    "'" + [Management.Automation.Language.CodeGeneration]::EscapeSingleQuotedStringContent([string]$v) + "'"
}
function Add-Line([string]$Text = '') { [void]$script:Out.AppendLine($Text) }
function Add-Section([string]$Name) { Add-Line; Add-Line "    Write-SBSection $(ConvertTo-Literal $Name)" }
function Add-Call([string]$Command, [System.Collections.IDictionary]$Params = @{}) {
    $s = "    $Command"
    foreach ($k in $Params.Keys) {
        $v = $Params[$k]
        if ($null -eq $v -or ($v -is [string] -and $v -eq '') -or ($v -is [array] -and $v.Count -eq 0)) { continue }
        $s += $(if ($v -is [bool]) { " -${k}:$(ConvertTo-Literal $v)" } else { " -$k $(ConvertTo-Literal $v)" })
    }
    Add-Line $s
}

function Get-Secrets($d) {
    $b = $d['基本情報']; $s = [ordered]@{}
    $add = { param($k, $u) if ($k) { if ($s.Contains($k)) { if ($s[$k] -notlike "*$u*") { $s[$k] += "、$u" } } else { $s[$k] = $u } } }
    if ($b['構成'] -in 'ドメイン参加', '既存ドメインへのDC追加') { & $add $b['参加用パスワードキー'] "ドメイン参加用 $($b['参加用アカウント'])" }
    if ($b['構成'] -in '新規フォレスト', '既存ドメインへのDC追加') { & $add $b['DSRMパスワードキー'] 'ディレクトリサービス復元モード' }
    foreach ($r in $d['ローカルユーザー']) { & $add $r['パスワードキー'] "ローカルユーザー $($r['ユーザー名'])" }
    foreach ($r in $d['AD_ユーザー']) { & $add $r['パスワードキー'] 'ADユーザーの初期パスワード' }
    foreach ($r in $d['IIS_アプリプール']) { & $add $r['パスワードキー'] "アプリプール実行用 $($r['実行アカウント'])" }
    $s
}

function New-ScriptText($d, [string]$SourceName) {
    $b = $d['基本情報']; $mode = $b['構成']; $name = $b['ホスト名'].ToUpper()
    $isDc = $mode -in '新規フォレスト', '既存ドメインへのDC追加'
    $script:Out = New-Object Text.StringBuilder
    $head = @'
<#
  {NAME} 構築スクリプト（Windows Server 2022 / Windows PowerShell 5.1）
  元のデザインシート: {SOURCE}
  生成日時: {DATE}
  このファイルは自動生成です。変更するときはデザインシートを直して再生成してください。

  確認だけ（変更しない）: powershell -ExecutionPolicy Bypass -File .\Build-{NAME}.ps1 -Mode Check
  適用（変更する）      : powershell -ExecutionPolicy Bypass -File .\Build-{NAME}.ps1 -Mode Apply
  終了コード: 0=すべて一致 1=中断 2=差異や失敗あり 3010=再起動が必要（-NoReboot 指定時）
#>
param(
    [ValidateSet('Check', 'Apply')][string]$Mode = 'Check',
    [switch]$Force,        # 適用前の確認入力を省く
    [switch]$NoReboot,     # 自動で再起動せず、必要になった時点で終了する
    [switch]$Resume,       # 再起動後の自動再開で使う（手動では指定しない）
    [switch]$SkipOsCheck   # Checkのときだけ、対象外のOSでも動かす
)
$ErrorActionPreference = 'Stop'
$ProgressPreference = 'SilentlyContinue'
$SBMode = $Mode

'@
    Add-Line $head.Replace('{NAME}', $name).Replace('{SOURCE}', $SourceName.Replace('#>', '')).Replace('{DATE}', (Get-Date -Format 'yyyy/MM/dd HH:mm'))
    Add-Line ([IO.File]::ReadAllText("$PSScriptRoot\lib\Runtime.ps1"))
    Add-Line '# ===== ここからデザインシートの内容 ====='
    $sec = Get-Secrets $d
    Add-Line '$Secrets = [ordered]@{'
    foreach ($k in $sec.Keys) { Add-Line "    $(ConvertTo-Literal $k) = $(ConvertTo-Literal $sec[$k])" }
    Add-Line '}'
    Add-Line 'try {'
    Add-Line "    Start-SBBuild -Target $(ConvertTo-Literal $name) -Secrets `$Secrets"

    Add-Section 'ネットワークとホスト名'
    Add-Call 'Set-SBTimeZone' ([ordered]@{ Id = $b['タイムゾーン'] })
    foreach ($r in $d['ネットワーク']) {
        $st = $r['IP設定'] -eq '固定'
        Add-Call 'Set-SBNetwork' ([ordered]@{ Adapter = $r['対象アダプター']; NewName = $r['変更後の名前']; Dhcp = -not $st
            Ip = $(if ($st) { $r['IPアドレス'] }); Prefix = $(if ($st) { $r['プレフィックス長'] }); Gateway = $(if ($st) { $r['ゲートウェイ'] })
            Dns = @(@($r['優先DNS'], $r['代替DNS']) | Where-Object { $_ }); Ipv6 = (B $r['IPv6']); RegisterDns = (B $r['DNSに登録']) })
    }
    Add-Call 'Set-SBHostName' @{ Name = $name }
    Add-Call 'Invoke-SBRebootPoint'

    if ($d['ディスク'] -or $b['DVDドライブ文字']) {
        Add-Section 'ディスク'
        if ($b['DVDドライブ文字']) { Add-Call 'Set-SBDvdLetter' @{ Letter = $b['DVDドライブ文字'].ToUpper() } }
        foreach ($r in $d['ディスク']) { Add-Call 'Set-SBDisk' ([ordered]@{ Number = $r['ディスク番号']; Letter = $r['ドライブ文字'].ToUpper(); Label = $r['ボリューム名']; SizeGB = $r['サイズGB']; ClusterKB = [int]$r['クラスターKB'] }) }
    }

    if ($mode -eq 'ワークグループ') { Add-Section 'ワークグループ'; Add-Call 'Set-SBWorkgroup' @{ Name = $b['ワークグループ名'] }; Add-Call 'Invoke-SBRebootPoint' }
    if ($mode -eq 'ドメイン参加') {
        Add-Section 'ドメイン参加'
        Add-Call 'Join-SBDomain' ([ordered]@{ Domain = $b['ドメイン名']; User = $b['参加用アカウント']; PasswordKey = $b['参加用パスワードキー']; OuPath = $b['参加先OU'] })
        Add-Call 'Invoke-SBRebootPoint'
    }

    Add-Section '役割と機能'
    $auto = @()
    if ($isDc) { $auto += 'AD-Domain-Services', 'DNS' }
    if ($d['共有']) { $auto += 'FS-FileServer' }
    if ($d['IIS_サイト'] -or $d['IIS_アプリプール']) { $auto += 'Web-Server' }
    $listed = @($d['役割と機能'] | ForEach-Object { $_['機能名'] })
    foreach ($f in ($auto | Where-Object { $listed -notcontains $_ })) { Add-Call 'Set-SBFeature' ([ordered]@{ Name = $f }) }
    foreach ($r in $d['役割と機能']) {
        $in = $r['状態'] -eq 'インストール'
        Add-Call 'Set-SBFeature' ([ordered]@{ Name = $r['機能名']; Present = $in; Tools = (B $r['管理ツール']); Source = $(if ($in) { $b['機能の代替ソース'] }) })
    }
    Add-Call 'Invoke-SBRebootPoint'

    if ($isDc) {
        Add-Section 'Active Directory'
        $p = [ordered]@{ Domain = $b['ドメイン名'] }
        if ($mode -eq '新規フォレスト') { $cmd = 'New-SBForest'; $p.NetBios = $b['NetBIOS名'].ToUpper() }
        else { $cmd = 'Add-SBDomainController'; $p.User = $b['参加用アカウント']; $p.PasswordKey = $b['参加用パスワードキー']; $p.Site = $b['サイト名'] }
        $p.DsrmKey = $b['DSRMパスワードキー']; $p.DbPath = $b['データベースのパス']; $p.LogPath = $b['ログのパス']; $p.SysvolPath = $b['SYSVOLのパス']
        Add-Call $cmd $p
        Add-Call 'Invoke-SBRebootPoint'
        Add-Call 'Wait-SBActiveDirectory'
        $dn = ($b['ドメイン名'].Split('.') | ForEach-Object { "DC=$_" }) -join ','
        foreach ($r in $d['AD_OU']) {
            $parts = @($r['OUパス'].Split('/') | ForEach-Object { $_.Trim() })
            $parent = ($parts | Select-Object -SkipLast 1) -join '/'
            Add-Call 'Set-SBAdOu' ([ordered]@{ Name = $parts[-1]; Parent = $(if ($parent) { ConvertTo-OuDn $parent $dn } else { $dn }); Description = $r['説明']; Protect = (B $r['削除保護']) })
        }
        $scope = @{ 'グローバル' = 'Global'; 'ドメインローカル' = 'DomainLocal'; 'ユニバーサル' = 'Universal' }
        foreach ($r in $d['AD_グループ']) { Add-Call 'Set-SBAdGroup' ([ordered]@{ Name = $r['グループ名']; Scope = $scope[$r['スコープ']]; Category = $(if ($r['種類'] -eq '配布') { 'Distribution' } else { 'Security' }); Path = (ConvertTo-OuDn $r['OUパス'] $dn); Description = $r['説明'] }) }
        foreach ($r in $d['AD_ユーザー']) {
            Add-Call 'Set-SBAdUser' ([ordered]@{ Sam = $r['ログオン名']; Upn = "$($r['ログオン名'])@$($b['ドメイン名'])"; Surname = $r['姓']; GivenName = $r['名']; DisplayName = $r['表示名']; Path = (ConvertTo-OuDn $r['OUパス'] $dn); Mail = $r['メール']
                PasswordKey = $r['パスワードキー']; ChangeAtLogon = (B $r['初回ログオン時に変更']); NeverExpires = (B $r['パスワード無期限']); Enabled = (B $r['アカウント']) })
        }
        foreach ($r in $d['AD_グループ']) { if ($r['所属先グループ']) { Add-Call 'Add-SBAdMember' ([ordered]@{ Member = $r['グループ名']; Groups = $r['所属先グループ'] }) } }
        foreach ($r in $d['AD_ユーザー']) { if ($r['所属グループ']) { Add-Call 'Add-SBAdMember' ([ordered]@{ Member = $r['ログオン名']; Groups = $r['所属グループ'] }) } }
    }

    if ($b['DNSフォワーダー'] -or $d['DNS_ゾーン'] -or $d['DNS_レコード']) {
        Add-Section 'DNSサーバー'
        if ($b['DNSフォワーダー']) { Add-Call 'Set-SBDnsForwarder' @{ Servers = $b['DNSフォワーダー'] } }
        foreach ($r in $d['DNS_ゾーン']) { Add-Call 'Set-SBDnsZone' ([ordered]@{ Zone = $r._zone; NetworkId = $(if ($r['種類'] -eq '逆引き') { $r['ゾーン'] }); AdIntegrated = $isDc }) }
        foreach ($r in $d['DNS_レコード']) { Add-Call 'Set-SBDnsRecord' ([ordered]@{ Zone = $r['ゾーン']; Name = $r['名前']; Type = $r['種類']; Value = $r._value; Preference = $r._pref }) }
    }

    Add-Section 'OSの設定'
    if ($b['用途']) { Add-Call 'Set-SBDescription' @{ Text = $b['用途'] } }
    $plan = if ($b['電源プラン'] -eq 'バランス') { '381b4222-f694-41f0-9685-ff5bb260df2e' } else { '8c5e7fda-e8bf-4a96-9a85-a6e23a8c635c' }
    Add-Call 'Set-SBPowerPlan' ([ordered]@{ Guid = $plan; Name = $b['電源プラン'] })
    if ($b['NTPサーバー']) { Add-Call 'Set-SBNtp' @{ Servers = $b['NTPサーバー'] } }
    Add-Call 'Set-SBIeEsc' @{ Enabled = (B $b['IEセキュリティ強化']) }
    foreach ($x in @(@('ドメイン', 'Domain'), @('プライベート', 'Private'), @('パブリック', 'Public'))) { Add-Call 'Set-SBFirewallProfile' ([ordered]@{ Name = $x[1]; Enabled = (B $b["ファイアウォール($($x[0]))"]) }) }
    Add-Call 'Set-SBRemoteDesktop' ([ordered]@{ Allow = (B $b['リモートデスクトップ']); Nla = (B $b['ネットワークレベル認証']) })
    $prof = @{ 'ドメイン' = 'Domain'; 'プライベート' = 'Private'; 'パブリック' = 'Public' }
    foreach ($r in $d['ファイアウォール']) {
        Add-Call 'Set-SBFirewallRule' ([ordered]@{ Name = $r['規則名']; Direction = $(if ($r['方向'] -eq '受信') { 'Inbound' } else { 'Outbound' }); Action = $(if ($r['操作'] -eq '許可') { 'Allow' } else { 'Block' }); Protocol = $r['プロトコル']
            Port = $r['ポート']; Remote = $r['リモートアドレス']; Profiles = @(if (@($r['プロファイル']).Count -lt 3) { $r['プロファイル'] | ForEach-Object { $prof[$_] } }); Enabled = (B $r['状態']) })
    }
    foreach ($r in $d['レジストリ']) { Add-Call 'Set-SBRegistry' ([ordered]@{ Key = ($r['キー'] -replace '(?i)^(HKLM|HKEY_LOCAL_MACHINE):?\\', 'HKEY_LOCAL_MACHINE\').TrimEnd('\'); Name = $r['値の名前']; Type = $r['種類']; Data = $r._data }) }
    $start = @{ '自動' = 'Automatic'; '自動(遅延)' = 'AutomaticDelayed'; '手動' = 'Manual'; '無効' = 'Disabled' }
    $state = @{ '実行中' = 'Running'; '停止' = 'Stopped' }
    foreach ($r in $d['サービス']) { Add-Call 'Set-SBService' ([ordered]@{ Name = $r['サービス名']; Startup = $start[$r['スタートアップ']]; State = $state[$r['状態']] }) }

    if ($d['ローカルグループ'] -or $d['ローカルユーザー']) {
        Add-Section 'ローカルユーザーとグループ'
        foreach ($r in $d['ローカルグループ']) { Add-Call 'Set-SBLocalGroup' ([ordered]@{ Name = $r['グループ名']; Description = $r['説明'] }) }
        foreach ($r in $d['ローカルユーザー']) { Add-Call 'Set-SBLocalUser' ([ordered]@{ Name = $r['ユーザー名']; FullName = $r['フルネーム']; Description = $r['説明']; PasswordKey = $r['パスワードキー']; NeverExpires = (B $r['パスワード無期限']); Enabled = (B $r['アカウント']) }) }
        foreach ($r in $d['ローカルユーザー']) { foreach ($g in $r['所属グループ']) { Add-Call 'Add-SBLocalMember' ([ordered]@{ Group = $g; Members = @($r['ユーザー名']) }) } }
        foreach ($r in $d['ローカルグループ']) { if ($r['メンバー']) { Add-Call 'Add-SBLocalMember' ([ordered]@{ Group = $r['グループ名']; Members = $r['メンバー'] }) } }
    }

    if ($d['共有'] -or $d['NTFS権限'] -or $d['IIS_サイト']) {
        Add-Section 'フォルダーと共有'
        $folders = @($d['共有'] | ForEach-Object { $_['パス'] }) + @($d['NTFS権限'] | ForEach-Object { $_['パス'] }) + @($d['IIS_サイト'] | ForEach-Object { $_['物理パス'] })
        foreach ($p in ($folders | Group-Object | ForEach-Object Name | Sort-Object)) { Add-Call 'Set-SBFolder' @{ Path = $p } }
        $right = @{ 'フルコントロール' = 'FullControl'; '変更' = 'Modify'; '読み取りと実行' = 'ReadAndExecute'; '読み取り' = 'Read'; '書き込み' = 'Write' }
        $apply = @{ 'フォルダーと配下すべて' = @('ContainerInherit,ObjectInherit', 'None'); 'このフォルダーのみ' = @('None', 'None'); '配下のみ' = @('ContainerInherit,ObjectInherit', 'InheritOnly') }
        foreach ($g in ($d['NTFS権限'] | Group-Object { $_['パス'] } | Sort-Object Name)) {
            $rules = @(foreach ($r in $g.Group) { , @($r['アカウント'], $right[$r['権限']], $apply[$r['適用先']][0], $apply[$r['適用先']][1], $(if ($r['許可/拒否'] -eq '拒否') { 'Deny' } else { 'Allow' })) })
            Add-Call 'Set-SBNtfs' ([ordered]@{ Path = $g.Name; Protect = ($g.Group[0]['継承'] -eq '切断'); Rules = $rules })
        }
        foreach ($r in $d['共有']) { Add-Call 'Set-SBShare' ([ordered]@{ Name = $r['共有名']; Path = $r['パス']; Description = $r['説明']; Full = $r['フルコントロール']; Change = $r['変更']; Read = $r['読み取り']; Abe = (B $r['アクセスベースの列挙']); Offline = (B $r['オフライン利用']) }) }
    }

    if ($d['IIS_サイト'] -or $d['IIS_アプリプール'] -or $b['既定のWebサイト'] -ne 'そのまま') {
        Add-Section 'IIS'
        if ($b['既定のWebサイト'] -ne 'そのまま') { Add-Call 'Set-SBDefaultSite' @{ Mode = $b['既定のWebサイト'] } }
        foreach ($r in $d['IIS_アプリプール']) {
            Add-Call 'Set-SBAppPool' ([ordered]@{ Name = $r['プール名']; Clr = $(if ($r['.NET CLR'] -ne 'なし') { $r['.NET CLR'] }); Pipeline = $(if ($r['パイプライン'] -eq '統合') { 'Integrated' } else { 'Classic' }); Bit32 = (B $r['32ビット']); StartMode = $r['開始モード']; User = $r['実行アカウント']; PasswordKey = $r['パスワードキー'] })
        }
        foreach ($g in ($d['IIS_サイト'] | Group-Object { $_['サイト名'] })) {
            $bs = @(foreach ($r in $g.Group) { , @($r['プロトコル'], [string]$r['IPアドレス'], $r['ポート'], [string]$r['ホスト名'], [string]$r._thumb) })
            Add-Call 'Set-SBWebsite' ([ordered]@{ Name = $g.Name; Path = $g.Group[0]['物理パス']; Pool = $g.Group[0]['プール名']; Bindings = $bs })
        }
    }
    Add-Line
    Add-Line '    Complete-SBBuild'
    Add-Line '}'
    Add-Line 'catch { Complete-SBBuild -Abort $_.Exception.Message }'
    $script:Out.ToString() -replace "`r?`n", "`r`n"
}

# ---- 実行 ----
$failed = 0
foreach ($p in $Path) {
    $script:Issues = New-Object Collections.ArrayList
    try {
        $file = (Resolve-Path -LiteralPath $p).ProviderPath
        Write-Host "`n■ $(Split-Path $file -Leaf)" -ForegroundColor White
        $d = Read-Design $file
        Test-Design $d
        foreach ($i in ($Issues | Sort-Object { $_.Level -eq '注意' })) { Write-Host "  [$($i.Level)] $($i.Where): $($i.Text)" -ForegroundColor $(if ($i.Level -eq '注意') { 'Yellow' } else { 'Red' }) }
        $errs = @($Issues | Where-Object Level -eq 'エラー').Count
        if ($errs) { Write-Host "  エラーが $errs 件あるため、スクリプトを生成しませんでした。" -ForegroundColor Red; $failed++; continue }

        $text = New-ScriptText $d (Split-Path $file -Leaf)
        $tok = $null; $perr = $null
        [void][Management.Automation.Language.Parser]::ParseInput($text, [ref]$tok, [ref]$perr)
        if ($perr) { throw "生成結果の構文エラー: $($perr[0].Message)（$($perr[0].Extent.StartLineNumber)行目）" }

        $name = $d['基本情報']['ホスト名'].ToUpper()
        $dir = Join-Path $OutDir $name
        New-Item -ItemType Directory -Path $dir -Force | Out-Null
        [IO.File]::WriteAllText("$dir\Build-$name.ps1", $text, (New-Object Text.UTF8Encoding $true))   # 5.1で日本語を読むためBOM付き
        foreach ($x in @(@('1_確認', 'Check'), @('2_適用', 'Apply'))) {
            [IO.File]::WriteAllText("$dir\$($x[0]).cmd", "@echo off`r`npowershell.exe -NoProfile -ExecutionPolicy Bypass -File `"%~dp0Build-$name.ps1`" -Mode $($x[1])`r`npause`r`n", [Text.Encoding]::ASCII)
        }
        Write-Host "  生成しました: $dir" -ForegroundColor Green
    }
    catch { Write-Host "  [エラー] $p : $($_.Exception.Message)" -ForegroundColor Red; $failed++ }
}
exit $(if ($failed) { 1 } else { 0 })
