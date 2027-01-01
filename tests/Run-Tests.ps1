# 自動テスト。管理者権限もWindows Serverも不要。このPCの設定は変えない（HKCUのテスト用キーと一時フォルダーだけを使い、最後に消す）。
$ErrorActionPreference = 'Stop'
$Root = Split-Path $PSScriptRoot
. "$Root\lib\Schema.ps1"; . "$Root\lib\Xlsx.ps1"; . "$Root\tools\Samples.ps1"
$Tmp = Join-Path $env:TEMP "sbtest_$PID"; New-Item -ItemType Directory $Tmp -Force | Out-Null
$script:Pass = 0; $script:Fail = 0
function Assert($Cond, [string]$Name, $Info = '') {
    if ($Cond) { $script:Pass++; Write-Host "  OK  $Name" } else { $script:Fail++; Write-Host "  NG  $Name  $Info" -ForegroundColor Red }
}
Add-Type -AssemblyName System.IO.Compression
function X([string]$s) { [Security.SecurityElement]::Escape($s) }
function Get-ColName([int]$n) { [string][char](64 + $n) }
function New-TestXlsx([string]$File, $Data) {
    # Excelなしで様式と同じ配置のブックを作る
    $fs = [IO.File]::Create($File); $zip = New-Object IO.Compression.ZipArchive($fs, [IO.Compression.ZipArchiveMode]::Create)
    $put = { param($n, $t) $w = New-Object IO.StreamWriter($zip.CreateEntry($n).Open()); $w.Write($t); $w.Dispose() }
    $sheets = ''; $rels = ''; $i = 0
    foreach ($name in $Schema.Keys) {
        $i++; $def = $Schema[$name]; $body = ''
        $row = { param($r, $vals) $c = 0; "<row r=`"$r`">" + (($vals | ForEach-Object { $c++; if ("$_" -ne '') { "<c r=`"$(Get-ColName $c)$r`" t=`"inlineStr`"><is><t>$(X $_)</t></is></c>" } }) -join '') + '</row>' }
        if ($def.Kind -eq 'kv') { $r = 5; foreach ($c in $def.Cols) { $v = $Data[$name][$c.N]; if ($null -eq $v) { $v = $c.Def }; $body += & $row $r @($c.Cat, $c.N, $v); $r++ } }
        else { $body = & $row 4 @($def.Cols.N); $r = 6; foreach ($m in $Data[$name]) { $body += & $row $r @($def.Cols | ForEach-Object { "$($m[$_.N])" }); $r++ } }
        & $put "xl/worksheets/sheet$i.xml" "<worksheet xmlns=`"http://schemas.openxmlformats.org/spreadsheetml/2006/main`"><sheetData>$body</sheetData></worksheet>"
        $sheets += "<sheet name=`"$name`" sheetId=`"$i`" r:id=`"rId$i`"/>"; $rels += "<Relationship Id=`"rId$i`" Target=`"worksheets/sheet$i.xml`"/>"
    }
    & $put 'xl/workbook.xml' "<workbook xmlns=`"http://schemas.openxmlformats.org/spreadsheetml/2006/main`" xmlns:r=`"http://schemas.openxmlformats.org/officeDocument/2006/relationships`"><sheets>$sheets</sheets></workbook>"
    & $put 'xl/_rels/workbook.xml.rels' "<Relationships xmlns=`"http://schemas.openxmlformats.org/package/2006/relationships`">$rels</Relationships>"
    $zip.Dispose(); $fs.Dispose()
}
function Copy-Data($d) { $h = @{}; foreach ($k in $d.Keys) { if ($k -eq '基本情報') { $h[$k] = $d[$k].Clone() } else { $h[$k] = @($d[$k] | ForEach-Object { $_.Clone() }) } }; $h }
function Invoke-Gen([string]$File) {
    $o = & powershell.exe -NoProfile -ExecutionPolicy Bypass -File "$Root\New-BuildScript.ps1" $File -OutDir "$Tmp\out" 2>&1 | Out-String
    [pscustomobject]@{ Code = $LASTEXITCODE; Text = $o }
}

Write-Host '■ Excelで作った記入例からの生成'
foreach ($k in $Samples.Keys) {
    $r = Invoke-Gen "$Root\samples\$k.xlsx"
    Assert ($r.Code -eq 0 -and $r.Text -notmatch 'エラー|注意') $k $r.Text
}

Write-Host '■ 入力の誤りを止める'
$cases = @(
    , @('ホスト名16文字', 'WEB01', { $args[0]['基本情報']['ホスト名'] = 'ABCDEFGHIJKLMNOP' }, '15文字以内')
    , @('必須の空欄', 'WEB01', { $args[0]['基本情報']['構成'] = '' }, '構成: 必須')
    , @('IPの範囲外', 'WEB01', { $args[0]['ネットワーク'][0]['IPアドレス'] = '192.168.10.300' }, 'IPv4アドレスではありません')
    , @('別ネットワークのゲートウェイ', 'WEB01', { $args[0]['ネットワーク'][0]['ゲートウェイ'] = '192.168.11.1' }, '同じネットワークにありません')
    , @('生パスワードの記入', 'WEB01', { $args[0]['ローカルユーザー'][0]['パスワードキー'] = 'P@ssw0rd' }, 'パスワードそのものは書かないで')
    , @('選択肢にない値', 'WEB01', { $args[0]['基本情報']['リモートデスクトップ'] = 'する' }, '選べません')
    , @('DCにローカルユーザー', 'DC01', { $args[0]['ローカルユーザー'] = @(@{ 'ユーザー名' = 'a'; 'パスワードキー' = 'PW_A' }) }, 'ローカルユーザー・グループを使えません')
    , @('メンバーサーバーにAD', 'FS01', { $args[0]['AD_OU'] = @(@{ 'OUパス' = 'x' }) }, 'ドメインコントローラーのときだけ')
    , @('親OUなし', 'DC01', { $args[0]['AD_OU'] = @($args[0]['AD_OU'] | Select-Object -Skip 1) }, '親のOU')
    , @('継承切断で管理者なし', 'FS01', { $args[0]['NTFS権限'] = @($args[0]['NTFS権限'] | Select-Object -Skip 1) }, 'SYSTEM のフルコントロール')
    , @('既定サイトと競合', 'WEB01', { $args[0]['基本情報']['既定のWebサイト'] = 'そのまま' }, '競合')
    , @('存在しないプール', 'WEB01', { $args[0]['IIS_サイト'][0]['プール名'] = 'nai' }, 'IIS_アプリプールにありません')
    , @('DWordの範囲外', 'WEB01', { $args[0]['レジストリ'][0]['データ'] = '4294967296' }, '種類 DWord に合いません')
    , @('ユーザー重複', 'DC01', { $args[0]['AD_ユーザー'][1]['ログオン名'] = 'YAMADA' }, '重複')
    , @('ポート形式', 'WEB01', { $args[0]['ファイアウォール'][0]['ポート'] = '80,443' }, 'ポートの形式')
)
foreach ($c in $cases) {
    $d = Copy-Data $Samples["記入例_$($c[1])"]; & $c[2] $d
    New-TestXlsx "$Tmp\bad.xlsx" $d; $r = Invoke-Gen "$Tmp\bad.xlsx"
    Assert ($r.Code -eq 1 -and ($r.Text -replace '\s', '') -match [regex]::Escape(($c[3] -replace '\s', ''))) $c[0] $r.Text
}

Write-Host '■ 特殊な値の扱い'
$evil = "a'; Write-Host x; ’`$(1)`" ``n"
$d = Copy-Data $Samples['記入例_WEB01']
$d['基本情報']['用途'] = $evil
$d['ネットワーク'][0]['IPアドレス'] = '１９２．１６８．１０．３１'
$d['レジストリ'] += @{ 'キー' = 'HKLM\SOFTWARE\T'; '値の名前' = 'b'; '種類' = 'Binary'; 'データ' = '00 FF' }
$d['レジストリ'] += @{ 'キー' = 'HKLM\SOFTWARE\T'; '値の名前' = 'd'; '種類' = 'DWord'; 'データ' = '0xFFFFFFFF' }
New-TestXlsx "$Tmp\evil.xlsx" $d; $r = Invoke-Gen "$Tmp\evil.xlsx"
Assert ($r.Code -eq 0) '生成できる' $r.Text
$t = $null; $e = $null
$ast = [Management.Automation.Language.Parser]::ParseFile("$Tmp\out\WEB01\Build-WEB01.ps1", [ref]$t, [ref]$e)
$call = $ast.Find({ $args[0] -is [Management.Automation.Language.CommandAst] -and $args[0].GetCommandName() -eq 'Set-SBDescription' }, $true)
Assert ($call.CommandElements.Count -eq 3 -and $call.CommandElements[2].Value -ceq $evil.Trim()) '引用符などがコードとして実行されない' $call.Extent.Text
$src = [IO.File]::ReadAllText("$Tmp\out\WEB01\Build-WEB01.ps1")
Assert ($src.Contains("-Ip '192.168.10.31'")) '全角のIPを半角にそろえる'
Assert ($src.Contains('-Data @(0, 255)') -and $src.Contains('-Data 4294967295')) 'BinaryとDWord最大値'

$x = New-Object Xml.XmlDocument
$x.LoadXml('<si xmlns="http://schemas.openxmlformats.org/spreadsheetml/2006/main"><r><t>営業</t></r><r><t>部</t></r><rPh sb="0" eb="2"><t>エイギョウ</t></rPh></si>')
Assert ((Get-RichText $x.DocumentElement) -eq '営業部') 'Excelのふりがなを読み込まない'

Write-Host '■ 使っているコマンドと引数の存在'
$ast = [Management.Automation.Language.Parser]::ParseFile("$Root\lib\Runtime.ps1", [ref]$t, [ref]$e)
$own = $ast.FindAll({ $args[0] -is [Management.Automation.Language.FunctionDefinitionAst] }, $true).Name
$unknown = @{}; $badp = @()
foreach ($c in $ast.FindAll({ $args[0] -is [Management.Automation.Language.CommandAst] }, $true)) {
    $n = $c.GetCommandName(); if (-not $n -or $own -contains $n -or $n -like '*.exe') { continue }
    $cmd = Get-Command $n -ErrorAction SilentlyContinue
    if (-not $cmd) { $unknown[$n] = 1; continue }
    if ($cmd.CommandType -eq 'Alias') { $cmd = $cmd.ResolvedCommand }
    foreach ($p in ($c.CommandElements | Where-Object { $_ -is [Management.Automation.Language.CommandParameterAst] })) {
        # レジストリ用の動的引数（PropertyTypeなど）は本体の引数として解決できる
        try { [void]$cmd.ResolveParameter($p.ParameterName) } catch { $badp += "$n -$($p.ParameterName)" }
    }
}
Assert (-not $badp) 'このPCにあるコマンドの引数名' ($badp -join ', ')
Write-Host "  --  このPCに無く未確認: $(($unknown.Keys | Sort-Object) -join ', ')" -ForegroundColor DarkYellow

Write-Host '■ 実行部（本物の処理）'
. "$Root\lib\Runtime.ps1"
function Last { $script:SBResults[$script:SBResults.Count - 1] }
function Twice([string]$Name, [scriptblock]$Do) {
    # 確認→適用→再適用 で 差異→変更済→一致 になること
    $s = @(); foreach ($m in 'Check', 'Apply', 'Apply') { $script:SBMode = $m; & $Do; $s += (Last).結果 }
    Assert (($s -join ',') -eq '差異,変更済,一致') $Name "$($s -join ',') $((Last).詳細)"
}
$hk = 'HKEY_CURRENT_USER\Software\SBTest'
try {
    Twice 'レジストリ DWord' { Set-SBRegistry -Key $hk -Name d -Type DWord -Data 4294967295 }
    Twice 'レジストリ QWord' { Set-SBRegistry -Key $hk -Name q -Type QWord -Data 5 }
    Twice 'レジストリ Multi' { Set-SBRegistry -Key $hk -Name m -Type MultiString -Data @('a', 'b') }
    Twice 'レジストリ Multi1件' { Set-SBRegistry -Key $hk -Name m1 -Type MultiString -Data @(, 'a') }
    Twice 'レジストリ Binary' { Set-SBRegistry -Key $hk -Name b -Type Binary -Data @(0, 255) }
    Twice 'レジストリ Expand' { Set-SBRegistry -Key $hk -Name e -Type ExpandString -Data '%TEMP%\x' }
    Twice 'レジストリ 空文字' { Set-SBRegistry -Key $hk -Name s -Type String -Data '' }
    Assert ((Get-Item "Registry::$hk").GetValueNames().Count -eq 7) '既存の値を消さない'
} finally { Remove-Item "Registry::$hk" -Recurse -Force -ErrorAction SilentlyContinue }
$me = [Security.Principal.WindowsIdentity]::GetCurrent().Name
$full = 'ContainerInherit,ObjectInherit'
Twice 'フォルダー作成' { Set-SBFolder "$Tmp\acl [1]" }
Twice 'NTFS 継承切断' { Set-SBNtfs -Path "$Tmp\acl [1]" -Protect:$true -Rules @(@('SYSTEM', 'FullControl', $full, 'None', 'Allow'), @('BUILTIN\Administrators', 'FullControl', $full, 'None', 'Allow'), @($me, 'Modify', $full, 'None', 'Allow')) }
Twice 'NTFS 1行だけ・拒否' { Set-SBNtfs -Path "$Tmp\acl [1]" -Protect:$true -Rules @(, @('Guest', 'Write', 'None', 'None', 'Deny')) }
$SBMode = 'Apply'; Set-SBNtfs -Path "$Tmp\acl [1]" -Protect:$true -Rules @(, @('NoSuchUser_x', 'Read', $full, 'None', 'Allow'))
Assert ((Last).結果 -eq '失敗' -and (Last).詳細 -match 'アカウントが見つかりません') '存在しないアカウントは失敗になる'
Assert ((ConvertTo-SBCidr '192.168.10.0/255.255.255.0') -eq '192.168.10.0/24') 'サブネット表記の変換'

Write-Host '■ 実行部（模擬のコマンド）'
$db = @{ share = @{}; acc = @{}; ad = @{}; site = @{}; }
function ConvertTo-SBSid([string]$a) { if ($a -eq 'nai') { throw 'x' }; "S-$($a.ToLower())" }
function Get-SmbShare($Name, $ErrorAction) { $db.share[$Name] }
function New-SmbShare($Name, $Path, $FolderEnumerationMode, $CachingMode, $FullAccess, $ChangeAccess, $ReadAccess) {
    $db.share[$Name] = [pscustomobject]@{ Path = $Path; Description = ''; FolderEnumerationMode = $FolderEnumerationMode; CachingMode = $CachingMode }
    $db.acc.Clear(); foreach ($a in $FullAccess) { $db.acc[$a] = 'Full' }; foreach ($a in $ChangeAccess) { $db.acc[$a] = 'Change' }; foreach ($a in $ReadAccess) { $db.acc[$a] = 'Read' }
}
function Set-SmbShare($Name, $Description, $FolderEnumerationMode, $CachingMode, [switch]$Force) { $db.share[$Name].Description = $Description; $db.share[$Name].FolderEnumerationMode = $FolderEnumerationMode }
function Get-SmbShareAccess($Name) { foreach ($k in $db.acc.Keys) { [pscustomobject]@{ AccountName = $k; AccessRight = $db.acc[$k]; AccessControlType = 'Allow' } } }
function Grant-SmbShareAccess($Name, $AccountName, $AccessRight, [switch]$Force) { $db.acc[$AccountName] = $AccessRight }
function Revoke-SmbShareAccess($Name, $AccountName, [switch]$Force) { $db.acc.Remove($AccountName) }
$shareCall = { Set-SBShare -Name 's' -Path 'D:\s' -Description '説明' -Full @(, 'Adm') -Change @('G1', 'G2') -Abe:$true -Offline:$false }
Twice '共有 新規' $shareCall
$db.acc['Everyone'] = 'Read'; $db.acc['G1'] = 'Full'
Twice '共有 余分な許可と違う許可を直す' $shareCall
$db.share['s'].Path = 'E:\other'; & $shareCall
Assert ((Last).結果 -eq '失敗') '共有 別パスの同名共有には触れない'

$SBSecrets['PW_A'] = ConvertTo-SecureString 'x' -AsPlainText -Force
function Get-ADUser($LDAPFilter, $Properties) { $db.ad['u'] }
function New-ADUser($Name, $SamAccountName, $Path, $AccountPassword, $ChangePasswordAtLogon, $DisplayName, $UserPrincipalName, $PasswordNeverExpires, $Enabled, $Surname, $GivenName, $EmailAddress) {
    $db.ad['u'] = [pscustomobject]@{ DisplayName = $DisplayName; UserPrincipalName = $UserPrincipalName; PasswordNeverExpires = $PasswordNeverExpires; Enabled = $Enabled; Surname = $Surname; GivenName = $GivenName; EmailAddress = $EmailAddress; DistinguishedName = "CN=$Name,$Path"; ObjectGUID = 1 }
    if ($db.weak) { throw 'パスワードが要件を満たしません' }
}
function Remove-ADUser { param([Parameter(ValueFromPipeline)]$Identity, [switch]$Confirm) process { $db.ad.Remove('u') } }
$userCall = { Set-SBAdUser -Sam 'u' -Upn 'u@x.y' -Surname '山田' -DisplayName '山田 太郎' -Path 'OU=a,DC=x' -PasswordKey 'PW_A' -ChangeAtLogon:$true -NeverExpires:$false -Enabled:$true }
$db.weak = $true; $SBMode = 'Apply'; & $userCall
Assert ((Last).結果 -eq '失敗' -and -not $db.ad['u']) 'AD 弱いパスワードで失敗したとき、作りかけを残さない'
$db.weak = $false
Twice 'AD ユーザー作成' $userCall

function Import-SBIis { }
function Get-Website { $db.site.Values }
function New-Website($Name, $Id, $PhysicalPath, $ApplicationPool, $Port, $IPAddress, $HostHeader, [switch]$Ssl, $SslFlags) {
    $bi = [pscustomobject]@{ protocol = 'http'; bindingInformation = "*:${Port}:$HostHeader"; certificateHash = '' }
    $db.site[$Name] = [pscustomobject]@{ Name = $Name; id = $Id; physicalPath = $PhysicalPath; applicationPool = $ApplicationPool; State = 'Started'; bindings = [pscustomobject]@{ Collection = @($bi) } }
}
function Set-ItemProperty($Path, $Name, $Value) { }
function Get-WebBinding($Name, $Protocol) { $db.site[$Name].bindings.Collection | Where-Object { -not $Protocol -or $_.protocol -eq $Protocol } }
function New-WebBinding($Name, $Protocol, $Port, $IPAddress, $HostHeader, $SslFlags) {
    $n = [pscustomobject]@{ protocol = $Protocol; bindingInformation = "${IPAddress}:${Port}:$HostHeader"; certificateHash = '' }
    $n | Add-Member ScriptMethod AddSslCertificate { param($h, $s) $this.certificateHash = $h }
    $db.site[$Name].bindings.Collection += $n
}
function Remove-WebBinding { }
function Test-Path($Path, $LiteralPath, $PathType) { $true }
Twice 'IIS サイトと複数バインド' { Set-SBWebsite -Name 'w' -Path 'C:\w' -Pool 'p' -Bindings @(@('http', '', 80, '', ''), @('https', '', 443, 'a.b', 'ABC')) }
Remove-Item function:Test-Path, function:Set-ItemProperty

Write-Host '■ 再起動と再開'
$reboot = @'
. "$env:SB_ROOT\lib\Runtime.ps1"
Import-Module ScheduledTasks   # 後から自動で読み込まれると、下の模擬が上書きされる
$SBMode = 'Apply'; $SBRoot = $env:SB_TMP; $SBStamp = 't'; $SBStateFile = "$SBRoot\state.json"; $SBSecretFile = "$SBRoot\secrets.xml"
New-Item -ItemType Directory "$SBRoot\logs" -Force | Out-Null
function Register-ScheduledTask($TaskName, $Action, $Trigger, $Principal, [switch]$Force) { $Action.Arguments | Set-Content "$SBRoot\task.txt" }
function Restart-Computer { 'x' | Set-Content "$SBRoot\restarted.txt" }
$SBSecrets['PW_X'] = ConvertTo-SecureString 'ひみつ!$"' -AsPlainText -Force
Invoke-SBStep '再起動が要る設定' { '差' } { $script:SBRebootNeeded = $true }
Invoke-SBStep '要らない設定' { if (-not $script:done) { '差' } } { $script:done = $true }
Invoke-SBRebootPoint
'ここには来ない' | Set-Content "$SBRoot\bad.txt"
'@
[IO.File]::WriteAllText("$Tmp\reboot.ps1", $reboot, (New-Object Text.UTF8Encoding $true))
$env:SB_ROOT = $Root; $env:SB_TMP = "$Tmp\rb"
$o = powershell.exe -NoProfile -ExecutionPolicy Bypass -File "$Tmp\reboot.ps1" | Out-String
Assert ((Test-Path "$Tmp\rb\restarted.txt") -and -not (Test-Path "$Tmp\rb\bad.txt")) '必要なときだけ再起動し、そこで止まる' $o
Assert ((Get-Content "$Tmp\rb\task.txt" -Raw) -match '-Mode Apply -Resume') '再開タスクの引数'
Add-Type -AssemblyName System.Security
$enc = Import-Clixml "$Tmp\rb\secrets.xml"
$plain = [Text.Encoding]::UTF8.GetString([Security.Cryptography.ProtectedData]::Unprotect([Convert]::FromBase64String($enc['PW_X']), $null, 'LocalMachine'))
Assert ($plain -ceq 'ひみつ!$"' -and (Get-Content "$Tmp\rb\secrets.xml" -Raw) -notmatch 'ひみつ') 'パスワードを暗号化して引き継ぐ'

Write-Host '■ 生成物の確認モードをこのPCで実行（読み取りだけ）'
foreach ($n in 'DC01', 'FS01', 'WEB01') {
    if ($n -eq 'WEB01') { [void](Invoke-Gen "$Root\samples\記入例_WEB01.xlsx") }
    $o = powershell.exe -NoProfile -ExecutionPolicy Bypass -File "$Tmp\out\$n\Build-$n.ps1" -SkipOsCheck | Out-String
    Assert ($LASTEXITCODE -eq 2 -and $o -match '結果: ' -and $o -notmatch '途中で止まりました') "$n を最後まで確認できる" $o
    if ($env:SB_SHOW) { Write-Host $o }
}
$o = powershell.exe -NoProfile -ExecutionPolicy Bypass -File "$Tmp\out\WEB01\Build-WEB01.ps1" -Mode Apply -Force | Out-String
Assert ($LASTEXITCODE -eq 1 -and $o -match '中止') 'Server 2022以外では適用を拒否する' $o

[IO.Directory]::Delete("\\?\$Tmp", $true)
Write-Host "`n合格 $Pass / 不合格 $Fail" -ForegroundColor $(if ($Fail) { 'Red' } else { 'Green' })
exit $Fail
