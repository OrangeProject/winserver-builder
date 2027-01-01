#region 実行基盤 ------------------------------------------------------------
# 各設定は「Test＝設計との差分を文字列で返す（空なら一致）」「Set＝設計に合わせる」の組で書く。
# 何度実行しても、差分のある項目だけを変更する。
$SBTaskName = 'ServerBuild-Resume'
$SBMaxReboot = 8
$script:SBResults = New-Object Collections.ArrayList
$script:SBSecrets = @{}
$script:SBRebootNeeded = $false
$script:SBNewDisks = @()

function Write-SBLine([string]$Status, [string]$Title, [string]$Detail = '') {
    $color = @{ '一致' = 'Gray'; '変更済' = 'Green'; '差異' = 'Yellow'; '再起動待ち' = 'Cyan'; '確認不可' = 'DarkYellow'; '失敗' = 'Red' }[$Status]
    Write-Host ("[{0}] {1}{2}" -f $Status, $Title, $(if ($Detail) { " … $Detail" })) -ForegroundColor $color
    [void]$script:SBResults.Add([pscustomobject]@{ 時刻 = (Get-Date -Format 'yyyy/MM/dd HH:mm:ss'); 結果 = $Status; 項目 = $Title; 詳細 = $Detail })
}

function Invoke-SBStep {
    param([string]$SBTitle, [scriptblock]$SBTest, [scriptblock]$SBSet, [switch]$SBCritical)
    try { $SBDiff = @(& $SBTest | Where-Object { $_ }) }
    catch {
        if ($SBMode -eq 'Check') { Write-SBLine '確認不可' $SBTitle $_.Exception.Message; return }
        Write-SBLine '失敗' $SBTitle "確認中: $($_.Exception.Message)"
        if ($SBCritical) { throw "中断: $SBTitle" }
        return
    }
    if (-not $SBDiff) { Write-SBLine '一致' $SBTitle; return }
    $SBText = $SBDiff -join ' / '
    if ($SBMode -eq 'Check') { Write-SBLine '差異' $SBTitle $SBText; return }
    try {
        $SBBefore = $script:SBRebootNeeded
        $script:SBRebootNeeded = $false
        & $SBSet | Out-Null
        $SBThis = $script:SBRebootNeeded
        $script:SBRebootNeeded = $SBBefore -or $SBThis
        if ($SBThis) { Write-SBLine '再起動待ち' $SBTitle $SBText; return }
        $SBRemain = @(& $SBTest | Where-Object { $_ })
        if ($SBRemain) { throw "変更後も設計と違います: $($SBRemain -join ' / ')" }
        Write-SBLine '変更済' $SBTitle $SBText
    }
    catch {
        $script:SBRebootNeeded = $SBBefore -or $script:SBRebootNeeded
        Write-SBLine '失敗' $SBTitle $_.Exception.Message
        if ($SBCritical) { throw "中断: $SBTitle" }
    }
}

function Compare-SB([string]$Name, $Now, $Want) {
    if ("$Now" -ne "$Want") { "${Name}: 現在=$(if ("$Now" -eq '') { '(なし)' } else { $Now }), 設計=$Want" }
}

function Test-SBAdmin {
    (New-Object Security.Principal.WindowsPrincipal([Security.Principal.WindowsIdentity]::GetCurrent())).IsInRole([Security.Principal.WindowsBuiltInRole]::Administrator)
}

function Protect-SBFolder([string]$Path) {
    # 再開時にSYSTEMで実行するファイルを置くため、管理者以外が書き込めないようにする
    New-Item -ItemType Directory -Path $Path -Force | Out-Null
    $acl = New-Object Security.AccessControl.DirectorySecurity
    $acl.SetAccessRuleProtection($true, $false)
    $acl.SetOwner((New-Object Security.Principal.SecurityIdentifier 'S-1-5-32-544'))
    foreach ($sid in 'S-1-5-32-544', 'S-1-5-18') {
        $acl.AddAccessRule((New-Object Security.AccessControl.FileSystemAccessRule((New-Object Security.Principal.SecurityIdentifier $sid), 'FullControl', 'ContainerInherit,ObjectInherit', 'None', 'Allow')))
    }
    (Get-Item -LiteralPath $Path).SetAccessControl($acl)
}

function Start-SBBuild {
    param([string]$Target, [System.Collections.IDictionary]$Secrets)
    $admin = Test-SBAdmin
    $os = Get-CimInstance Win32_OperatingSystem
    $is2022 = $os.BuildNumber -eq '20348' -and $os.ProductType -ne 1
    if (-not $is2022) {
        if ($SBMode -eq 'Apply' -or -not $SkipOsCheck) { throw "Windows Server 2022 ではないため中止しました（$($os.Caption)）" }
        Write-Warning "対象外のOSで確認だけを行います: $($os.Caption)"
    }
    if (-not $admin) {
        if ($SBMode -eq 'Apply') { throw '管理者として実行してください' }
        Write-Warning '管理者ではないため、確認できない項目があります'
    }
    $script:SBRoot = if ($admin) { "$env:ProgramData\ServerBuild" } else { "$env:TEMP\ServerBuild" }
    if ($admin) { Protect-SBFolder $SBRoot }
    New-Item -ItemType Directory -Path "$SBRoot\logs" -Force | Out-Null
    $script:SBStateFile = "$SBRoot\state.json"
    $script:SBSecretFile = "$SBRoot\secrets.xml"
    $script:SBStamp = Get-Date -Format 'yyyyMMdd_HHmmss'
    try { Start-Transcript -Path "$SBRoot\logs\${SBStamp}_$SBMode.log" | Out-Null } catch { }
    Write-Host "対象: $Target ／ 現在のホスト名: $env:COMPUTERNAME ／ モード: $SBMode$(if ($Resume) { '（再起動後の再開）' })"
    if ($SBMode -ne 'Apply') { return }

    if (-not $Resume) {
        if (-not $Force) {
            Write-Host "このサーバー（$env:COMPUTERNAME）を $Target として構築します。必要に応じて自動で再起動します。" -ForegroundColor Yellow
            if ((Read-Host "続けるには設計上のホスト名「$Target」を入力してください") -ne $Target) { throw '入力が一致しないため中止しました' }
        }
        Remove-Item -LiteralPath $SBStateFile, $SBSecretFile -Force -ErrorAction SilentlyContinue
        foreach ($k in $Secrets.Keys) { $script:SBSecrets[$k] = Read-SBSecret $k $Secrets[$k] }
    }
    elseif ($Secrets.Count) {
        if (-not (Test-Path -LiteralPath $SBSecretFile)) { throw '保存したパスワードがありません。手動で適用をやり直してください' }
        Add-Type -AssemblyName System.Security
        $saved = Import-Clixml -LiteralPath $SBSecretFile
        foreach ($k in $saved.Keys) {
            $plain = [Text.Encoding]::UTF8.GetString([Security.Cryptography.ProtectedData]::Unprotect([Convert]::FromBase64String($saved[$k]), $null, 'LocalMachine'))
            $script:SBSecrets[$k] = ConvertTo-SecureString $plain -AsPlainText -Force
        }
    }
}

function Read-SBSecret([string]$Key, [string]$Use) {
    while ($true) {
        $a = Read-Host "パスワード入力 $Key（$Use）" -AsSecureString
        $b = Read-Host '  確認のためもう一度' -AsSecureString
        $pa = ConvertFrom-SBSecret $a
        if ($pa -and $pa -ceq (ConvertFrom-SBSecret $b)) { return $a }
        Write-Warning '空欄、または2回の入力が一致しません'
    }
}

function ConvertFrom-SBSecret([securestring]$Secret) { (New-Object Net.NetworkCredential('', $Secret)).Password }

function Get-SBSecret([string]$Key) {
    if (-not $script:SBSecrets.ContainsKey($Key)) { throw "パスワードキー $Key が入力されていません" }
    $script:SBSecrets[$Key]
}

function New-SBCredential([string]$User, [string]$Key) { New-Object pscredential($User, (Get-SBSecret $Key)) }

function Invoke-SBRebootPoint {
    if ($SBMode -ne 'Apply' -or -not $script:SBRebootNeeded) { return }
    if ($NoReboot) {
        Write-Host '再起動が必要です。再起動後に、もう一度「適用」を実行してください。' -ForegroundColor Cyan
        Save-SBResult; Clear-SBResume
        try { Stop-Transcript | Out-Null } catch { }
        exit 3010
    }
    $count = 0
    if (Test-Path -LiteralPath $SBStateFile) { $count = [int](Get-Content -LiteralPath $SBStateFile -Raw | ConvertFrom-Json).Reboots }
    if ($count -ge $SBMaxReboot) { throw "再起動が $SBMaxReboot 回を超えました。ログを確認してください" }
    @{ Reboots = $count + 1 } | ConvertTo-Json | Set-Content -LiteralPath $SBStateFile -Encoding UTF8

    Add-Type -AssemblyName System.Security
    $enc = @{}
    foreach ($k in $script:SBSecrets.Keys) {
        $bytes = [Text.Encoding]::UTF8.GetBytes((ConvertFrom-SBSecret $script:SBSecrets[$k]))
        $enc[$k] = [Convert]::ToBase64String([Security.Cryptography.ProtectedData]::Protect($bytes, $null, 'LocalMachine'))
    }
    $enc | Export-Clixml -LiteralPath $SBSecretFile

    $copy = "$SBRoot\Build.ps1"
    if ($PSCommandPath -ne $copy) { Copy-Item -LiteralPath $PSCommandPath -Destination $copy -Force }
    $action = New-ScheduledTaskAction -Execute "$env:SystemRoot\System32\WindowsPowerShell\v1.0\powershell.exe" -Argument "-NoProfile -ExecutionPolicy Bypass -File `"$copy`" -Mode Apply -Resume"
    $trigger = New-ScheduledTaskTrigger -AtStartup
    $trigger.Delay = 'PT30S'
    $principal = New-ScheduledTaskPrincipal -UserId 'S-1-5-18' -LogonType ServiceAccount -RunLevel Highest
    Register-ScheduledTask -TaskName $SBTaskName -Action $action -Trigger $trigger -Principal $principal -Force | Out-Null
    Save-SBResult
    Write-Host "再起動して自動で続行します。経過は $SBRoot\logs で確認できます。" -ForegroundColor Cyan
    try { Stop-Transcript | Out-Null } catch { }
    Restart-Computer -Force
    exit 0
}

function Save-SBResult {
    $script:SBResults | Export-Csv -LiteralPath "$SBRoot\logs\${SBStamp}_$SBMode.csv" -NoTypeInformation -Encoding UTF8
}

function Clear-SBResume {
    Remove-Item -LiteralPath $SBSecretFile, $SBStateFile -Force -ErrorAction SilentlyContinue
    if (Get-ScheduledTask -TaskName $SBTaskName -ErrorAction SilentlyContinue) { Unregister-ScheduledTask -TaskName $SBTaskName -Confirm:$false }
}

function Complete-SBBuild([string]$Abort) {
    if (-not $script:SBRoot -or -not $script:SBStamp) { Write-Host "中止: $Abort" -ForegroundColor Red; exit 1 }
    if ($SBMode -eq 'Apply') { Clear-SBResume }
    Save-SBResult
    $sum = ($script:SBResults | Group-Object 結果 | ForEach-Object { "$($_.Name) $($_.Count)" }) -join '、'
    $bad = @($script:SBResults | Where-Object { $_.結果 -in '失敗', '差異', '確認不可' }).Count
    Write-Host ''
    if ($Abort) { Write-Host "途中で止まりました: $Abort" -ForegroundColor Red }
    Write-Host "結果: $sum" -ForegroundColor $(if ($bad -or $Abort) { 'Yellow' } else { 'Green' })
    Write-Host "詳細: $SBRoot\logs\${SBStamp}_$SBMode.csv"
    try { Stop-Transcript | Out-Null } catch { }
    exit $(if ($Abort) { 1 } elseif ($bad) { 2 } else { 0 })
}

function ConvertTo-SBSid([string]$Account) {
    if ($Account -match '^S-1-[\d-]+$') { return $Account }
    try { (New-Object Security.Principal.NTAccount $Account).Translate([Security.Principal.SecurityIdentifier]).Value }
    catch { throw "アカウントが見つかりません: $Account" }
}

function Write-SBSection([string]$Name) { Write-Host "`n== $Name ==" -ForegroundColor White }
#endregion

#region OSの基本設定 --------------------------------------------------------
function Set-SBRegistry {
    param([string]$Key, [string]$Name, [string]$Type, $Data, [string]$Title)
    if (-not $Title) { $Title = "レジストリ $Key\$Name" }
    $regPath = "Registry::$Key"
    $want = switch ($Type) {
        'DWord' { [BitConverter]::ToInt32([BitConverter]::GetBytes([uint32]$Data), 0) }
        'QWord' { [BitConverter]::ToInt64([BitConverter]::GetBytes([uint64]$Data), 0) }
        'MultiString' { , [string[]]@($Data) }
        'Binary' { , [byte[]]@($Data) }
        default { [string]$Data }
    }
    Invoke-SBStep $Title {
        $item = Get-Item -LiteralPath $regPath -ErrorAction SilentlyContinue
        if (-not $item -or $item.GetValueNames() -notcontains $Name) { return '値なし' }
        Compare-SB '種類' $item.GetValueKind($Name) $Type
        $now = $item.GetValue($Name, $null, 'DoNotExpandEnvironmentNames')
        if ((@($now) -join '|') -cne (@($want) -join '|')) { "現在=$(@($now) -join ';'), 設計=$(@($want) -join ';')" }
    } {
        if (-not (Test-Path -LiteralPath $regPath)) { New-Item -Path $regPath -Force }
        New-ItemProperty -LiteralPath $regPath -Name $Name -PropertyType $Type -Value $want -Force
    }
}

function Set-SBTimeZone([string]$Id) {
    Invoke-SBStep 'タイムゾーン' { Compare-SB 'ID' (Get-TimeZone).Id $Id } { Set-TimeZone -Id $Id }
}

function Set-SBDescription([string]$Text) {
    Set-SBRegistry -Title 'コンピューターの説明' -Key 'HKEY_LOCAL_MACHINE\SYSTEM\CurrentControlSet\Services\LanmanServer\Parameters' -Name 'srvcomment' -Type String -Data $Text
}

function Set-SBPowerPlan([string]$Guid, [string]$Name) {
    Invoke-SBStep "電源プラン $Name" {
        if ("$(powercfg.exe /getactivescheme)" -notmatch $Guid) { '別のプランが有効' }
    } { powercfg.exe /setactive $Guid }
}

function Set-SBNtp([string[]]$Servers) {
    $peers = ($Servers | ForEach-Object { "$_,0x8" }) -join ' '
    $key = 'HKLM:\SYSTEM\CurrentControlSet\Services\W32Time\Parameters'
    Invoke-SBStep 'NTPサーバー' {
        $p = Get-ItemProperty $key
        Compare-SB '同期元' $p.NtpServer $peers
        Compare-SB '方式' $p.Type 'NTP'
        $s = Get-Service W32Time
        Compare-SB '状態' $s.Status 'Running'
        Compare-SB '起動' $s.StartType 'Automatic'
    } {
        Set-Service W32Time -StartupType Automatic
        Start-Service W32Time
        $out = w32tm.exe /config "/manualpeerlist:$peers" /syncfromflags:manual /update
        if ($LASTEXITCODE) { throw "w32tm: $out" }
    }
}

function Set-SBDvdLetter([string]$Letter) {
    Invoke-SBStep "DVDドライブ文字 ${Letter}:" {
        $dvd = Get-CimInstance Win32_Volume -Filter 'DriveType=5' | Where-Object DriveLetter | Select-Object -First 1
        if ($dvd) { Compare-SB '文字' $dvd.DriveLetter "${Letter}:" }
    } {
        Get-CimInstance Win32_Volume -Filter 'DriveType=5' | Where-Object DriveLetter | Select-Object -First 1 |
            Set-CimInstance -Property @{ DriveLetter = "${Letter}:" }
    }
}

function Set-SBDisk {
    param([int]$Number, [string]$Letter, [string]$Label, [int]$SizeGB, [int]$ClusterKB)
    Invoke-SBStep "ディスク$Number → ${Letter}:" -SBCritical {
        $v = Get-Volume -DriveLetter $Letter -ErrorAction SilentlyContinue
        if (-not $v) { return 'ボリュームなし' }
        Compare-SB '種類' $v.DriveType 'Fixed'
        Compare-SB '形式' $v.FileSystem 'NTFS'
        if ($Label) { Compare-SB 'ボリューム名' $v.FileSystemLabel $Label }
    } {
        $v = Get-Volume -DriveLetter $Letter -ErrorAction SilentlyContinue
        if ($v -and $v.DriveType -eq 'Fixed' -and $v.FileSystem -eq 'NTFS') { Set-Volume -DriveLetter $Letter -NewFileSystemLabel $Label; return }
        if ($v) { throw "${Letter}: は使用中です（$($v.DriveType)）。DVDなら基本情報の「DVDドライブ文字」で移してください" }
        $d = Get-Disk -Number $Number
        if ($d.PartitionStyle -ne 'RAW' -and $script:SBNewDisks -notcontains $Number) { throw "ディスク$Number は初期化済みです。既存データを守るため変更しません" }
        if ($d.IsOffline) { Set-Disk -Number $Number -IsOffline $false }
        if ($d.IsReadOnly) { Set-Disk -Number $Number -IsReadOnly $false }
        if ($d.PartitionStyle -eq 'RAW') { Initialize-Disk -Number $Number -PartitionStyle GPT; $script:SBNewDisks += $Number }
        $size = if ($SizeGB) { @{ Size = [uint64]$SizeGB * 1GB } } else { @{ UseMaximumSize = $true } }
        New-Partition -DiskNumber $Number -DriveLetter $Letter @size | Out-Null
        $fmt = @{ DriveLetter = $Letter; FileSystem = 'NTFS'; AllocationUnitSize = $ClusterKB * 1KB; Confirm = $false }
        if ($Label) { $fmt.NewFileSystemLabel = $Label }
        Format-Volume @fmt
    }
}

function Find-SBAdapter([string]$Match, [string]$NewName) {
    $mac = ($Match -replace '[-:.]', '').ToUpper()
    if ($mac -match '^[0-9A-F]{12}$') { $a = Get-NetAdapter | Where-Object { ($_.MacAddress -replace '-', '') -eq $mac } }
    else {
        $a = Get-NetAdapter | Where-Object Name -eq $Match
        if (-not $a -and $NewName) { $a = Get-NetAdapter | Where-Object Name -eq $NewName }
    }
    if (@($a).Count -ne 1) { throw "アダプター「$Match」を特定できません。候補: $((Get-NetAdapter).Name -join ', ')" }
    $a
}

function Set-SBNetwork {
    param([string]$Adapter, [string]$NewName, [bool]$Dhcp, [string]$Ip, [int]$Prefix, [string]$Gateway, [string[]]$Dns = @(), [bool]$Ipv6, [bool]$RegisterDns)
    Invoke-SBStep "ネットワーク $Adapter" -SBCritical {
        $a = Find-SBAdapter $Adapter $NewName
        if ($NewName) { Compare-SB '名前' $a.Name $NewName }
        Compare-SB 'IPv6' (Get-NetAdapterBinding -Name $a.Name -ComponentID ms_tcpip6).Enabled $Ipv6
        Compare-SB 'DHCP' (Get-NetIPInterface -InterfaceIndex $a.ifIndex -AddressFamily IPv4).Dhcp $(if ($Dhcp) { 'Enabled' } else { 'Disabled' })
        if (-not $Dhcp) {
            $now = Get-NetIPAddress -InterfaceIndex $a.ifIndex -AddressFamily IPv4 -ErrorAction SilentlyContinue
            Compare-SB 'IP' (($now | ForEach-Object { "$($_.IPAddress)/$($_.PrefixLength)" }) -join ';') "$Ip/$Prefix"
            $gw = Get-NetRoute -InterfaceIndex $a.ifIndex -DestinationPrefix '0.0.0.0/0' -ErrorAction SilentlyContinue
            Compare-SB 'ゲートウェイ' ($gw.NextHop -join ';') $Gateway
        }
        if ($Dns) { Compare-SB 'DNS' ((Get-DnsClientServerAddress -InterfaceIndex $a.ifIndex -AddressFamily IPv4).ServerAddresses -join ';') ($Dns -join ';') }
        Compare-SB 'DNS登録' (Get-DnsClient -InterfaceIndex $a.ifIndex).RegisterThisConnectionsAddress $RegisterDns
    } {
        $a = Find-SBAdapter $Adapter $NewName
        $i = $a.ifIndex
        if ($NewName -and $a.Name -ne $NewName) { Rename-NetAdapter -Name $a.Name -NewName $NewName; $a = Get-NetAdapter -InterfaceIndex $i }
        Set-NetAdapterBinding -Name $a.Name -ComponentID ms_tcpip6 -Enabled $Ipv6
        if ($Dhcp) {
            Remove-NetRoute -InterfaceIndex $i -DestinationPrefix '0.0.0.0/0' -Confirm:$false -ErrorAction SilentlyContinue
            Set-NetIPInterface -InterfaceIndex $i -AddressFamily IPv4 -Dhcp Enabled
        }
        else {
            $addr = @(Get-NetIPAddress -InterfaceIndex $i -AddressFamily IPv4 -ErrorAction SilentlyContinue)
            $gwNow = (Get-NetRoute -InterfaceIndex $i -DestinationPrefix '0.0.0.0/0' -ErrorAction SilentlyContinue).NextHop -join ';'
            $isDhcp = (Get-NetIPInterface -InterfaceIndex $i -AddressFamily IPv4).Dhcp -eq 'Enabled'
            # アドレスが設計どおりなら触らず、接続を切らない
            if ($isDhcp -or $gwNow -ne $Gateway -or (($addr | ForEach-Object { "$($_.IPAddress)/$($_.PrefixLength)" }) -join ';') -ne "$Ip/$Prefix") {
                Set-NetIPInterface -InterfaceIndex $i -AddressFamily IPv4 -Dhcp Disabled
                Remove-NetRoute -InterfaceIndex $i -DestinationPrefix '0.0.0.0/0' -Confirm:$false -ErrorAction SilentlyContinue
                Remove-NetIPAddress -InterfaceIndex $i -AddressFamily IPv4 -Confirm:$false -ErrorAction SilentlyContinue
                $new = @{ InterfaceIndex = $i; AddressFamily = 'IPv4'; IPAddress = $Ip; PrefixLength = $Prefix }
                if ($Gateway) { $new.DefaultGateway = $Gateway }
                New-NetIPAddress @new | Out-Null
                for ($n = 0; $n -lt 15; $n++) {
                    $state = (Get-NetIPAddress -InterfaceIndex $i -IPAddress $Ip -PolicyStore ActiveStore).AddressState
                    if ($state -eq 'Duplicate') { throw "IPアドレス $Ip は他の機器と重複しています" }
                    if ($state -eq 'Preferred') { break }
                    Start-Sleep 1
                }
            }
        }
        if ($Dns) { Set-DnsClientServerAddress -InterfaceIndex $i -ServerAddresses $Dns }
        Set-DnsClient -InterfaceIndex $i -RegisterThisConnectionsAddress $RegisterDns
    }
}

function Set-SBHostName([string]$Name) {
    Invoke-SBStep "ホスト名 $Name" -SBCritical { Compare-SB '名前' $env:COMPUTERNAME $Name } {
        Rename-Computer -NewName $Name -Force -WarningAction SilentlyContinue
        $script:SBRebootNeeded = $true
    }
}

function Set-SBWorkgroup([string]$Name) {
    Invoke-SBStep "ワークグループ $Name" -SBCritical {
        $c = Get-CimInstance Win32_ComputerSystem
        if ($c.PartOfDomain) { "ドメイン $($c.Domain) に参加中" } else { Compare-SB '名前' $c.Workgroup $Name }
    } {
        if ((Get-CimInstance Win32_ComputerSystem).PartOfDomain) { throw 'ドメイン参加中です。自動では離脱しません' }
        Add-Computer -WorkgroupName $Name -WarningAction SilentlyContinue
        $script:SBRebootNeeded = $true
    }
}

function Join-SBDomain {
    param([string]$Domain, [string]$User, [string]$PasswordKey, [string]$OuPath)
    Invoke-SBStep "ドメイン参加 $Domain" -SBCritical {
        $c = Get-CimInstance Win32_ComputerSystem
        Compare-SB 'ドメイン' $(if ($c.PartOfDomain) { $c.Domain } else { '(未参加)' }) $Domain
    } {
        if ((Get-CimInstance Win32_ComputerSystem).PartOfDomain) { throw '別のドメインに参加中です。自動では離脱しません' }
        $p = @{ DomainName = $Domain; Credential = (New-SBCredential $User $PasswordKey); Force = $true; WarningAction = 'SilentlyContinue' }
        if ($OuPath) { $p.OUPath = $OuPath }
        Add-Computer @p
        $script:SBRebootNeeded = $true
    }
}

function Set-SBFeature {
    param([string]$Name, [bool]$Present = $true, [bool]$Tools = $true, [string]$Source)
    Invoke-SBStep "機能 $Name" {
        $f = Get-WindowsFeature -Name $Name
        if (-not $f) { throw "機能名が正しくありません: $Name" }
        Compare-SB '状態' $f.InstallState $(if ($Present) { 'Installed' } elseif ($f.InstallState -eq 'Removed') { 'Removed' } else { 'Available' })
    } {
        if ($Present) {
            $p = @{ Name = $Name; IncludeManagementTools = $Tools }
            if ($Source) { $p.Source = $Source }
            $r = Install-WindowsFeature @p
        }
        else { $r = Uninstall-WindowsFeature -Name $Name }
        if (-not $r.Success) { throw "処理に失敗しました（$($r.ExitCode)）" }
        if ($r.RestartNeeded -ne 'No') { $script:SBRebootNeeded = $true }
    }
}

function Set-SBFirewallProfile([string]$Name, [bool]$Enabled) {
    Invoke-SBStep "ファイアウォール プロファイル $Name" {
        Compare-SB '有効' (Get-NetFirewallProfile -Name $Name).Enabled $Enabled
    } { Set-NetFirewallProfile -Name $Name -Enabled $(if ($Enabled) { 'True' } else { 'False' }) }
}

function ConvertTo-SBCidr([string]$Address) {
    if ($Address -match '^([\d.]+)/(\d+\.\d+\.\d+\.\d+)$') {
        $bits = ([Net.IPAddress]::Parse($Matches[2]).GetAddressBytes() | ForEach-Object { [Convert]::ToString($_, 2) }) -join ''
        $Address = "$($Matches[1])/$(($bits -replace '0', '').Length)"
    }
    $Address -replace '/32$', ''
}

function Set-SBFirewallRule {
    param([string]$Name, [string]$Direction, [string]$Action, [string]$Protocol, [string[]]$Port = @(), [string[]]$Remote = @(), [string[]]$Profiles = @(), [bool]$Enabled)
    $id = "ServerBuild-$Name"
    $join = { param($v) (@($v) | Sort-Object) -join ';' }
    Invoke-SBStep "ファイアウォール規則 $Name" {
        $r = Get-NetFirewallRule -Name $id -ErrorAction SilentlyContinue
        if (-not $r) { return '規則なし' }
        Compare-SB '方向' $r.Direction $Direction
        Compare-SB '操作' $r.Action $Action
        Compare-SB '有効' $r.Enabled $Enabled
        Compare-SB 'プロファイル' (& $join ("$($r.Profile)" -split ',\s*')) (& $join $(if ($Profiles) { $Profiles } else { 'Any' }))
        $pf = $r | Get-NetFirewallPortFilter
        Compare-SB 'プロトコル' $pf.Protocol $Protocol
        if ($Protocol -in 'TCP', 'UDP') { Compare-SB 'ポート' (& $join $(if ($Direction -eq 'Inbound') { $pf.LocalPort } else { $pf.RemotePort })) (& $join $(if ($Port) { $Port } else { 'Any' })) }
        $ra = @(($r | Get-NetFirewallAddressFilter).RemoteAddress | ForEach-Object { ConvertTo-SBCidr $_ })
        Compare-SB 'リモート' (& $join $ra) (& $join $(if ($Remote) { $Remote | ForEach-Object { ConvertTo-SBCidr $_ } } else { 'Any' }))
    } {
        Get-NetFirewallRule -Name $id -ErrorAction SilentlyContinue | Remove-NetFirewallRule
        $p = @{ Name = $id; DisplayName = $Name; Direction = $Direction; Action = $Action; Protocol = $Protocol; Enabled = $(if ($Enabled) { 'True' } else { 'False' }) }
        if ($Port) { if ($Direction -eq 'Inbound') { $p.LocalPort = $Port } else { $p.RemotePort = $Port } }
        if ($Remote) { $p.RemoteAddress = $Remote }
        if ($Profiles) { $p.Profile = $Profiles }
        New-NetFirewallRule @p
    }
}

function Set-SBRemoteDesktop([bool]$Allow, [bool]$Nla) {
    $ts = 'HKEY_LOCAL_MACHINE\SYSTEM\CurrentControlSet\Control\Terminal Server'
    Set-SBRegistry -Title 'リモートデスクトップ' -Key $ts -Name fDenyTSConnections -Type DWord -Data ([int](-not $Allow))
    Set-SBRegistry -Title 'リモートデスクトップのネットワークレベル認証' -Key "$ts\WinStations\RDP-Tcp" -Name UserAuthentication -Type DWord -Data ([int]$Nla)
    Invoke-SBStep 'リモートデスクトップのファイアウォール規則' {
        $rules = Get-NetFirewallRule -Group '@FirewallAPI.dll,-28752'
        if (@($rules | Where-Object { "$($_.Enabled)" -ne "$Allow" })) { "設計=$(if ($Allow) { '有効' } else { '無効' })" }
    } { Set-NetFirewallRule -Group '@FirewallAPI.dll,-28752' -Enabled $(if ($Allow) { 'True' } else { 'False' }) }
}

function Set-SBIeEsc([bool]$Enabled) {
    $base = 'HKEY_LOCAL_MACHINE\SOFTWARE\Microsoft\Active Setup\Installed Components'
    Set-SBRegistry -Title 'IEセキュリティ強化(管理者)' -Key "$base\{A509B1A7-37EF-4b3f-8CFC-4F3A74704073}" -Name IsInstalled -Type DWord -Data ([int]$Enabled)
    Set-SBRegistry -Title 'IEセキュリティ強化(ユーザー)' -Key "$base\{A509B1A8-37EF-4b3f-8CFC-4F3A74704073}" -Name IsInstalled -Type DWord -Data ([int]$Enabled)
}

function Set-SBService {
    param([string]$Name, [string]$Startup, [string]$State)
    Invoke-SBStep "サービス $Name" {
        $s = Get-Service -Name $Name
        $delayed = (Get-ItemProperty -LiteralPath "HKLM:\SYSTEM\CurrentControlSet\Services\$Name").DelayedAutostart -eq 1
        Compare-SB '起動' $(if ($s.StartType -eq 'Automatic' -and $delayed) { 'AutomaticDelayed' } else { $s.StartType }) $Startup
        if ($State) { Compare-SB '状態' $s.Status $State }
    } {
        $sc = @{ Automatic = 'auto'; AutomaticDelayed = 'delayed-auto'; Manual = 'demand'; Disabled = 'disabled' }[$Startup]
        $out = sc.exe config $Name start= $sc
        if ($LASTEXITCODE) { throw "sc.exe: $out" }
        if ($State -eq 'Running') { Start-Service -Name $Name }
        if ($State -eq 'Stopped') { Stop-Service -Name $Name -Force }
    }
}

function Add-SBLocalMember([string]$Group, [string[]]$Members) {
    foreach ($m in $Members) {
        Invoke-SBStep "ローカルグループ $Group ← $m" {
            $sid = ConvertTo-SBSid $m
            $g = [ADSI]"WinNT://$env:COMPUTERNAME/$Group,group"
            $now = @($g.psbase.Invoke('Members')) | ForEach-Object {
                (New-Object Security.Principal.SecurityIdentifier([byte[]]$_.GetType().InvokeMember('objectSid', 'GetProperty', $null, $_, $null), 0)).Value
            }
            if ($now -notcontains $sid) { '未所属' }
        } { Add-LocalGroupMember -Group $Group -Member $m }
    }
}

function Set-SBLocalGroup([string]$Name, [string]$Description) {
    Invoke-SBStep "ローカルグループ $Name" {
        $g = Get-LocalGroup -Name $Name -ErrorAction SilentlyContinue
        if (-not $g) { return '未作成' }
        if ($Description) { Compare-SB '説明' $g.Description $Description }
    } {
        if (-not (Get-LocalGroup -Name $Name -ErrorAction SilentlyContinue)) { New-LocalGroup -Name $Name }
        if ($Description) { Set-LocalGroup -Name $Name -Description $Description }
    }
}

function Set-SBLocalUser {
    param([string]$Name, [string]$FullName, [string]$Description, [string]$PasswordKey, [bool]$NeverExpires, [bool]$Enabled)
    Invoke-SBStep "ローカルユーザー $Name" {
        $u = Get-LocalUser -Name $Name -ErrorAction SilentlyContinue
        if (-not $u) { return '未作成' }
        if ($FullName) { Compare-SB 'フルネーム' $u.FullName $FullName }
        if ($Description) { Compare-SB '説明' $u.Description $Description }
        Compare-SB '無期限' ($null -eq $u.PasswordExpires) $NeverExpires
        Compare-SB '有効' $u.Enabled $Enabled
    } {
        if (-not (Get-LocalUser -Name $Name -ErrorAction SilentlyContinue)) { New-LocalUser -Name $Name -Password (Get-SBSecret $PasswordKey) }
        $p = @{ Name = $Name; PasswordNeverExpires = $NeverExpires }
        if ($FullName) { $p.FullName = $FullName }
        if ($Description) { $p.Description = $Description }
        Set-LocalUser @p
        if ($Enabled) { Enable-LocalUser -Name $Name } else { Disable-LocalUser -Name $Name }
    }
}
#endregion

#region Active Directory / DNS ----------------------------------------------
function Test-SBDomainController([string]$Domain) {
    $c = Get-CimInstance Win32_ComputerSystem
    if ($c.DomainRole -lt 4) { 'DCではない' } else { Compare-SB 'ドメイン' $c.Domain $Domain }
}

function New-SBForest {
    param([string]$Domain, [string]$NetBios, [string]$DsrmKey, [string]$DbPath, [string]$LogPath, [string]$SysvolPath)
    Invoke-SBStep "新規フォレスト $Domain" -SBCritical { Test-SBDomainController $Domain } {
        $c = Get-CimInstance Win32_ComputerSystem
        if ($c.PartOfDomain) { throw "既にドメイン $($c.Domain) に参加しています" }
        $r = Install-ADDSForest -DomainName $Domain -DomainNetbiosName $NetBios -SafeModeAdministratorPassword (Get-SBSecret $DsrmKey) `
            -ForestMode WinThreshold -DomainMode WinThreshold -InstallDns:$true -DatabasePath $DbPath -LogPath $LogPath -SysvolPath $SysvolPath `
            -NoRebootOnCompletion:$true -Force -WarningAction SilentlyContinue
        if ("$($r.Status)" -eq 'Error') { throw $r.Message }
        $script:SBRebootNeeded = $true
    }
}

function Add-SBDomainController {
    param([string]$Domain, [string]$User, [string]$PasswordKey, [string]$DsrmKey, [string]$Site, [string]$DbPath, [string]$LogPath, [string]$SysvolPath)
    Invoke-SBStep "ドメインコントローラー追加 $Domain" -SBCritical { Test-SBDomainController $Domain } {
        $p = @{ DomainName = $Domain; Credential = (New-SBCredential $User $PasswordKey); SafeModeAdministratorPassword = (Get-SBSecret $DsrmKey)
            InstallDns = $true; DatabasePath = $DbPath; LogPath = $LogPath; SysvolPath = $SysvolPath; NoRebootOnCompletion = $true; Force = $true; WarningAction = 'SilentlyContinue' }
        if ($Site) { $p.SiteName = $Site }
        $r = Install-ADDSDomainController @p
        if ("$($r.Status)" -eq 'Error') { throw $r.Message }
        $script:SBRebootNeeded = $true
    }
}

function Wait-SBActiveDirectory {
    # 昇格・再起動の直後はADがまだ応答しないため、SYSVOLの公開まで待つ
    if ($SBMode -ne 'Apply') { return }
    $limit = (Get-Date).AddMinutes(20)
    while ($true) {
        try {
            Get-ADDomain -ErrorAction Stop | Out-Null
            if (Get-SmbShare -Name SYSVOL -ErrorAction SilentlyContinue) { return }
        } catch { }
        if ((Get-Date) -gt $limit) { throw 'Active Directoryが20分以内に応答しませんでした' }
        Write-Host 'Active Directoryの起動を待っています…'
        Start-Sleep 15
    }
}

function Get-SBAdObject([string]$Sam) {
    $f = $Sam.Replace('\', '\5c').Replace('*', '\2a').Replace('(', '\28').Replace(')', '\29')
    Get-ADObject -LDAPFilter "(sAMAccountName=$f)" -Properties memberOf, primaryGroupID, objectSid
}

function Set-SBAdOu([string]$Name, [string]$Parent, [string]$Description, [bool]$Protect) {
    Invoke-SBStep "OU $Name（$Parent）" {
        $ou = Get-ADOrganizationalUnit -Filter * -SearchBase $Parent -SearchScope OneLevel -Properties Description, ProtectedFromAccidentalDeletion | Where-Object Name -eq $Name
        if (-not $ou) { return '未作成' }
        if ($Description) { Compare-SB '説明' $ou.Description $Description }
        Compare-SB '削除保護' $ou.ProtectedFromAccidentalDeletion $Protect
    } {
        $dn = "OU=$Name,$Parent"
        $ou = Get-ADOrganizationalUnit -Filter * -SearchBase $Parent -SearchScope OneLevel | Where-Object Name -eq $Name
        if (-not $ou) { New-ADOrganizationalUnit -Name $Name -Path $Parent -ProtectedFromAccidentalDeletion $Protect }
        $p = @{ Identity = $dn; ProtectedFromAccidentalDeletion = $Protect }
        if ($Description) { $p.Description = $Description }
        Set-ADOrganizationalUnit @p
    }
}

function Set-SBAdGroup([string]$Name, [string]$Scope, [string]$Category, [string]$Path, [string]$Description) {
    Invoke-SBStep "ADグループ $Name" {
        $g = Get-ADGroup -Filter * -Properties Description | Where-Object SamAccountName -eq $Name
        if (-not $g) { return '未作成' }
        Compare-SB 'スコープ' $g.GroupScope $Scope
        Compare-SB '種類' $g.GroupCategory $Category
        Compare-SB '場所' ($g.DistinguishedName -replace '^CN=.+?(?<!\\),', '') $Path
        if ($Description) { Compare-SB '説明' $g.Description $Description }
    } {
        $g = Get-ADGroup -Filter * | Where-Object SamAccountName -eq $Name
        if (-not $g) { $g = New-ADGroup -Name $Name -SamAccountName $Name -GroupScope $Scope -GroupCategory $Category -Path $Path -PassThru }
        $p = @{ Identity = $g.ObjectGUID; GroupScope = $Scope; GroupCategory = $Category }
        if ($Description) { $p.Description = $Description }
        Set-ADGroup @p
        if (($g.DistinguishedName -replace '^CN=.+?(?<!\\),', '') -ne $Path) { Move-ADObject -Identity $g.ObjectGUID -TargetPath $Path }
    }
}

function Set-SBAdUser {
    param([string]$Sam, [string]$Upn, [string]$Surname, [string]$GivenName, [string]$DisplayName, [string]$Path, [string]$Mail, [string]$PasswordKey, [bool]$ChangeAtLogon, [bool]$NeverExpires, [bool]$Enabled)
    Invoke-SBStep "ADユーザー $Sam" {
        $u = Get-ADUser -LDAPFilter "(sAMAccountName=$Sam)" -Properties DisplayName, EmailAddress, PasswordNeverExpires
        if (-not $u) { return '未作成' }
        Compare-SB '表示名' $u.DisplayName $DisplayName
        Compare-SB 'UPN' $u.UserPrincipalName $Upn
        if ($Surname) { Compare-SB '姓' $u.Surname $Surname }
        if ($GivenName) { Compare-SB '名' $u.GivenName $GivenName }
        if ($Mail) { Compare-SB 'メール' $u.EmailAddress $Mail }
        Compare-SB '無期限' $u.PasswordNeverExpires $NeverExpires
        Compare-SB '有効' $u.Enabled $Enabled
        Compare-SB '場所' ($u.DistinguishedName -replace '^CN=.+?(?<!\\),', '') $Path
    } {
        $u = Get-ADUser -LDAPFilter "(sAMAccountName=$Sam)"
        $p = @{ DisplayName = $DisplayName; UserPrincipalName = $Upn; PasswordNeverExpires = $NeverExpires; Enabled = $Enabled }
        if ($Surname) { $p.Surname = $Surname }
        if ($GivenName) { $p.GivenName = $GivenName }
        if ($Mail) { $p.EmailAddress = $Mail }
        if (-not $u) {
            try { New-ADUser -Name $DisplayName -SamAccountName $Sam -Path $Path -AccountPassword (Get-SBSecret $PasswordKey) -ChangePasswordAtLogon $ChangeAtLogon @p }
            catch {
                # パスワードが要件を満たさないと、無効なユーザーだけが残るため取り消す
                $why = $_.Exception.Message
                Get-ADUser -LDAPFilter "(sAMAccountName=$Sam)" | Remove-ADUser -Confirm:$false
                throw $why
            }
        }
        else {
            Set-ADUser -Identity $u.ObjectGUID @p
            if (($u.DistinguishedName -replace '^CN=.+?(?<!\\),', '') -ne $Path) { Move-ADObject -Identity $u.ObjectGUID -TargetPath $Path }
        }
    }
}

function Add-SBAdMember([string]$Member, [string[]]$Groups) {
    foreach ($g in $Groups) {
        Invoke-SBStep "ADグループ $g ← $Member" {
            $m = Get-SBAdObject $Member
            if (-not $m) { throw "ADに見つかりません: $Member" }
            $grp = Get-SBAdObject $g
            if (-not $grp) { throw "ADグループが見つかりません: $g" }
            $isPrimary = $m.primaryGroupID -and "$($grp.objectSid)" -like "*-$($m.primaryGroupID)"
            if (-not $isPrimary -and $m.memberOf -notcontains $grp.DistinguishedName) { '未所属' }
        } { Add-ADGroupMember -Identity (Get-SBAdObject $g).ObjectGUID -Members (Get-SBAdObject $Member).ObjectGUID }
    }
}

function Set-SBDnsForwarder([string[]]$Servers) {
    Invoke-SBStep 'DNSフォワーダー' {
        Compare-SB '転送先' ((Get-DnsServerForwarder).IPAddress.IPAddressToString -join ';') ($Servers -join ';')
    } { Set-DnsServerForwarder -IPAddress $Servers }
}

function Set-SBDnsZone([string]$Zone, [string]$NetworkId, [bool]$AdIntegrated) {
    Invoke-SBStep "DNSゾーン $Zone" {
        $z = Get-DnsServerZone -Name $Zone -ErrorAction SilentlyContinue
        if (-not $z) { return '未作成' }
        Compare-SB '種類' $z.ZoneType 'Primary'
    } {
        if (Get-DnsServerZone -Name $Zone -ErrorAction SilentlyContinue) { throw 'プライマリ以外の同名ゾーンがあります。自動では変更しません' }
        $p = if ($NetworkId) { @{ NetworkId = $NetworkId } } else { @{ Name = $Zone } }
        if ($AdIntegrated) { $p.ReplicationScope = 'Domain'; $p.DynamicUpdate = 'Secure' } else { $p.ZoneFile = "$Zone.dns"; $p.DynamicUpdate = 'None' }
        Add-DnsServerPrimaryZone @p
    }
}

function Set-SBDnsRecord([string]$Zone, [string]$Name, [string]$Type, [string]$Value, [int]$Preference) {
    Invoke-SBStep "DNSレコード $Name.$Zone $Type" {
        if (-not (Get-DnsServerZone -Name $Zone -ErrorAction SilentlyContinue)) { throw "ゾーンがありません: $Zone" }
        $now = @(Get-DnsServerResourceRecord -ZoneName $Zone -Name $Name -RRType $Type -ErrorAction SilentlyContinue | ForEach-Object {
            $d = $_.RecordData
            switch ($Type) {
                'A' { $d.IPv4Address.IPAddressToString }
                'CNAME' { $d.HostNameAlias.TrimEnd('.') }
                'PTR' { $d.PtrDomainName.TrimEnd('.') }
                'MX' { "$($d.Preference) $($d.MailExchange.TrimEnd('.'))" }
                'TXT' { $d.DescriptiveText }
            }
        })
        $want = if ($Type -eq 'MX') { "$Preference $Value" } else { $Value }
        if ($now -notcontains $want) { "現在=$(if ($now) { $now -join ';' } else { '(なし)' }), 設計=$want" }
    } {
        $p = @{ ZoneName = $Zone; Name = $Name }
        switch ($Type) {
            'A' { Add-DnsServerResourceRecordA @p -IPv4Address $Value }
            'CNAME' { Add-DnsServerResourceRecordCName @p -HostNameAlias $Value }
            'PTR' { Add-DnsServerResourceRecordPtr @p -PtrDomainName $Value }
            'MX' { Add-DnsServerResourceRecordMX @p -MailExchange $Value -Preference $Preference }
            'TXT' { Add-DnsServerResourceRecord @p -Txt -DescriptiveText $Value }
        }
    }
}
#endregion

#region ファイルサーバー ----------------------------------------------------
function Set-SBFolder([string]$Path) {
    Invoke-SBStep "フォルダー $Path" {
        if (-not (Test-Path -LiteralPath $Path -PathType Container)) { '未作成' }
    } { [void][IO.Directory]::CreateDirectory($Path) }
}

function Set-SBNtfs {
    # Rules: アカウント, 権限, 継承フラグ, 伝達フラグ, Allow/Deny の配列
    param([string]$Path, [bool]$Protect, [object[]]$Rules)
    $make = {
        foreach ($r in $Rules) {
            New-Object Security.AccessControl.FileSystemAccessRule((New-Object Security.Principal.SecurityIdentifier (ConvertTo-SBSid $r[0])), $r[1], $r[2], $r[3], $r[4])
        }
    }
    Invoke-SBStep "NTFS権限 $Path" {
        if (-not (Test-Path -LiteralPath $Path -PathType Container)) { return 'フォルダーなし' }
        $acl = (Get-Item -LiteralPath $Path -Force).GetAccessControl('Access')
        if ($acl.AreAccessRulesProtected -ne $Protect) { "継承: 設計=$(if ($Protect) { '切断' } else { '継続' })" }
        $now = @($acl.GetAccessRules($true, $false, [Security.Principal.SecurityIdentifier]))
        $n = 0
        foreach ($w in (& $make)) {
            $hit = $now | Where-Object {
                $_.IdentityReference -eq $w.IdentityReference -and $_.AccessControlType -eq $w.AccessControlType -and
                ($_.FileSystemRights -band $w.FileSystemRights) -eq $w.FileSystemRights -and
                (($_.InheritanceFlags -eq $w.InheritanceFlags -and $_.PropagationFlags -eq $w.PropagationFlags) -or
                 ("$($_.InheritanceFlags)" -eq 'ContainerInherit, ObjectInherit' -and "$($_.PropagationFlags)" -eq 'None'))
            }
            if (-not $hit) { "不足: $($Rules[$n][0]) $($Rules[$n][1]) $($Rules[$n][4])" }
            $n++
        }
    } {
        $item = Get-Item -LiteralPath $Path -Force
        $acl = $item.GetAccessControl('Access')
        $acl.SetAccessRuleProtection($Protect, $false)
        foreach ($w in (& $make)) { $acl.AddAccessRule($w) }
        $item.SetAccessControl($acl)
    }
}

function Set-SBShare {
    param([string]$Name, [string]$Path, [string]$Description, [string[]]$Full = @(), [string[]]$Change = @(), [string[]]$Read = @(), [bool]$Abe, [bool]$Offline)
    $enum = if ($Abe) { 'AccessBased' } else { 'Unrestricted' }
    $cache = if ($Offline) { 'Manual' } else { 'None' }
    $want = {
        $h = @{}
        foreach ($a in $Read) { $h[(ConvertTo-SBSid $a)] = @($a, 'Read') }
        foreach ($a in $Change) { $h[(ConvertTo-SBSid $a)] = @($a, 'Change') }
        foreach ($a in $Full) { $h[(ConvertTo-SBSid $a)] = @($a, 'Full') }
        $h
    }
    $current = {
        $h = @{}
        foreach ($x in (Get-SmbShareAccess -Name $Name)) {
            $key = try { ConvertTo-SBSid $x.AccountName } catch { $x.AccountName }
            $h[$key] = @($x.AccountName, $(if ("$($x.AccessControlType)" -eq 'Deny') { 'Deny' } else { "$($x.AccessRight)" }))
        }
        $h
    }
    Invoke-SBStep "共有 $Name" {
        $s = Get-SmbShare -Name $Name -ErrorAction SilentlyContinue
        if (-not $s) { return '未作成' }
        Compare-SB 'パス' $s.Path $Path
        if ($Description) { Compare-SB '説明' $s.Description $Description }
        Compare-SB '列挙' $s.FolderEnumerationMode $enum
        Compare-SB 'オフライン' $s.CachingMode $cache
        $w = & $want; $c = & $current
        foreach ($k in $w.Keys) { if (-not $c.ContainsKey($k) -or $c[$k][1] -ne $w[$k][1]) { "許可の不足: $($w[$k][0]) $($w[$k][1])" } }
        foreach ($k in $c.Keys) { if (-not $w.ContainsKey($k)) { "設計にない許可: $($c[$k][0]) $($c[$k][1])" } }
    } {
        $w = & $want
        $s = Get-SmbShare -Name $Name -ErrorAction SilentlyContinue
        if ($s -and $s.Path -ne $Path) { throw "同名の共有が別のパス（$($s.Path)）にあります。自動では変更しません" }
        if (-not $s) {
            $p = @{ Name = $Name; Path = $Path; FolderEnumerationMode = $enum; CachingMode = $cache }
            # 作成直後に既定のEveryone許可が付かないよう、作成時に許可を渡す
            foreach ($right in 'Full', 'Change', 'Read') {
                $names = @($w.Values | Where-Object { $_[1] -eq $right } | ForEach-Object { $_[0] })
                if ($names) { $p["${right}Access"] = $names }
            }
            New-SmbShare @p | Out-Null
        }
        $p = @{ Name = $Name; FolderEnumerationMode = $enum; CachingMode = $cache; Force = $true }
        if ($Description) { $p.Description = $Description }
        Set-SmbShare @p
        $c = & $current
        foreach ($k in $c.Keys) {
            if ($w.ContainsKey($k) -and $w[$k][1] -eq $c[$k][1]) { continue }
            if ($c[$k][1] -eq 'Deny') { Unblock-SmbShareAccess -Name $Name -AccountName $c[$k][0] -Force | Out-Null }
            else { Revoke-SmbShareAccess -Name $Name -AccountName $c[$k][0] -Force | Out-Null }
        }
        foreach ($k in $w.Keys) {
            if (-not $c.ContainsKey($k) -or $c[$k][1] -ne $w[$k][1]) { Grant-SmbShareAccess -Name $Name -AccountName $w[$k][0] -AccessRight $w[$k][1] -Force | Out-Null }
        }
    }
}
#endregion

#region IIS -----------------------------------------------------------------
function Import-SBIis { Import-Module WebAdministration -ErrorAction Stop }

function Set-SBDefaultSite([string]$Mode) {
    Invoke-SBStep "Default Web Site を$Mode" {
        Import-SBIis
        $s = Get-Website | Where-Object Name -eq 'Default Web Site'
        if ($s -and $Mode -eq '削除') { '残っている' }
        if ($s -and $Mode -eq '停止') {
            Compare-SB '状態' $s.State 'Stopped'
            Compare-SB '自動開始' $s.serverAutoStart 'False'
        }
    } {
        if ($Mode -eq '削除') { Remove-Website -Name 'Default Web Site' }
        else {
            Stop-Website -Name 'Default Web Site'
            Set-ItemProperty 'IIS:\Sites\Default Web Site' -Name serverAutoStart -Value $false
        }
    }
}

function Set-SBAppPool {
    param([string]$Name, [string]$Clr, [string]$Pipeline, [bool]$Bit32, [string]$StartMode, [string]$User, [string]$PasswordKey)
    Invoke-SBStep "アプリプール $Name" {
        Import-SBIis
        $iisPath = "IIS:\AppPools\$Name"
        if (-not (Test-Path $iisPath)) { return '未作成' }
        $a = Get-Item $iisPath
        Compare-SB 'CLR' $a.managedRuntimeVersion $Clr
        Compare-SB 'パイプライン' $a.managedPipelineMode $Pipeline
        Compare-SB '32ビット' $a.enable32BitAppOnWin64 $Bit32
        Compare-SB '開始モード' $a.startMode $StartMode
        Compare-SB '識別' $a.processModel.identityType $(if ($User) { 'SpecificUser' } else { 'ApplicationPoolIdentity' })
        if ($User) {
            Compare-SB 'アカウント' $a.processModel.userName $User
            if ($SBMode -eq 'Apply' -and $a.processModel.password -cne (ConvertFrom-SBSecret (Get-SBSecret $PasswordKey))) { 'パスワードが違う' }
        }
    } {
        $iisPath = "IIS:\AppPools\$Name"
        if (-not (Test-Path $iisPath)) { New-WebAppPool -Name $Name | Out-Null }
        Set-ItemProperty $iisPath -Name managedRuntimeVersion -Value $Clr
        Set-ItemProperty $iisPath -Name managedPipelineMode -Value $Pipeline
        Set-ItemProperty $iisPath -Name enable32BitAppOnWin64 -Value $Bit32
        Set-ItemProperty $iisPath -Name startMode -Value $StartMode
        if ($User) { Set-ItemProperty $iisPath -Name processModel -Value @{ identityType = 'SpecificUser'; userName = $User; password = (ConvertFrom-SBSecret (Get-SBSecret $PasswordKey)) } }
        else { Set-ItemProperty $iisPath -Name processModel.identityType -Value 'ApplicationPoolIdentity' }
    }
}

function Set-SBWebsite {
    # Bindings: プロトコル, IP, ポート, ホスト名, 拇印 の配列
    param([string]$Name, [string]$Path, [string]$Pool, [object[]]$Bindings)
    $info = { param($b) "$(if ($b[1]) { $b[1] } else { '*' }):$($b[2]):$($b[3])" }
    Invoke-SBStep "Webサイト $Name" {
        Import-SBIis
        $s = Get-Website | Where-Object Name -eq $Name
        if (-not $s) { return '未作成' }
        Compare-SB 'パス' $s.physicalPath $Path
        Compare-SB 'プール' $s.applicationPool $Pool
        Compare-SB '状態' $s.State 'Started'
        $now = @($s.bindings.Collection)
        foreach ($b in $Bindings) {
            $hit = $now | Where-Object { $_.protocol -eq $b[0] -and $_.bindingInformation -eq (& $info $b) }
            if (-not $hit) { "バインドなし: $($b[0]) $(& $info $b)" }
            elseif ($b[0] -eq 'https') { Compare-SB "証明書 $(& $info $b)" $hit.certificateHash $b[4] }
        }
        $wantAll = @($Bindings | ForEach-Object { "$($_[0]) $(& $info $_)" })
        foreach ($x in $now) { if ($wantAll -notcontains "$($x.protocol) $($x.bindingInformation)") { "設計にないバインド: $($x.protocol) $($x.bindingInformation)" } }
    } {
        foreach ($b in $Bindings) {
            if ($b[0] -eq 'https' -and -not (Test-Path "Cert:\LocalMachine\My\$($b[4])")) { throw "証明書が「コンピューター」の「個人」ストアにありません: $($b[4])" }
        }
        $s = Get-Website | Where-Object Name -eq $Name
        if (-not $s) {
            $id = 1 + [int](Get-Website | Measure-Object -Property id -Maximum).Maximum
            $f = $Bindings[0]
            $p = @{ Name = $Name; Id = $id; PhysicalPath = $Path; ApplicationPool = $Pool; Port = $f[2] }
            if ($f[1]) { $p.IPAddress = $f[1] }
            if ($f[3]) { $p.HostHeader = $f[3] }
            if ($f[0] -eq 'https') { $p.Ssl = $true; if ($f[3]) { $p.SslFlags = 1 } }
            New-Website @p | Out-Null
        }
        Set-ItemProperty "IIS:\Sites\$Name" -Name physicalPath -Value $Path
        Set-ItemProperty "IIS:\Sites\$Name" -Name applicationPool -Value $Pool
        foreach ($b in $Bindings) {
            $find = { Get-WebBinding -Name $Name -Protocol $b[0] | Where-Object bindingInformation -eq (& $info $b) }
            if (-not (& $find)) {
                $p = @{ Name = $Name; Protocol = $b[0]; Port = $b[2]; IPAddress = $(if ($b[1]) { $b[1] } else { '*' }) }
                if ($b[3]) { $p.HostHeader = $b[3] }
                if ($b[0] -eq 'https' -and $b[3]) { $p.SslFlags = 1 }
                New-WebBinding @p
            }
            if ($b[0] -eq 'https') {
                $bind = & $find
                if ($bind.certificateHash -ne $b[4]) { $bind.AddSslCertificate($b[4], 'My') }
            }
        }
        $wantAll = @($Bindings | ForEach-Object { "$($_[0]) $(& $info $_)" })
        Get-WebBinding -Name $Name | Where-Object { $wantAll -notcontains "$($_.protocol) $($_.bindingInformation)" } | Remove-WebBinding
        if ((Get-Website | Where-Object Name -eq $Name).State -ne 'Started') { Start-Website -Name $Name }
    }
}
#endregion
