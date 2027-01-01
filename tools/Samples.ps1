# 記入例。テストでも使う。
function T([string]$Cols, [string[]]$Rows) {
    $c = $Cols -split '\|'
    foreach ($r in $Rows) { $v = $r -split '\|'; $h = @{}; for ($i = 0; $i -lt $v.Count; $i++) { if ($v[$i]) { $h[$c[$i]] = $v[$i] } }; $h }
}
$Samples = [ordered]@{}
$Samples['記入例_DC01'] = @{
    '基本情報' = @{ 'ホスト名' = 'DC01'; '用途' = '1台目のドメインコントローラー'; 'NTPサーバー' = 'ntp.nict.jp'; 'DVDドライブ文字' = 'Z'; 'リモートデスクトップ' = '許可'; '構成' = '新規フォレスト'; 'ドメイン名' = 'corp.example.local'; 'NetBIOS名' = 'CORP'; 'DSRMパスワードキー' = 'PW_DSRM'; 'DNSフォワーダー' = '8.8.8.8;1.1.1.1' }
    'ネットワーク' = T '対象アダプター|変更後の名前|IP設定|IPアドレス|プレフィックス長|ゲートウェイ|優先DNS' 'Ethernet|LAN1|固定|192.168.10.11|24|192.168.10.1|127.0.0.1'
    'AD_OU' = T 'OUパス|説明' '東京|東京本社', '東京/営業部', '東京/情報システム部', 'Servers|メンバーサーバー'
    'AD_グループ' = T 'グループ名|スコープ|OUパス|説明|所属先グループ' 'GG_営業部|グローバル|東京/営業部|営業部の全員|DL_営業共有_変更', 'GG_情シス|グローバル|東京/情報システム部|情報システム部の全員', 'DL_営業共有_変更|ドメインローカル|東京/営業部|営業共有の変更権限'
    'AD_ユーザー' = T 'ログオン名|姓|名|表示名|OUパス|メール|パスワードキー|初回ログオン時に変更|パスワード無期限|所属グループ' 'yamada|山田|太郎|山田 太郎|東京/営業部|yamada@example.com|PW_ADUSER|||GG_営業部', 'sato|佐藤|花子|佐藤 花子|東京/情報システム部|sato@example.com|PW_ADUSER|||GG_情シス', 'svc_web|||Webアプリ実行用|Servers||PW_SVCWEB|いいえ|はい|'
    'DNS_ゾーン' = T '種類|ゾーン' '逆引き|192.168.10.0/24'
    'DNS_レコード' = T 'ゾーン|名前|種類|値' 'corp.example.local|www|A|192.168.10.31', 'corp.example.local|intra|CNAME|www.corp.example.local', '10.168.192.in-addr.arpa|31|PTR|www.corp.example.local', 'corp.example.local|@|MX|10 mail.corp.example.local'
}
$Samples['記入例_FS01'] = @{
    '基本情報' = @{ 'ホスト名' = 'FS01'; '用途' = '部門共有用ファイルサーバー'; 'DVDドライブ文字' = 'Z'; 'リモートデスクトップ' = '許可'; '構成' = 'ドメイン参加'; 'ドメイン名' = 'corp.example.local'; '参加用アカウント' = 'CORP\Administrator'; '参加用パスワードキー' = 'PW_JOIN'; '参加先OU' = 'OU=Servers,DC=corp,DC=example,DC=local' }
    'ネットワーク' = T '対象アダプター|変更後の名前|IP設定|IPアドレス|プレフィックス長|ゲートウェイ|優先DNS' 'Ethernet|LAN1|固定|192.168.10.21|24|192.168.10.1|192.168.10.11'
    'ディスク' = T 'ディスク番号|ドライブ文字|ボリューム名' '1|D|DATA'
    '役割と機能' = T '機能名|備考' 'FS-Resource-Manager|クォータ管理用'
    'ローカルグループ' = T 'グループ名|メンバー' 'Administrators|CORP\GG_情シス'
    '共有' = T '共有名|パス|説明|フルコントロール|変更' '営業|D:\Share\営業|営業部の共有|BUILTIN\Administrators|CORP\GG_営業部'
    'NTFS権限' = T 'パス|継承|アカウント|許可/拒否|権限|適用先' 'D:\Share\営業|切断|SYSTEM||フルコントロール|', 'D:\Share\営業|切断|BUILTIN\Administrators||フルコントロール|', 'D:\Share\営業|切断|CORP\DL_営業共有_変更||変更|'
}
$Samples['記入例_WEB01'] = @{
    '基本情報' = @{ 'ホスト名' = 'WEB01'; '用途' = '社内Webサーバー'; 'NTPサーバー' = 'ntp.nict.jp'; 'IEセキュリティ強化' = '無効'; 'リモートデスクトップ' = '許可'; '構成' = 'ワークグループ'; '既定のWebサイト' = '削除' }
    'ネットワーク' = T '対象アダプター|変更後の名前|IP設定|IPアドレス|プレフィックス長|ゲートウェイ|優先DNS|代替DNS|IPv6' 'Ethernet|LAN1|固定|192.168.10.31|24|192.168.10.1|192.168.10.11|192.168.10.12|無効'
    '役割と機能' = T '機能名|備考' 'Web-Asp-Net45|ASP.NET 4.8', 'Web-Http-Redirect|'
    'ローカルグループ' = T 'グループ名|説明' 'WebOperators|Web運用担当'
    'ローカルユーザー' = T 'ユーザー名|フルネーム|説明|パスワードキー|パスワード無期限|アカウント|所属グループ' 'webadmin|Web管理者|保守用|PW_WEBADMIN|はい||WebOperators;Remote Desktop Users'
    'ファイアウォール' = T '規則名|方向|操作|プロトコル|ポート|リモートアドレス|プロファイル' '社内Web|受信|許可|TCP|80;8080|192.168.10.0/24|', '監視用Ping|受信|許可|ICMPv4||192.168.10.5|'
    'サービス' = T 'サービス名|スタートアップ|状態|備考' 'Spooler|無効|停止|印刷しないため'
    'レジストリ' = T 'キー|値の名前|種類|データ|備考' 'HKLM\SYSTEM\CurrentControlSet\Services\LanmanServer\Parameters|SMB1|DWord|0|SMBv1を無効化'
    'IIS_アプリプール' = T 'プール名|.NET CLR' 'IntraPool|v4.0', 'StaticPool|なし'
    'IIS_サイト' = T 'サイト名|物理パス|プール名|プロトコル|IPアドレス|ポート|ホスト名' 'Intra|C:\inetpub\intra|IntraPool|http||80|', 'Static|C:\inetpub\static|StaticPool|http||8080|', 'Static|C:\inetpub\static|StaticPool|http||80|static.example.local'
}
