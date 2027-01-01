# デザインシートの項目定義。Excel様式の作成と、読み取り時の入力チェックの両方がこの定義を使う。
#   N=項目名 T=型 R=必須 Ch=選択肢 Def=空欄時の既定値 D=説明 W=列幅
#   型: text / choice / int / ip / path / pwkey / list / host / fqdn
function New-Item_ {
    param([string]$N, [string]$T = 'text', [switch]$R, [string[]]$Ch, [string]$Def = '', [string]$D = '', [int]$W = 18,
          [int]$Min = 0, [int]$Max = 2147483647, [string]$P = '', [string]$Cat = '')
    [pscustomobject]@{ N = $N; T = $T; R = [bool]$R; Ch = $Ch; Def = $Def; D = $D; W = $W; Min = $Min; Max = $Max; P = $P; Cat = $Cat }
}

$YesNo = 'はい', 'いいえ'
$OnOff = '有効', '無効'
$NoDnChars = '^[^,+"\\<>;=#]+$'      # OU・AD名に使わせない文字
$Account = 'ドメインのものは CORP\名前 の形'

$Schema = [ordered]@{}

$Schema['基本情報'] = @{ Kind = 'kv'; D = 'サーバー1台につき1ブックです。「値」の列に記入します。'; Cols = @(
    New-Item_ 'ホスト名' host -R -Cat '全般' -D '15文字以内。半角英数字とハイフン'
    New-Item_ '用途' -Cat '全般' -D 'メモ。コンピューターの説明に設定'
    New-Item_ 'タイムゾーン' choice -Ch 'Tokyo Standard Time', 'UTC' -Def 'Tokyo Standard Time' -Cat '全般'
    New-Item_ 'NTPサーバー' list -Cat '全般' -D '複数は ; 区切り。ドメイン参加サーバーは通常空欄（DCと同期）'
    New-Item_ '電源プラン' choice -Ch '高パフォーマンス', 'バランス' -Def '高パフォーマンス' -Cat '全般'
    New-Item_ 'DVDドライブ文字' -P '^[D-Zd-z]$' -Cat '全般' -D 'D:をデータ用に空けるとき、移動先の文字（例: Z）'
    New-Item_ '機能の代替ソース' -Cat '全般' -D '.NET 3.5など、インストール元が必要なとき（例: E:\sources\sxs）'
    New-Item_ 'リモートデスクトップ' choice -Ch '許可', '拒否' -Def '拒否' -Cat 'セキュリティ'
    New-Item_ 'ネットワークレベル認証' choice -Ch '必須', '不要' -Def '必須' -Cat 'セキュリティ'
    New-Item_ 'IEセキュリティ強化' choice -Ch $OnOff -Def '有効' -Cat 'セキュリティ'
    New-Item_ 'ファイアウォール(ドメイン)' choice -Ch $OnOff -Def '有効' -Cat 'セキュリティ'
    New-Item_ 'ファイアウォール(プライベート)' choice -Ch $OnOff -Def '有効' -Cat 'セキュリティ'
    New-Item_ 'ファイアウォール(パブリック)' choice -Ch $OnOff -Def '有効' -Cat 'セキュリティ'
    New-Item_ '構成' choice -R -Ch 'ワークグループ', 'ドメイン参加', '新規フォレスト', '既存ドメインへのDC追加' -Cat 'ドメイン' -D '新規フォレスト＝最初のドメインコントローラー'
    New-Item_ 'ワークグループ名' -Cat 'ドメイン' -Def 'WORKGROUP' -P '^[A-Za-z0-9\-_]{1,15}$' -D '構成がワークグループのとき'
    New-Item_ 'ドメイン名' fqdn -Cat 'ドメイン' -D 'FQDN（例: corp.example.local）。ワークグループ以外は必須'
    New-Item_ '参加用アカウント' -P '^.+[\\@].+$' -Cat 'ドメイン' -D '例: CORP\joinuser。ドメイン参加とDC追加で必須'
    New-Item_ '参加用パスワードキー' pwkey -Cat 'ドメイン' -D '同上'
    New-Item_ '参加先OU' -P '(?i)^(OU|CN)=.+,DC=.+$' -Cat 'ドメイン' -D '例: OU=Servers,DC=corp,DC=example,DC=local。空欄なら既定の場所'
    New-Item_ 'NetBIOS名' -P '^[A-Za-z0-9\-]{1,15}$' -Cat 'AD DS' -D '新規フォレストで必須（例: CORP）'
    New-Item_ 'DSRMパスワードキー' pwkey -Cat 'AD DS' -D 'ディレクトリサービス復元モード用。DCで必須'
    New-Item_ 'サイト名' -Cat 'AD DS' -P $NoDnChars -D 'DC追加のとき。空欄なら自動'
    New-Item_ 'データベースのパス' path -Cat 'AD DS' -Def 'C:\Windows\NTDS'
    New-Item_ 'ログのパス' path -Cat 'AD DS' -Def 'C:\Windows\NTDS'
    New-Item_ 'SYSVOLのパス' path -Cat 'AD DS' -Def 'C:\Windows\SYSVOL'
    New-Item_ 'DNSフォワーダー' list -Cat 'DNS' -D 'IPアドレス。複数は ; 区切り'
    New-Item_ '既定のWebサイト' choice -Ch 'そのまま', '停止', '削除' -Def 'そのまま' -Cat 'IIS' -D 'Default Web Site の扱い'
) }

$Schema['ネットワーク'] = @{ Kind = 'table'; D = 'ネットワークアダプター1つにつき1行。'; Key = @('対象アダプター'); Cols = @(
    New-Item_ '対象アダプター' -R -W 22 -D '現在の名前（例: イーサネット）またはMACアドレス'
    New-Item_ '変更後の名前' -W 16
    New-Item_ 'IP設定' choice -R -Ch '固定', 'DHCP' -W 10
    New-Item_ 'IPアドレス' ip -D '固定のとき必須'
    New-Item_ 'プレフィックス長' int -Min 1 -Max 32 -W 14 -D '例: 24（＝255.255.255.0）'
    New-Item_ 'ゲートウェイ' ip
    New-Item_ '優先DNS' ip -D '最初のDCは自分のIPか127.0.0.1'
    New-Item_ '代替DNS' ip
    New-Item_ 'IPv6' choice -Ch $OnOff -Def '有効' -W 10
    New-Item_ 'DNSに登録' choice -Ch $YesNo -Def 'はい' -W 12
) }

$Schema['ディスク'] = @{ Kind = 'table'; D = 'データ用ディスク。未初期化（RAW）のディスクだけを処理し、既存データのあるディスクには触れません。'; Key = @('ドライブ文字'); Cols = @(
    New-Item_ 'ディスク番号' int -R -Min 1 -Max 255 -W 14 -D 'Get-Disk の番号。0はOS用のため不可'
    New-Item_ 'ドライブ文字' -R -P '^[D-Zd-z]$' -W 14
    New-Item_ 'ボリューム名' -P '^.{1,32}$'
    New-Item_ 'サイズGB' int -Min 1 -W 12 -D '空欄なら残り全部'
    New-Item_ 'クラスターKB' choice -Ch '4', '8', '16', '32', '64' -Def '4' -W 14
) }

$Schema['役割と機能'] = @{ Kind = 'table'; D = 'AD DS・DNS・ファイルサーバー・IISの本体は、他のシートの内容から自動で追加されます。それ以外の機能を記入します。'; Key = @('機能名'); Cols = @(
    New-Item_ '機能名' -R -P '^[A-Za-z0-9\-\.]+$' -W 30 -D 'Get-WindowsFeature の Name（例: Web-Asp-Net45）'
    New-Item_ '状態' choice -Ch 'インストール', '削除' -Def 'インストール' -W 14
    New-Item_ '管理ツール' choice -Ch '含む', '含まない' -Def '含む' -W 14
    New-Item_ '備考' -W 40
) }

$Schema['ローカルグループ'] = @{ Kind = 'table'; D = '無いグループは作成し、メンバーを追加します。記載のないメンバーは削除しません。DCでは使えません。'; Key = @('グループ名'); Cols = @(
    New-Item_ 'グループ名' -R -W 26
    New-Item_ '説明' -W 30
    New-Item_ 'メンバー' list -W 50 -D "複数は ; 区切り。$Account"
) }

$Schema['ローカルユーザー'] = @{ Kind = 'table'; D = 'パスワードは新規作成時だけ設定します。DCでは使えません。'; Key = @('ユーザー名'); Cols = @(
    New-Item_ 'ユーザー名' -R -P '^[^"/\\\[\]:;|=,+*?<>@]{1,20}$'
    New-Item_ 'フルネーム'
    New-Item_ '説明' -W 30
    New-Item_ 'パスワードキー' pwkey -R
    New-Item_ 'パスワード無期限' choice -Ch $YesNo -Def 'いいえ' -W 16
    New-Item_ 'アカウント' choice -Ch $OnOff -Def '有効' -W 12
    New-Item_ '所属グループ' list -W 40 -D '複数は ; 区切り'
) }

$Schema['ファイアウォール'] = @{ Kind = 'table'; D = '追加する規則。RDPの規則は基本情報の設定で有効になります。'; Key = @('規則名'); Cols = @(
    New-Item_ '規則名' -R -W 28
    New-Item_ '方向' choice -R -Ch '受信', '送信' -W 10
    New-Item_ '操作' choice -R -Ch '許可', 'ブロック' -W 10
    New-Item_ 'プロトコル' choice -R -Ch 'TCP', 'UDP', 'ICMPv4', 'Any' -W 12
    New-Item_ 'ポート' list -D '例: 80;443;5000-5010。送信は宛先ポート'
    New-Item_ 'リモートアドレス' list -W 30 -D '例: 192.168.10.0/24。空欄はすべて'
    New-Item_ 'プロファイル' list -W 22 -D 'ドメイン;プライベート;パブリック。空欄はすべて'
    New-Item_ '状態' choice -Ch $OnOff -Def '有効' -W 10
) }

$Schema['サービス'] = @{ Kind = 'table'; D = 'サービスの起動設定。'; Key = @('サービス名'); Cols = @(
    New-Item_ 'サービス名' -R -P '^[^/\\"]+$' -W 24 -D '表示名ではなくサービス名（例: Spooler）'
    New-Item_ 'スタートアップ' choice -R -Ch '自動', '自動(遅延)', '手動', '無効' -W 16
    New-Item_ '状態' choice -Ch '実行中', '停止', '指定なし' -Def '指定なし' -W 12
    New-Item_ '備考' -W 40
) }

$Schema['レジストリ'] = @{ Kind = 'table'; D = '個別のレジストリ値。HKLMだけが対象です。'; Key = @('キー', '値の名前'); Cols = @(
    New-Item_ 'キー' -R -P '(?i)^(HKLM|HKEY_LOCAL_MACHINE):?\\.+' -W 60 -D '例: HKLM\SOFTWARE\Policies\...'
    New-Item_ '値の名前' -R -W 26
    New-Item_ '種類' choice -R -Ch 'DWord', 'QWord', 'String', 'ExpandString', 'MultiString', 'Binary' -W 14
    New-Item_ 'データ' -W 30 -D '数値は10進か0x。MultiStringは ; 区切り。Binaryは16進（例: 00 FF）'
    New-Item_ '備考' -W 30
) }

$Schema['AD_OU'] = @{ Kind = 'table'; D = 'DCだけで使います。親のOUを先の行に書きます。'; Key = @('OUパス'); Cols = @(
    New-Item_ 'OUパス' -R -P $NoDnChars -W 40 -D '上位から / 区切り（例: 東京/営業部）'
    New-Item_ '説明' -W 40
    New-Item_ '削除保護' choice -Ch $YesNo -Def 'はい' -W 12
) }

$Schema['AD_グループ'] = @{ Kind = 'table'; D = 'DCだけで使います。'; Key = @('グループ名'); Cols = @(
    New-Item_ 'グループ名' -R -P '^[^,+"\\<>;=#/\[\]:|*?@]{1,64}$' -W 26
    New-Item_ 'スコープ' choice -Ch 'グローバル', 'ドメインローカル', 'ユニバーサル' -Def 'グローバル' -W 18
    New-Item_ '種類' choice -Ch 'セキュリティ', '配布' -Def 'セキュリティ' -W 14
    New-Item_ 'OUパス' -P $NoDnChars -W 30 -D '空欄ならUsersコンテナー'
    New-Item_ '説明' -W 30
    New-Item_ '所属先グループ' list -W 34 -D 'このグループを入れる先。複数は ; 区切り'
) }

$Schema['AD_ユーザー'] = @{ Kind = 'table'; D = 'DCだけで使います。パスワードは新規作成時だけ設定します。'; Key = @('ログオン名'); Cols = @(
    New-Item_ 'ログオン名' -R -P '^[^"/\\\[\]:;|=,+*?<>@ ]{1,20}$'
    New-Item_ '姓' -W 12
    New-Item_ '名' -W 12
    New-Item_ '表示名' -R -P $NoDnChars
    New-Item_ 'OUパス' -P $NoDnChars -W 30 -D '空欄ならUsersコンテナー'
    New-Item_ 'メール' -P '^[^@\s]+@[^@\s]+$' -W 28
    New-Item_ 'パスワードキー' pwkey -R
    New-Item_ '初回ログオン時に変更' choice -Ch $YesNo -Def 'はい' -W 20
    New-Item_ 'パスワード無期限' choice -Ch $YesNo -Def 'いいえ' -W 16
    New-Item_ 'アカウント' choice -Ch $OnOff -Def '有効' -W 12
    New-Item_ '所属グループ' list -W 34 -D '複数は ; 区切り'
) }

$Schema['DNS_ゾーン'] = @{ Kind = 'table'; D = 'ADドメインのゾーンは自動で作られるため、追加分だけ書きます。'; Key = @('ゾーン'); Cols = @(
    New-Item_ '種類' choice -R -Ch '正引き', '逆引き' -W 12
    New-Item_ 'ゾーン' -R -W 34 -D '正引き: example.local／逆引き: 192.168.10.0/24（/8 /16 /24）'
) }

$Schema['DNS_レコード'] = @{ Kind = 'table'; D = '静的レコード。同名で値の違う既存レコードは削除しません。'; Key = @('ゾーン', '名前', '種類', '値'); Cols = @(
    New-Item_ 'ゾーン' fqdn -R -W 34 -D '逆引きは 10.168.192.in-addr.arpa の形'
    New-Item_ '名前' -R -W 20 -D 'ゾーン自身は @'
    New-Item_ '種類' choice -R -Ch 'A', 'CNAME', 'PTR', 'MX', 'TXT' -W 10
    New-Item_ '値' -R -W 40 -D 'MXは「10 mail.example.local」の形'
) }

$Schema['共有'] = @{ Kind = 'table'; D = '共有アクセス許可は記載どおりにそろえます（記載のない許可は外します）。'; Key = @('共有名'); Cols = @(
    New-Item_ '共有名' -R -P '^[^"/\\\[\]:|<>+=;,*?]{1,80}$'
    New-Item_ 'パス' path -R -W 34 -D '無ければ作成'
    New-Item_ '説明' -W 28
    New-Item_ 'フルコントロール' list -W 30 -D "複数は ; 区切り。$Account"
    New-Item_ '変更' list -W 30
    New-Item_ '読み取り' list -W 30
    New-Item_ 'アクセスベースの列挙' choice -Ch $OnOff -Def '有効' -W 20 -D '権限のないフォルダーを見せない'
    New-Item_ 'オフライン利用' choice -Ch '許可', '不可' -Def '不可' -W 16
) }

$Schema['NTFS権限'] = @{ Kind = 'table'; D = '同じパスの行をまとめて設定します。継承を「切断」にするパスは、SYSTEMとAdministratorsのフルコントロールも書きます。'; Key = @('パス', 'アカウント', '許可/拒否', '適用先'); Cols = @(
    New-Item_ 'パス' path -R -W 34 -D '無ければ作成'
    New-Item_ '継承' choice -Ch '継続', '切断' -Def '継続' -W 10
    New-Item_ 'アカウント' -R -W 28 -D $Account
    New-Item_ '許可/拒否' choice -Ch '許可', '拒否' -Def '許可' -W 12
    New-Item_ '権限' choice -R -Ch 'フルコントロール', '変更', '読み取りと実行', '読み取り', '書き込み' -W 18
    New-Item_ '適用先' choice -Ch 'フォルダーと配下すべて', 'このフォルダーのみ', '配下のみ' -Def 'フォルダーと配下すべて' -W 24
) }

$Schema['IIS_アプリプール'] = @{ Kind = 'table'; D = 'IISのアプリケーションプール。'; Key = @('プール名'); Cols = @(
    New-Item_ 'プール名' -R -P '^[^/\\"|<>&*?\[\]]{1,64}$' -W 24
    New-Item_ '.NET CLR' choice -Ch 'v4.0', 'なし' -Def 'v4.0' -W 12 -D 'ASP.NET Coreや静的サイトは「なし」'
    New-Item_ 'パイプライン' choice -Ch '統合', 'クラシック' -Def '統合' -W 14
    New-Item_ '32ビット' choice -Ch $OnOff -Def '無効' -W 12
    New-Item_ '開始モード' choice -Ch 'OnDemand', 'AlwaysRunning' -Def 'OnDemand' -W 16
    New-Item_ '実行アカウント' -W 26 -D '空欄ならApplicationPoolIdentity'
    New-Item_ 'パスワードキー' pwkey -D '実行アカウントを書いたとき必須'
) }

$Schema['IIS_サイト'] = @{ Kind = 'table'; D = '1つのサイトに複数のバインドを付けるときは、同じサイト名で行を増やします。'; Key = @('サイト名', 'プロトコル', 'IPアドレス', 'ポート', 'ホスト名'); Cols = @(
    New-Item_ 'サイト名' -R -P '^[^/\\"|<>&*?\[\]:;]{1,64}$' -W 22
    New-Item_ '物理パス' path -R -W 34 -D '無ければ作成'
    New-Item_ 'プール名' -R -W 22
    New-Item_ 'プロトコル' choice -R -Ch 'http', 'https' -W 12
    New-Item_ 'IPアドレス' ip -D '空欄はすべて'
    New-Item_ 'ポート' int -R -Min 1 -Max 65535 -W 10
    New-Item_ 'ホスト名' fqdn -W 28
    New-Item_ '証明書の拇印' -P '^[0-9A-Fa-f ]{40,60}$' -W 46 -D 'httpsで必須。先にコンピューターの「個人」ストアへ取り込む'
) }
