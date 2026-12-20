<#
.SYNOPSIS
  jmeter_scrn_tool.ps1 v1.0.0 （Windows 11 用 / Windows PowerShell 5.1）

.DESCRIPTION
  画面（Web 画面）の操作の定義（scrn_definition.xlsx / CSV）から、Apache JMeter 5.6.3 の GUI で実行する
  画面テスト用の JMX を生成するツールです。
  生成した JMX は JMeter の GUI で開き、「開始」ボタン（緑の右向き矢印）で実行し、実行中は GUI のリスナーで監視して、
  「停止」ボタン（赤い STOP 標識）・「シャットダウン」ボタンで止めます（ループ回数 -1 = 無限の場合）。
  セッション維持（クッキー）・CSRF トークン / ViewState の引継ぎ・セッション切れ検出・思考時間・埋め込みリソースなど、
  画面テストの要素は scrn_definition.xlsx の「差し込み要素」シートで、必須 / 任意として差し込み・取り外しできます。
  追加モジュール・Excel のインストールは不要です（xlsx は ZIP + XML として直接読み書きします）。

  実行ポリシーで .ps1 の実行が禁止されている場合は、同じフォルダの jmeter_scrn_tool.bat から実行してください。

.EXAMPLE
  .\jmeter_scrn_tool.bat init
  .\jmeter_scrn_tool.bat generate -i input\scrn_definition.xlsx
  .\jmeter_scrn_tool.bat gui -t output\scrn_test.jmx
  .\jmeter_scrn_tool.bat manual
#>
param(
    [Parameter(Position = 0)][string]$Command = 'help',
    [Alias('i')][string]$InputFile = '',
    [Alias('s')][string]$SettingsFile = '',
    [Alias('e')][string]$ElementsFile = '',
    [Alias('o')][string]$OutDir = '',
    [Alias('n')][string]$JmxName = '',
    [Alias('f')][switch]$Force,
    [Alias('t')][string]$Jmx = '',
    [string]$JMeterHome = '',
    [string]$Heap = '',
    [string[]]$Prop = @(),
    [switch]$DryRun
)

Set-StrictMode -Version 2.0
$ErrorActionPreference = 'Stop'
$script:ToolVersion = '1.0.0'
$script:Warnings = New-Object System.Collections.Generic.List[string]
try { Add-Type -AssemblyName System.IO.Compression } catch { }
try { Add-Type -AssemblyName System.IO.Compression.FileSystem } catch { }

$script:SpecJson = @'
{
 "tool": {
  "name": "jmeter_scrn_tool",
  "version": "1.0.0",
  "jmeter": "5.6.3"
 },
 "settings": [
  {
   "category": "基本",
   "key": "test_plan_name",
   "label": "テストプラン名",
   "default": "画面テスト",
   "type": "text",
   "desc": "JMeter の GUI に表示されるテストプラン名"
  },
  {
   "category": "基本",
   "key": "output_file",
   "label": "出力JMXファイル名",
   "default": "scrn_test.jmx",
   "type": "text",
   "desc": "生成する JMX のファイル名（英数字・_・-・. 以外の文字は _ に置き換えます）。GUI 起動用の「JMX名_gui.bat」・手順書「JMX名_gui_guide.txt」もこの名前で作ります"
  },
  {
   "category": "基本",
   "key": "base_url",
   "label": "ベースURL",
   "default": "",
   "type": "text",
   "template": "http://localhost:8080",
   "desc": "画面一覧の URL が「/」で始まる場合に先頭に付ける URL（例: https://app.example.com/myapp）。接続先は共通変数 PROTOCOL / HOST / PORT になり、GUI の「共通変数」または -JHOST=… で切り替えられます"
  },
  {
   "category": "基本",
   "key": "content_encoding",
   "label": "文字コード",
   "default": "UTF-8",
   "type": "text",
   "desc": "送信データ（フォーム・本文）の文字コード。Shift_JIS の画面は Shift_JIS（Windows-31J）にします"
  },
  {
   "category": "負荷",
   "key": "threads",
   "label": "スレッド数（同時ユーザー数）",
   "default": "5",
   "type": "int",
   "desc": "同時に画面を操作する仮想ユーザー数。共通変数 THREADS（GUI で変更可。-JTHREADS）"
  },
  {
   "category": "負荷",
   "key": "ramp_up",
   "label": "ランプアップ(秒)",
   "default": "10",
   "type": "int",
   "desc": "全スレッドが動き始めるまでの秒数（この秒数をかけて少しずつ開始）。共通変数 RAMP_UP（-JRAMP_UP）"
  },
  {
   "category": "負荷",
   "key": "loops",
   "label": "ループ回数",
   "default": "-1",
   "type": "int",
   "desc": "各スレッドが画面一覧を繰り返す回数。-1 = 無限（GUI の停止ボタンで止めるまで繰り返す）。1 にすると 1 回だけ通して動作確認できます。共通変数 LOOPS（-JLOOPS）"
  },
  {
   "category": "負荷",
   "key": "duration",
   "label": "実行時間(秒)",
   "default": "",
   "type": "int",
   "desc": "指定するとスケジューラを有効にし、この秒数で自動的に終了します（空欄 = 停止ボタンで止めるまで）。共通変数 DURATION（-JDURATION）"
  },
  {
   "category": "負荷",
   "key": "on_sample_error",
   "label": "エラー時の動作",
   "default": "continue",
   "type": "enum",
   "choices": [
    "continue",
    "startnextloop",
    "stopthread",
    "stoptest",
    "stoptestnow"
   ],
   "desc": "リクエストが失敗したときの動作。continue = 続行 / startnextloop = 次のループへ / stopthread = スレッド停止 / stoptest = テスト停止 / stoptestnow = 即時停止（ログイン失敗・セッション切れは下の login_failure_action / session_expired_action で別に指定します）"
  },
  {
   "category": "負荷",
   "key": "throughput_per_min",
   "label": "目標スループット(件/分)",
   "default": "60",
   "type": "int",
   "desc": "差し込み要素 throughput_timer（スループット制御）の目標値（全スレッドのリクエストの合計。-JTHROUGHPUT）"
  },
  {
   "category": "ログイン・セッション",
   "key": "login_mode",
   "label": "ログイン方式",
   "default": "each",
   "type": "enum",
   "choices": [
    "each",
    "once"
   ],
   "desc": "each = 毎回ログイン（1 回の反復 = ログイン → 業務の画面 → ログアウト。反復ごとにクッキーを消して新しいセッションにする）/ once = 初回のみログイン（スレッドごとに最初の 1 回だけログインし、業務の画面を繰り返す。セッション切れを検出したら次の反復でログインし直す。ログアウトの行は無効で生成）"
  },
  {
   "category": "ログイン・セッション",
   "key": "login_failure_action",
   "label": "ログイン失敗時の動作",
   "default": "next_iteration",
   "type": "enum",
   "choices": [
    "next_iteration",
    "continue",
    "stop_thread"
   ],
   "desc": "処理区分「ログイン」のリクエストが 1 件でも失敗したとき。next_iteration = 業務の画面を飛ばして次の反復へ（次の反復でログインし直す）/ continue = そのまま業務の画面へ / stop_thread = スレッドを停止"
  },
  {
   "category": "ログイン・セッション",
   "key": "session_login_url",
   "label": "ログイン画面のURL",
   "default": "",
   "type": "text",
   "desc": "業務の画面の応答の最終 URL（リダイレクト後）がこの画面ならセッション切れとします。「/」で始まり、記号 \\ * ( ) [ ] { } | ^ $ を含まない値はパスの完全一致（例: /login、/login.html。? より後ろは無視）、それ以外は URL に対する正規表現（例: /login\\?.*timeout、.*(login|signin).*）。空欄 = 処理区分「ログイン」の最初の GET の行のパス"
  },
  {
   "category": "ログイン・セッション",
   "key": "session_expired_texts",
   "label": "セッション切れの文言",
   "default": "セッションがタイムアウト,セッションの有効期限が切れ",
   "type": "text",
   "desc": "業務の画面の応答にこの文言のどれかが含まれていればセッション切れとします（カンマ区切り。文字としてのカンマは \\,）。空欄 = 文言では判定しない"
  },
  {
   "category": "ログイン・セッション",
   "key": "session_expired_action",
   "label": "セッション切れ時の動作",
   "default": "next_iteration",
   "type": "enum",
   "choices": [
    "next_iteration",
    "fail",
    "log",
    "stop_thread"
   ],
   "desc": "next_iteration = 失敗として記録し、この反復の残りの画面を飛ばして次の反復へ（初回のみログインはログインし直す）/ fail = 失敗として記録して続行 / log = jmeter.log に警告を書くだけ（成功のまま）/ stop_thread = 失敗にしてスレッドを停止"
  },
  {
   "category": "ログイン・セッション",
   "key": "cookie_clear_each_iteration",
   "label": "反復ごとにクッキーを消す",
   "default": "auto",
   "type": "enum",
   "choices": [
    "auto",
    "true",
    "false"
   ],
   "desc": "auto = ログイン方式 each は消す（毎回新しいセッション）・once は消さない（セッションを続ける）/ true = 消す / false = 消さない。キャッシュ管理も同じ"
  },
  {
   "category": "ログイン・セッション",
   "key": "cookies",
   "label": "事前設定クッキー",
   "default": "",
   "type": "lines",
   "desc": "最初から送信するクッキー（言語設定など）。「名前=値」を改行区切り"
  },
  {
   "category": "ログイン・セッション",
   "key": "cookie_domain",
   "label": "クッキーのドメイン",
   "default": "",
   "type": "text",
   "desc": "事前設定クッキーのドメイン。空欄 = 1 つ目の接続先（${HOST}）"
  },
  {
   "category": "CSRF・トークン",
   "key": "token_names",
   "label": "引き継ぐ hidden 項目",
   "default": "_csrf,csrf_token,csrfmiddlewaretoken,authenticity_token,__RequestVerificationToken,_token,org.apache.struts.taglib.html.TOKEN,javax.faces.ViewState,jakarta.faces.ViewState,__VIEWSTATE,__VIEWSTATEGENERATOR,__EVENTVALIDATION",
   "type": "text",
   "desc": "差し込み要素 token_carry（トークン自動引継ぎ）が、画面の HTML の <input type=\"hidden\">（type の省略も可） / <meta> から取り出してフォーム送信に付ける項目の名前（カンマ区切り。同名は最後の値）。Spring・Rails・Django・Laravel・ASP.NET・Struts・JSF の標準の名前を既定にしています。業務で使う hidden 項目（例: screenId）を足すこともできます"
  },
  {
   "category": "CSRF・トークン",
   "key": "token_header_name",
   "label": "Ajax で送る CSRF ヘッダ",
   "default": "",
   "type": "text",
   "desc": "種別「Ajax」の POST / PUT / PATCH / DELETE に付けるヘッダの名前（例: X-CSRF-TOKEN）。値は取り出した CSRF トークン（${CSRF_TOKEN}）。空欄 = 付けない"
  },
  {
   "category": "画面検証",
   "key": "error_texts",
   "label": "共通エラー文字列",
   "default": "システムエラー,Internal Server Error",
   "type": "text",
   "desc": "差し込み要素 error_page_check（共通エラー画面検出）: すべての画面の応答にこの文字列のどれかが含まれていれば失敗にします（カンマ区切り。文字としてのカンマは \\,）"
  },
  {
   "category": "ブラウザ",
   "key": "user_agent",
   "label": "User-Agent",
   "default": "Mozilla/5.0 (Windows NT 10.0; Win64; x64) AppleWebKit/537.36 (KHTML, like Gecko) Chrome/131.0.0.0 Safari/537.36",
   "type": "text",
   "desc": "ブラウザ共通ヘッダの User-Agent（サーバがブラウザを判定する画面では、実際に使うブラウザの値にします）"
  },
  {
   "category": "ブラウザ",
   "key": "accept_language",
   "label": "Accept-Language",
   "default": "ja,en-US;q=0.9,en;q=0.8",
   "type": "text",
   "desc": "ブラウザ共通ヘッダの Accept-Language"
  },
  {
   "category": "ブラウザ",
   "key": "common_headers",
   "label": "追加の共通ヘッダ",
   "default": "",
   "type": "lines",
   "desc": "すべてのリクエストに付けるヘッダ（「名前: 値」を改行区切り）。ブラウザ共通ヘッダと同じ名前はこちらの値を使います"
  },
  {
   "category": "HTTP",
   "key": "connect_timeout",
   "label": "接続タイムアウト(ms)",
   "default": "10000",
   "type": "int",
   "desc": "-JCONNECT_TIMEOUT"
  },
  {
   "category": "HTTP",
   "key": "response_timeout",
   "label": "応答タイムアウト(ms)",
   "default": "60000",
   "type": "int",
   "desc": "-JRESPONSE_TIMEOUT"
  },
  {
   "category": "HTTP",
   "key": "follow_redirects",
   "label": "リダイレクト追従",
   "default": "true",
   "type": "bool",
   "choices": [
    "true",
    "false"
   ],
   "desc": "true = 3xx 応答の転送先を自動で取得（ブラウザと同じ。1 つの画面操作として計測）"
  },
  {
   "category": "HTTP",
   "key": "keep_alive",
   "label": "KeepAlive",
   "default": "true",
   "type": "bool",
   "choices": [
    "true",
    "false"
   ],
   "desc": "true = 接続を再利用する（ブラウザと同じ）"
  },
  {
   "category": "埋め込みリソース",
   "key": "embedded_parallel",
   "label": "並列ダウンロード数",
   "default": "6",
   "type": "int",
   "desc": "差し込み要素 embedded_resources（埋め込みリソースの取得）で、画像・CSS・JavaScript を同時に取得する数（ブラウザは 6 程度）"
  },
  {
   "category": "埋め込みリソース",
   "key": "embedded_include",
   "label": "取得するURL（正規表現）",
   "default": "",
   "type": "text",
   "desc": "取得する埋め込みリソースの URL の正規表現（URL 全体に一致）。空欄 = 接続先と同じホストのものだけ（外部の CDN・解析タグは取得しない）。* = すべて"
  },
  {
   "category": "埋め込みリソース",
   "key": "embedded_exclude",
   "label": "取得しないURL（正規表現）",
   "default": "",
   "type": "text",
   "desc": "取得しない埋め込みリソースの URL の正規表現（例: .*\\.(woff2?|ico)）。空欄 = 除外なし"
  },
  {
   "category": "思考時間",
   "key": "think_time_ms",
   "label": "既定の思考時間(ms)",
   "default": "3000",
   "type": "int",
   "desc": "画面一覧の「思考時間(ms)」が空欄の画面操作の後に待つ時間（ユーザーが画面を見て次の操作をするまでの時間）"
  },
  {
   "category": "思考時間",
   "key": "think_time_random_ms",
   "label": "思考時間のばらつき(ms)",
   "default": "2000",
   "type": "int",
   "desc": "思考時間に 0～この値のランダムな時間を足します（範囲 2000-5000 で書いた行は除く）。0 = ばらつきなし"
  },
  {
   "category": "思考時間",
   "key": "think_time_rate",
   "label": "思考時間の倍率(%)",
   "default": "100",
   "type": "int",
   "desc": "すべての思考時間に掛ける倍率。0 = 思考時間なし（動作確認用）/ 50 = 半分。共通変数 THINK_TIME_RATE（GUI で変更可。-JTHINK_TIME_RATE）"
  },
  {
   "category": "テストデータ",
   "key": "csv_file",
   "label": "CSVファイル",
   "default": "data/users.csv",
   "type": "text",
   "desc": "差し込み要素 csv_data（テストデータ読込）が読む CSV（ログインユーザーなど。1 行目 = 変数名）。JMX からの相対パスまたは絶対パス。-JCSV_FILE"
  },
  {
   "category": "テストデータ",
   "key": "csv_variables",
   "label": "CSVの変数名",
   "default": "",
   "type": "text",
   "desc": "カンマ区切り。空欄 = 生成時に CSV ファイルの 1 行目を読み取って設定"
  },
  {
   "category": "テストデータ",
   "key": "csv_encoding",
   "label": "CSVの文字コード",
   "default": "UTF-8",
   "type": "text",
   "desc": ""
  },
  {
   "category": "テストデータ",
   "key": "csv_delimiter",
   "label": "CSVの区切り文字",
   "default": ",",
   "type": "text",
   "desc": ""
  },
  {
   "category": "テストデータ",
   "key": "csv_recycle",
   "label": "終端で先頭に戻る",
   "default": "true",
   "type": "bool",
   "choices": [
    "true",
    "false"
   ],
   "desc": "true = 最終行の次は先頭行に戻る（無限ループで使う場合は true）"
  },
  {
   "category": "テストデータ",
   "key": "csv_stop_thread",
   "label": "終端でスレッド停止",
   "default": "false",
   "type": "bool",
   "choices": [
    "true",
    "false"
   ],
   "desc": "true = 最終行まで読んだらスレッドを停止（csv_recycle=false と併用）"
  },
  {
   "category": "テストデータ",
   "key": "csv_share_mode",
   "label": "CSVの共有範囲",
   "default": "all",
   "type": "enum",
   "choices": [
    "all",
    "group",
    "thread"
   ],
   "desc": "all = 全スレッドで 1 行ずつ分け合う（ユーザーが重ならない）/ group = スレッドグループ単位 / thread = スレッドごとに先頭から"
  },
  {
   "category": "変数",
   "key": "user_variables",
   "label": "共通変数",
   "default": "",
   "type": "lines",
   "desc": "「名前=値」を改行区切り。${名前} で参照でき、GUI の「共通変数」で変更、または -J名前=値 で変更できます"
  },
  {
   "category": "変数",
   "key": "counter_name",
   "label": "連番の変数名",
   "default": "SEQ",
   "type": "text",
   "desc": "差し込み要素 counter（連番）の変数名"
  },
  {
   "category": "変数",
   "key": "counter_start",
   "label": "連番の開始値",
   "default": "1",
   "type": "int",
   "desc": ""
  },
  {
   "category": "変数",
   "key": "counter_increment",
   "label": "連番の増分",
   "default": "1",
   "type": "int",
   "desc": ""
  },
  {
   "category": "変数",
   "key": "counter_format",
   "label": "連番の書式",
   "default": "000000",
   "type": "text",
   "desc": "0 埋めの桁数など（Java の DecimalFormat 形式）。空欄 = 書式なし"
  },
  {
   "category": "変数",
   "key": "counter_per_thread",
   "label": "スレッドごとの連番",
   "default": "false",
   "type": "bool",
   "choices": [
    "true",
    "false"
   ],
   "desc": "true = スレッドごとに開始値から採番 / false = 全スレッドで一意"
  },
  {
   "category": "変数",
   "key": "random_name",
   "label": "乱数の変数名",
   "default": "RANDOM_NO",
   "type": "text",
   "desc": "差し込み要素 random_variable（乱数）の変数名"
  },
  {
   "category": "変数",
   "key": "random_min",
   "label": "乱数の最小値",
   "default": "1",
   "type": "int",
   "desc": ""
  },
  {
   "category": "変数",
   "key": "random_max",
   "label": "乱数の最大値",
   "default": "99999",
   "type": "int",
   "desc": ""
  },
  {
   "category": "認証（Basic 認証）",
   "key": "auth_url",
   "label": "Basic認証のURL",
   "default": "",
   "type": "text",
   "desc": "差し込み要素 auth_manager（認証管理）を使う場合: 認証をかける URL の先頭（空欄 = すべての接続先）"
  },
  {
   "category": "認証（Basic 認証）",
   "key": "auth_user",
   "label": "Basic認証のユーザー",
   "default": "",
   "type": "text",
   "desc": "-JAUTH_USER"
  },
  {
   "category": "認証（Basic 認証）",
   "key": "auth_password",
   "label": "Basic認証のパスワード",
   "default": "",
   "type": "text",
   "desc": "-JAUTH_PASSWORD"
  },
  {
   "category": "結果出力",
   "key": "result_dir",
   "label": "結果出力フォルダ",
   "default": "~/results",
   "type": "text",
   "desc": "結果ファイル（result.jtl・error_detail.xml・scrn_result.log・run_info.txt・jmeter.log の写し）を、この下の「JMX名_日時」のフォルダに出力します（開始ボタンを押すたびに新しいフォルダ）。~/ = JMX のフォルダ。-JRESULT_DIR"
  },
  {
   "category": "結果出力",
   "key": "gui_live_graphs",
   "label": "統計レポートと応答時間グラフ",
   "default": "true",
   "type": "bool",
   "choices": [
    "true",
    "false"
   ],
   "desc": "true = 差し込み要素の設定に従う / false = 長時間の GUI 実行でメモリ使用量を抑えるため、統計レポートと応答時間グラフの ON を DISABLE に変更。90% Line は終了後の Excel レポートで確認します"
  },
  {
   "category": "結果出力",
   "key": "view_tree_errors_only",
   "label": "結果ツリーはエラーのみ",
   "default": "true",
   "type": "bool",
   "choices": [
    "true",
    "false"
   ],
   "desc": "true = 結果ツリーに失敗したリクエストだけを表示（負荷をかける間の GUI の負担を抑える）/ false = すべて表示（動作確認用）"
  },
  {
   "category": "結果出力",
   "key": "log_response",
   "label": "結果ログの本文出力",
   "default": "error",
   "type": "enum",
   "choices": [
    "none",
    "error",
    "all"
   ],
   "desc": "scrn_result.log に本文を書くか。none = 書かない / error = 失敗時のみ / all = すべて。-JLOG_RESPONSE"
  },
  {
   "category": "結果出力",
   "key": "log_max_chars",
   "label": "本文の最大文字数",
   "default": "1000",
   "type": "int",
   "desc": "-JLOG_MAX_CHARS"
  },
  {
   "category": "環境（GUI の起動）",
   "key": "jmeter_home",
   "label": "JMETER_HOME",
   "default": "",
   "type": "text",
   "desc": "JMeter のインストールフォルダ（例: C:\\apache-jmeter-5.6.3）。gui コマンドと「JMX名_gui.bat」が使います。空欄 = 環境変数 JMETER_HOME → PATH → よく使うフォルダの順に探します"
  },
  {
   "category": "環境（GUI の起動）",
   "key": "java_home",
   "label": "JAVA_HOME",
   "default": "",
   "type": "text",
   "desc": "Java（17 以上）のフォルダ（例: C:\\Program Files\\Eclipse Adoptium\\jdk-17）。空欄 = 既存の環境変数 JAVA_HOME / PATH"
  },
  {
   "category": "環境（GUI の起動）",
   "key": "heap",
   "label": "HEAP",
   "default": "-Xms1g -Xmx1g -XX:MaxMetaspaceSize=256m",
   "type": "text",
   "desc": "JMeter（JVM）のヒープ。サイズ（例: 2g）または JVM 引数（例: -Xms2g -Xmx2g）。GUI で多くのスレッドを動かす場合は増やします"
  }
 ],
 "columns": [
  {
   "key": "no",
   "header": "No",
   "aliases": [
    "番号",
    "no."
   ],
   "required": false,
   "width": 6,
   "hint": "#説明",
   "desc": "番号（警告の表示・JMX のコメントに使用。空欄可）。上の行から順に実行します。# で始まる行は読み飛ばします",
   "example": "1"
  },
  {
   "key": "enabled",
   "header": "有効",
   "aliases": [
    "enabled",
    "有効/無効",
    "有効フラグ"
   ],
   "required": false,
   "width": 6,
   "hint": "Y / N",
   "desc": "Y = 有効、N = 無効化した状態で生成（GUI で有効にできます）。空欄 = Y",
   "example": "Y"
  },
  {
   "key": "screen_id",
   "header": "画面ID",
   "aliases": [
    "screen_id",
    "画面番号",
    "画面コード"
   ],
   "required": false,
   "width": 9,
   "hint": "任意（例: SC01）",
   "desc": "画面の ID。画面操作（トランザクション）の名前に付けます",
   "example": "SC01"
  },
  {
   "key": "screen_name",
   "header": "画面名",
   "aliases": [
    "screen_name",
    "screen",
    "画面"
   ],
   "required": false,
   "width": 12,
   "hint": "例: ログイン",
   "desc": "画面の名前",
   "example": "ログイン"
  },
  {
   "key": "action",
   "header": "操作",
   "aliases": [
    "action",
    "operation",
    "操作名",
    "イベント"
   ],
   "required": false,
   "width": 16,
   "hint": "例: 初期表示 / 検索ボタン押下",
   "desc": "画面での操作。画面ID・画面名・操作が同じ連続した行は 1 つの画面操作（Transaction Controller）にまとめ、その応答時間の合計を「画面の応答時間」として計測します（例: ログインボタン押下の POST と、表示されたメニュー画面が呼ぶ Ajax）",
   "example": "初期表示"
  },
  {
   "key": "step_type",
   "header": "処理区分",
   "aliases": [
    "step_type",
    "区分",
    "ログイン区分",
    "セッション区分"
   ],
   "required": false,
   "width": 9,
   "hint": "ログイン / 業務 / ログアウト",
   "desc": "ログイン = ログイン画面の表示・ログインの送信（セッション切れ検出の対象外。初回のみログインでは未ログインのときだけ実行）/ 業務 = それ以外の画面 / ログアウト = ログアウト（初回のみログインでは無効で生成）。空欄 = 業務",
   "example": "ログイン"
  },
  {
   "key": "request_type",
   "header": "種別",
   "aliases": [
    "request_type",
    "type",
    "リクエスト種別"
   ],
   "required": false,
   "width": 7,
   "hint": "画面 / Ajax",
   "desc": "画面 = 画面（HTML）の取得・フォームの送信（埋め込みリソースを取得）/ Ajax = 画面内の非同期通信（XMLHttpRequest・fetch。X-Requested-With と JSON 用の Accept を付け、埋め込みリソースは取得しない）。空欄 = 画面",
   "example": "画面"
  },
  {
   "key": "name",
   "header": "リクエスト名",
   "aliases": [
    "name",
    "名前",
    "api名",
    "api"
   ],
   "required": false,
   "width": 16,
   "hint": "任意",
   "desc": "HTTP リクエストの名前（レポートのラベル S01-1_リクエスト名）。空欄 = メソッドとパス",
   "example": "ログイン画面"
  },
  {
   "key": "method",
   "header": "メソッド",
   "aliases": [
    "method",
    "httpメソッド",
    "httpmethod"
   ],
   "required": true,
   "width": 8,
   "hint": "GET / POST",
   "desc": "HTTP メソッド（画面は通常 GET / POST）",
   "example": "GET"
  },
  {
   "key": "url",
   "header": "URL",
   "aliases": [
    "url",
    "パス",
    "エンドポイント",
    "endpoint"
   ],
   "required": true,
   "width": 30,
   "hint": "必須（/パス または https://～）",
   "desc": "「/」で始まるパス（設定 base_url の後に付けます）または完全な URL。${変数} 可。? 以降のクエリも可",
   "example": "/login"
  },
  {
   "key": "query",
   "header": "クエリパラメータ",
   "aliases": [
    "query",
    "params",
    "クエリ"
   ],
   "required": false,
   "width": 20,
   "hint": "名前=値（改行 / & 区切り）",
   "desc": "URL のクエリパラメータ",
   "example": ""
  },
  {
   "key": "body_type",
   "header": "送信形式",
   "aliases": [
    "body_type",
    "bodytype",
    "ボディ形式",
    "形式"
   ],
   "required": false,
   "width": 9,
   "hint": "auto / form / multipart / json / xml / raw",
   "desc": "送信データの形式。form = 画面の入力項目（application/x-www-form-urlencoded）/ multipart = ファイル送信のフォーム / json・xml・raw = 本文をそのまま送信。空欄 = auto（「名前=値」なら form、{ や [ で始まれば json）",
   "example": "form"
  },
  {
   "key": "body",
   "header": "送信データ",
   "aliases": [
    "body",
    "リクエストボディ",
    "ボディ",
    "フォーム",
    "フォーム項目",
    "postパラメータ"
   ],
   "required": false,
   "width": 28,
   "hint": "名前=値（改行区切り）/ JSON 等",
   "desc": "POST などで送る画面の入力項目（form は「名前=値」を改行区切り。値の & は %26）または本文。multipart のファイルは「名前=@ファイルのパス」（JMX のフォルダからの相対パスまたは絶対パス。;type=MIME で種類を指定可）。CSRF トークン・ViewState などの hidden 項目は、差し込み要素 token_carry が自動で付けるため書かなくてかまいません",
   "example": "userId=${USER_ID}\npassword=${PASSWORD}"
  },
  {
   "key": "headers",
   "header": "ヘッダ",
   "aliases": [
    "headers",
    "header",
    "リクエストヘッダ"
   ],
   "required": false,
   "width": 20,
   "hint": "名前: 値（改行区切り）",
   "desc": "このリクエストだけに付けるヘッダ（全リクエスト共通はブラウザ共通ヘッダ・設定 common_headers）",
   "example": ""
  },
  {
   "key": "embedded",
   "header": "埋め込みリソース",
   "aliases": [
    "embedded",
    "埋込リソース",
    "リソース取得"
   ],
   "required": false,
   "width": 9,
   "hint": "Y / N",
   "desc": "画面の画像・CSS・JavaScript を取得するか（差し込み要素 embedded_resources が ON の場合）。空欄 = 種別「画面」は Y・「Ajax」は N",
   "example": ""
  },
  {
   "key": "think_ms",
   "header": "思考時間(ms)",
   "aliases": [
    "think_ms",
    "think_time",
    "待機時間(ms)",
    "待機時間",
    "wait_ms"
   ],
   "required": false,
   "width": 10,
   "hint": "3000 / 2000-5000 / 0",
   "desc": "この画面操作の後に待つ時間（ユーザーが画面を見て次の操作をするまで）。空欄 = 設定 think_time_ms、0 = 待たない、2000-5000 = 2～5 秒の一様乱数。1 つの画面操作の行に複数書いた場合は最後の値",
   "example": "3000"
  },
  {
   "key": "expected_status",
   "header": "期待ステータス",
   "aliases": [
    "status",
    "expected_status",
    "ステータス"
   ],
   "required": false,
   "width": 9,
   "hint": "200 / 200,302",
   "desc": "期待する HTTP ステータス（リダイレクト後の最終の応答。カンマ区切りで複数可）。空欄 = 検証しない（JMeter は 400 以上を失敗とします）",
   "example": "200"
  },
  {
   "key": "expected_text",
   "header": "画面検証文字列",
   "aliases": [
    "expected_text",
    "応答検証文字列",
    "検証文字列",
    "assert"
   ],
   "required": false,
   "width": 22,
   "hint": "文字列（改行区切り）",
   "desc": "正しい画面が表示されたことを確かめる文字列（例: <title>メニュー</title>）。複数書くとすべて含む場合に成功。ログインの行には、ログイン後の画面にだけある文字列を書いてください",
   "example": "<title>ログイン</title>"
  },
  {
   "key": "error_text",
   "header": "エラー検出文字列",
   "aliases": [
    "error_text",
    "custom_error_text",
    "カスタムエラー文字列",
    "エラー文字列"
   ],
   "required": false,
   "width": 20,
   "hint": "文字列（カンマ区切り）",
   "desc": "応答にこの文字列のどれかが含まれると失敗にします（HTTP 200 で返るエラー画面・入力エラーの検出。文字としてのカンマは \\,）。全画面共通の文字列は差し込み要素 error_page_check（設定 error_texts）",
   "example": ""
  },
  {
   "key": "max_time_ms",
   "header": "応答時間上限(ms)",
   "aliases": [
    "max_time",
    "max_time_ms",
    "応答時間上限"
   ],
   "required": false,
   "width": 10,
   "hint": "数値（ms）",
   "desc": "このリクエストの応答時間（埋め込みリソースを含む）がこの時間を超えたら失敗（Duration Assertion）",
   "example": "5000"
  },
  {
   "key": "regex_extract",
   "header": "正規表現抽出",
   "aliases": [
    "regex",
    "regex_extract",
    "正規表現"
   ],
   "required": false,
   "width": 24,
   "hint": "変数名=正規表現（改行区切り）",
   "desc": "応答から ( ) 内を抽出して変数に設定（見つからない場合は NOT_FOUND）",
   "example": "ITEM_ID=/detail\\?id=([0-9]+)"
  },
  {
   "key": "css_extract",
   "header": "CSS抽出",
   "aliases": [
    "css_extract",
    "css",
    "cssセレクタ抽出",
    "cssセレクタ"
   ],
   "required": false,
   "width": 24,
   "hint": "変数名=CSSセレクタ@属性",
   "desc": "画面の HTML から CSS セレクタで値を取り出して変数に設定（CSS Selector Extractor）。@属性 を付けると属性値、付けないと要素の文字列（例: ITEM_ID=input[name=itemId]@value / TITLE=h1）。見つからない場合は NOT_FOUND",
   "example": "SEARCH_ID=input[name=searchId]@value"
  },
  {
   "key": "json_extract",
   "header": "JSON抽出",
   "aliases": [
    "json",
    "json_extract",
    "jsonpath"
   ],
   "required": false,
   "width": 20,
   "hint": "変数名=JSONPath（改行区切り）",
   "desc": "Ajax の応答 JSON から値を抽出して変数に設定（見つからない場合は NOT_FOUND）",
   "example": "NOTICE_COUNT=$.count"
  },
  {
   "key": "pre_script",
   "header": "前処理スクリプト",
   "aliases": [
    "pre",
    "pre_script",
    "前処理"
   ],
   "required": false,
   "width": 22,
   "hint": "Groovy",
   "desc": "リクエストの直前に実行する Groovy（JSR223 PreProcessor）",
   "example": ""
  },
  {
   "key": "post_script",
   "header": "後処理スクリプト",
   "aliases": [
    "post",
    "post_script",
    "後処理"
   ],
   "required": false,
   "width": 22,
   "hint": "Groovy",
   "desc": "リクエストの直後に実行する Groovy（JSR223 PostProcessor）。抽出の後に実行",
   "example": ""
  },
  {
   "key": "comment",
   "header": "備考",
   "aliases": [
    "comment",
    "コメント",
    "メモ"
   ],
   "required": false,
   "width": 18,
   "hint": "任意",
   "desc": "JMeter のコメント欄に設定",
   "example": ""
  }
 ],
 "elements": [
  {
   "key": "http_defaults",
   "name": "HTTPリクエスト初期値",
   "jmeter": "HTTP Request Defaults",
   "cls": "必須",
   "mode": "ON",
   "values": [
    "ON",
    "OFF",
    "DISABLE"
   ],
   "settings": "content_encoding / connect_timeout / response_timeout",
   "desc": "全リクエスト共通の文字コード・タイムアウト・HTTP の実装（HttpClient4）",
   "impact": "タイムアウトが無制限になり、応答の無い画面でスレッドが止まったままになります"
  },
  {
   "key": "browser_headers",
   "name": "ブラウザ共通ヘッダ",
   "jmeter": "HTTP Header Manager",
   "cls": "必須",
   "mode": "ON",
   "values": [
    "ON",
    "OFF",
    "DISABLE"
   ],
   "settings": "user_agent / accept_language / common_headers",
   "desc": "ブラウザと同じ User-Agent・Accept・Accept-Language・Accept-Encoding（gzip）を全リクエストに付けます",
   "impact": "User-Agent が Apache-HttpClient になり、ブラウザ判定・圧縮（gzip）の有無で画面の応答がブラウザと変わることがあります"
  },
  {
   "key": "cookie_manager",
   "name": "クッキー管理（セッション維持）",
   "jmeter": "HTTP Cookie Manager",
   "cls": "必須",
   "mode": "ON",
   "values": [
    "ON",
    "OFF",
    "DISABLE"
   ],
   "settings": "cookie_clear_each_iteration / cookies / cookie_domain",
   "desc": "応答の Set-Cookie（JSESSIONID などのセッション ID）を保存し、以降のリクエストで送ります。画面のセッションを保つために必要です",
   "impact": "セッション ID を送らないため、ログイン後の画面がすべてログイン画面に戻されます"
  },
  {
   "key": "cache_manager",
   "name": "キャッシュ管理（ブラウザキャッシュ）",
   "jmeter": "HTTP Cache Manager",
   "cls": "任意",
   "mode": "ON",
   "values": [
    "ON",
    "OFF",
    "DISABLE"
   ],
   "settings": "cookie_clear_each_iteration（キャッシュも同じ）",
   "desc": "画像・CSS・JavaScript を、ブラウザと同じくキャッシュ（Cache-Control / Expires / ETag）に従って再利用します",
   "impact": "埋め込みリソースを毎回取得するため、ブラウザより通信量・応答時間が大きくなります"
  },
  {
   "key": "auth_manager",
   "name": "認証管理（Basic 認証）",
   "jmeter": "HTTP Authorization Manager",
   "cls": "任意",
   "mode": "OFF",
   "values": [
    "ON",
    "OFF",
    "DISABLE"
   ],
   "settings": "auth_url / auth_user / auth_password",
   "desc": "Basic 認証（ブラウザの認証ダイアログ）がかかった画面の認証情報を送ります",
   "impact": "Basic 認証の画面が 401 になります"
  },
  {
   "key": "transaction",
   "name": "画面操作の計測",
   "jmeter": "Transaction Controller",
   "cls": "必須",
   "mode": "ON",
   "values": [
    "ON",
    "OFF"
   ],
   "settings": "（画面一覧の 画面ID・画面名・操作）",
   "desc": "画面ID・画面名・操作が同じ行を 1 つの画面操作にまとめ、画面の応答時間（リダイレクト・埋め込みリソース・Ajax を含む）を S01_画面名_操作 の名前で計測します",
   "impact": "画面ごとの応答時間が出ず、リクエストごとの応答時間だけになります（jmeter_report の画面別統計が空になります）"
  },
  {
   "key": "login_control",
   "name": "ログイン制御",
   "jmeter": "If Controller / JSR223 Assertion",
   "cls": "必須",
   "mode": "ON",
   "values": [
    "ON",
    "OFF"
   ],
   "settings": "login_mode / login_failure_action",
   "desc": "処理区分「ログイン」の行を、ログイン方式（毎回 / 初回のみ）に合わせて実行し、ログインに失敗したら業務の画面を飛ばします",
   "impact": "ログインの行も業務の行と同じく毎回実行し、ログインに失敗しても業務の画面へ進みます"
  },
  {
   "key": "session_check",
   "name": "セッション切れ検出",
   "jmeter": "JSR223 Assertion",
   "cls": "必須",
   "mode": "ON",
   "values": [
    "ON",
    "OFF",
    "DISABLE"
   ],
   "settings": "session_login_url / session_expired_texts / session_expired_action",
   "desc": "業務の画面でログイン画面に戻された応答・タイムアウトの文言を検出し、セッション切れとして記録します（初回のみログインはログインし直します）",
   "impact": "セッションが切れてログイン画面が返っても HTTP 200 のため成功として記録され、応答時間が実態より短く見えます"
  },
  {
   "key": "token_carry",
   "name": "トークン自動引継ぎ（CSRF・ViewState）",
   "jmeter": "JSR223 PostProcessor / PreProcessor",
   "cls": "必須",
   "mode": "ON",
   "values": [
    "ON",
    "OFF",
    "DISABLE"
   ],
   "settings": "token_names / token_header_name",
   "desc": "画面の hidden 項目（CSRF トークン・ViewState など）を取り出し、次のフォーム送信に自動で付けます（ブラウザの動きと同じ）",
   "impact": "CSRF トークン・ViewState を送らないため、フォームの送信が 403 やエラー画面になります（送信データに ${CSRF_TOKEN} などを書いた場合を除く）"
  },
  {
   "key": "error_page_check",
   "name": "共通エラー画面検出",
   "jmeter": "Response Assertion",
   "cls": "任意",
   "mode": "ON",
   "values": [
    "ON",
    "OFF",
    "DISABLE"
   ],
   "settings": "error_texts",
   "desc": "すべての画面の応答に、共通のエラー文字列（設定 error_texts）のどれかが含まれていれば失敗にします",
   "impact": "HTTP 200 で返るエラー画面を、画面一覧の「エラー検出文字列」を書いた行でしか検出できません"
  },
  {
   "key": "screen_assertion",
   "name": "画面検証",
   "jmeter": "Response Assertion / Duration Assertion",
   "cls": "必須",
   "mode": "ON",
   "values": [
    "ON",
    "OFF",
    "DISABLE"
   ],
   "settings": "（画面一覧の 期待ステータス・画面検証文字列・エラー検出文字列・応答時間上限）",
   "desc": "画面一覧に書いた期待ステータス・画面検証文字列・エラー検出文字列・応答時間上限で、正しい画面が表示されたかを確かめます",
   "impact": "画面の中身を確かめないため、エラー画面でも HTTP の成功（400 未満）なら成功として記録されます"
  },
  {
   "key": "think_time",
   "name": "思考時間",
   "jmeter": "Flow Control Action + Uniform Random Timer",
   "cls": "任意",
   "mode": "ON",
   "values": [
    "ON",
    "OFF",
    "DISABLE"
   ],
   "settings": "think_time_ms / think_time_random_ms / think_time_rate",
   "desc": "画面操作の後に、ユーザーが画面を見て次の操作をするまでの時間を待ちます（GUI の共通変数 THINK_TIME_RATE で一括して倍率を変えられます）",
   "impact": "待ち時間なしで画面を連続して操作するため、同じスレッド数でも実際のユーザーより大きな負荷になります"
  },
  {
   "key": "embedded_resources",
   "name": "埋め込みリソースの取得",
   "jmeter": "HTTP Request（Retrieve All Embedded Resources）",
   "cls": "任意",
   "mode": "ON",
   "values": [
    "ON",
    "OFF"
   ],
   "settings": "embedded_parallel / embedded_include / embedded_exclude",
   "desc": "画面（種別「画面」）の HTML から画像・CSS・JavaScript を並列で取得し、画面の応答時間に含めます",
   "impact": "HTML だけを取得するため、画面の応答時間がブラウザで表示し終わるまでの時間より短くなります"
  },
  {
   "key": "csv_data",
   "name": "テストデータ読込",
   "jmeter": "CSV Data Set Config",
   "cls": "任意",
   "mode": "ON",
   "values": [
    "ON",
    "OFF",
    "DISABLE"
   ],
   "settings": "csv_file / csv_variables / csv_encoding / csv_delimiter / csv_recycle / csv_stop_thread / csv_share_mode",
   "desc": "ログインユーザーなどの CSV を 1 反復につき 1 行読み込み、列を変数（例: ${USER_ID} ${PASSWORD}）に設定します",
   "impact": "CSV の変数（${USER_ID} など）が値に置き換わらず、そのままの文字で送信されます"
  },
  {
   "key": "counter",
   "name": "連番",
   "jmeter": "Counter",
   "cls": "任意",
   "mode": "OFF",
   "values": [
    "ON",
    "OFF",
    "DISABLE"
   ],
   "settings": "counter_name / counter_start / counter_increment / counter_format / counter_per_thread",
   "desc": "反復ごとに連番を変数（既定 ${SEQ}）に設定します（登録番号の重複を避ける場合など）",
   "impact": ""
  },
  {
   "key": "random_variable",
   "name": "乱数",
   "jmeter": "Random Variable",
   "cls": "任意",
   "mode": "OFF",
   "values": [
    "ON",
    "OFF",
    "DISABLE"
   ],
   "settings": "random_name / random_min / random_max",
   "desc": "反復ごとに乱数を変数（既定 ${RANDOM_NO}）に設定します",
   "impact": ""
  },
  {
   "key": "common_preprocessor",
   "name": "共通前処理",
   "jmeter": "JSR223 PreProcessor",
   "cls": "任意",
   "mode": "OFF",
   "values": [
    "ON",
    "OFF",
    "DISABLE"
   ],
   "settings": "",
   "desc": "全リクエストの直前に毎回実行する Groovy（${REQUEST_ID} ${TIMESTAMP} などを設定。処理を追加できます）",
   "impact": ""
  },
  {
   "key": "common_postprocessor",
   "name": "共通後処理",
   "jmeter": "JSR223 PostProcessor",
   "cls": "任意",
   "mode": "OFF",
   "values": [
    "ON",
    "OFF",
    "DISABLE"
   ],
   "settings": "",
   "desc": "全リクエストの直後に毎回実行する Groovy（${LAST_STATUS} ${LAST_URL} などを設定。処理を追加できます）",
   "impact": ""
  },
  {
   "key": "throughput_timer",
   "name": "スループット制御",
   "jmeter": "Constant Throughput Timer",
   "cls": "任意",
   "mode": "DISABLE",
   "values": [
    "ON",
    "OFF",
    "DISABLE"
   ],
   "settings": "throughput_per_min",
   "desc": "全スレッドのリクエストを 1 分あたり一定の件数に抑えます（無効で生成するため、使う場合は GUI で有効にします）",
   "impact": ""
  },
  {
   "key": "setup_teardown",
   "name": "開始・終了処理",
   "jmeter": "setUp / tearDown Thread Group",
   "cls": "任意",
   "mode": "ON",
   "values": [
    "ON",
    "OFF",
    "DISABLE"
   ],
   "settings": "result_dir",
   "desc": "開始時に実行条件を run_info.txt に記録し、終了時（停止ボタンで止めた場合も）に件数を記録して jmeter.log の写しを結果フォルダに作ります（jmeter_report が読み込みます）",
   "impact": ""
  },
  {
   "key": "summary_report",
   "name": "集計レポート（GUI 監視）",
   "jmeter": "Summary Report",
   "cls": "必須",
   "mode": "ON",
   "values": [
    "ON",
    "OFF",
    "DISABLE"
   ],
   "settings": "",
   "desc": "実行中の画面操作・リクエストごとの件数・平均・最小・最大・エラー率・スループットを GUI に表示します（実行中の監視の中心）",
   "impact": "GUI で件数・エラー率を確かめる画面が無くなります"
  },
  {
   "key": "aggregate_report",
   "name": "統計レポート（GUI 監視）",
   "jmeter": "Aggregate Report",
   "cls": "任意",
   "mode": "ON",
   "values": [
    "ON",
    "OFF",
    "DISABLE"
   ],
   "settings": "gui_live_graphs",
   "desc": "実行中の中央値・90% / 95% / 99% の応答時間（パーセンタイル）を GUI に表示します",
   "impact": ""
  },
  {
   "key": "response_time_graph",
   "name": "応答時間グラフ（GUI 監視）",
   "jmeter": "Response Time Graph",
   "cls": "任意",
   "mode": "ON",
   "values": [
    "ON",
    "OFF",
    "DISABLE"
   ],
   "settings": "gui_live_graphs",
   "desc": "画面操作ごとの応答時間の推移をグラフで表示します（［Display Graph］で表示）",
   "impact": ""
  },
  {
   "key": "view_results_tree",
   "name": "結果ツリー（GUI 監視）",
   "jmeter": "View Results Tree",
   "cls": "任意",
   "mode": "ON",
   "values": [
    "ON",
    "OFF",
    "DISABLE"
   ],
   "settings": "view_tree_errors_only",
   "desc": "失敗したリクエストの送信内容・応答（画面の HTML）を GUI で確かめます（既定はエラーのみ）",
   "impact": ""
  },
  {
   "key": "jtl_writer",
   "name": "結果ファイル出力（result.jtl）",
   "jmeter": "Simple Data Writer",
   "cls": "必須",
   "mode": "ON",
   "values": [
    "ON",
    "OFF",
    "DISABLE"
   ],
   "settings": "result_dir",
   "desc": "すべての画面操作・リクエストの結果を result.jtl（CSV）に書きます。jmeter_report の Excel レポートの元データです",
   "impact": "result.jtl が作られないため、jmeter_report で Excel レポートを作れません"
  },
  {
   "key": "error_writer",
   "name": "エラー詳細出力（error_detail.xml）",
   "jmeter": "Simple Data Writer",
   "cls": "任意",
   "mode": "ON",
   "values": [
    "ON",
    "OFF",
    "DISABLE"
   ],
   "settings": "result_dir",
   "desc": "失敗したリクエストだけを、送信内容・応答の全文付きで error_detail.xml に書きます（結果ツリーで読み込めます）",
   "impact": ""
  },
  {
   "key": "result_log",
   "name": "結果ログ出力（scrn_result.log）",
   "jmeter": "JSR223 Listener",
   "cls": "任意",
   "mode": "ON",
   "values": [
    "ON",
    "OFF",
    "DISABLE"
   ],
   "settings": "log_response / log_max_chars",
   "desc": "画面操作・リクエストの結果を 1 件 1 行で scrn_result.log に書きます（実行中もメモ帳で確認できます）",
   "impact": ""
  },
  {
   "key": "summariser",
   "name": "定期サマリー（jmeter.log）",
   "jmeter": "Generate Summary Results",
   "cls": "任意",
   "mode": "ON",
   "values": [
    "ON",
    "OFF",
    "DISABLE"
   ],
   "settings": "",
   "desc": "30 秒ごとの件数・平均・エラー率を jmeter.log（GUI のログビューア）に書きます（jmeter_report のログ分析で推移を確認できます）",
   "impact": ""
  },
  {
   "key": "debug_sampler",
   "name": "変数確認（デバッグ）",
   "jmeter": "Debug Sampler",
   "cls": "任意",
   "mode": "DISABLE",
   "values": [
    "ON",
    "OFF",
    "DISABLE"
   ],
   "settings": "",
   "desc": "反復の最後に全変数を結果ツリーに表示します（無効で生成するため、使う場合は GUI で有効にし、結果ツリーをエラーのみでなくします）",
   "impact": ""
  }
 ],
 "sample_rows": [
  {
   "no": "1",
   "enabled": "Y",
   "screen_id": "SC01",
   "screen_name": "ログイン",
   "action": "初期表示",
   "step_type": "ログイン",
   "request_type": "画面",
   "name": "ログイン画面",
   "method": "GET",
   "url": "/login",
   "expected_status": "200",
   "expected_text": "<title>ログイン</title>",
   "think_ms": "2000",
   "comment": "ログイン画面の表示（CSRF トークンは差し込み要素 token_carry が自動で取り出します）"
  },
  {
   "no": "2",
   "enabled": "Y",
   "screen_id": "SC01",
   "screen_name": "ログイン",
   "action": "ログインボタン押下",
   "step_type": "ログイン",
   "request_type": "画面",
   "name": "ログイン認証",
   "method": "POST",
   "url": "/login",
   "body_type": "form",
   "body": "userId=${USER_ID}\npassword=${PASSWORD}",
   "expected_status": "200",
   "expected_text": "<title>メニュー</title>",
   "error_text": "ユーザーIDまたはパスワードが正しくありません",
   "max_time_ms": "5000",
   "comment": "ユーザー・パスワードは data/users.csv（差し込み要素 csv_data）。ログイン後はメニュー画面にリダイレクト"
  },
  {
   "no": "3",
   "enabled": "Y",
   "screen_id": "SC01",
   "screen_name": "ログイン",
   "action": "ログインボタン押下",
   "step_type": "ログイン",
   "request_type": "Ajax",
   "name": "お知らせ件数",
   "method": "GET",
   "url": "/api/notice",
   "expected_status": "200",
   "json_extract": "NOTICE_COUNT=$.count",
   "think_ms": "3000",
   "comment": "メニュー画面が表示時に呼ぶ Ajax（同じ画面操作にまとめ、画面が表示されるまでの時間に含めます）"
  },
  {
   "no": "4",
   "enabled": "Y",
   "screen_id": "SC02",
   "screen_name": "検索",
   "action": "初期表示",
   "request_type": "画面",
   "name": "検索画面",
   "method": "GET",
   "url": "/search",
   "expected_status": "200",
   "expected_text": "<title>検索</title>"
  },
  {
   "no": "5",
   "enabled": "Y",
   "screen_id": "SC02",
   "screen_name": "検索",
   "action": "検索ボタン押下",
   "request_type": "画面",
   "name": "検索実行",
   "method": "POST",
   "url": "/search",
   "body_type": "form",
   "body": "keyword=りんご",
   "expected_status": "200",
   "expected_text": "<title>検索結果</title>",
   "max_time_ms": "5000",
   "regex_extract": "ITEM_ID=/detail\\?id=([0-9]+)",
   "css_extract": "SEARCH_ID=input[name=searchId]@value"
  },
  {
   "no": "6",
   "enabled": "Y",
   "screen_id": "SC03",
   "screen_name": "詳細",
   "action": "初期表示",
   "request_type": "画面",
   "name": "商品詳細",
   "method": "GET",
   "url": "/detail?id=${ITEM_ID}",
   "expected_status": "200",
   "expected_text": "<title>詳細</title>",
   "css_extract": "ITEM_NAME=#itemName"
  },
  {
   "no": "7",
   "enabled": "Y",
   "screen_id": "SC04",
   "screen_name": "ログアウト",
   "action": "ログアウト",
   "step_type": "ログアウト",
   "request_type": "画面",
   "name": "ログアウト",
   "method": "GET",
   "url": "/logout",
   "expected_status": "200",
   "expected_text": "<title>ログイン</title>",
   "think_ms": "0"
  }
 ],
 "sample_users": {
  "header": [
   "USER_ID",
   "PASSWORD"
  ],
  "rows": [
   [
    "user001",
    "Passw0rd"
   ],
   [
    "user002",
    "Passw0rd"
   ],
   [
    "user003",
    "Passw0rd"
   ],
   [
    "user004",
    "Passw0rd"
   ],
   [
    "user005",
    "Passw0rd"
   ],
   [
    "user006",
    "Passw0rd"
   ],
   [
    "user007",
    "Passw0rd"
   ],
   [
    "user008",
    "Passw0rd"
   ],
   [
    "user009",
    "Passw0rd"
   ],
   [
    "user010",
    "Passw0rd"
   ]
  ]
 },
 "names": {
  "udv": "[必須] 共通変数 (User Defined Variables)",
  "http_defaults": "@@P@@ HTTPリクエスト初期値 (HTTP Request Defaults)",
  "browser_headers": "@@P@@ ブラウザ共通ヘッダ (HTTP Header Manager)",
  "cookie": "@@P@@ クッキー管理・セッション維持 (HTTP Cookie Manager)",
  "cache": "@@P@@ キャッシュ管理 (HTTP Cache Manager)",
  "auth": "@@P@@ 認証管理・Basic認証 (HTTP Authorization Manager)",
  "setup_tg": "@@P@@ 事前処理 (setUp Thread Group)",
  "setup_start": "@@P@@ テスト開始処理 (JSR223 Sampler)",
  "main_tg": "[必須] 画面操作 (Thread Group)",
  "csv": "@@P@@ テストデータ読込 (CSV Data Set Config)",
  "counter": "@@P@@ 連番 @@NAME@@ (Counter)",
  "random": "@@P@@ 乱数 @@NAME@@ (Random Variable)",
  "common_pre": "@@P@@ 共通前処理 (JSR223 PreProcessor)",
  "common_post": "@@P@@ 共通後処理 (JSR223 PostProcessor)",
  "token_extract": "@@P@@ トークン取得・CSRF/ViewState (JSR223 PostProcessor)",
  "token_inject": "@@P@@ トークン送信・CSRF/ViewState (JSR223 PreProcessor)",
  "session_check": "@@P@@ セッション切れ検出 (JSR223 Assertion)",
  "error_page": "@@P@@ 共通エラー画面検出 (Response Assertion)",
  "throughput": "@@P@@ スループット制御 (Constant Throughput Timer)",
  "login_if": "@@P@@ ログイン・未ログインのときだけ実行 (If Controller)",
  "logout_off": "[任意] ログアウト・初回のみログインのため無効 (Simple Controller)",
  "login_judge": "@@P@@ @@ID@@ ログイン結果の判定 (JSR223 Assertion)",
  "think": "@@P@@ @@ID@@ 思考時間 @@TEXT@@ (Flow Control Action)",
  "think_timer": "@@P@@ @@ID@@ 思考時間 @@TEXT@@ (Uniform Random Timer)",
  "req_headers": "[任意] @@ID@@ ヘッダ (HTTP Header Manager)",
  "req_pre": "[任意] @@ID@@ 前処理 (JSR223 PreProcessor)",
  "req_regex": "[任意] @@ID@@ 正規表現抽出 @@VAR@@ (Regular Expression Extractor)",
  "req_css": "[任意] @@ID@@ CSS抽出 @@VAR@@ (CSS Selector Extractor)",
  "req_json": "[任意] @@ID@@ JSON抽出 @@VAR@@ (JSON Extractor)",
  "req_post": "[任意] @@ID@@ 後処理 (JSR223 PostProcessor)",
  "req_status": "@@P@@ @@ID@@ ステータス検証 @@CODES@@ (Response Assertion)",
  "req_text": "@@P@@ @@ID@@ 画面検証 (Response Assertion)",
  "req_error": "@@P@@ @@ID@@ エラー文字列検出 (Response Assertion)",
  "req_duration": "@@P@@ @@ID@@ 応答時間検証 @@MS@@ms (Duration Assertion)",
  "debug": "@@P@@ 変数確認 (Debug Sampler)",
  "teardown_tg": "@@P@@ 事後処理 (tearDown Thread Group)",
  "teardown_end": "@@P@@ テスト終了処理 (JSR223 Sampler)",
  "summary": "@@P@@ 集計レポート・監視用 (Summary Report)",
  "aggregate": "@@P@@ 統計レポート・監視用 (Aggregate Report)",
  "rtgraph": "@@P@@ 応答時間グラフ・監視用 (Response Time Graph)",
  "view_tree": "@@P@@ 結果ツリー・@@MODE@@ (View Results Tree)",
  "jtl": "@@P@@ 結果ファイル出力 result.jtl (Simple Data Writer)",
  "error_xml": "@@P@@ エラー詳細出力 error_detail.xml (Simple Data Writer)",
  "result_log": "@@P@@ 結果ログ出力 scrn_result.log (JSR223 Listener)",
  "summariser": "@@P@@ 定期サマリー"
 },
 "comments": {
  "test_plan": "jmeter_scrn_tool v@@VERSION@@ で生成（@@DATE@@ / 入力: @@INPUT@@）\n画面テスト用の JMX です。JMeter の GUI で開き、「開始」ボタン（緑の右向き矢印。Ctrl+R）で実行します。\n実行中は「集計レポート」など有効なリスナーで監視し、ループ回数が -1（無限）の場合は\n「停止」ボタン（赤い STOP 標識。Ctrl+.。実行中のリクエストを中断してすぐに停止）または「シャットダウン」ボタン（その右隣。Ctrl+,。実行中のリクエストが終わってから停止）で止めます。\n結果は @@RESULT@@ の下の「@@STEM@@_日時」のフォルダに出力され、jmeter_report.bat で Excel レポートにできます。\n名前が [必須] の要素は画面テストの動作に必要です。[任意] の要素は不要であれば削除・無効化できます（各要素のコメント参照）。\n開始前に GUI のメニュー［実行］→［全て消去］（Ctrl+E）で前回の表示を消すと、監視しやすくなります。",
  "udv": "[必須] 接続先・負荷・結果フォルダの共通変数。値は ${__P(名前,既定値)} 形式のため、GUI でここの値を書き換えるか、\nJMeter の起動時に -J名前=値（例: jmeter -t この JMX -JTHREADS=10）で変更できます。\nスレッドグループ・各リクエストが ${THREADS} ${HOST} などを参照しているため削除しないでください。",
  "udv_protocol": "プロトコル（http / https）。-J@@VAR@@=値 で変更",
  "udv_host": "接続先のホスト名。-J@@VAR@@=値 で変更",
  "udv_port": "ポート番号（空欄 = http は 80 / https は 443）。-J@@VAR@@=値 で変更",
  "udv_threads": "スレッド数（同時に画面を操作する仮想ユーザー数）。-JTHREADS=値",
  "udv_rampup": "ランプアップ秒（全スレッドが動き始めるまでの秒数）。-JRAMP_UP=値",
  "udv_loops": "ループ回数（-1 = 停止ボタンで止めるまで無限に繰り返す / 1 = 1 回だけ通して動作確認）。-JLOOPS=値",
  "udv_duration": "実行時間（秒。この秒数で自動終了）。-JDURATION=値",
  "udv_think": "思考時間の倍率（%）。0 = 思考時間なし（動作確認用）/ 100 = 画面一覧のとおり。-JTHINK_TIME_RATE=値",
  "udv_result": "結果フォルダの親フォルダ（~/ = JMX のフォルダ）。-JRESULT_DIR=値",
  "udv_runid": "今回の実行の ID（開始ボタンを押した日時）。結果は RESULT_DIR の下の RUN_ID のフォルダに出力されます（書き換えないでください）",
  "udv_csrf": "トークン自動引継ぎが画面から取り出した CSRF トークン（取り出す前は空）",
  "udv_user": "共通変数。-J@@VAR@@=値 で変更",
  "http_defaults": "@@P@@ 全リクエスト共通の文字コード・タイムアウト・HTTP の実装（HttpClient4）。\nタイムアウトは -JCONNECT_TIMEOUT / -JRESPONSE_TIMEOUT（ミリ秒）で変更できます。無くすとタイムアウトが無制限になります。",
  "browser_headers": "@@P@@ ブラウザと同じヘッダを全リクエストに付けます（User-Agent・Accept・Accept-Language・Accept-Encoding）。\nリクエスト固有のヘッダは各リクエストの配下にあります（同じ名前の場合はリクエスト側が優先）。",
  "cookie": "@@P@@ セッションを保つためのクッキー管理（応答の Set-Cookie を保存し、以降のリクエストで送信）。反復ごとにクリア = @@CLEAR@@。\n無くすとセッション ID が送られず、ログイン後の画面がログイン画面に戻されます。",
  "cache": "@@P@@ ブラウザキャッシュの再現（Cache-Control / Expires / ETag に従い、画像・CSS・JavaScript を再利用）。反復ごとにクリア = @@CLEAR@@。",
  "auth": "@@P@@ Basic 認証の認証情報（URL・ユーザー・パスワード）。ユーザー・パスワードは -JAUTH_USER / -JAUTH_PASSWORD で変更できます。",
  "setup_tg": "@@P@@ 開始ボタンを押すたびに、画面操作より前に 1 回だけ実行されます。",
  "setup_start": "@@P@@ 実行条件を jmeter.log と結果フォルダの run_info.txt に書き、前回の実行の件数をリセットします。",
  "main_tg": "[必須] 画面を操作するスレッドグループ。\nスレッド数 = ${THREADS} / ランプアップ秒 = ${RAMP_UP} / ループ回数 = ${LOOPS}（-1 = 無限）@@DURATION@@\n値は「共通変数」で変更します。配下の要素は、画面一覧の上の行から順に実行されます。\nログイン方式: @@LOGIN@@",
  "main_tg_duration": " / 実行時間（秒）= ${DURATION}",
  "login_each": "each（毎回ログイン。1 回の反復 = ログイン → 業務の画面 → ログアウト）",
  "login_once": "once（初回のみログイン。スレッドごとに最初の 1 回だけログインし、業務の画面を繰り返す）",
  "login_none": "処理区分「ログイン」の行なし",
  "csv": "@@P@@ CSV ファイルを 1 反復につき 1 行読み込み、列を変数に設定します（変数: @@VARS@@）。\nファイルは -JCSV_FILE で変更できます（相対パスは JMX のフォルダ基準）。CSV は jmeter_csv_editor.bat で編集・確認できます。",
  "counter": "@@P@@ 反復（ループ）ごとに連番を ${@@NAME@@} に設定します（@@SCOPE@@）。",
  "counter_scope_global": "全スレッドで一意",
  "counter_scope_thread": "スレッドごとに採番",
  "random": "@@P@@ 反復ごとに @@MIN@@ ～ @@MAX@@ の乱数を ${@@NAME@@} に設定します。",
  "common_pre": "@@P@@ 全リクエストの直前に毎回実行（Groovy）。${REQUEST_ID} ${TIMESTAMP} ${EPOCH_MS} を設定します。",
  "common_post": "@@P@@ 全リクエストの直後に毎回実行（Groovy）。${LAST_STATUS} ${LAST_ELAPSED_MS} ${LAST_URL} を設定します。",
  "token_extract": "@@P@@ 画面（HTML）の応答から CSRF トークン・ViewState などの hidden 項目を取り出して保存します（パラメータ欄の名前。設定 token_names）。\n同名は最後の値を使い、設定順で最初に見つかった CSRF 系トークンは ${CSRF_TOKEN} でも参照できます。「トークン送信」と組で使います。",
  "token_inject": "@@P@@ フォーム送信（POST など）の直前に、「トークン取得」が保存した値を送信データに自動で追加します\n（送信データに同じ名前の項目がある場合は追加しません）。「トークン取得」と組で使います。",
  "session_check": "@@P@@ 処理区分「業務」の画面で、ログイン画面に戻された応答（@@LOGIN@@）・セッション切れの文言を検出します。\n動作: @@ACTION@@（設定 session_expired_action）。パラメータ欄: 動作|ログイン画面のパス|正規表現|対象外のラベル|ログイン方式|文言",
  "error_page": "@@P@@ すべての画面の応答に、共通のエラー文字列（@@TEXTS@@）のどれかが含まれていれば失敗にします（設定 error_texts）。",
  "throughput": "@@P@@ スループット制御。全スレッドのリクエストを 1 分あたり -JTHROUGHPUT 件（既定 @@VALUE@@）に抑えます。\n無効の場合は、使うときに右クリック → 有効（Enable）にしてください。",
  "login_if": "@@P@@ 初回のみログイン（設定 login_mode = once）: 未ログイン（変数 SCRN_LOGGED_IN が true でない）のときだけ、配下のログインの画面操作を実行します。\nログインに成功すると SCRN_LOGGED_IN = true になり、次の反復からはログインを飛ばします。セッション切れを検出すると false に戻り、ログインし直します。",
  "logout_off": "[任意] 初回のみログイン（login_mode = once）では反復のたびにログアウトしないため、ログアウトの画面操作を無効で生成しています。\n無限ループを停止ボタンで止めるため、ログアウトは送信されません。必要な場合は右クリック → 有効（Enable）にしてください。",
  "login_judge": "@@P@@ 各 HTTP リクエストの成否を記録し、区間の最後ですべて成功ならログイン成功（${SCRN_LOGGED_IN} = true）。失敗の場合の動作: @@ACTION@@（設定 login_failure_action）。\nログインの行の「画面検証文字列」に、ログイン後の画面にだけある文字列を書いてください。",
  "tx": "画面操作 @@ID@@: @@DESC@@（画面一覧の @@ROWS@@）。配下のリクエストの応答時間の合計を、この名前で計測します（思考時間は含みません）。",
  "tx_plain": "画面操作 @@ID@@: @@DESC@@（画面一覧の @@ROWS@@）",
  "think": "@@P@@ 画面操作 @@ID@@ の後の思考時間（ユーザーが画面を見て次の操作をするまでの時間）: @@TEXT@@ × 共通変数 THINK_TIME_RATE（%）。\nFlow Control Action はサンプルを記録しないため、レポートの件数・応答時間に影響しません。",
  "sampler": "@@ID@@: @@METHOD@@ @@URL@@（画面一覧 @@ROW@@ 行目@@NO@@・処理区分 @@STEP@@・種別 @@TYPE@@）",
  "req_headers": "[任意] このリクエストだけに付けるヘッダ。",
  "req_pre": "[任意] このリクエストの直前に実行（Groovy）。",
  "req_post": "[任意] このリクエストの直後に実行（Groovy）。抽出の後に実行されます。",
  "req_regex": "[任意] 応答から正規表現で抽出し ${@@VAR@@} に設定します（見つからない場合は NOT_FOUND）。",
  "req_css": "[任意] 画面の HTML から CSS セレクタ @@EXPR@@ で抽出し ${@@VAR@@} に設定します（見つからない場合は NOT_FOUND）。",
  "req_json": "[任意] 応答 JSON から @@PATH@@ を抽出し ${@@VAR@@} に設定します（見つからない場合は NOT_FOUND）。",
  "req_status": "@@P@@ HTTP ステータス（リダイレクト後の最終の応答）が @@CODES@@ であることを検証します。",
  "req_status_ignore": "（4xx / 5xx を期待するため「ステータスを無視」を有効にしています）",
  "req_text": "@@P@@ 応答（画面の HTML）に指定した文字列がすべて含まれることを検証します（正しい画面が表示されたか）。",
  "req_error": "@@P@@ 応答にエラー検出文字列（@@TEXTS@@）のどれかが含まれていれば失敗にします。",
  "req_duration": "@@P@@ 応答時間（埋め込みリソースを含む）が @@MS@@ ミリ秒以内であることを検証します。",
  "debug": "@@P@@ デバッグ用。全変数を結果ツリーに表示します。無効の場合は、使うときに右クリック → 有効（Enable）にしてください（結果ツリーをエラーのみでなくする必要があります）。",
  "teardown_tg": "@@P@@ 全スレッドの終了後（「停止」「シャットダウン」で止めた場合も）に 1 回だけ実行されます。",
  "teardown_end": "@@P@@ 件数を jmeter.log と run_info.txt に書き、結果ログを閉じて、jmeter.log のこのテストの分を結果フォルダに写します。",
  "summary": "@@P@@ 実行中の監視の中心。画面操作（S01_～）・リクエスト（S01-1_～）ごとの件数・平均・最小・最大・標準偏差・エラー率・スループットを表示します。",
  "aggregate": "@@P@@ 実行中の中央値・90% / 95% / 99% の応答時間（パーセンタイル）を表示します。",
  "rtgraph": "@@P@@ 応答時間の推移のグラフ。［設定］タブで表示する間隔・ラベルを選び、［グラフを表示］で表示します。",
  "view_tree": "@@P@@ リクエストの送信内容・応答（画面の HTML。「Response data」タブの HTML 表示）を確かめます。@@MODE@@。",
  "view_tree_errors": "失敗したリクエストだけを表示します（設定 view_tree_errors_only = true）",
  "view_tree_all": "すべてのリクエストを表示します（大量に実行すると GUI が重くなるため、負荷をかける場合はエラーのみにしてください）",
  "jtl": "@@P@@ すべての画面操作・リクエストの結果を result.jtl（CSV）に書きます（jmeter_report の Excel レポートの元データ）。\n出力先: ${RESULT_DIR}/${RUN_ID}/result.jtl（既定 @@DIR@@/@@STEM@@_日時/。~/ は JMX のフォルダ）。開始ボタンを押すたびに新しいフォルダになります。",
  "error_xml": "@@P@@ 失敗したリクエストだけを、送信内容・応答の全文付きで error_detail.xml に書きます（結果ツリーの「ファイル名」に指定すると読み込めます）。",
  "result_log": "@@P@@ 画面操作・リクエストの結果を 1 件 1 行で scrn_result.log に書きます。パラメータ欄: 結果フォルダ|RUN_ID|本文出力(none/error/all)|最大文字数。\n実行中もメモ帳などで開いて確認できます。",
  "summariser": "@@P@@ 定期サマリー（Generate Summary Results）。一定間隔（jmeter.properties の summariser.interval。既定 30 秒）ごとの件数・平均・エラー率を、この名前で jmeter.log に書きます（GUI のログビューアで確認できます。jmeter_report のログ分析で推移を表示します）。"
 },
 "scripts": {
  "setup_start": "// ============================================================\n// [任意] テスト開始処理（setUp Thread Group / JSR223 Sampler）\n//  GUI の開始ボタンを押すたびに、画面操作より前に 1 回だけ実行されます。\n//  ・実行条件を jmeter.log と結果フォルダの run_info.txt に書きます\n//    （jmeter_report の「試験情報」シートに表示されます）。\n//  ・前回の実行（GUI で続けて実行した場合）の件数・状態をリセットします。\n//  パラメータ欄: 結果フォルダ|RUN_ID|JMX名|スレッド数|ランプアップ秒|ループ回数|実行時間秒|思考時間の倍率(%)|ログイン方式|接続先\n//  削除しても他の要素の動作には影響しません（run_info.txt が作られなくなります）。\n//  ※ JMeter の変数置換と衝突しないよう、このスクリプトでは「ドル記号+波括弧」を使いません。\n// ============================================================\nimport java.text.SimpleDateFormat\nimport org.apache.jmeter.services.FileServer\nimport org.apache.jmeter.util.JMeterUtils\n\nSampleResult.setIgnore()   // この処理は結果（JTL・集計）に含めない\n\nString[] p = (Parameters ?: '').split('\\\\|', -1)\ndef at = { int i -> p.length > i ? p[i].trim() : '' }\ndef resolveDir = { String base, String runId ->\n    String b = (base ?: '~/results').replace('\\\\', '/')\n    File d = b.startsWith('~/') ? new File(FileServer.getFileServer().getBaseDir(), b.substring(2)) : new File(b)\n    return runId ? new File(d, runId) : d\n}\n\n// 前回の実行の集計・状態を消す（GUI では JMeter を終了するまで props が残るため）\nsynchronized (props) {\n    def keys = props.keySet().findAll { String.valueOf(it).startsWith('SCRN_') }\n    keys.each { k ->\n        def v = props.remove(k)\n        if (v instanceof Closeable) {\n            try {\n                v.close()\n            } catch (Exception ignored) {\n            }\n        }\n    }\n}\nlong now = System.currentTimeMillis()\nprops.put('SCRN_TEST_START_MS', String.valueOf(now))\nprops.put('SCRN_RUN_ID', at(1))\n\nString stamp = new SimpleDateFormat('yyyy-MM-dd HH:mm:ss').format(new Date(now))\nboolean gui = !org.apache.jmeter.JMeter.isNonGUI()\nString hostName = ''\ntry {\n    hostName = InetAddress.getLocalHost().getHostName()\n} catch (Exception ignored) {\n}\ndef lines = [\n        '# jmeter_scrn_tool 実行情報（テスト開始処理・テスト終了処理が出力。jmeter_report が読み込みます）',\n        'run_id=' + at(1),\n        'jmx=' + at(2),\n        'jmx_dir=' + FileServer.getFileServer().getBaseDir(),\n        'start=' + stamp,\n        'start_ms=' + now,\n        'mode=' + (gui ? 'GUI' : 'CLI'),\n        'threads=' + at(3),\n        'ramp_up=' + at(4),\n        'loops=' + at(5),\n        'duration=' + at(6),\n        'think_time_rate=' + at(7),\n        'login_mode=' + at(8),\n        'hosts=' + at(9),\n        'jmeter_version=' + JMeterUtils.getJMeterVersion(),\n        'java_version=' + System.getProperty('java.version'),\n        'os=' + System.getProperty('os.name') + ' ' + System.getProperty('os.version'),\n        'client_host=' + hostName\n]\ntry {\n    File dir = resolveDir(at(0), at(1))\n    dir.mkdirs()\n    File info = new File(dir, 'run_info.txt')\n    info.withWriter('UTF-8') { w -> lines.each { w.println(it) } }\n    log.info('[画面テスト] 結果フォルダ: ' + dir.getAbsolutePath())\n} catch (Exception e) {\n    log.warn('[画面テスト] run_info.txt を書けません: ' + e.getMessage())\n}\nlog.info('==== 画面テスト開始: RUN_ID=' + at(1) + ' スレッド数=' + at(3) + ' ランプアップ秒=' + at(4) +\n        ' ループ回数=' + at(5) + (at(6) ? ' 実行時間秒=' + at(6) : '') + ' 思考時間の倍率=' + at(7) + '% ログイン方式=' + at(8) +\n        ' 接続先=' + at(9) + ' 実行方法=' + (gui ? 'GUI' : 'CLI'))\n",
  "teardown_end": "// ============================================================\n// [任意] テスト終了処理（tearDown Thread Group / JSR223 Sampler）\n//  全スレッドの終了後に 1 回だけ実行されます。GUI の停止ボタン（■）・終了ボタンで止めた場合も実行されます\n//  （テストプランの「メインスレッドの終了後に tearDown スレッドグループを実行」が有効なため）。\n//  ・画面操作・リクエストの件数（成功 / 失敗）と経過時間を jmeter.log と run_info.txt に書きます。\n//  ・結果ログ（scrn_result.log）を閉じます。\n//  ・jmeter.log のうち、このテストの開始以降の行を結果フォルダに写します（jmeter_report のログ分析に使用）。\n//  パラメータ欄: 結果フォルダ|RUN_ID\n//  ※ JMeter の変数置換と衝突しないよう、このスクリプトでは「ドル記号+波括弧」を使いません。\n// ============================================================\nimport java.nio.charset.CharacterCodingException\nimport java.nio.charset.Charset\nimport java.nio.charset.CodingErrorAction\nimport java.nio.charset.StandardCharsets\nimport java.nio.file.Files\nimport java.text.SimpleDateFormat\nimport org.apache.jmeter.services.FileServer\nimport org.apache.jmeter.util.JMeterUtils\n\nSampleResult.setIgnore()   // この処理は結果（JTL・集計）に含めない\n\nString[] p = (Parameters ?: '').split('\\\\|', -1)\ndef at = { int i -> p.length > i ? p[i].trim() : '' }\ndef resolveDir = { String base, String runId ->\n    String b = (base ?: '~/results').replace('\\\\', '/')\n    File d = b.startsWith('~/') ? new File(FileServer.getFileServer().getBaseDir(), b.substring(2)) : new File(b)\n    return runId ? new File(d, runId) : d\n}\ndef num = { String key -> props.get(key)?.get() ?: 0L }\n\nlong now = System.currentTimeMillis()\nlong start = now\ntry {\n    start = Long.parseLong(String.valueOf(props.get('SCRN_TEST_START_MS') ?: now))\n} catch (Exception ignored) {\n}\nlong elapsed = Math.max(0L, (long) ((now - start) / 1000))\nboolean counted = props.get('SCRN_RESULT_TOTAL') != null || props.get('SCRN_TX_TOTAL') != null\nString counts = counted ?\n        ('画面操作=' + num('SCRN_TX_TOTAL') + '（失敗 ' + num('SCRN_TX_NG') + '） リクエスト=' + num('SCRN_RESULT_TOTAL') + '（失敗 ' + num('SCRN_RESULT_NG') + '）') :\n        '件数=集計なし（結果ログ出力が無効）'\nString session = 'セッション切れ検出=' + num('SCRN_SESSION_EXPIRED') + ' ログイン成功=' + num('SCRN_LOGIN_OK') + ' ログイン失敗=' + num('SCRN_LOGIN_NG')\nString summary = '==== 画面テスト終了: ' + counts + ' ' + session + ' 経過秒=' + elapsed\nlog.info(summary)\n\n// 結果ログを閉じる\ndef writer = props.remove('SCRN_RESULT_LOG_WRITER')\nprops.remove('SCRN_RESULT_LOG_RUN')\nif (writer != null) {\n    synchronized (writer) {\n        writer.println('# ' + summary)\n        writer.close()\n    }\n}\n\nFile dir = resolveDir(at(0), at(1))\ntry {\n    dir.mkdirs()\n    File info = new File(dir, 'run_info.txt')\n    String stamp = new SimpleDateFormat('yyyy-MM-dd HH:mm:ss').format(new Date(now))\n    def lines = ['end=' + stamp, 'end_ms=' + now, 'elapsed_sec=' + elapsed,\n                 'tx_total=' + num('SCRN_TX_TOTAL'), 'tx_ng=' + num('SCRN_TX_NG'),\n                 'req_total=' + num('SCRN_RESULT_TOTAL'), 'req_ng=' + num('SCRN_RESULT_NG'),\n                 'session_expired=' + num('SCRN_SESSION_EXPIRED'), 'login_ok=' + num('SCRN_LOGIN_OK'), 'login_ng=' + num('SCRN_LOGIN_NG')]\n    info.withWriterAppend('UTF-8') { w -> lines.each { w.println(it) } }\n} catch (Exception e) {\n    log.warn('[画面テスト] run_info.txt に書けません: ' + e.getMessage())\n}\n\n// jmeter.log のうち、このテストの開始以降の行を結果フォルダに写す（GUI では 1 つの jmeter.log に複数回の実行が書かれるため）\ntry {\n    List<File> cands = []\n    String lf = System.getProperty('jmeter.logfile')\n    if (lf) {\n        File f = new File(lf)\n        cands << (f.isAbsolute() ? f : new File(System.getProperty('user.dir'), lf))\n    }\n    cands << new File(System.getProperty('user.dir'), 'jmeter.log')\n    try {\n        cands << new File(JMeterUtils.getJMeterBinDir(), 'jmeter.log')\n    } catch (Exception ignored) {\n    }\n    File src = cands.find { it.isFile() && it.lastModified() >= start - 60000L }\n    if (src == null) {\n        log.info('[画面テスト] jmeter.log が見つからないため、結果フォルダへの写しは作りません')\n        return\n    }\n    File out = new File(dir, 'jmeter.log')\n    if (src.getCanonicalPath() == out.getCanonicalPath()) {\n        return\n    }\n    byte[] bytes = Files.readAllBytes(src.toPath())\n    String text\n    try {\n        text = StandardCharsets.UTF_8.newDecoder().onMalformedInput(CodingErrorAction.REPORT)\n                .onUnmappableCharacter(CodingErrorAction.REPORT).decode(java.nio.ByteBuffer.wrap(bytes)).toString()\n    } catch (CharacterCodingException ignored) {\n        text = new String(bytes, Charset.defaultCharset())\n    }\n    def fmt = new SimpleDateFormat('yyyy-MM-dd HH:mm:ss,SSS')\n    long from = start - 2000L\n    List<String> all = text.readLines()\n    // ログの行の時刻（ログの行でなければ null）\n    def timeOf = { String line ->\n        if (line.length() >= 23 && line.charAt(4) == ('-' as char) && line.charAt(10) == (' ' as char)) {\n            try {\n                return fmt.parse(line.substring(0, 23)).getTime()\n            } catch (Exception ignored) {\n            }\n        }\n        return null\n    }\n    int first = -1\n    for (int i = 0; i < all.size(); i++) {\n        Long t = timeOf(all[i])\n        if (t != null && t >= from) {\n            first = i\n            break\n        }\n    }\n    StringBuilder sb = new StringBuilder()\n    if (first >= 0) {\n        // JMeter の起動時の行（バージョン・Java・OS・ホスト・-J のプロパティ）を先頭に付ける。\n        // JMX の読み込みに時間がかかると、起動時の行はテストの開始の 2 秒より前になるため\n        int vi = -1\n        for (int i = 0; i < first; i++) {\n            if (all[i].contains(' o.a.j.JMeter: Version ')) {\n                vi = i\n            }\n        }\n        if (vi >= 0) {\n            for (int i = vi; i < first && i < vi + 120; i++) {\n                if (all[i].contains(' o.a.j.JMeter: ')) {\n                    sb.append(all[i]).append('\\n')\n                }\n            }\n        }\n        for (int i = first; i < all.size(); i++) {\n            sb.append(all[i]).append('\\n')\n        }\n    }\n    out.withWriter('UTF-8') { w -> w.write(sb.toString()) }\n    log.info('[画面テスト] jmeter.log の写しを作成しました: ' + out.getAbsolutePath())\n} catch (Exception e) {\n    log.warn('[画面テスト] jmeter.log の写しを作成できません: ' + e.getMessage())\n}\n",
  "result_listener": "// ============================================================\n// [任意] 結果ログ出力（JSR223 Listener）\n//  画面操作（Transaction Controller）とリクエストの結果を 1 件 1 行（タブ区切り）で scrn_result.log に書きます。\n//  実行中もメモ帳などで開いて確認できます（1 行ごとに書き出します）。\n//  パラメータ欄: 結果フォルダ|RUN_ID|本文出力|最大文字数\n//   ・結果フォルダ: -JRESULT_DIR で変更（~/ は JMX のフォルダ）。RUN_ID ごとのフォルダに出力します\n//   ・本文出力  : none = 出力しない / error = 失敗時のみ / all = 全件（-JLOG_RESPONSE）\n//   ・最大文字数: リクエスト・レスポンス本文の最大文字数（-JLOG_MAX_CHARS）\n//  件数の集計（画面操作・リクエストの成功 / 失敗）は、テスト終了処理が jmeter.log と run_info.txt に書きます。\n//  ※ JMeter の変数置換と衝突しないよう、このスクリプトでは「ドル記号+波括弧」を使いません。\n// ============================================================\nimport java.text.SimpleDateFormat\nimport java.util.concurrent.atomic.AtomicLong\nimport java.util.function.Function\nimport org.apache.jmeter.services.FileServer\n\ndef res = sampleResult\nif (res == null) {\n    return\n}\nString[] p = (Parameters ?: '').split('\\\\|', -1)\ndef at = { int i -> p.length > i ? p[i].trim() : '' }\nString runId = at(1)\nString mode = (at(2) ?: 'error').toLowerCase()\nint maxChars = at(3).isInteger() ? at(3).toInteger() : 1000\nboolean isTx = (res.getResponseMessage() ?: '').startsWith('Number of samples in transaction')\n\n// 件数の集計（テスト終了処理で出力）\ndef count = { String key -> props.computeIfAbsent(key, { k -> new AtomicLong(0) } as Function).incrementAndGet() }\nif (isTx) {\n    count('SCRN_TX_TOTAL')\n    if (!res.isSuccessful()) {\n        count('SCRN_TX_NG')\n    }\n} else {\n    count('SCRN_RESULT_TOTAL')\n    count(res.isSuccessful() ? 'SCRN_RESULT_OK' : 'SCRN_RESULT_NG')\n}\n\n// 出力ファイル（RUN_ID ごとに作成し、全スレッドで共有。GUI で続けて実行すると新しい RUN_ID のフォルダに切り替える）\ndef writer = null\nsynchronized (props) {\n    writer = props.get('SCRN_RESULT_LOG_WRITER')\n    if (writer == null || props.get('SCRN_RESULT_LOG_RUN') != runId) {\n        if (writer != null) {\n            try {\n                writer.close()\n            } catch (Exception ignored) {\n            }\n        }\n        String b = (at(0) ?: '~/results').replace('\\\\', '/')\n        File base = b.startsWith('~/') ? new File(FileServer.getFileServer().getBaseDir(), b.substring(2)) : new File(b)\n        File dir = runId ? new File(base, runId) : base\n        dir.mkdirs()\n        File file = new File(dir, 'scrn_result.log')\n        boolean isNew = !file.exists() || file.length() == 0\n        writer = new PrintWriter(new OutputStreamWriter(new FileOutputStream(file, true), 'UTF-8'), true)\n        if (isNew) {\n            writer.println(['日時', '種別', '結果', 'ステータス', '応答時間ms', '受信バイト', 'ラベル', 'リクエスト', 'スレッド', 'メッセージ'].join('\\t'))\n        }\n        props.put('SCRN_RESULT_LOG_WRITER', writer)\n        props.put('SCRN_RESULT_LOG_RUN', runId)\n        log.info('[結果ログ] 出力先: ' + file.getAbsolutePath())\n    }\n}\n\n// 改行・タブを除き、最大文字数で切り詰める\ndef oneLine = { String s, int limit ->\n    if (s == null) {\n        return ''\n    }\n    String t = s.replace('\\r', '').replace('\\n', '\\\\n').replace('\\t', ' ')\n    return (limit > 0 && t.length() > limit) ? t.substring(0, limit) + '...(全' + t.length() + '文字)' : t\n}\nString request = ''\nif (res instanceof org.apache.jmeter.protocol.http.sampler.HTTPSampleResult) {\n    request = (res.getHTTPMethod() ?: '') + ' ' + (res.getUrlAsString() ?: '')\n}\nString message = res.getResponseMessage() ?: ''\ndef failures = res.getAssertionResults().findAll { it.isFailure() || it.isError() }\nif (failures) {\n    message += ' / ' + failures.collect { it.getName() + ': ' + it.getFailureMessage() }.join(' / ')\n}\nString time = new SimpleDateFormat('yyyy-MM-dd HH:mm:ss.SSS').format(new Date(res.getTimeStamp()))\ndef cols = [time, isTx ? '画面操作' : 'リクエスト', res.isSuccessful() ? 'OK' : 'NG', res.getResponseCode(), String.valueOf(res.getTime()),\n            String.valueOf(res.getBytesAsLong()), res.getSampleLabel(), request, res.getThreadName(), oneLine(message, 500)]\nboolean withBody = !isTx && (mode == 'all' || (mode == 'error' && !res.isSuccessful()))\nsynchronized (writer) {\n    writer.println(cols.collect { oneLine(String.valueOf(it), 0) }.join('\\t'))\n    if (withBody) {\n        writer.println('    >> リクエスト: ' + oneLine(res.getSamplerData(), maxChars))\n        writer.println('    << レスポンス: ' + oneLine(res.getResponseDataAsString(), maxChars))\n    }\n}\n",
  "token_extract": "// ============================================================\n// トークン取得（JSR223 PostProcessor。スレッドグループ直下 = すべてのリクエストの直後に実行）\n//  画面（HTML）の応答から、CSRF トークン・ViewState などの hidden 項目（type が hidden または省略の input。同名は最後の値）と\n//  <meta name=\"...\" content=\"...\"> の値を取り出して変数に保存します。\n//  保存した値は「トークン送信」が次のフォーム送信（POST など）に自動で付けます\n//  （ブラウザがフォームの hidden 項目を一緒に送るのと同じ動きです）。\n//  パラメータ欄: 取り出す項目の名前（カンマ区切り。設定 token_names で変更できます）\n//  変数: SCRN_TOKEN_<名前> = 値（見つかった項目だけ更新し、見つからない画面では前の値のまま）\n//        CSRF_TOKEN = 設定順で最初に見つかった CSRF 系トークン（ViewState 系以外）の値。ヘッダ・送信データで参照できます\n//  ※ JMeter の変数置換と衝突しないよう、このスクリプトでは「ドル記号+波括弧」を使いません。\n// ============================================================\nimport org.apache.jmeter.protocol.http.sampler.HTTPSampleResult\n\ndef res = prev\nif (!(res instanceof HTTPSampleResult)) {\n    return\n}\nString ct = (res.getContentType() ?: '').toLowerCase(Locale.ROOT)\nif (ct && !(ct.contains('html') || ct.contains('xml'))) {\n    return    // JSON・画像などは対象外\n}\nif (res.getResponseData().length > 20000000) {\n    return\n}\nString body = res.getResponseDataAsString()\nif (!body || body.length() > 20000000) {\n    return\n}\nList<String> names = (Parameters ?: '').split(',').collect { it.trim() }.findAll { it }\nif (names.isEmpty()) {\n    return\n}\nMap<String, String> found = [:]\ndef collectToken = { String name, String type, String value ->\n    String n = name?.trim()\n    if (n && names.contains(n) && value != null && (type == null || type.equalsIgnoreCase('hidden'))) {\n        found[n] = value\n    }\n}\n// Jsoup は属性値の文字参照を復元する。静的 import すると未同梱の環境ではコンパイルできない。\nClass jsoup = null\ntry {\n    jsoup = Class.forName('org.jsoup.Jsoup')\n} catch (ClassNotFoundException missing) {\n    // Jsoup がない場合だけ下の簡易解析を使う。\n}\nif (jsoup != null) {\n    for (def tag : jsoup.parse(body).select('input[name][value], meta[name][content]')) {\n        boolean input = tag.normalName() == 'input'\n        collectToken(tag.attr('name'), input && tag.hasAttr('type') ? tag.attr('type') : null,\n                tag.attr(input ? 'value' : 'content'))\n    }\n} else {\n    // HTML の文字参照（&amp; &quot; &#43; &#x2F; など）を文字に戻す\n    def unescape = { String s ->\n        if (s == null || s.indexOf('&') < 0) {\n            return s\n        }\n        def m = (s =~ /&(amp|lt|gt|quot|apos|#[0-9]+|#[xX][0-9A-Fa-f]+);/)\n        StringBuffer sb = new StringBuffer()\n        while (m.find()) {\n            String e = m.group(1)\n            String r\n            if (e == 'amp') { r = '&' }\n            else if (e == 'lt') { r = '<' }\n            else if (e == 'gt') { r = '>' }\n            else if (e == 'quot') { r = '\"' }\n            else if (e == 'apos') { r = \"'\" }\n            else {\n                int code\n                try {\n                    code = (e.charAt(1) == ('x' as char) || e.charAt(1) == ('X' as char)) ? Integer.parseInt(e.substring(2), 16) : Integer.parseInt(e.substring(1))\n                    r = new String(Character.toChars(code))\n                } catch (IllegalArgumentException invalidReference) {\n                    r = m.group(0)\n                }\n            }\n            m.appendReplacement(sb, java.util.regex.Matcher.quoteReplacement(r))\n        }\n        m.appendTail(sb)\n        return sb.toString()\n    }\n    def attrRe = java.util.regex.Pattern.compile('([A-Za-z_:][-A-Za-z0-9_:.]*)\\\\s*=\\\\s*(?:\"([^\"]*)\"|\\'([^\\']*)\\'|([^\\\\s\"\\'>]+))')\n    def tagRe = java.util.regex.Pattern.compile('<(input|meta)\\\\b[^>]*>', java.util.regex.Pattern.CASE_INSENSITIVE)\n    def tags = tagRe.matcher(body)\n    while (tags.find()) {\n        String tag = tags.group(0)\n        String kind = tags.group(1).toLowerCase(Locale.ROOT)\n        Map<String, String> a = [:]\n        def m = attrRe.matcher(tag)\n        while (m.find()) {\n            String k = m.group(1).toLowerCase(Locale.ROOT)\n            if (!a.containsKey(k)) {\n                a[k] = unescape(m.group(2) != null ? m.group(2) : (m.group(3) != null ? m.group(3) : m.group(4)))\n            }\n        }\n        collectToken(a['name'], kind == 'input' ? a['type'] : null, kind == 'meta' ? a['content'] : a['value'])\n    }\n}\nif (found.isEmpty()) {\n    return\n}\nfound.each { k, v -> vars.put('SCRN_TOKEN_' + k, v) }\nvars.put('SCRN_TOKEN_PAGE', res.getSampleLabel())\nString csrf = names.find { found.containsKey(it) && !it.toLowerCase(Locale.ROOT).contains('viewstate') && it != '__EVENTVALIDATION' }\nif (csrf != null) {\n    vars.put('CSRF_TOKEN', found[csrf])\n}\n",
  "token_inject": "// ============================================================\n// トークン送信（JSR223 PreProcessor。スレッドグループ直下 = すべてのリクエストの直前に実行）\n//  POST / PUT / PATCH / DELETE でフォームを送信する直前に、「トークン取得」が保存した\n//  CSRF トークン・ViewState などの値（変数 SCRN_TOKEN_<名前>）を送信データに追加します。\n//  ・送信データ（画面一覧の「送信データ」列）に同じ名前の項目がある場合は追加しません\n//    （例: _csrf=値 と書いた場合はその値を送ります）。\n//  ・JSON などの本文（送信形式 json / xml / raw）には追加しません（ヘッダの CSRF_TOKEN 変数を使います）。\n//  ・まだ画面からトークンを取り出していない場合は何もしません。\n//  パラメータ欄: 追加する項目の名前（カンマ区切り。設定 token_names で変更できます）\n//  ※ JMeter の変数置換と衝突しないよう、このスクリプトでは「ドル記号+波括弧」を使いません。\n// ============================================================\nimport org.apache.jmeter.protocol.http.sampler.HTTPSamplerBase\nimport org.apache.jmeter.protocol.http.util.HTTPArgument\n\nif (!(sampler instanceof HTTPSamplerBase)) {\n    return    // 思考時間（Flow Control Action）などは対象外\n}\nString method = (sampler.getMethod() ?: '').toUpperCase(Locale.ROOT)\nif (!(method in ['POST', 'PUT', 'PATCH', 'DELETE'])) {\n    return\n}\nif (sampler.getPostBodyRaw()) {\n    return\n}\nList<String> names = (Parameters ?: '').split(',').collect { it.trim() }.findAll { it }\nif (names.isEmpty()) {\n    return\n}\nSet<String> existing = new HashSet<String>()\nsampler.getArguments().getArguments().each { prop ->\n    def arg = prop.getObjectValue()\n    if (arg instanceof org.apache.jmeter.config.Argument) {\n        existing.add(arg.getName())\n    }\n}\nList<String> added = []\nnames.each { n ->\n    String v = vars.get('SCRN_TOKEN_' + n)\n    if (v != null && !existing.contains(n)) {\n        HTTPArgument a = new HTTPArgument(n, v)\n        a.setAlwaysEncoded(true)\n        a.setUseEquals(true)\n        sampler.getArguments().addArgument(a)\n        added << n\n    }\n}\nif (added && log.isDebugEnabled()) {\n    log.debug('[トークン送信] ' + sampler.getName() + ': ' + added.join(', '))\n}\n",
  "session_check": "// ============================================================\n// セッション切れ検出（JSR223 Assertion。スレッドグループ直下 = すべての画面のリクエストに適用）\n//  処理区分が「業務」の画面で、次のどちらかのときに「セッション切れ」とします。\n//   1. 応答の最終 URL（リダイレクト後）がログイン画面（パラメータの「ログイン画面のパス」または「正規表現」）\n//   2. 応答の本文に「セッション切れの文言」（設定 session_expired_texts）のどれかが含まれる\n//  セッション切れのときの動作（設定 session_expired_action）:\n//   next_iteration = 失敗として記録し、この反復の残りの画面を飛ばして次の反復へ\n//                    （初回のみログインの場合は、次の反復でログインし直す）\n//   fail           = 失敗として記録して続行 / log = jmeter.log に警告を書くだけ（成功のまま）/ stop_thread = 失敗にしてスレッドを停止\n//  パラメータ欄: 動作|ログイン画面のパス|ログイン画面の正規表現|対象外のラベルの先頭（カンマ区切り）|ログイン方式|セッション切れの文言（カンマ区切り。\\, は文字のカンマ）\n//   先頭 5 項目の中の \\ と | は、\\\\ と \\| と書きます（正規表現の | で項目がずれないように）。\n//  ※ JMeter の変数置換と衝突しないよう、このスクリプトでは「ドル記号+波括弧」を使いません。\n// ============================================================\nimport java.util.concurrent.atomic.AtomicLong\nimport java.util.function.Function\nimport org.apache.jmeter.protocol.http.sampler.HTTPSampleResult\nimport org.apache.jmeter.threads.JMeterContext.TestLogicalAction\n\ndef res = SampleResult\nif (!(res instanceof HTTPSampleResult)) {\n    return\n}\n// 区切りの | で 6 項目に分ける。先頭 5 項目の \\\\ と \\| は文字の \\ と | に戻す（6 項目目の文言はそのまま）\nList<String> p = []\nString raw = Parameters ?: ''\nStringBuilder pc = new StringBuilder()\nint seps = 0\nfor (int i = 0; i < raw.length(); i++) {\n    char ch = raw.charAt(i)\n    if (seps < 5 && ch == ('\\\\' as char) && i + 1 < raw.length() && (raw.charAt(i + 1) == ('\\\\' as char) || raw.charAt(i + 1) == ('|' as char))) {\n        pc.append(raw.charAt(i + 1))\n        i++\n    } else if (seps < 5 && ch == ('|' as char)) {\n        p << pc.toString()\n        pc.setLength(0)\n        seps++\n    } else {\n        pc.append(ch)\n    }\n}\np << pc.toString()\ndef at = { int i -> p.size() > i ? p[i].trim() : '' }\nString action = at(0) ?: 'next_iteration'\nString loginPath = at(1)\nString loginRegex = at(2)\nString label = res.getSampleLabel() ?: ''\nfor (String s : at(3).split(',')) {\n    if (s && label.startsWith(s)) {\n        return    // ログイン・ログアウトの画面は対象外\n    }\n}\nString loginMode = at(4)\nList<String> texts = []\nStringBuilder cur = new StringBuilder()\nString src = at(5)\nfor (int i = 0; i < src.length(); i++) {\n    char ch = src.charAt(i)\n    if (ch == ('\\\\' as char) && i + 1 < src.length() && src.charAt(i + 1) == (',' as char)) {\n        cur.append(',')\n        i++\n    } else if (ch == (',' as char)) {\n        if (cur.toString().trim()) {\n            texts << cur.toString().trim()\n        }\n        cur.setLength(0)\n    } else {\n        cur.append(ch)\n    }\n}\nif (cur.toString().trim()) {\n    texts << cur.toString().trim()\n}\n\nString url = res.getUrlAsString() ?: ''\nString reason = null\nif (loginPath) {\n    try {\n        URL u = res.getURL()\n        if (u != null && u.getPath() == loginPath) {\n            reason = 'ログイン画面に戻されました（' + url + '）'\n        }\n    } catch (Exception ignored) {\n    }\n}\nif (reason == null && loginRegex) {\n    try {\n        if (java.util.regex.Pattern.compile(loginRegex).matcher(url).find()) {\n            reason = 'ログイン画面に戻されました（' + url + '）'\n        }\n    } catch (Exception e) {\n        log.warn('[セッション切れ検出] ログイン画面の正規表現（設定 session_login_url）が正しくありません: ' + loginRegex)\n    }\n}\nif (reason == null && !texts.isEmpty()) {\n    String body = res.getResponseDataAsString() ?: ''\n    String hit = texts.find { body.contains(it) }\n    if (hit != null) {\n        reason = '「' + hit + '」を検出しました'\n    }\n}\nif (reason == null) {\n    return\n}\nvars.put('SCRN_LOGGED_IN', 'false')\nprops.computeIfAbsent('SCRN_SESSION_EXPIRED', { k -> new AtomicLong(0) } as Function).incrementAndGet()\nString where = label + '（スレッド ' + ctx.getThread().getThreadName() + '）'\nif (action == 'log') {\n    log.warn('[セッション切れ検出] ' + where + ': ' + reason)\n    return\n}\nAssertionResult.setFailure(true)\nAssertionResult.setFailureMessage('セッション切れ: ' + reason)\nif (action == 'next_iteration') {\n    // 初回のみログイン（loginMode = once）は、SCRN_LOGGED_IN = false により次の反復でログインし直す\n    res.setTestLogicalAction(TestLogicalAction.START_NEXT_ITERATION_OF_THREAD)\n    log.warn('[セッション切れ検出] ' + where + ': ' + reason + ' → 次の反復へ進みます')\n} else if (action == 'stop_thread') {\n    res.setStopThread(true)\n    log.warn('[セッション切れ検出] ' + where + ': ' + reason + ' → スレッドを停止します')\n} else {\n    log.warn('[セッション切れ検出] ' + where + ': ' + reason)\n}\n",
  "login_judge": "// ============================================================\n// ログイン結果の判定（JSR223 Assertion。ログイン区間の各 HTTP リクエストの検証後に実行）\n//  ここまでの検証（期待ステータス・画面検証文字列・エラー検出文字列など）がすべて成功していれば\n//  ログイン成功とし、変数 SCRN_LOGGED_IN を true にします（初回のみログインの場合、次の反復からログインを飛ばします）。\n//  失敗している場合の動作（設定 login_failure_action）:\n//   next_iteration = この反復の業務の画面を飛ばして次の反復へ（次の反復でログインし直す）\n//   continue       = そのまま業務の画面へ進む / stop_thread = スレッドを停止\n//  ログイン後の画面にだけある文字列（例: <title>メニュー</title>・ログアウト）を、ログインの行の「画面検証文字列」に書いてください。\n//  パラメータ欄: ログイン失敗時の動作|区間内の位置|エラー時の動作\n//  ※ JMeter の変数置換と衝突しないよう、このスクリプトでは「ドル記号+波括弧」を使いません。\n// ============================================================\nimport java.util.concurrent.atomic.AtomicLong\nimport java.util.function.Function\nimport org.apache.jmeter.threads.JMeterContext.TestLogicalAction\n\ndef res = SampleResult\nString[] p = (Parameters ?: '').split('\\\\|', -1)\nString action = (p.length > 0 && p[0].trim()) ? p[0].trim() : 'next_iteration'\n// スレッドごとに最初の失敗だけを保持。途中で反復が打ち切られた場合も次回に持ち越さない。\nString key = 'SCRN_LOGIN_FAILURE'\nif (p[1] == 'first' || p[1] == 'only') {\n    vars.remove(key)\n}\nif (!res.isSuccessful() && vars.get(key) == null) {\n    String why = res.getAssertionResults().findAll { it.isFailure() || it.isError() }.collect { it.getFailureMessage() }.join(' / ')\n    if (!why) {\n        why = 'HTTP ' + res.getResponseCode() + ' ' + (res.getResponseMessage() ?: '')\n    }\n    vars.put(key, res.getSampleLabel() + '（スレッド ' + ctx.getThread().getThreadName() + '）: ' + why)\n}\n// on_sample_error で区間の途中で止まる場合は、その失敗をここで数える。\nif (p[1] != 'last' && p[1] != 'only' && (res.isSuccessful() || p[2] == 'continue')) {\n    return\n}\nString failure = vars.get(key)\nvars.remove(key)\ndef count = { String name -> props.computeIfAbsent(name, { k -> new AtomicLong(0) } as Function).incrementAndGet() }\nif (failure == null) {\n    vars.put('SCRN_LOGGED_IN', 'true')\n    count('SCRN_LOGIN_OK')\n    return\n}\nvars.put('SCRN_LOGGED_IN', 'false')\ncount('SCRN_LOGIN_NG')\nif (action == 'next_iteration') {\n    res.setTestLogicalAction(TestLogicalAction.START_NEXT_ITERATION_OF_THREAD)\n    log.warn('[ログイン失敗] ' + failure + ' → 次の反復へ進みます')\n} else if (action == 'stop_thread') {\n    res.setStopThread(true)\n    log.warn('[ログイン失敗] ' + failure + ' → スレッドを停止します')\n} else {\n    log.warn('[ログイン失敗] ' + failure)\n}\n",
  "common_pre": "// ============================================================\n// [任意] 共通前処理（JSR223 PreProcessor）\n//  画面操作のすべてのリクエストの直前に毎回実行されます。\n//  リクエストに使う値を準備する処理をここに書きます。\n//  sampler = これから送るリクエスト（思考時間の Flow Control Action でも実行されるため、型を確認してください）\n//  ※ JMeter の変数置換と衝突しないよう、このスクリプトでは「ドル記号+波括弧」を使いません。\n// ============================================================\nimport java.time.ZonedDateTime\nimport java.time.format.DateTimeFormatter\n\nif (!(sampler instanceof org.apache.jmeter.protocol.http.sampler.HTTPSamplerBase)) {\n    return\n}\n// リクエストごとの一意な ID とタイムスタンプ → 変数 REQUEST_ID / TIMESTAMP / EPOCH_MS\nvars.put('REQUEST_ID', UUID.randomUUID().toString())\nvars.put('TIMESTAMP', ZonedDateTime.now().format(DateTimeFormatter.ISO_OFFSET_DATE_TIME))\nvars.put('EPOCH_MS', String.valueOf(System.currentTimeMillis()))\n\n// 加工の例（必要に応じてコメントを外して使用）\n// vars.put('TODAY', new Date().format('yyyyMMdd'))\n",
  "common_post": "// ============================================================\n// [任意] 共通後処理（JSR223 PostProcessor）\n//  画面操作のすべてのリクエストの直後に毎回実行されます。\n//  応答から値を取り出し、次の画面で使う変数に設定する処理をここに書きます。\n//  prev = 直前のリクエストの結果（SampleResult）\n//  ※ 検証（Assertion）より前に実行されるため、prev.isSuccessful() は HTTP レベルの成否です。\n//  ※ JMeter の変数置換と衝突しないよう、このスクリプトでは「ドル記号+波括弧」を使いません。\n// ============================================================\nvars.put('LAST_STATUS', prev.getResponseCode())\nvars.put('LAST_ELAPSED_MS', String.valueOf(prev.getTime()))\nvars.put('LAST_URL', prev.getUrlAsString() ?: '')\n\n// 画面のタイトルを取り出す例（必要に応じてコメントを外して使用）\n// def m = (prev.getResponseDataAsString() ?: '') =~ /(?is)<title>(.*?)<\\/title>/\n// if (m.find()) {\n//     vars.put('LAST_TITLE', m.group(1).trim())\n// }\n"
 },
 "template": {
  "rows_sheet": "画面一覧",
  "settings_sheet": "設定",
  "elements_sheet": "差し込み要素",
  "guide_sheet": "記入方法",
  "rows_title": "画面定義一覧（画面テスト）",
  "rows_note": "1 行 = 1 リクエスト（上から順に実行）。画面ID・画面名・操作が同じ連続した行は 1 つの画面操作として計測します。複数の値はセル内改行（Alt + Enter）で区切ります。4 行目（記入のヒント）は読み込まれません。詳しくは「記入方法」シートを参照してください。",
  "settings_title": "全体設定",
  "settings_note": "「設定値」列を変更してください（空欄は既定値）。説明に -J名前 とある項目は、JMeter の起動時にも -J名前=値 で変更でき、共通変数の項目は GUI の「共通変数」でも変更できます。",
  "settings_headers": [
   "設定キー",
   "設定項目",
   "設定値",
   "既定値",
   "説明"
  ],
  "settings_widths": [
   28,
   26,
   40,
   16,
   74
  ],
  "elements_title": "差し込み要素（画面テストの要素のつけ外し）",
  "elements_note": "「区分」と「差し込み」を変更してください。区分: 必須 = 画面テストの動作に必要な要素（JMX の要素名が [必須] で始まり、OFF にすると generate が影響を警告）/ 任意 = 必要に応じて使う要素（要素名が [任意]。GUI で削除しても他の要素に影響しない）。差し込み: ON = 生成して有効 / OFF = 生成しない / DISABLE = 生成するが無効（GUI で有効にできる）。",
  "elements_headers": [
   "No",
   "要素キー",
   "要素名",
   "区分",
   "差し込み",
   "JMeter の要素",
   "関連する設定",
   "説明"
  ],
  "elements_widths": [
   5,
   22,
   30,
   7,
   9,
   30,
   40,
   70
  ],
  "empty_default": "（空欄）",
  "blank_rows": 20,
  "validation_rows": 300
 },
 "styles": {
  "fonts": [
   {
    "sz": 10,
    "color": "FF000000"
   },
   {
    "sz": 10,
    "b": true,
    "color": "FF000000"
   },
   {
    "sz": 16,
    "b": true,
    "color": "FF1A1A1A"
   },
   {
    "sz": 11,
    "b": true,
    "color": "FFFFFFFF"
   },
   {
    "sz": 10,
    "b": true,
    "color": "FFFFFFFF"
   },
   {
    "sz": 9,
    "color": "FF595959"
   },
   {
    "sz": 10,
    "color": "FF404040"
   },
   {
    "sz": 20,
    "b": true,
    "color": "FF1A1A1A"
   },
   {
    "sz": 10,
    "u": true,
    "color": "FF262626"
   },
   {
    "sz": 11,
    "b": true,
    "color": "FF262626"
   }
  ],
  "fills": [
   "",
   "",
   "FF262626",
   "FF404040",
   "FF595959",
   "FFD9D9D9",
   "FFF2F2F2",
   "FFF8F8F8",
   "FFEDEDED",
   "FFFFFFFF"
  ],
  "borders": [
   {},
   {
    "left": [
     "thin",
     "FFA6A6A6"
    ],
    "right": [
     "thin",
     "FFA6A6A6"
    ],
    "top": [
     "thin",
     "FFA6A6A6"
    ],
    "bottom": [
     "thin",
     "FFA6A6A6"
    ]
   },
   {
    "left": [
     "thin",
     "FF7F7F7F"
    ],
    "right": [
     "thin",
     "FF7F7F7F"
    ],
    "top": [
     "thin",
     "FF7F7F7F"
    ],
    "bottom": [
     "thin",
     "FF7F7F7F"
    ]
   },
   {
    "bottom": [
     "medium",
     "FF1A1A1A"
    ]
   },
   {
    "bottom": [
     "thin",
     "FF7F7F7F"
    ]
   },
   {
    "left": [
     "thin",
     "FFBFBFBF"
    ],
    "right": [
     "thin",
     "FFBFBFBF"
    ],
    "top": [
     "thin",
     "FFBFBFBF"
    ]
   },
   {
    "left": [
     "thin",
     "FFBFBFBF"
    ],
    "right": [
     "thin",
     "FFBFBFBF"
    ]
   },
   {
    "left": [
     "thin",
     "FFBFBFBF"
    ],
    "right": [
     "thin",
     "FFBFBFBF"
    ],
    "bottom": [
     "thin",
     "FFBFBFBF"
    ]
   },
   {
    "left": [
     "thin",
     "FFBFBFBF"
    ],
    "right": [
     "thin",
     "FFBFBFBF"
    ],
    "top": [
     "thin",
     "FFBFBFBF"
    ],
    "bottom": [
     "thin",
     "FFBFBFBF"
    ]
   },
   {
    "left": [
     "medium",
     "FF595959"
    ]
   },
   {
    "left": [
     "thin",
     "FF595959"
    ],
    "right": [
     "thin",
     "FF595959"
    ],
    "top": [
     "thin",
     "FF595959"
    ],
    "bottom": [
     "thin",
     "FF595959"
    ]
   }
  ],
  "xfs": [
   [
    "default",
    0,
    0,
    0,
    "",
    "",
    false,
    0,
    0
   ],
   [
    "title",
    2,
    0,
    3,
    "",
    "center",
    false,
    0,
    0
   ],
   [
    "cover_title",
    7,
    0,
    0,
    "",
    "center",
    false,
    0,
    0
   ],
   [
    "cover_sub",
    6,
    0,
    0,
    "",
    "center",
    false,
    0,
    0
   ],
   [
    "h3",
    3,
    3,
    0,
    "",
    "center",
    false,
    1,
    0
   ],
   [
    "h4",
    9,
    0,
    4,
    "",
    "center",
    false,
    0,
    0
   ],
   [
    "p",
    0,
    0,
    0,
    "",
    "top",
    true,
    0,
    0
   ],
   [
    "li",
    0,
    0,
    0,
    "",
    "top",
    true,
    1,
    0
   ],
   [
    "quote",
    6,
    6,
    9,
    "",
    "top",
    true,
    1,
    0
   ],
   [
    "code_first",
    0,
    6,
    5,
    "",
    "top",
    true,
    1,
    0
   ],
   [
    "code_mid",
    0,
    6,
    6,
    "",
    "top",
    true,
    1,
    0
   ],
   [
    "code_last",
    0,
    6,
    7,
    "",
    "top",
    true,
    1,
    0
   ],
   [
    "code_single",
    0,
    6,
    8,
    "",
    "top",
    true,
    1,
    0
   ],
   [
    "th",
    4,
    4,
    2,
    "",
    "center",
    true,
    0,
    0
   ],
   [
    "td",
    0,
    0,
    1,
    "",
    "top",
    true,
    0,
    0
   ],
   [
    "td_alt",
    0,
    7,
    1,
    "",
    "top",
    true,
    0,
    0
   ],
   [
    "link",
    8,
    0,
    0,
    "",
    "center",
    false,
    0,
    0
   ],
   [
    "api_hdr",
    4,
    3,
    2,
    "center",
    "center",
    true,
    0,
    0
   ],
   [
    "api_hdr_req",
    4,
    2,
    2,
    "center",
    "center",
    true,
    0,
    0
   ],
   [
    "hint",
    5,
    8,
    1,
    "",
    "top",
    true,
    0,
    49
   ],
   [
    "cell",
    0,
    0,
    1,
    "",
    "top",
    true,
    0,
    49
   ],
   [
    "cat",
    1,
    5,
    1,
    "",
    "center",
    false,
    0,
    0
   ],
   [
    "key",
    0,
    6,
    1,
    "",
    "top",
    true,
    0,
    0
   ],
   [
    "input",
    0,
    9,
    10,
    "",
    "top",
    true,
    0,
    49
   ],
   [
    "note",
    5,
    0,
    0,
    "",
    "center",
    true,
    0,
    0
   ],
   [
    "data_hdr",
    4,
    4,
    2,
    "center",
    "center",
    false,
    0,
    0
   ],
   [
    "data_cell",
    0,
    0,
    1,
    "",
    "center",
    false,
    0,
    49
   ],
   [
    "td_center",
    0,
    0,
    1,
    "center",
    "top",
    true,
    0,
    0
   ],
   [
    "toc_no",
    0,
    0,
    1,
    "center",
    "center",
    false,
    0,
    0
   ],
   [
    "toc_link",
    8,
    0,
    1,
    "",
    "center",
    false,
    0,
    0
   ],
   [
    "toc_td",
    0,
    0,
    1,
    "",
    "center",
    true,
    0,
    0
   ]
  ]
 },
 "xlsx": {
  "font_name": "Meiryo UI",
  "line_h10": 144,
  "pad_h10": 36,
  "max_h10": 4090,
  "units": {
   "upper": 22,
   "digit": 20,
   "lower": 17,
   "punct": 15,
   "latin": 20,
   "hankaku": 17,
   "kana": 27,
   "wide": 33
  },
  "min_total_width": 110,
  "manual_file": "JMeter_Scrn_Usage_Guide",
  "cover_sheet": "表紙",
  "toc_title": "目次",
  "toc_headers": [
   "No",
   "シート",
   "内容"
  ],
  "cover_widths": [
   6,
   26,
   82
  ]
 },
 "warmup": {
  "dir": "warmup",
  "targets_suffix": "_targets.txt",
  "file_bat": "ウォームアップ（Windows 用の起動ファイル。Linux では不要）",
  "file_ps1": "ウォームアップ（Windows 用の本体。.bat から起動。Linux では不要）",
  "file_targets": "ウォームアップの対象（JMX の接続先。接続先を変える場合は書き換え）",
  "targets": "# =============================================================================\n# Warm-up targets for @@JMX@@ (generated by jmeter_scrn_tool @@VERSION@@)\n#   Windows: warmup\\warmup.bat -TargetFile warmup\\@@STEM@@_targets.txt\n# Run the warm-up before JMeter, and start JMeter after \"RESULT: OK\" is shown.\n#\n# The targets are the hosts of the HTTP requests in the JMX, written with the\n# default values of the JMX (the comment shows the setting in the JMX).\n# If you change the host / port / protocol when you run JMeter (-J options or\n# the User Defined Variables in the GUI), change this file to the same values.\n#\n# One target per line. '#' starts a comment.\n#   host                 name resolution only\n#   host:port            name resolution + TCP connect\n#   http[s]://host/...   name resolution + TCP connect (port 80/443 if omitted)\n# =============================================================================\n\n@@TARGETS@@\n",
  "targets_none": "# (No host was found in the HTTP requests of the JMX. Add the hosts that JMeter connects to.)",
  "targets_unresolved": "# The hosts below could not be resolved from the default values of the JMX. Add the actual host[:port]:",
  "msg": {
   "created": "ウォームアップのファイルを作成しました: @@FILES@@",
   "kept": "ウォームアップの対象は既にあるため作成しません（JMX の接続先から作り直す場合は、削除してから実行するか、generate に -Force を付けます）: @@FILES@@",
   "kept_old": "ウォームアップのスクリプトが、この版（@@VERSION@@）で生成する内容と違います（前の版で生成したもの、または編集したもの）: @@FILES@@。この版のスクリプトにする場合は、削除してから実行し直すか、generate に -Force を付けてください"
  },
  "bat": "@echo off\nrem ===========================================================================\nrem  warmup.bat - launcher for warmup.ps1 (Windows 11)\nrem  Warm-up before running JMeter: resolves each target host (and connects to\nrem  its TCP port, if one is given) with retries, then checks all targets once\nrem  more. Then, if requests.txt (or -RequestFile) is given, sends each HTTP\nrem  request in it once with curl.exe and checks that it returns status 200.\nrem  Exit code: 0 = all checks OK, 1 = a check failed, 2 = usage error.\nrem  Runs the PowerShell script with \"-ExecutionPolicy Bypass\" for this process\nrem  only, so it works even when running .ps1 files is restricted.\nrem  Usage: warmup.bat app.test.local api.test.local:8443\nrem         warmup.bat -TargetFile targets.txt -MaxAttempts 20\nrem         warmup.bat -RequestFile requests.txt -SkipCertificateCheck\nrem         warmup.bat -Help\nrem ===========================================================================\nsetlocal DisableDelayedExpansion\nset \"ERRORLEVEL=\"\nset \"WU_PS1=%~dp0warmup.ps1\"\nif not exist \"%WU_PS1%\" (\n  echo [ERROR] warmup.ps1 not found: \"%WU_PS1%\"\n  exit /b 2\n)\n:scan_args\nif \"%~1\"==\"\" goto scan_empty\nif /i \"%~1\"==\"-Help\" goto help\nif /i \"%~1\"==\"-h\" goto help\nif /i \"%~1\"==\"--help\" goto help\nif \"%~1\"==\"-?\" goto help\nif \"%~1\"==\"/?\" goto help\nshift\ngoto scan_args\n:scan_empty\nif [%1]==[] goto scan_done\nshift\ngoto scan_args\n:scan_done\npowershell.exe -NoLogo -NoProfile -ExecutionPolicy Bypass -File \"%WU_PS1%\" %*\nexit /b %ERRORLEVEL%\n\n:help\npowershell.exe -NoLogo -NoProfile -ExecutionPolicy Bypass -Command \"Get-Help -Detailed -Name $env:WU_PS1\"\nexit /b 0\n",
  "ps1": "<#\n.SYNOPSIS\n    Warm-up before running JMeter (Windows 11 / PowerShell 5.1 or later).\n\n.DESCRIPTION\n    Right after the PC is connected to the test LAN (static IP + DNS server set\n    by hand), the first name resolution is slow and JMeter fails with an\n    \"unknown host\" error. This script resolves every target host (and connects\n    to its TCP port, if one is given), retrying until it succeeds, then checks\n    all targets once more.\n\n    After that, it sends each HTTP request in the request file (requests.txt)\n    once with curl.exe and checks that the response status is 200. All requests\n    are sent, even if some of them (or the warm-up above) failed. The hosts of\n    the requests are warmed up as targets, too.\n\n    Exit code: 0 = every check is OK, 1 = a check failed, 2 = usage error\n    (bad option value, unreadable target or request file, curl.exe not found).\n\n    Name resolution uses System.Net.Dns, which goes through the Windows resolver\n    (hosts file + DNS client), the same path JMeter (Java) uses.\n\n    If running .ps1 files is restricted by the execution policy, run this\n    script with warmup.bat in the same folder (it starts this script with\n    \"-ExecutionPolicy Bypass\" for that process only).\n\n    NOTE: This file is intentionally ASCII only. Windows PowerShell 5.1 reads a\n    script without BOM as ANSI (CP932), so Japanese text could break it.\n\n.PARAMETER Target\n    Targets to warm up. Formats:\n      host                 name resolution only\n      host:port            name resolution + TCP connect\n      http[s]://host/...   name resolution + TCP connect (port 80/443 if omitted)\n\n.PARAMETER TargetFile\n    Text file with targets (one per line, '#' starts a comment).\n    Default: targets.txt next to this script, if no -Target is given.\n\n.PARAMETER RequestFile\n    Text file (UTF-8) with the HTTP requests to send after the warm-up.\n    Default: requests.txt next to this script, if it exists.\n    Format (see requests.sample.txt):\n      [GET|POST] URL       start of a request (GET if the method is omitted)\n      Name: value          request header\n      (blank line)\n      body                 request body (POST only, may span several lines)\n    A request ends at the next request line or at a line starting with \"###\".\n    Lines starting with '#' are comments.\n\n.PARAMETER MaxAttempts\n    Max attempts per target (default: 10).\n\n.PARAMETER IntervalSec\n    Wait between attempts in seconds (default: 3).\n\n.PARAMETER TimeoutSec\n    Timeout of a single check in seconds (default: 5).\n\n.PARAMETER HttpTimeoutSec\n    Timeout of a single HTTP request in seconds (default: 30).\n\n.PARAMETER SkipCertificateCheck\n    Do not verify the server certificate of HTTPS requests\n    (e.g. for a test server with a self-signed certificate).\n\n.PARAMETER NoFlushDns\n    Do not run \"ipconfig /flushdns\" before a retry.\n\n.EXAMPLE\n    .\\warmup.bat app.test.local db.test.local:5432\n\n.EXAMPLE\n    .\\warmup.bat -TargetFile .\\targets.txt -MaxAttempts 20\n\n.EXAMPLE\n    .\\warmup.bat -RequestFile .\\requests.txt -SkipCertificateCheck\n\n.EXAMPLE\n    powershell -NoProfile -ExecutionPolicy Bypass -File .\\warmup.ps1 -TargetFile .\\targets.txt\n#>\n[CmdletBinding()]\nparam(\n    [Parameter(Position = 0, ValueFromRemainingArguments = $true)]\n    [string[]]$Target,\n    [string]$TargetFile,\n    [string]$RequestFile,\n    # The numeric options are bound as strings and checked below, so that a value\n    # that is not an integer (abc, 1.5) is a usage error (exit code 2), not a\n    # parameter binding error (exit code 1, which means \"a check failed\").\n    [string]$MaxAttempts = '10',\n    [string]$IntervalSec = '3',\n    [string]$TimeoutSec = '5',\n    [string]$HttpTimeoutSec = '30',\n    [switch]$SkipCertificateCheck,\n    [switch]$NoFlushDns\n)\n\n$ErrorActionPreference = 'Stop'\nif ($PSVersionTable.PSVersion.Major -ge 7) { $PSNativeCommandUseErrorActionPreference = $false }\n\nfunction Exit-Usage([string]$Message) {\n    Write-Host \"ERROR: $Message\" -ForegroundColor Red\n    Write-Host \"Try 'warmup.bat -Help' (or 'Get-Help .\\warmup.ps1 -Detailed') for help.\"\n    exit 2\n}\n\n# Parses an integer option (decimal digits with an optional sign only) or exits with code 2.\nfunction ConvertTo-IntOption([string]$Name, [string]$Value, [int]$Min, [int]$Max) {\n    $n = 0\n    $ok = [int]::TryParse($Value, [System.Globalization.NumberStyles]::Integer,\n        [System.Globalization.CultureInfo]::InvariantCulture, [ref]$n)\n    if (-not $ok -or $n -lt $Min -or $n -gt $Max) { Exit-Usage ('-{0} must be an integer between {1} and {2}' -f $Name, $Min, $Max) }\n    return $n\n}\n\n# Replace the string parameters with untyped integer variables (a [string]\n# parameter keeps its type, so \"$TimeoutSec * 1000\" would repeat the text).\nforeach ($opt in @(@('MaxAttempts', 1, 1000), @('IntervalSec', 0, 3600), @('TimeoutSec', 1, 300), @('HttpTimeoutSec', 1, 3600))) {\n    $n = ConvertTo-IntOption $opt[0] ([string](Get-Variable -Name $opt[0] -ValueOnly)) $opt[1] $opt[2]\n    Remove-Variable -Name $opt[0] -Force\n    Set-Variable -Name $opt[0] -Value $n\n}\n\n# ---- Build the target list ---------------------------------------------------\n\n# Split \"host\", \"host:port\", \"[v6]:port\" or \"http(s)://host[:port]/path\".\nfunction ConvertTo-TargetInfo([string]$Raw) {\n    $rest = $Raw\n    $port = $null\n    if ($rest -match '^https://') { $port = 443; $rest = $rest.Substring(8) }\n    elseif ($rest -match '^http://') { $port = 80; $rest = $rest.Substring(7) }\n    $rest = ($rest -split '[/?#]', 2)[0]                    # drop path / query / fragment\n    $rest = $rest.Substring($rest.LastIndexOf('@') + 1)     # drop user:pass@\n\n    $hostName = $null\n    $portText = $null\n    if ($rest -match '^\\[([^\\]]+)\\](?::(\\d+))?$') {          # [IPv6]:port\n        $hostName = $Matches[1]; $portText = $Matches[2]\n    }\n    elseif ($rest -match '^([^:]+)(?::(\\d+))?$') {           # host:port\n        $hostName = $Matches[1]; $portText = $Matches[2]\n    }\n    elseif ($rest -match '^[0-9A-Fa-f:.]*:[0-9A-Fa-f:.]*:[0-9A-Fa-f:.]*$') { # bare IPv6\n        $hostName = $rest\n    }\n    else {\n        Exit-Usage \"invalid target: $Raw\"\n    }\n    if ($hostName.StartsWith('-')) {\n        Exit-Usage \"invalid target: $Raw\"\n    }\n    if ($portText) {\n        $parsedPort = 0\n        if (-not [int]::TryParse($portText, [ref]$parsedPort) -or $parsedPort -lt 1 -or $parsedPort -gt 65535) {\n            Exit-Usage \"invalid port in target: $Raw\"\n        }\n        $port = $parsedPort\n    }\n    if ($null -ne $port -and ($port -lt 1 -or $port -gt 65535)) {\n        Exit-Usage \"invalid port in target: $Raw\"\n    }\n\n    $label = $hostName\n    if ($null -ne $port) {\n        if ($hostName.Contains(':')) { $label = \"[$hostName]:$port\" } else { $label = \"${hostName}:$port\" }\n    }\n    # LastDetail keeps the error of the last failed check (for the result).\n    return New-Object PSObject -Property @{ Host = $hostName; Port = $port; Label = $label; LastDetail = '' }\n}\n\n$rawTargets = New-Object System.Collections.Generic.List[string]\n\n# \"-File warmup.ps1 -Target a,b\" passes \"a,b\" as ONE string, so split non-URL tokens on commas.\nif ($Target) {\n    foreach ($item in $Target) {\n        foreach ($chunk in ($item -split '\\s+')) {\n            if (-not $chunk) { continue }\n            if ($chunk -match '^https?://') {\n                foreach ($word in ($chunk -split ',(?=https?://)')) {\n                    if ($word) { $rawTargets.Add($word) }\n                }\n            }\n            else {\n                foreach ($word in ($chunk -split ',')) {\n                    if ($word) { $rawTargets.Add($word) }\n                }\n            }\n        }\n    }\n}\n\nif ($rawTargets.Count -eq 0 -and -not $TargetFile) {\n    $defaultFile = Join-Path $PSScriptRoot 'targets.txt'\n    if (Test-Path -LiteralPath $defaultFile -PathType Leaf) { $TargetFile = $defaultFile }\n}\n\nif ($TargetFile) {\n    if (-not (Test-Path -LiteralPath $TargetFile -PathType Leaf)) {\n        Exit-Usage \"cannot read target file: $TargetFile\"\n    }\n    # Resolve the path first: .NET methods do not follow Set-Location.\n    $targetPath = (Resolve-Path -LiteralPath $TargetFile).ProviderPath\n    $targetText = [System.IO.File]::ReadAllText($targetPath, (New-Object System.Text.UTF8Encoding($false, $false)))\n    if ($targetText.Length -gt 0 -and $targetText[0] -eq [char]0xFEFF) { $targetText = $targetText.Substring(1) }\n    foreach ($line in ($targetText -split \"`r?`n\")) {\n        $line = $line -replace '#.*$', ''\n        foreach ($word in ($line -split '\\s+')) {\n            if ($word) { $rawTargets.Add($word) }\n        }\n    }\n}\n\n# ---- Read the HTTP requests --------------------------------------------------\n#\n# Format (see requests.sample.txt):\n#   [GET|POST] URL    start of a request (GET if the method is omitted)\n#   Name: value       request header\n#   (blank line)\n#   body              request body (POST only, may span several lines)\n# A request ends at the next request line or at a \"###\" line. '#' = comment.\n\n$requests = New-Object System.Collections.Generic.List[object]\n\nif (-not $RequestFile) {\n    $defaultFile = Join-Path $PSScriptRoot 'requests.txt'\n    if (Test-Path -LiteralPath $defaultFile -PathType Leaf) { $RequestFile = $defaultFile }\n}\n\nfunction Exit-RequestFileError([int]$LineNo, [string]$Message) {\n    $where = $RequestFile\n    if ($LineNo -gt 0) { $where = '{0} line {1}' -f $RequestFile, $LineNo }\n    Write-Host ('ERROR: {0}: {1}' -f $where, $Message) -ForegroundColor Red\n    Write-Host 'See requests.sample.txt for the format.'\n    exit 2\n}\n\n# \"[METHOD] http(s)://...\" starts a new request. Unsupported methods (PUT, ...)\n# are matched here too, so that they can be reported as errors.\n$RequestLinePattern = '^\\s*(?:(GET|POST|PUT|DELETE|PATCH|HEAD|OPTIONS|TRACE|CONNECT)\\s+)?(https?://\\S+)(?:\\s+HTTP/[\\d.]+)?\\s*$'\n$HeaderPattern = '^[A-Za-z0-9!#$%&*+.^_|~-]+:'\n\n# Finish the request being read and add it to $requests.\nfunction Add-Request($Current) {\n    if ($null -eq $Current) { return }\n    $lines = $Current.Body.ToArray()\n    $first = 0\n    $last = $lines.Count - 1\n    # Blank lines before and after the body are ignored.\n    while ($first -le $last -and $lines[$first].Trim() -eq '') { $first++ }\n    while ($last -ge $first -and $lines[$last].Trim() -eq '') { $last-- }\n    $body = ''\n    if ($first -le $last) { $body = $lines[$first..$last] -join \"`n\" }\n    $requests.Add((New-Object PSObject -Property @{\n        Method  = $Current.Method\n        Url     = $Current.Url\n        Headers = $Current.Headers.ToArray()\n        Body    = $body\n        Label   = '{0,-4} {1}' -f $Current.Method, $Current.Url\n    }))\n}\n\nfunction Read-RequestFile([string]$Path) {\n    # The body is sent as UTF-8, so the file must be UTF-8. (Get-Content of\n    # Windows PowerShell 5.1 would read a file without BOM as CP932.)\n    $bytes = [System.IO.File]::ReadAllBytes($Path)\n    try {\n        $text = (New-Object System.Text.UTF8Encoding($false, $true)).GetString($bytes)\n    }\n    catch {\n        Exit-RequestFileError 0 'the file is not UTF-8 text. Save it in UTF-8.'\n    }\n    $text = $text.TrimStart([char]0xFEFF)       # BOM\n\n    $current = $null\n    $state = 'none'\n    $lines = $text -split '\\r?\\n'\n    for ($i = 0; $i -lt $lines.Count; $i++) {\n        $line = $lines[$i]\n        $lineNo = $i + 1\n        if ($line -match '^\\s*###') {           # separator\n            Add-Request $current\n            $current = $null\n            $state = 'none'\n            continue\n        }\n        if ($line -match '^\\s*#') { continue }  # comment\n        if ($line -match $RequestLinePattern) { # start of a new request\n            $method = 'GET'\n            if ($Matches[1]) { $method = $Matches[1].ToUpperInvariant() }\n            $url = $Matches[2]\n            $schemeEnd = $url.IndexOf('://')                # \"HTTPS://...\" is accepted, too\n            $url = $url.Substring(0, $schemeEnd).ToLowerInvariant() + $url.Substring($schemeEnd)\n            if ($method -ne 'GET' -and $method -ne 'POST') {\n                Exit-RequestFileError $lineNo (\"unsupported method '{0}' (use GET or POST)\" -f $method)\n            }\n            Add-Request $current\n            $current = @{\n                Method  = $method\n                Url     = $url\n                Headers = (New-Object System.Collections.Generic.List[string])\n                Body    = (New-Object System.Collections.Generic.List[string])\n            }\n            $state = 'headers'\n            continue\n        }\n        $trimmed = $line.Trim()\n        if ($state -eq 'none') {\n            if ($trimmed -eq '') { continue }\n            Exit-RequestFileError $lineNo (\"expected a request line like 'GET https://host/path': {0}\" -f $trimmed)\n        }\n        elseif ($state -eq 'headers') {         # headers, up to a blank line\n            if ($trimmed -eq '') {\n                $state = 'body'\n                continue\n            }\n            if ($trimmed -notmatch $HeaderPattern) {\n                Exit-RequestFileError $lineNo (\"invalid header (write 'Name: value'; put a blank line before the body): {0}\" -f $trimmed)\n            }\n            $current.Headers.Add($trimmed)\n        }\n        else {                                  # body, after the blank line\n            if ($current.Method -eq 'GET') {\n                if ($trimmed -eq '') { continue }\n                Exit-RequestFileError $lineNo (\"a GET request cannot have a body (use POST): {0}\" -f $trimmed)\n            }\n            $current.Body.Add($line)\n        }\n    }\n    Add-Request $current\n}\n\nif ($RequestFile) {\n    if (-not (Test-Path -LiteralPath $RequestFile -PathType Leaf)) {\n        Exit-Usage \"cannot read request file: $RequestFile\"\n    }\n    # Resolve the path first: .NET methods do not follow Set-Location.\n    Read-RequestFile (Resolve-Path -LiteralPath $RequestFile).ProviderPath\n}\n\n# ---- Split the targets ---------------------------------------------------------\n\n$targets = New-Object System.Collections.Generic.List[object]\n$seen = @{}\nfunction Add-Target([string]$Raw) {\n    $info = ConvertTo-TargetInfo $Raw\n    if (-not $seen.ContainsKey($info.Label)) {      # ignore duplicates\n        $seen[$info.Label] = $true\n        $targets.Add($info)\n    }\n}\nforeach ($raw in $rawTargets) { Add-Target $raw }\n# The hosts of the HTTP requests are warmed up, too.\nforeach ($request in $requests) { Add-Target $request.Url }\n\nif ($targets.Count -eq 0) { Exit-Usage 'no targets given' }\n\n# Call curl.exe explicitly: in Windows PowerShell, \"curl\" is an alias of\n# Invoke-WebRequest. (curl.exe comes with Windows 10 1803 or later.)\n$CurlPath = $null\nif ($requests.Count -gt 0) {\n    $curlCommand = Get-Command -Name 'curl.exe', 'curl' -CommandType Application -ErrorAction SilentlyContinue |\n        Select-Object -First 1\n    if (-not $curlCommand) { Exit-Usage \"curl.exe is required for the HTTP requests in $RequestFile\" }\n    $CurlPath = $curlCommand.Path\n}\n\n# ---- Checks ------------------------------------------------------------------\n\nfunction New-CheckResult([bool]$Ok, [string]$Detail, [string]$Excerpt = '') {\n    return New-Object PSObject -Property @{ Ok = $Ok; Detail = $Detail; Excerpt = $Excerpt }\n}\n\n# Check one target: resolve the name, then connect to the port (if any).\nfunction Test-Target($Info) {\n    $timeoutMs = $TimeoutSec * 1000\n    $sw = [System.Diagnostics.Stopwatch]::StartNew()\n\n    $addresses = @()\n    try {\n        $task = [System.Net.Dns]::GetHostAddressesAsync($Info.Host)\n        if (-not $task.Wait($timeoutMs)) {\n            return New-CheckResult $false \"DNS timeout (${TimeoutSec}s)\"\n        }\n        $addresses = @($task.Result)\n    }\n    catch {\n        $message = $_.Exception.GetBaseException().Message\n        return New-CheckResult $false (\"DNS: {0} ({1} ms)\" -f $message, $sw.ElapsedMilliseconds)\n    }\n    if ($addresses.Count -eq 0) {\n        return New-CheckResult $false (\"DNS: no address returned ({0} ms)\" -f $sw.ElapsedMilliseconds)\n    }\n    $detail = \"DNS {0} ({1} ms)\" -f (($addresses | ForEach-Object { $_.ToString() }) -join ','), $sw.ElapsedMilliseconds\n\n    if ($null -eq $Info.Port) { return New-CheckResult $true $detail }\n\n    # Try IPv4 addresses first, like Java does by default.\n    $ordered = @($addresses | Where-Object { $_.AddressFamily -eq [System.Net.Sockets.AddressFamily]::InterNetwork }) +\n               @($addresses | Where-Object { $_.AddressFamily -ne [System.Net.Sockets.AddressFamily]::InterNetwork })\n    $sw.Restart()\n    $lastError = 'connect failed'\n    foreach ($address in $ordered) {\n        $client = New-Object System.Net.Sockets.TcpClient($address.AddressFamily)\n        try {\n            $task = $client.ConnectAsync($address, [int]$Info.Port)\n            if ($task.Wait($timeoutMs)) {\n                return New-CheckResult $true (\"{0}, TCP {1} connected ({2} ms)\" -f $detail, $Info.Port, $sw.ElapsedMilliseconds)\n            }\n            $lastError = \"timeout (${TimeoutSec}s)\"\n        }\n        catch {\n            $lastError = $_.Exception.GetBaseException().Message\n        }\n        finally {\n            $client.Close()\n        }\n    }\n    return New-CheckResult $false (\"{0}, TCP {1} {2}\" -f $detail, $Info.Port, $lastError)\n}\n\n# Windows caches failed lookups for a while; clear the cache so that a retry\n# really asks the DNS server again. (Does not require administrator rights.)\nfunction Clear-DnsCache {\n    if ($NoFlushDns -or $env:OS -ne 'Windows_NT') { return }\n    try { & ipconfig.exe /flushdns | Out-Null } catch { }\n}\n\n$Utf8NoBom = New-Object System.Text.UTF8Encoding($false)\n\n# Reason phrases of HTTP status codes (for the messages).\n$HttpReasons = @{\n    201 = 'Created'; 202 = 'Accepted'; 204 = 'No Content'\n    301 = 'Moved Permanently'; 302 = 'Found'; 303 = 'See Other'; 304 = 'Not Modified'\n    307 = 'Temporary Redirect'; 308 = 'Permanent Redirect'\n    400 = 'Bad Request'; 401 = 'Unauthorized'; 403 = 'Forbidden'; 404 = 'Not Found'\n    405 = 'Method Not Allowed'; 408 = 'Request Timeout'; 409 = 'Conflict'\n    413 = 'Content Too Large'; 415 = 'Unsupported Media Type'; 422 = 'Unprocessable Content'\n    429 = 'Too Many Requests'; 500 = 'Internal Server Error'; 501 = 'Not Implemented'\n    502 = 'Bad Gateway'; 503 = 'Service Unavailable'; 504 = 'Gateway Timeout'\n}\n\n# Quote a value for a curl config file (\"curl.exe -K FILE\").\nfunction ConvertTo-CurlConfigString([string]$Value) {\n    return '\"' + ($Value -replace '\\\\', '\\\\' -replace '\"', '\\\"') + '\"'\n}\n\n# The ANSI code page of Windows (CP932 on Japanese Windows).\nfunction Get-AnsiEncoding {\n    try { return [System.Text.Encoding]::GetEncoding([System.Globalization.CultureInfo]::CurrentCulture.TextInfo.ANSICodePage) }\n    catch { return [System.Text.Encoding]::Default }\n}\n\n# Read an error message file of curl.exe. It is UTF-8 or ANSI text, depending\n# on how curl.exe was built (Windows error messages can be in Japanese).\nfunction Read-CurlMessage([string]$Path) {\n    if (-not (Test-Path -LiteralPath $Path -PathType Leaf)) { return '' }\n    $bytes = [System.IO.File]::ReadAllBytes($Path)\n    try { return (New-Object System.Text.UTF8Encoding($false, $true)).GetString($bytes) }\n    catch { return (Get-AnsiEncoding).GetString($bytes) }\n}\n\n# The beginning of the response body as one line (for a failed request).\nfunction Get-ResponseExcerpt([string]$Path) {\n    if (-not (Test-Path -LiteralPath $Path -PathType Leaf)) { return '' }\n    $buffer = New-Object byte[] 2000\n    $stream = [System.IO.File]::OpenRead($Path)\n    try { $count = $stream.Read($buffer, 0, $buffer.Length) }\n    finally { $stream.Dispose() }\n    $text = [System.Text.Encoding]::UTF8.GetString($buffer, 0, $count)\n    $text = ($text -replace '[\\x00-\\x1F\\x7F\\uFEFF]', ' ' -replace '\\s+', ' ').TrimEnd([char]0xFFFD).Trim()\n    if ($text.Length -gt 120) { $text = $text.Substring(0, 120) + '...' }\n    return $text\n}\n\n# Send one HTTP request with curl.exe. Ok is $true when the status is 200.\n# The URL and the headers are passed in a curl config file, not as arguments,\n# so that double quotes in them reach the server exactly as written (Windows\n# PowerShell 5.1 drops them from the arguments of a native command). The body\n# is passed in a file for the same reason.\nfunction Invoke-HttpCheck($Request) {\n    $configFile = Join-Path $WorkDir 'curl.cfg'\n    $bodyFile = Join-Path $WorkDir 'body.bin'\n    $responseFile = Join-Path $WorkDir 'response.bin'\n    $stderrFile = Join-Path $WorkDir 'stderr.txt'\n    foreach ($file in $responseFile, $stderrFile) {\n        if (Test-Path -LiteralPath $file) { Remove-Item -LiteralPath $file -Force }\n    }\n\n    $config = New-Object System.Collections.Generic.List[string]\n    $config.Add('silent')\n    $config.Add('show-error')\n    $config.Add('max-time = ' + $HttpTimeoutSec)\n    $config.Add('write-out = \"%{http_code}|%{time_total}|%{redirect_url}\"')\n    if ($SkipCertificateCheck) { $config.Add('insecure') }\n    # Skip the certificate revocation check (Schannel): a test LAN usually\n    # cannot reach the CRL servers. Java (JMeter) does not check it either.\n    if ($env:OS -eq 'Windows_NT') { $config.Add('ssl-no-revoke') }\n    $config.Add('url = ' + (ConvertTo-CurlConfigString $Request.Url))\n    foreach ($header in $Request.Headers) {\n        $config.Add('header = ' + (ConvertTo-CurlConfigString $header))\n    }\n    [System.IO.File]::WriteAllText($configFile, ($config.ToArray() -join \"`n\") + \"`n\", $Utf8NoBom)\n\n    # File paths are passed as arguments, not in the config file, so that a\n    # TEMP path with a Japanese user name works with any build of curl.exe.\n    # -q must come first to ignore user curl settings (redirects, retries, etc.).\n    $curlArgs = @('-q', '--globoff', '--stderr', $stderrFile, '-K', $configFile, '-o', $responseFile)\n    if ($Request.Method -eq 'POST') {\n        [System.IO.File]::WriteAllText($bodyFile, $Request.Body, $Utf8NoBom)\n        $curlArgs += @('--data-binary', ('@' + $bodyFile))\n    }\n    $writeOut = & $CurlPath @curlArgs\n    $exitCode = $LASTEXITCODE\n\n    $code = '000'\n    $seconds = ''\n    $location = ''\n    if ((@($writeOut) -join '') -match '^(\\d{3})\\|([^|]*)\\|(.*)$') {\n        $code = $Matches[1]\n        $seconds = $Matches[2]\n        $location = $Matches[3]\n    }\n    $elapsed = ''\n    if ($seconds -match '^(\\d+)[.,](\\d{3})') {\n        $elapsed = ' ({0} ms)' -f ([int]$Matches[1] * 1000 + [int]$Matches[2])\n    }\n\n    if ($exitCode -ne 0) {\n        # No HTTP response: name resolution, connection, timeout, TLS error, ...\n        $lines = @((Read-CurlMessage $stderrFile) -split '\\r?\\n' | Where-Object { $_.Trim() -ne '' })\n        $errorLines = @($lines | Where-Object { $_ -match '^curl: \\(' })\n        if ($errorLines.Count -gt 0) { $message = $errorLines[-1].Trim() }\n        elseif ($lines.Count -gt 0) { $message = ($lines -join ' ').Trim() }\n        else { $message = 'curl.exe exit code {0}' -f $exitCode }\n        if (($exitCode -eq 51 -or $exitCode -eq 60) -and -not $SkipCertificateCheck) {\n            $message += ' (to skip the certificate check, run with -SkipCertificateCheck)'\n        }\n        return New-CheckResult $false $message\n    }\n    if ($code -eq '200') { return New-CheckResult $true ('HTTP 200' + $elapsed) }\n    if ($code -eq '000') { return New-CheckResult $false 'no HTTP response' }\n\n    $detail = 'HTTP ' + $code\n    $reason = $HttpReasons[[int]$code]\n    if ($reason) { $detail += ' ' + $reason }\n    $detail += ', expected 200' + $elapsed\n    if ($location) { $detail += ', Location: ' + $location }\n    return New-CheckResult $false $detail (Get-ResponseExcerpt $responseFile)\n}\n\nWrite-Host (\"=== JMeter warm-up: {0} target(s), max {1} attempts, interval {2}s, timeout {3}s ===\" -f `\n    $targets.Count, $MaxAttempts, $IntervalSec, $TimeoutSec)\nif (Get-Command Get-DnsClientServerAddress -ErrorAction SilentlyContinue) {\n    try {\n        Get-DnsClientServerAddress -AddressFamily IPv4 |\n            Where-Object { $_.ServerAddresses } |\n            ForEach-Object { Write-Host (\"DNS servers: {0} [{1}]\" -f ($_.ServerAddresses -join ', '), $_.InterfaceAlias) }\n    }\n    catch { }\n}\n\n# Retry only the targets that have not succeeded yet, until all of them are OK\n# or MaxAttempts is reached.\n# NOTE: do not write \"@($targets)\" here. Windows PowerShell 5.1 fails with\n# \"Argument types do not match\" when @() is applied to a generic List.\n$pending = $targets.ToArray()\n$attempt = 1\nwhile ($true) {\n    $failed = @()\n    foreach ($info in $pending) {\n        $result = Test-Target $info\n        if ($result.Ok) {\n            Write-Host (\"[ OK ] {0,-30} {1} (attempt {2})\" -f $info.Label, $result.Detail, $attempt) -ForegroundColor Green\n        }\n        else {\n            Write-Host (\"[FAIL] {0,-30} {1} (attempt {2}/{3})\" -f $info.Label, $result.Detail, $attempt, $MaxAttempts) -ForegroundColor Yellow\n            $info.LastDetail = $result.Detail\n            $failed += $info\n        }\n    }\n    $pending = $failed\n    if ($pending.Count -eq 0 -or $attempt -ge $MaxAttempts) { break }\n    $attempt++\n    Write-Host (\"  ... {0} target(s) not ready, retrying in {1}s\" -f $pending.Count, $IntervalSec)\n    Start-Sleep -Seconds $IntervalSec\n    Clear-DnsCache\n}\n\n# Final verification: check every target once more in the warmed-up state.\n$ng = @()\nif ($pending.Count -eq 0) {\n    Write-Host '--- verify ---'\n    foreach ($info in $targets) {\n        $result = Test-Target $info\n        if ($result.Ok) {\n            Write-Host (\"[ OK ] {0,-30} {1}\" -f $info.Label, $result.Detail) -ForegroundColor Green\n        }\n        else {\n            Write-Host (\"[FAIL] {0,-30} {1}\" -f $info.Label, $result.Detail) -ForegroundColor Red\n            $info.LastDetail = $result.Detail\n            $ng += $info\n        }\n    }\n}\nelse {\n    $ng = $pending\n}\n\n# HTTP check: send every request once, even if some of them (or the warm-up\n# above) failed.\n$httpNg = New-Object System.Collections.Generic.List[object]\nif ($requests.Count -gt 0) {\n    $width = 30                                 # column width (max 60)\n    foreach ($request in $requests) {\n        if ($request.Label.Length -gt $width) { $width = $request.Label.Length }\n    }\n    if ($width -gt 60) { $width = 60 }\n\n    Write-Host (\"--- HTTP check: {0} request(s), timeout {1}s ---\" -f $requests.Count, $HttpTimeoutSec)\n    $WorkDir = Join-Path ([System.IO.Path]::GetTempPath()) ('warmup-' + [System.IO.Path]::GetRandomFileName())\n    [System.IO.Directory]::CreateDirectory($WorkDir) | Out-Null\n    try {\n        foreach ($request in $requests) {\n            $result = Invoke-HttpCheck $request\n            $line = '{0} {1}' -f $request.Label.PadRight($width), $result.Detail\n            if ($result.Ok) {\n                Write-Host ('[ OK ] ' + $line) -ForegroundColor Green\n            }\n            else {\n                Write-Host ('[FAIL] ' + $line) -ForegroundColor Red\n                if ($result.Excerpt) { Write-Host ('       response: ' + $result.Excerpt) }\n                $httpNg.Add((New-Object PSObject -Property @{\n                    Label  = '{0} {1}' -f $request.Method, $request.Url\n                    Detail = $result.Detail\n                }))\n            }\n        }\n    }\n    finally {\n        Remove-Item -LiteralPath $WorkDir -Recurse -Force -ErrorAction SilentlyContinue\n    }\n}\n\nif ($ng.Count -eq 0 -and $httpNg.Count -eq 0) {\n    $summary = 'all {0} target(s) are ready' -f $targets.Count\n    if ($requests.Count -gt 0) { $summary += ', all {0} HTTP request(s) returned 200' -f $requests.Count }\n    Write-Host (\"=== RESULT: OK - {0}. You can start JMeter. ===\" -f $summary) -ForegroundColor Green\n    exit 0\n}\n\n$parts = @()\nif ($ng.Count -gt 0) { $parts += '{0} of {1} target(s)' -f $ng.Count, $targets.Count }\nif ($httpNg.Count -gt 0) { $parts += '{0} of {1} HTTP request(s)' -f $httpNg.Count, $requests.Count }\nWrite-Host (\"=== RESULT: NG - {0} failed: ===\" -f ($parts -join ' and ')) -ForegroundColor Red\nforeach ($info in $ng) { Write-Host (\"  - {0}: {1}\" -f $info.Label, $info.LastDetail) -ForegroundColor Red }\nforeach ($item in $httpNg) { Write-Host (\"  - {0}: {1}\" -f $item.Label, $item.Detail) -ForegroundColor Red }\nif ($ng.Count -gt 0) {\n    Write-Host 'Check the LAN cable / IP address / DNS server settings, then run again.'\n}\nif ($httpNg.Count -gt 0) {\n    Write-Host (\"Check the server status and the HTTP requests in {0}, then run again.\" -f $RequestFile)\n}\nexit 1\n"
 },
 "manual_md": "# JMeter 画面テスト 利用方法\n\n> 対象: Apache JMeter 5.6.3 ／ Windows 11（Windows PowerShell 5.1）／ ツール: jmeter_scrn_tool v@@VERSION@@（@@DATE@@ 出力）\n\n本書は、Web アプリケーションの画面での操作（画面の表示・ボタンの押下・入力項目の送信）を Excel（scrn_definition.xlsx）または CSV に記入して、JMeter の画面テスト用のテスト計画ファイル（JMX）を自動生成し、JMeter の GUI で実行・監視・停止して、結果を Excel レポートにするまでの手順をまとめたものです。\n\n## 1.概要\n<!-- summary: ツールでできること・ファイル構成・作業の流れ・画面操作とリクエストの考え方 -->\n\n### このツールでできること\n- 画面での操作を 1 行 = 1 リクエストで記入した Excel（scrn_definition.xlsx）または CSV から、JMeter 5.6.3 の GUI で実行する画面テストの JMX を生成します。\n- 画面ID・画面名・操作が同じ行を 1 つの「画面操作」（JMeter の Transaction Controller）にまとめ、画面の応答時間（リダイレクト・画像 / CSS / JavaScript の取得・Ajax を含む）を計測します。\n- 画面テストに必要な要素（セッションを保つクッキー管理・CSRF トークンや ViewState の自動引継ぎ・セッション切れの検出・ログインの制御・思考時間・埋め込みリソースの取得・キャッシュ・画面の検証・結果の出力など）を、scrn_definition.xlsx の「差し込み要素」シートで、区分（必須 / 任意）と差し込み（ON / OFF / DISABLE）を指定して付け外しできます。\n- 生成した JMX は JMeter の GUI で開き、ツールバーの「開始」ボタンで実行します。実行中は GUI の集計レポート・統計レポート・応答時間グラフ・結果ツリーで監視し、ループ回数が無限（-1）の場合は GUI の「停止」「シャットダウン」ボタンで止めます。\n- JMX と一緒に、GUI で開くためのバッチ（JMX名_gui.bat）と、その JMX の GUI での実行手順（JMX名_gui_guide.txt）を出力します。\n- 実行の結果（result.jtl・error_detail.xml・scrn_result.log・run_info.txt・jmeter.log の写し）は、開始ボタンを押すたびに「results\\JMX名_日時」のフォルダにまとめて出力されます。\n- 結果から、画面テストの Excel レポート（総合判定・問題点と推奨対応・画面別統計・リクエスト別統計・埋め込みリソース・時系列・エラー分析など）を作成できます（jmeter_report.bat。「12.結果確認」参照）。\n- 本書と Excel の入力テンプレートは、まったく同じ内容の Base64 文字列（xlsx名_base64.txt）でも出力します。Base64 から xlsx に戻すスクリプト（jmeter_base64_decode.bat）を同梱しています（「16.Base64からの復元」参照）。\n- スクリプトはすべて Windows 11 の Windows PowerShell 5.1 で動作します（PowerShell 7 でも動作します）。Excel・追加モジュールは不要です。\n\n### ファイル構成\n<!-- cols: 40,78 -->\n| パス | 内容 |\n|---|---|\n| jmeter_scrn_tool.ps1 | 画面テスト用 JMX の生成ツール（Windows PowerShell 5.1 / PowerShell 7） |\n| jmeter_scrn_tool.bat | jmeter_scrn_tool.ps1 の起動ファイル（実行ポリシーを一時的に回避して .ps1 を起動） |\n| jmeter_report.ps1 / jmeter_report.bat | 実行結果から画面テストの Excel レポートを作成するスクリプト / 起動ファイル |\n| jmeter_csv_editor.ps1 / jmeter_csv_editor.bat | テストデータの CSV（data\\users.csv など）を、JMeter が読める形かを確かめながら編集するツール / 起動ファイル |\n| jmeter_base64_decode.ps1 / jmeter_base64_decode.bat | xlsx名_base64.txt（Base64 文字列）から xlsx を復元するスクリプト / 起動ファイル |\n| input/scrn_definition.xlsx | 入力テンプレート（Excel）：「画面一覧」「設定」「差し込み要素」「記入方法」シート |\n| input/scrn_definition.csv | 入力テンプレート（CSV）：画面一覧 |\n| input/scrn_definition_settings.csv | 入力テンプレート（CSV）：設定 |\n| input/scrn_definition_elements.csv | 入力テンプレート（CSV）：差し込み要素 |\n| output/scrn_test.jmx | 生成された JMX（サンプル） |\n| output/scrn_test_gui.bat | JMeter の GUI で scrn_test.jmx を開くバッチ（サンプル） |\n| output/scrn_test_gui_guide.txt | scrn_test.jmx の GUI での実行手順（サンプル） |\n| output/data/users.csv | テストデータ（ログインユーザー）のサンプル |\n| output/warmup/ | JMeter の前に接続先の名前解決・接続を確かめるウォームアップのスクリプトと対象の一覧 |\n| output/results/JMX名_日時/ | 実行の結果（開始ボタンを押すたびに作られます） |\n| warmup/ | ウォームアップのスクリプトの元のファイルと説明（README.md） |\n| docs/JMeter_Scrn_Usage_Guide.xlsx | 本書（jmeter_scrn_tool.bat manual で出力） |\n| docs/JMeter_Report_Metrics_Guide.xlsx | Excel レポートの各数値項目の説明書（jmeter_report.bat -Guide で出力） |\n| xlsx名_base64.txt | 同じフォルダにある xlsx とまったく同じ内容の Base64 文字列（改行なしの 1 行） |\n\n### 作業の流れ\n1. Java 17 と JMeter 5.6.3 をインストールします（「2.環境構築」）。\n2. 入力テンプレートを作成します（`jmeter_scrn_tool.bat init`）。\n3. 「画面一覧」シートに画面での操作を記入し、「設定」シートで接続先・スレッド数などを、「差し込み要素」シートで使う要素を指定します（「3.画面定義の作成」～「6.差し込み要素」）。\n4. JMX を生成します（`jmeter_scrn_tool.bat generate -i input\\scrn_definition.xlsx`。「7.JMX生成」）。\n5. テストデータ（data\\users.csv）を実際のユーザーに書き換えます（「11.テストデータ」）。\n6. JMeter の GUI で JMX を開き、1 スレッド・1 ループで動作を確かめてから、本番の条件で「開始」ボタンを押します（「8.GUIでの実行」）。\n7. 実行中は GUI のリスナーで監視し、「停止」または「シャットダウン」ボタンで止めます。\n8. 結果フォルダから Excel レポートを作成します（`jmeter_report.bat -i <結果フォルダ>`。「12.結果確認」）。\n\n### 画面操作とリクエストの考え方\n画面での 1 回の操作は、複数の HTTP リクエストになることがあります。例えば「ログインボタン押下」は、ログインの送信（POST）→ メニュー画面へのリダイレクト（GET）→ 画面の画像・CSS・JavaScript の取得 → メニュー画面が表示時に呼ぶ Ajax、と続きます。このツールでは次の 3 つの単位で結果を記録します。\n\n<!-- cols: 18,34,66 -->\n| 単位 | JMeter での名前（ラベル） | 内容 |\n|---|---|---|\n| 画面操作 | S01_SC01_ログイン_ログインボタン押下 | 画面一覧の 画面ID・画面名・操作 が同じ連続した行のまとまり（Transaction Controller）。応答時間は中のリクエストの合計で、利用者が操作してから画面が表示されるまでの待ち時間の目安です。番号 S01・S02 … は画面操作の順番です |\n| リクエスト | S02-1_ログイン認証 | 画面一覧の 1 行（1 つの HTTP リクエスト）。リダイレクトの各段と埋め込みリソースの取得の時間を含みます |\n| サブリクエスト | S02-1_ログイン認証-0、-1 … | リクエストの中で取得したリダイレクト先・埋め込みリソース。結果ファイル（result.jtl）にだけ記録され、Excel レポートの「埋め込みリソース」シートで集計します |\n\n思考時間（利用者が画面を見て次の操作をするまでの時間）は、画面操作の後に待ちます。応答時間には含みません。\n\n## 2.環境構築\n<!-- summary: Java 17・JMeter 5.6.3 のインストールと、ツールの配置・動作確認（Windows 11） -->\n\n### 必要なソフトウェア\n<!-- cols: 30,22,66 -->\n| ソフトウェア | バージョン | 用途・入手先 |\n|---|---|---|\n| Windows 11 | - | Windows PowerShell 5.1（標準で入っています）でツールを実行します |\n| Java（JDK / JRE） | 17 以上 | JMeter の実行に使います。Eclipse Temurin（https://adoptium.net/）・Oracle JDK など |\n| Apache JMeter | 5.6.3 | https://jmeter.apache.org/download_jmeter.cgi の Binaries（apache-jmeter-5.6.3.zip） |\n| Microsoft Excel | 任意 | scrn_definition.xlsx・Excel レポートの閲覧と編集（無い場合は CSV で記入できます） |\n\n### Java と JMeter のインストール\n1. Java 17 をインストールします（インストーラで「JAVA_HOME を設定」「PATH に追加」を選ぶと簡単です）。\n2. apache-jmeter-5.6.3.zip を展開し、例えば `C:\\apache-jmeter-5.6.3` に置きます（フォルダ名に日本語・空白を含まない場所を推奨します）。\n3. 環境変数 JMETER_HOME に JMeter のフォルダを設定します（設定しない場合は、「設定」シートの jmeter_home、PATH、よく使うフォルダの順に探します）。\n4. PowerShell を開き直し、次のコマンドで確かめます。\n\n```\n# 環境変数 JMETER_HOME を設定する（ユーザー環境変数。PowerShell を開き直すと有効）\n[Environment]::SetEnvironmentVariable('JMETER_HOME', 'C:\\apache-jmeter-5.6.3', 'User')\n\n# 開き直した PowerShell で確認する\njava -version\n& \"$env:JMETER_HOME\\bin\\jmeter.bat\" -v\n```\n\n### ツールの配置と動作確認\n1. このフォルダ（jmeter_scrn_tool.bat などがあるフォルダ）を、日本語・空白を含まない場所（例: `C:\\work\\JMeter_Scrn_Generate`）に置きます。\n2. PowerShell またはコマンドプロンプトでこのフォルダに移動し、次のコマンドでバージョンと使い方が表示されることを確かめます。\n\n```\ncd C:\\work\\JMeter_Scrn_Generate\n.\\jmeter_scrn_tool.bat version\n.\\jmeter_scrn_tool.bat help\n```\n\n- .bat は、実行ポリシーをそのプロセスの間だけ回避（-ExecutionPolicy Bypass）して .ps1 を起動します。.ps1 の実行が禁止されている環境でも、.bat から実行できます。\n- インターネットからダウンロードした zip を展開した場合は、展開する前に zip のプロパティで「許可する」（ブロックの解除）にしておくと、警告が表示されません。\n\n## 3.画面定義の作成\n<!-- summary: テンプレートの作成、画面一覧・設定・差し込み要素の記入の手順と記入例 -->\n\n### 手順1：テンプレートを作成する\n```\n.\\jmeter_scrn_tool.bat init\n```\ninput フォルダに次のファイルができます（既にある場合は上書きしません。作り直す場合は -Force）。\n- scrn_definition.xlsx（「画面一覧」「設定」「差し込み要素」「記入方法」シート）と、まったく同じ内容の scrn_definition_base64.txt\n- scrn_definition.csv（画面一覧）・scrn_definition_settings.csv（設定）・scrn_definition_elements.csv（差し込み要素）\n\nテンプレートには、ログイン → 検索 → 詳細 → ログアウトの記入例（7 行）が入っています。記入例を書き換えて使います。\n\n### 手順2：画面での操作を調べる\n画面一覧に書く URL・メソッド・送信データは、ブラウザの開発者ツールで調べます。\n1. ブラウザ（Chrome / Edge）で F12 を押して開発者ツールを開き、「ネットワーク」タブを選びます。「ログを保持」にチェックを入れます（画面の移動・リダイレクトでも記録が消えないように）。\n2. テストする画面の操作を、実際の利用者と同じ順に行います。\n3. 一覧の「ドキュメント」（Doc）の行が画面の表示・フォームの送信、「Fetch/XHR」の行が Ajax です。行を選び、「ヘッダー」タブで URL とメソッド、「ペイロード」タブでフォームの入力項目（送信データ）を確かめます。\n4. リダイレクト（302 など）の行は書く必要がありません（JMeter が自動で追います）。画像・CSS・JavaScript の行も書く必要がありません（差し込み要素 embedded_resources が HTML から取得します）。\n5. フォームの hidden 項目のうち、CSRF トークン・ViewState などの毎回変わる値は書かなくてかまいません（差し込み要素 token_carry が画面から取り出して自動で送ります）。\n\n### 手順3：画面一覧を記入する\n1 行 = 1 リクエストで、操作する順に上から記入します。主な列は次のとおりです（全部の列は「4.入力項目_画面一覧」）。\n- 画面ID・画面名・操作: 同じ値が続く行が 1 つの画面操作になります。\n- 処理区分: ログイン画面の表示とログインの送信は「ログイン」、ログアウトは「ログアウト」、それ以外は空欄（業務）にします。\n- 種別: 画面の表示・フォームの送信は「画面」（空欄）、画面の中から呼ばれる非同期通信は「Ajax」にします。\n- メソッド・URL・送信データ: 開発者ツールで調べた値を書きます。URL は「/」で始まるパスにすると、接続先を共通変数で切り替えられます。\n- 画面検証文字列: 正しい画面が表示されたことが分かる文字列（例: `<title>メニュー</title>`）を書きます。\n- 思考時間(ms): その画面操作の後に待つ時間です。空欄は設定 think_time_ms の値です。\n\n### 手順4：設定を記入する\n「設定」シートで、少なくとも次の項目を確かめます（空欄は既定値。全項目は「5.入力項目_設定」）。\n- base_url: 接続先（例: `https://app.example.com/myapp`）\n- threads・ramp_up・loops・duration: スレッド数・ランプアップ秒・ループ回数（-1 = 無限）・実行時間\n- login_mode: each（毎回ログイン）/ once（初回のみログイン）\n- think_time_ms・think_time_random_ms: 思考時間とばらつき\n- jmeter_home・heap: JMeter のフォルダ・ヒープ（GUI の起動に使います）\n\n### 手順5：差し込み要素を選ぶ\n「差し込み要素」シートで、要素ごとに区分（必須 / 任意）と差し込み（ON / OFF / DISABLE）を指定します。既定のままで、一般的な画面テストに必要な要素が入ります（「6.差し込み要素」）。\n\n### CSV で記入する場合\n- 画面一覧（scrn_definition.csv）・設定（scrn_definition_settings.csv）・差し込み要素（scrn_definition_elements.csv）を、Excel またはテキストエディタで編集します（UTF-8。1 行目は列名）。\n- generate の -i に画面一覧の CSV を指定すると、同じフォルダの「入力ファイル名_settings.csv」「入力ファイル名_elements.csv」を読み込みます（-s・-e で別のファイルも指定できます）。\n- 1 つのセルに複数の値を書く場合は、セルを \" で囲んで改行します。\n\n### 記入例\n<!-- cols: 8,10,16,10,8,8,18,40 -->\n| No | 画面ID | 操作 | 処理区分 | 種別 | メソッド | URL | 送信データ・検証など |\n|---|---|---|---|---|---|---|---|\n| 1 | SC01 | 初期表示 | ログイン | 画面 | GET | /login | 画面検証文字列 `<title>ログイン</title>` |\n| 2 | SC01 | ログインボタン押下 | ログイン | 画面 | POST | /login | userId=${USER_ID}<br>password=${PASSWORD}<br>画面検証文字列 `<title>メニュー</title>` |\n| 3 | SC01 | ログインボタン押下 | ログイン | Ajax | GET | /api/notice | JSON抽出 NOTICE_COUNT=$.count（No.2 と同じ画面操作） |\n| 4 | SC02 | 初期表示 |  | 画面 | GET | /search | 画面検証文字列 `<title>検索</title>` |\n| 5 | SC02 | 検索ボタン押下 |  | 画面 | POST | /search | keyword=りんご<br>正規表現抽出 ITEM_ID=/detail\\?id=([0-9]+) |\n| 6 | SC03 | 初期表示 |  | 画面 | GET | /detail?id=${ITEM_ID} | 前の画面で取り出した ITEM_ID を使う |\n| 7 | SC04 | ログアウト | ログアウト | 画面 | GET | /logout | 思考時間 0 |\n\nこの例から、6 つの画面操作（S01～S06）と 7 つのリクエストを持つ JMX ができます。\n\n## 4.入力項目_画面一覧\n<!-- summary: 「画面一覧」シート（画面一覧 CSV）の列と記入のルール -->\n\n### 画面一覧の列\n<!-- @COLUMNS_TABLE@ -->\n\n### 記入のルール\n- 上の行から順に実行します。No が `#` で始まる行は読み飛ばします（テンプレートの 4 行目の記入のヒントも読み込みません）。\n- 有効を N にした行は、無効の状態で JMX に入ります（GUI で右クリック → 有効にすると使えます）。\n- 画面ID・画面名・操作がすべて空欄の行は、それぞれ 1 行で 1 つの画面操作になります（名前はリクエスト名）。\n- 1 つのセルに複数の値を書く場合は、セル内改行（Alt + Enter）で区切ります。\n- URL・クエリパラメータ・送信データ・ヘッダには `${変数名}` を書けます（「13.変数と関数」）。\n- エラー検出文字列はカンマ区切りです。文字としてのカンマは `\\,` と書きます。\n- 送信データ（form）・クエリパラメータは「&」でも区切ります。値に「&」を含む場合は `%26` と書きます（%XX の形の値はそのまま送ります）。\n\n### 送信形式と送信データ\n<!-- cols: 14,40,64 -->\n| 送信形式 | 送信データの書き方 | 送信の内容 |\n|---|---|---|\n| auto（空欄） | 「名前=値」の行なら form、`{` や `[` で始まれば json として扱います | 内容から判定 |\n| form | 名前=値 を改行区切り（例: userId=${USER_ID}） | application/x-www-form-urlencoded（画面のフォームの送信） |\n| multipart | 名前=値 を改行区切り。ファイルは 名前=@ファイルのパス（JMX のフォルダからの相対パスまたは絶対パス。末尾に ;type=MIME タイプ を付けると種類を指定。省略時は拡張子から判定） | multipart/form-data（ファイルを添付するフォーム） |\n| json | JSON の本文 | application/json（Ajax） |\n| xml | XML の本文 | application/xml |\n| raw | 本文をそのまま | Content-Type はヘッダ列で指定 |\n\n### 画面から値を取り出して次の画面で使う\n検索結果の ID など、前の画面の応答にある値を次の画面で使う場合は、取り出す列に「変数名=式」を書き、次の行で `${変数名}` を使います。見つからない場合、変数の値は NOT_FOUND になります。\n<!-- cols: 16,44,58 -->\n| 列 | 書き方の例 | 意味 |\n|---|---|---|\n| 正規表現抽出 | ITEM_ID=/detail\\?id=([0-9]+) | 応答の中で正規表現に一致した部分の ( ) の中 |\n| CSS抽出 | SEARCH_ID=input[name=searchId]@value | CSS セレクタに一致した要素の属性（@属性）。@ が無ければ要素の文字列 |\n| CSS抽出 | ITEM_NAME=#itemName | id が itemName の要素の文字列 |\n| JSON抽出 | NOTICE_COUNT=$.count | Ajax の応答 JSON の値（JSONPath） |\n\n### 画面の検証\n<!-- cols: 18,100 -->\n| 列 | 検証の内容 |\n|---|---|\n| 期待ステータス | リダイレクトの後の最終の応答の HTTP ステータス（例: 200）。空欄は検証しません（JMeter は 400 以上を失敗にします） |\n| 画面検証文字列 | 応答にすべて含まれていれば成功（正しい画面が表示された）。ログイン画面に戻された応答・エラー画面を失敗として記録するために、できるだけ全部の画面の行に書きます |\n| エラー検出文字列 | どれかが含まれていれば失敗（HTTP 200 で返るエラー画面・入力エラー）。全画面に共通の文字列は、設定 error_texts（差し込み要素 error_page_check）に書きます |\n| 応答時間上限(ms) | 埋め込みリソースを含む応答時間がこの時間を超えたら失敗 |\n\n共通エラー文字列には、正常な画面の HTML に通常は含まれない文言だけを指定してください。\nログイン失敗などの業務上のエラー文言を共通にすると、再表示後に同じ文言を含む応答も失敗になるため、画面一覧の該当行の「エラー検出文字列」に書いてください。\n\n## 5.入力項目_設定\n<!-- summary: 「設定」シート（設定 CSV）の全項目と既定値 -->\n\n「設定」シートの値は、空欄にすると既定値になります。共通変数（THREADS など）になる項目は、生成した後でも JMeter の GUI の「[必須] 共通変数」で変更でき、gui コマンドの -Prop・JMeter の -J でも変更できます。\n\n<!-- @SETTINGS_TABLE@ -->\n\n## 6.差し込み要素\n<!-- summary: セッション・トークン・検証・思考時間などの要素の区分（必須 / 任意）と差し込み（ON / OFF / DISABLE） -->\n\n### 区分と差し込み\n画面テストに必要な要素は、「差し込み要素」シートで 1 行ずつ付け外しします。\n<!-- cols: 22,96 -->\n| 指定 | 意味 |\n|---|---|\n| 区分 = 必須 | 画面テストの動作に必要な要素です。JMX の要素名が [必須] で始まります。差し込みを OFF / DISABLE にすると、generate が影響を警告します（生成は行います） |\n| 区分 = 任意 | 必要に応じて使う要素です。JMX の要素名が [任意] で始まり、JMeter の GUI で削除しても他の要素に影響しません |\n| 差し込み = ON | 生成して有効にします |\n| 差し込み = OFF | 生成しません（JMX に入れません） |\n| 差し込み = DISABLE | 無効の状態で生成します（JMeter の GUI で右クリック →「有効」（Enable）にすると使えます。Ctrl+T で有効 / 無効を切り替え） |\n\n- 区分は、その要素を自分たちの試験で必須とするかの指定です。既定の区分を変えると、JMX の要素名の [必須] / [任意] と、OFF にしたときの警告が変わります。\n- 「差し込み要素」シートが無い入力（古い CSV など）や、シートに無い要素は、既定の区分・差し込みになります。\n- 「画面操作の計測」「ログイン制御」「埋め込みリソースの取得」は、ON / OFF だけを指定できます。\n\n### 差し込み要素の一覧\n<!-- @ELEMENTS_TABLE@ -->\n\n### 目的別の設定例\n<!-- cols: 30,88 -->\n| 目的 | 差し込み要素・設定 |\n|---|---|\n| 画面の動作確認（1 人で 1 回） | GUI の共通変数で THREADS=1・LOOPS=1・THINK_TIME_RATE=0、設定 view_tree_errors_only=false（結果ツリーにすべて表示） |\n| 実際の利用者に近い負荷 | 既定のまま（思考時間・埋め込みリソース・キャッシュ・クッキー管理を ON）。threads と think_time_ms で業務量を合わせる |\n| サーバの処理だけを測る | embedded_resources を OFF（HTML・Ajax だけを取得）、cache_manager は ON のまま |\n| ログインの無い画面 | 処理区分「ログイン」の行を書かない（login_control・session_check はログインの行が無ければ何もしません） |\n| 1 時間あたりの操作件数を一定にする | throughput_timer を ON（設定 throughput_per_min） |\n| Basic 認証がかかった環境 | auth_manager を ON（設定 auth_url・auth_user・auth_password） |\n| 外部のサイトのリソースを取得しない | 設定 embedded_include を空欄（接続先と同じホストのみ）、または embedded_exclude に除外する URL の正規表現 |\n| 画面の値を確かめながら作る | debug_sampler を ON（結果ツリーに全変数を表示）、view_tree_errors_only=false |\n\n### 必須の要素を外すとき\n区分が必須の要素の差し込みを OFF / DISABLE にすると、generate が次のように警告します（例: クッキー管理）。生成は行うため、意図して外す場合は警告を確かめたうえで使ってください。\n```\n[WARN] [必須] クッキー管理（セッション維持） を OFF にしました: セッション ID を送らないため、ログイン後の画面がすべてログイン画面に戻されます\n```\n\n## 7.JMX生成\n<!-- summary: generate コマンド、生成されるファイル、JMX の要素の構成と名前のルール -->\n\n### 生成のコマンド\n```\n# Excel から生成（出力先は output）\n.\\jmeter_scrn_tool.bat generate -i input\\scrn_definition.xlsx\n\n# CSV から生成し、JMX のファイル名を指定する\n.\\jmeter_scrn_tool.bat generate -i input\\scrn_definition.csv -n order_scrn.jmx\n\n# 出力先を指定し、テストデータのサンプル・ウォームアップも作り直す\n.\\jmeter_scrn_tool.bat generate -i input\\scrn_definition.xlsx -o C:\\work\\scrn -f\n```\n- 同じ名前の JMX がある場合は、元の JMX を「JMX名.日時.bak」に残してから書き換えます。\n- 生成の最後に、画面操作の数・リクエストの数・差し込んだ要素の数と、GUI での実行の手順を表示します。\n- 記入の誤り（URL が無い・メソッドが不正・抽出の書き方の誤りなど）は、行の番号とともにエラー・警告として表示します。\n\n### 生成されるファイル\n<!-- cols: 34,84 -->\n| ファイル | 内容 |\n|---|---|\n| JMX名.jmx | 画面テストのテスト計画。JMeter の GUI で開きます |\n| JMX名_gui.bat | ダブルクリックで JMeter の GUI を起動し、この JMX を開くバッチ。JMeter のログは results\\jmeter_gui.log に出力します |\n| JMX名_gui_guide.txt | この JMX の内容（スレッド数・画面操作の一覧・差し込み要素）と、GUI での実行・監視・停止・結果の確認の手順 |\n| data\\users.csv | テストデータ（ログインユーザー）のサンプル。既にある場合は上書きしません（-f で作り直し） |\n| warmup\\ | ウォームアップのスクリプト（warmup.bat・warmup.ps1）と、この JMX の接続先の一覧（JMX名_targets.txt） |\n\n### 生成される JMX の構成\n```\nテストプラン\n├ [必須] 共通変数（ユーザー定義変数）          … PROTOCOL・HOST・PORT・THREADS・RAMP_UP・LOOPS・THINK_TIME_RATE など\n├ [必須] HTTPリクエスト初期値                  … 文字コード・タイムアウト\n├ [必須] ブラウザ共通ヘッダ                    … User-Agent・Accept・Accept-Language・Accept-Encoding\n├ [必須] クッキー管理・セッション維持\n├ [任意] キャッシュ管理\n├ [任意] 事前処理（setUp スレッドグループ）\n│   └ [任意] テスト開始処理                    … run_info.txt に実行条件を記録\n├ [必須] 画面操作（スレッドグループ）\n│   ├ [任意] テストデータ読込（CSV Data Set Config）\n│   ├ [必須] トークン取得・トークン送信（CSRF / ViewState）\n│   ├ [必須] セッション切れ検出\n│   ├ [任意] 共通エラー画面検出\n│   ├ S01_SC01_ログイン_初期表示（トランザクションコントローラ）\n│   │   └ S01-1_ログイン画面（HTTP リクエスト）＋ 検証・抽出\n│   ├ [任意] S01 思考時間（Flow Control Action ＋ 一様乱数タイマ）\n│   ├ S02_SC01_ログイン_ログインボタン押下\n│   │   ├ S02-1_ログイン認証\n│   │   └ S02-2_お知らせ件数（Ajax）\n│   └ …（画面操作ごとに繰り返し）\n├ [任意] 事後処理（tearDown スレッドグループ）\n│   └ [任意] テスト終了処理                    … 件数の記録・jmeter.log の写し\n├ [必須] 集計レポート・監視用（Summary Report）\n├ [任意] 統計レポート・監視用（Aggregate Report）\n├ [任意] 応答時間グラフ・監視用（Response Time Graph）\n├ [任意] 結果ツリー・エラーのみ（View Results Tree）\n├ [必須] 結果ファイル出力 result.jtl\n├ [任意] エラー詳細出力 error_detail.xml\n├ [任意] 結果ログ出力 scrn_result.log\n└ [任意] 定期サマリー（jmeter.log）\n```\nログイン方式が once（初回のみログイン）の場合は、処理区分「ログイン」の画面操作を If Controller（未ログインのときだけ実行）で囲み、ログアウトの画面操作は無効で生成します。\n\n### 要素の名前のルール\n- [必須] / [任意] は差し込み要素の区分です。[任意] の要素は、GUI で右クリック →「削除」（Remove）で取り除いても、他の要素に影響しません。\n- 画面操作は「S + 番号_画面ID_画面名_操作」、リクエストは「S + 画面操作の番号-順番_リクエスト名」です。Excel レポートはこの名前で画面操作とリクエストを分けて集計するため、GUI で名前を変える場合は先頭の「S01_」「S01-1_」の形を残してください。\n- 各要素のコメント欄（GUI の右側の「コメント」）に、その要素の役割と、削除・無効化したときの影響を書いています。\n\n## 8.GUIでの実行\n<!-- summary: JMeter の GUI で JMX を開き、開始ボタンで実行し、リスナーで監視して、停止ボタンで止める手順 -->\n\n### JMeter の GUI で JMX を開く\n次のどれかで開きます。\n1. output フォルダの「JMX名_gui.bat」をダブルクリックします（推奨。ヒープ・JMeter のログの出力先を設定して起動します）。\n2. ツールの gui コマンドで起動します。\n```\n.\\jmeter_scrn_tool.bat gui -t output\\scrn_test.jmx\n.\\jmeter_scrn_tool.bat gui -t output\\scrn_test.jmx -Prop THREADS=1,LOOPS=1,THINK_TIME_RATE=0\n```\n3. JMeter の bin\\jmeter.bat を起動し、メニュー［ファイル］→［開く］（Ctrl+O）で JMX を選びます。\n\nJMeter の GUI は、Windows の表示言語が日本語の場合は日本語の表示になります（一部は英語のままです）。本書では「日本語の表示（英語の表示）」の形で書きます。\n\n### 実行前の確認\n1. 左のツリーの「[必須] 共通変数」を選び、接続先（PROTOCOL・HOST・PORT）・THREADS・RAMP_UP・LOOPS・THINK_TIME_RATE を確かめます。値は `${__P(THREADS,5)}` の形（-J の指定が無ければ 5）です。変える場合は、値の欄を数値・ホスト名に書き換えます（例: `${__P(THREADS,5)}` → `10`）。\n2. 初めて動かすときは、THREADS=1・LOOPS=1・THINK_TIME_RATE=0 にして 1 回だけ通し、結果ツリーで全部の画面が成功することを確かめます（動作確認のときは設定 view_tree_errors_only=false で生成すると、成功したリクエストも結果ツリーに表示されます）。\n3. GUI で値を書き換えた JMX を保存する場合は、メニュー［ファイル］→［テスト計画を保存］（Ctrl+S）です。保存しなければ、次に開いたときは生成したときの値に戻ります。\n\n### 開始\n1. メニュー［実行］→［全て消去］（Clear All。Ctrl+E）で、前回の表示を消します。\n2. ツールバーの「開始」ボタン（Start。緑の右向き矢印。Ctrl+R）を押します。\n3. 右上の数字（例: 5/5）が、動いているスレッド数 / 全スレッド数です。ランプアップの秒数をかけて増えていきます。\n\n- 「開始(タイマを無視)」（Start no pauses）は思考時間を飛ばして実行します。動作確認のときだけ使います。\n- 開始ボタンを押すたびに、結果フォルダ（results\\JMX名_日時）が新しく作られます。\n\n### 実行中の監視\n<!-- cols: 34,84 -->\n| リスナー（左のツリー） | 見るところ |\n|---|---|\n| [必須] 集計レポート・監視用（Summary Report） | 監視の中心です。S01_～ が画面操作、S01-1_～ がリクエストの行です。# Samples = 件数、Average = 平均応答時間（ms）、Min / Max = 最小 / 最大、Error % = エラー率、Throughput = 1 秒（/sec）または 1 分（/min）あたりの件数 |\n| [任意] 統計レポート・監視用（Aggregate Report） | Median = 中央値、90% Line・95% Line・99% Line = 全体の 90% などがこの値以下になる応答時間 |\n| [任意] 応答時間グラフ・監視用（Response Time Graph） | 「Graph settings」で間隔（Interval）を選び、「Display Graph」で画面操作ごとの応答時間の推移を表示します |\n| [任意] 結果ツリー・エラーのみ（View Results Tree） | 失敗したリクエストを選ぶと、「サンプラー結果」（ステータス・応答時間）、「リクエスト」（送信した URL・送信データ・ヘッダ）、「応答データ」（返った画面の HTML）を確かめられます。表示形式を「HTML」にすると画面の見た目で表示します |\n| ログビューア | 右上の黄色い三角（警告・エラーの件数）をクリックするか、メニュー［オプション］→［ログビューア］で表示します。[セッション切れ検出]・[ログイン失敗] の警告、30 秒ごとの定期サマリーが出ます |\n\n- エラー率が増え続ける・応答時間が伸び続ける場合は、停止して、結果ツリーの応答の画面とサーバのログで原因を確かめます。\n- 結果ツリーは、多くの結果を表示するとメモリを使います。負荷をかける間は「エラーのみ」のまま使います。\n- 結果フォルダの scrn_result.log は、実行中もメモ帳で開いて 1 件ずつ確かめられます。\n\n### 停止（ループ回数 -1 = 無限の場合）\n<!-- cols: 34,84 -->\n| ボタン | 動作 |\n|---|---|\n| 「停止」（Stop。赤い STOP 標識のアイコン。Ctrl+.） | 実行中のリクエストを中断して、すぐに止めます。中断したリクエストはエラーとして記録されることがあります |\n| 「シャットダウン」（Shutdown。停止ボタンの右隣。Ctrl+,） | 各スレッドが実行中のリクエストを最後まで実行してから止めます（推奨） |\n\n- 右上の数字が 0/5 になり、開始ボタンが押せる状態に戻ったら、停止の完了です。\n- 停止した後に「テスト終了処理」が件数を run_info.txt に書き、jmeter.log のこのテストの分を結果フォルダに写します。JMeter の GUI は、停止が完了してから閉じてください。\n- 実行時間（DURATION）を指定した場合、ループ回数が 1 以上の場合は、自動的に終了します。\n- シャットダウンを押しても止まらない（応答の無いリクエストを待ち続けている）場合は、停止ボタンを押します。\n\n### GUI の操作一覧\n<!-- cols: 40,22,56 -->\n| 操作（日本語の表示 / 英語の表示） | キー | 内容 |\n|---|---|---|\n| 開始 / Start | Ctrl+R | テストを開始します |\n| 開始(タイマを無視) / Start no pauses | Ctrl+Shift+N | 思考時間・タイマーを飛ばして開始します（動作確認用） |\n| 停止 / Stop | Ctrl+. | 実行中のリクエストを中断して止めます |\n| シャットダウン / Shutdown | Ctrl+, | 実行中のリクエストが終わってから止めます |\n| 全て消去 / Clear All | Ctrl+E | すべてのリスナーの表示を消します |\n| 消去 / Clear | Ctrl+Shift+E | 選んでいるリスナーの表示を消します |\n| 有効・無効の切り替え / Toggle | Ctrl+T | 選んでいる要素の有効・無効を切り替えます |\n| テスト計画を保存 / Save | Ctrl+S | JMX を保存します |\n| 開く / Open | Ctrl+O | JMX を開きます |\n| 検索 / Search | Ctrl+F | ツリーの要素を名前で探します |\n| 関数ヘルパー / Function Helper | Ctrl+Shift+F1 | ${__Random} などの関数の書き方を組み立てます |\n\n## 9.セッションとログイン\n<!-- summary: ログイン方式（毎回 / 初回のみ）、セッション切れの検出、ログインの判定、CSRF トークン・クッキー・Basic 認証 -->\n\n### ログイン方式\n<!-- cols: 22,48,48 -->\n| 設定 login_mode | 1 回の反復（ループ）の内容 | 向いている試験 |\n|---|---|---|\n| each（既定） | ログイン → 業務の画面 → ログアウト。反復ごとにクッキーを消して、新しいセッションで始めます | 利用者が入れ替わる業務（ログイン・ログアウトの負荷も含めて測る） |\n| once | 各スレッドで最初の 1 回だけログインし、以降は業務の画面だけを繰り返します。ログアウトの画面操作は無効で生成します | 利用者がログインしたまま長く使う業務。セッションを長く保てるかの確認 |\n\n- once では、セッション切れを検出すると、次の反復でログインからやり直します。\n- 処理区分「ログイン」の行が無い場合は、ログインの制御を行いません（ログインの無い画面のテスト）。\n\n### セッション切れの検出\n差し込み要素 session_check は、業務の画面の応答について、次のどちらかに当てはまるとセッション切れとして記録します。\n1. リダイレクトの後の最終の URL が、ログイン画面（設定 session_login_url。空欄 = 処理区分「ログイン」の最初の GET の行のパス）である。\n2. 応答に、セッション切れの文言（設定 session_expired_texts）のどれかが含まれている。\n\n検出した後の動作は設定 session_expired_action で選びます（既定 next_iteration = 失敗として記録し、その反復の残りの画面を飛ばして次の反復へ）。検出した回数は jmeter.log（[セッション切れ検出]）・run_info.txt に記録され、Excel レポートの問題点に表示されます。\n\nセッション切れが起きる主な原因:\n- セッションのタイムアウトが、思考時間・ループの間隔より短い。\n- 同じユーザーで同時にログインし、前のセッションが無効になった（テストデータのユーザー数がスレッド数より少ない）。\n- クッキーが送られていない（cookie_manager が OFF、ドメインの不一致）。\n- ロードバランサの振り分けで、別のサーバに送られた（スティッキーセッションが無効）。\n\n### ログインの成否の判定\n差し込み要素 login_control は、連続する「ログイン」区間の有効な HTTP リクエストがすべて検証に通ったときだけ成功とします。ログイン後の画面を返す行（記入例では POST）の画面検証文字列に、その画面にだけある文字列（例: `<title>メニュー</title>`）を書いてください。失敗したときの動作は設定 login_failure_action で選びます（既定 next_iteration = 業務の画面を飛ばして次の反復へ）。\n\n### CSRF トークン・ViewState の引継ぎ\n差し込み要素 token_carry は、画面の HTML の hidden 項目（`<input type=\"hidden\">` または type の省略）と `<meta>` から、設定 token_names に書いた名前の値を取り出し、次のフォームの送信（POST など）に自動で付けます。\n- 既定の token_names は、Spring（_csrf）・Rails（authenticity_token）・Django（csrfmiddlewaretoken）・Laravel（_token）・ASP.NET（__RequestVerificationToken・__VIEWSTATE・__EVENTVALIDATION）・Struts・JSF（javax.faces.ViewState）の標準の名前です。業務で使う hidden 項目の名前を足すこともできます。\n- 送信データに同じ名前を書いた場合は、書いた値を優先します。\n- 同じ名前が複数ある場合は最後の値を使います。フォームごとに値が違う場合は、対象のフォームから CSS 抽出し、送信データに明示してください。\n- token_names の順で最初に見つかった CSRF トークンは変数 ${CSRF_TOKEN}、項目ごとの値は ${SCRN_TOKEN_項目名} でも使えます。\n- Ajax の POST などでトークンをヘッダで送る画面は、設定 token_header_name（例: X-CSRF-TOKEN）を指定します。\n\n### クッキー\n差し込み要素 cookie_manager は、応答の Set-Cookie（JSESSIONID などのセッション ID）を保存し、以降のリクエストで送ります。スレッドごとに別のクッキーを持つため、スレッド = 別々の利用者になります。\n- 反復ごとにクッキーを消すかは設定 cookie_clear_each_iteration（auto = each は消す・once は消さない）です。\n- 言語の設定など、最初から送るクッキーは設定 cookies に書きます。\n\n### Basic 認証\nブラウザの認証ダイアログが出る環境（Basic 認証）は、差し込み要素 auth_manager を ON にし、設定 auth_url・auth_user・auth_password を指定します。フォームのログイン画面には使いません（画面一覧にログインの行を書きます）。\n\n## 10.思考時間と埋め込みリソース\n<!-- summary: 思考時間・埋め込みリソースの取得・キャッシュ・スループット制御で、実際の利用者に近い負荷にする -->\n\n### 思考時間\n- 画面操作の後に、画面一覧の「思考時間(ms)」の時間だけ待ちます（空欄 = 設定 think_time_ms ＋ 0～think_time_random_ms のばらつき、0 = 待たない、2000-5000 = 2～5 秒の一様乱数）。\n- 共通変数 THINK_TIME_RATE で、すべての思考時間に倍率を掛けられます（0 = 思考時間なし、50 = 半分、200 = 2 倍）。GUI の共通変数で変えると、生成し直さずに調整できます。\n- 思考時間は応答時間に含みません。1 スレッドの 1 回の画面操作は「応答時間 ＋ 思考時間」なので、スレッド数と思考時間で業務量（1 時間あたりの操作件数）が決まります。\n\n業務量の目安: 1 時間あたりの画面操作の件数 ≒ スレッド数 × 3,600 ÷（1 回の画面操作の平均の応答時間 ＋ 平均の思考時間）（秒）\n\n### 埋め込みリソース\n- 種別「画面」のリクエストは、応答の HTML から画像・CSS・JavaScript・フォントを取得し、画面の応答時間に含めます（差し込み要素 embedded_resources）。種別「Ajax」は取得しません。行ごとに変える場合は、画面一覧の「埋め込みリソース」列に Y / N を書きます。\n- 同時に取得する数は設定 embedded_parallel（ブラウザと同じ 6 程度）です。\n- 取得する範囲は設定 embedded_include（空欄 = 接続先と同じホストだけ）・embedded_exclude で絞れます。外部の CDN・解析タグ・広告を取得しないようにするには、embedded_include を空欄のままにします。\n- JavaScript が実行時に読み込むリソース・Ajax は取得しません。必要なものは画面一覧に Ajax の行として書きます。\n\n### キャッシュ\n差し込み要素 cache_manager は、一度取得した画像・CSS・JavaScript を、Cache-Control・Expires・ETag に従って再利用します（ブラウザと同じ）。ログイン方式 each では反復ごとにキャッシュを消すため、初めて来た利用者と同じ取得になります。\n\n### スループット制御\n差し込み要素 throughput_timer を ON にすると、全スレッドのリクエストを 1 分あたり設定 throughput_per_min の件数に抑えます（既定は DISABLE = 無効で生成）。スレッド数を多めにして、送る件数を一定にしたい場合に使います。\n\n## 11.テストデータ\n<!-- summary: ログインユーザーなどのテストデータ（data\\users.csv）の書き方と読み込み方 -->\n\n### data\\users.csv\n差し込み要素 csv_data は、設定 csv_file（既定 data/users.csv。JMX のフォルダからの相対パス）を 1 反復につき 1 行読み込み、列を変数にします。\n```\nUSER_ID,PASSWORD\nuser001,Passw0rd\nuser002,Passw0rd\n```\n- 1 行目は変数名です。画面一覧の送信データで `${USER_ID}` `${PASSWORD}` と参照します。\n- 列を足すと、その列名の変数が増えます（設定 csv_variables が空欄の場合、生成するときに 1 行目を読み取ります。生成した後で列を足した場合は、generate し直すか、GUI の「[任意] テストデータ読込」の変数名を書き換えます）。\n- 文字コードは UTF-8（設定 csv_encoding）です。Excel で保存する場合は「CSV UTF-8（コンマ区切り）」を選びます。\n\n### ユーザーの割り当て\n<!-- cols: 26,92 -->\n| 設定 | 動作 |\n|---|---|\n| csv_share_mode = all（既定） | 全スレッドで 1 行ずつ分け合います。同時に同じユーザーでログインしないよう、行数をスレッド数以上にします |\n| csv_recycle = true（既定） | 最後の行の次は先頭の行に戻ります（無限ループで使う場合は true） |\n| csv_stop_thread = true | 最後の行まで読んだらスレッドを止めます（各ユーザーで 1 回ずつ実行する場合。csv_recycle=false と一緒に使います） |\n\nログイン方式 once では、各スレッドが最初の反復で読んだユーザーでログインし続けます（2 回目以降に読んだ行は、ログインし直すときに使われます）。\n\n### jmeter_csv_editor\njmeter_csv_editor.bat でテストデータの CSV を開くと、文字コード・区切り文字・列の数など、JMeter が読める形かを確かめながら編集できます。\n```\n.\\jmeter_csv_editor.bat output\\data\\users.csv\n```\n\n### 連番・乱数\n- 差し込み要素 counter を ON にすると、反復ごとに連番を変数（既定 ${SEQ}。書式 000000）に設定します。登録する番号の重複を避ける場合に使います。\n- 差し込み要素 random_variable を ON にすると、反復ごとに乱数を変数（既定 ${RANDOM_NO}）に設定します。\n\n## 12.結果確認\n<!-- summary: 結果フォルダのファイル、Excel レポート（jmeter_report）、HTML レポートの作り方 -->\n\n### 結果フォルダ\n開始ボタンを押すたびに、設定 result_dir（既定 ~/results。~ は JMX のフォルダ）の下に「JMX名_日時」のフォルダができ、次のファイルが出力されます。\n<!-- cols: 24,22,72 -->\n| ファイル | 出力する要素 | 内容 |\n|---|---|---|\n| result.jtl | [必須] 結果ファイル出力 | すべての画面操作・リクエスト・サブリクエストの結果（CSV）。Excel レポートの元データです |\n| error_detail.xml | [任意] エラー詳細出力 | 失敗したリクエストの送信内容・応答の全文。GUI の結果ツリーで「参照」から開くと、画面の HTML を確かめられます |\n| scrn_result.log | [任意] 結果ログ出力 | 1 件 1 行の結果（日時・種別・結果・ステータス・応答時間・ラベル・URL）。失敗したリクエストは本文の先頭も書きます（設定 log_response） |\n| run_info.txt | [任意] 開始・終了処理 | 実行の条件（スレッド数・ループ回数・ログイン方式・接続先など）と、終了時の件数（画面操作・リクエストの件数と失敗、セッション切れ、ログインの成否） |\n| jmeter.log | [任意] 開始・終了処理 | JMeter のログのうち、このテストの分の写し（UTF-8） |\n\nGUI 起動用のバッチで起動した場合、JMeter のログ全体は results\\jmeter_gui.log に出力されます（複数回の実行分を含みます）。\n\n### Excel レポート（jmeter_report）\n```\n# 結果フォルダを指定する（レポートは結果フォルダに出力）\n.\\jmeter_report.bat -i output\\results\\scrn_test_20261218_100000\n\n# 結果フォルダの親を指定すると、最も新しい結果を使う\n.\\jmeter_report.bat -i output\\results\n\n# 引数なし: 結果フォルダを選ぶダイアログ（レポートは reports フォルダ）\n.\\jmeter_report.bat\n\n# 判定の基準を変える（画面操作の 95%tile ≦ 2 秒・エラー率 ≦ 0.5%）\n.\\jmeter_report.bat -i output\\results\\scrn_test_20261218_100000 -Percentile 95 -ResponseTimeLimit 2000 -ErrorRateLimit 0.5\n```\nレポート（JMeter_Scrn_Report_RUN ID.xlsx）には次のシートがあります。各数値の意味は docs\\JMeter_Report_Metrics_Guide.xlsx（jmeter_report.bat -Guide で出力）を参照してください。\n<!-- cols: 22,96 -->\n| シート | 内容 |\n|---|---|\n| サマリー | 総合判定（合格 / 要確認 / 不合格）、試験の概要、主要指標、判定基準と結果、ポイント、問題点・リスクと推奨対応 |\n| 画面別統計 | 画面操作ごとの件数・エラー率・応答時間（平均・90/95/99%tile・最大）と、画面操作の内訳（どのリクエストが時間を使っているか） |\n| リクエスト別統計 | リクエストごとの統計と、応答時間の内訳（接続・処理待ち・受信） |\n| 埋め込みリソース | 画像・CSS・JavaScript・リダイレクトの種類別・URL 別の集計 |\n| 時系列 | 一定間隔ごとの件数・応答時間・エラー・スレッド数のグラフ |\n| 周期・スパイク分析 | 1 秒単位の遅延の集中と、その周期・原因の切り分け |\n| 応答時間分布 | パーセンタイル・度数分布・Apdex |\n| エラー分析 | エラーの分類（セッション切れ・エラー画面の検出・画面検証エラー・HTTP エラーなど）と、エラーの詳細（応答の画面） |\n| ログ分析 | jmeter.log の WARN / ERROR と定期サマリー |\n| 試験情報 | 実行情報（run_info.txt）・入力ファイル・データの照合・判定基準 |\n\n### HTML レポート\nJMeter の HTML レポート（ダッシュボード）は、結果フォルダで次のコマンドを実行して作ります。\n```\ncd output\\results\\scrn_test_20261218_100000\n& \"$env:JMETER_HOME\\bin\\jmeter.bat\" -g result.jtl -o report\n```\nreport\\index.html をブラウザで開きます。HTML レポートは画面操作・リクエスト・サブリクエストを同じ一覧に表示します。\n\n## 13.変数と関数\n<!-- summary: 生成される変数、画面一覧で使える関数、抽出・Groovy の書き方 -->\n\n### 生成される変数\n<!-- cols: 26,92 -->\n| 変数 | 内容 |\n|---|---|\n| ${PROTOCOL} ${HOST} ${PORT} | 接続先（設定 base_url から作る共通変数。-JHOST=… などで変更） |\n| ${THREADS} ${RAMP_UP} ${LOOPS} ${DURATION} | スレッド数・ランプアップ秒・ループ回数・実行時間 |\n| ${THINK_TIME_RATE} | 思考時間の倍率（%） |\n| ${RESULT_DIR} ${RUN_ID} | 結果フォルダの親と、今回の実行の ID（JMX名_日時） |\n| ${CSRF_TOKEN} | トークン自動引継ぎが取り出した CSRF トークン |\n| ${SCRN_TOKEN_項目名} | トークン自動引継ぎが取り出した hidden 項目の値（例: ${SCRN_TOKEN___VIEWSTATE}） |\n| ${USER_ID} ${PASSWORD} など | テストデータ（data\\users.csv）の列 |\n| 抽出の変数（例: ${ITEM_ID}） | 画面一覧の正規表現抽出・CSS抽出・JSON抽出で設定した変数 |\n| ${SEQ} ${RANDOM_NO} | 連番・乱数（差し込み要素 counter・random_variable が ON の場合） |\n| 設定 user_variables の変数 | 「名前=値」で追加した変数 |\n\n### よく使う関数\n<!-- cols: 40,78 -->\n| 関数 | 結果の例・用途 |\n|---|---|\n| ${__Random(1,100)} | 1～100 の乱数 |\n| ${__RandomString(8,abcdef0123456789)} | 指定した文字からなる 8 文字の文字列 |\n| ${__UUID()} | 一意な ID |\n| ${__time(yyyyMMdd,)} | 今日の日付（例: 20261218） |\n| ${__timeShift(yyyy-MM-dd,,P1D,,)} | 明日の日付（例: 2026-12-19） |\n| ${__threadNum} | スレッドの番号（1 から） |\n| ${__counter(FALSE,)} | 全スレッドで通しの連番 |\n| ${__P(名前,既定値)} | JMeter のプロパティ（-J名前=値）の値 |\n| ${__urlencode(${KEYWORD})} | URL エンコードした値（URL・クエリに日本語を入れる場合） |\n\n### Groovy（前処理スクリプト・後処理スクリプト）\n画面一覧の前処理スクリプト・後処理スクリプトには Groovy を書きます。よく使う書き方:\n```\n// 変数の読み書き\ndef id = vars.get('ITEM_ID')\nvars.put('ITEM_ID2', id + '-01')\n\n// 後処理: 応答の本文・ステータス\ndef body = prev.getResponseDataAsString()\ndef code = prev.getResponseCode()\n\n// 後処理: 条件によって失敗にする\nif (!body.contains('完了')) { prev.setSuccessful(false); prev.setResponseMessage('完了の文言がありません') }\n\n// jmeter.log に書く（GUI のログビューアで確認）\nlog.info('ITEM_ID=' + id)\n```\n- スクリプトの中で `${変数}` と書くと、実行前に値に置き換わり、キャッシュが効かなくなります。変数は vars.get('名前') で読みます。\n\n## 14.トラブル対応\n<!-- summary: よくあるエラーと対処方法 -->\n\n<!-- cols: 34,40,44 -->\n| 症状 | 主な原因 | 対処 |\n|---|---|---|\n| JMX名_gui.bat で「JMeter not found」 | JMeter の場所が分からない | 環境変数 JMETER_HOME を設定するか、設定 jmeter_home に JMeter のフォルダを書いて generate し直します |\n| GUI が起動しない・すぐ閉じる | Java が無い・古い、ヒープが大きすぎる | `java -version` で 17 以上か確かめます。設定 heap を小さく（例: 1g）します |\n| ログイン後の画面がすべてログイン画面になる | クッキーが送られていない、CSRF トークンが送られていない | cookie_manager・token_carry が ON か確かめます。結果ツリーで Set-Cookie と送信データを確かめます |\n| ログインの POST が 403 / 419 | CSRF トークンの名前が token_names に無い | ログイン画面の HTML の hidden 項目の名前を token_names に足します |\n| セッション切れが多い | タイムアウト・同時ログイン・ユーザーの不足 | 「9.セッションとログイン」のセッション切れの原因を確かめます |\n| 画面検証エラーが出る | 画面の文言の変更・テストデータの不足・抽出の失敗 | 結果ツリーの応答データで実際の画面を確かめ、画面検証文字列・抽出を直します |\n| 変数が ${ITEM_ID} のまま送られる・NOT_FOUND | 抽出の式が一致しない、前の画面が失敗した | 差し込み要素 debug_sampler を有効にして変数を確かめ、抽出の式を直します |\n| 文字化けした値が送られる | 画面の文字コードと設定 content_encoding が違う | Shift_JIS の画面は content_encoding を Windows-31J にします |\n| 埋め込みリソースで 404 | 存在しないリソース、外部のサイトのリソース | embedded_exclude で除外するか、embedded_include を空欄にします |\n| 応答時間がブラウザより長い・短い | 埋め込みリソースの取得・キャッシュの違い、JavaScript の実行時間を含まない | embedded_parallel・cache_manager を実際の利用に合わせます。JMeter は画面の描画・JavaScript の実行を測りません |\n| GUI が重い・OutOfMemoryError | 結果ツリーにすべて表示している、スレッドが多い | view_tree_errors_only=true、heap を増やします。不要な監視用のリスナーを無効（Ctrl+T）にします |\n| 停止しても終わらない | 応答の無いリクエストを待っている | 「停止」ボタンを押します。設定 response_timeout を短くします |\n| 結果フォルダに run_info.txt・jmeter.log が無い | 停止の完了前に JMeter を閉じた、setup_teardown が OFF | 右上の数字が 0 になってから閉じます |\n| generate で「有効な画面の定義が 1 行もありません」 | 列名が違う、No が # で始まっている | 1 行目の列名がテンプレートと同じか確かめます |\n| .ps1 を直接実行するとエラー | 実行ポリシーで禁止されている | .bat から実行します |\n\n## 15.コマンド一覧\n<!-- summary: jmeter_scrn_tool・jmeter_report・jmeter_base64_decode と JMeter のコマンドラインオプション -->\n\n### jmeter_scrn_tool\n<!-- cols: 54,64 -->\n| コマンド | 内容 |\n|---|---|\n| jmeter_scrn_tool.bat init [-OutDir フォルダ] [-Force] | 入力テンプレート（xlsx・Base64・CSV 3 つ）を作成します（既定: input） |\n| jmeter_scrn_tool.bat generate -i 入力ファイル [-s 設定] [-e 差し込み要素] [-o フォルダ] [-n JMX名] [-f] | 画面定義から JMX・GUI 起動用のバッチ・手順書・テストデータのサンプル・ウォームアップを生成します（既定: output） |\n| jmeter_scrn_tool.bat gui [-t JMX] [-s 設定] [-JMeterHome フォルダ] [-Heap サイズ] [-Prop 名前=値,...] [-DryRun] | JMeter の GUI を起動して JMX を開きます（-t 省略時は output の最も新しい JMX） |\n| jmeter_scrn_tool.bat manual [-OutDir フォルダ] | 本書（JMeter_Scrn_Usage_Guide.xlsx）と、まったく同じ内容の Base64 文字列を出力します（既定: docs） |\n| jmeter_scrn_tool.bat help / version | 使い方・バージョンを表示します |\n\n### jmeter_report\n<!-- cols: 54,64 -->\n| コマンド | 内容 |\n|---|---|\n| jmeter_report.bat | 結果フォルダを選ぶダイアログを表示します |\n| jmeter_report.bat -i 結果フォルダ [-o 出力先] | 結果フォルダから Excel レポートを作成します |\n| -Percentile 50/90/95/99・-ResponseTimeLimit ms・-ErrorRateLimit % | 判定の基準（既定: 90%tile ≦ 3,000 ms・エラー率 ≦ 1%） |\n| -ApdexSatisfied ms・-ApdexTolerated ms・-Interval 秒・-Title 名前・-SlowThreshold ms | Apdex のしきい値・時系列の間隔・テストプラン名・遅延の基準 |\n| -Base64 | レポートと同じ内容の Base64 文字列も出力します |\n| jmeter_report.bat -Guide | レポートの指標の説明書と、その Base64 文字列を出力します |\n\n### jmeter_base64_decode\n<!-- cols: 54,64 -->\n| コマンド | 内容 |\n|---|---|\n| jmeter_base64_decode.bat | docs・input フォルダの xlsx名_base64.txt のうち、xlsx がまだ無いものを復元します |\n| jmeter_base64_decode.bat ファイル名_base64.txt [-OutFile 出力ファイル] | 指定した Base64 のファイルを復元します |\n| jmeter_base64_decode.bat フォルダ [-Recurse] | フォルダの中のすべての xlsx名_base64.txt を復元します |\n| jmeter_base64_decode.bat -Clipboard -OutFile 出力ファイル | クリップボードの Base64 文字列から復元します |\n| -Force | 同じ名前のファイルがあっても上書きします（既定は上書きしません） |\n\n### JMeter の主なオプション\n<!-- cols: 40,78 -->\n| オプション | 内容 |\n|---|---|\n| -t JMX | 開く（実行する）JMX |\n| -J名前=値 | JMeter のプロパティ（共通変数の ${__P(名前,既定値)} に入ります。例: -JTHREADS=10） |\n| -j ログファイル | JMeter のログの出力先 |\n| -n -t JMX -l 結果.jtl | GUI を使わずに実行します（CLI。本ツールは GUI での実行を基本にしています） |\n| -g 結果.jtl -o フォルダ | JTL から HTML レポートを作成します |\n| -v | バージョンを表示します |\n\n## 16.Base64からの復元\n<!-- summary: xlsx名_base64.txt から xlsx を復元するスクリプト（Windows PowerShell 5.1）と、スクリプトを使わない方法 -->\n\n### Base64 のファイルについて\n本書・入力テンプレート・レポートの説明書は、同じフォルダに「xlsx名_base64.txt」を出力しています。xlsx とまったく同じ内容を Base64 の文字列（改行なしの 1 行）にしたもので、xlsx（バイナリ）を扱えない場所（GitHub の画面・テキストだけを送れる環境）でも、コピーした文字列から元の xlsx に戻せます。\n\n### 復元スクリプト（jmeter_base64_decode）\njmeter_base64_decode.ps1 は Windows 11 の Windows PowerShell 5.1 で動作します。jmeter_base64_decode.bat から起動すると、実行ポリシーの設定に関係なく実行できます。\n```\n# docs・input の xlsx名_base64.txt から、まだ無い xlsx を復元する\n.\\jmeter_base64_decode.bat\n\n# ファイルを指定して復元する（docs\\JMeter_Scrn_Usage_Guide.xlsx ができる）\n.\\jmeter_base64_decode.bat docs\\JMeter_Scrn_Usage_Guide_base64.txt\n\n# クリップボード（GitHub の Copy raw file でコピーした文字列）から復元する\n.\\jmeter_base64_decode.bat -Clipboard -OutFile JMeter_Scrn_Usage_Guide.xlsx\n```\n- 出力するファイル名は、Base64 のファイル名から「_base64.txt」を除き、内容から判定した拡張子（xlsx など）を付けたものです。\n- 復元した後に、xlsx として正しい形か（ZIP の構造と [Content_Types].xml）を確かめ、サイズと SHA-256 を表示します。\n- 同じ名前のファイルがある場合は上書きしません（-Force で上書き）。\n- スクリプトの文字はすべて ASCII で書いているため、メモ帳などで UTF-8（BOM なし）で保存し直しても、Windows PowerShell 5.1 で文字化けせずに動作します。\n\n### スクリプトを使わない方法\n```\n# PowerShell（クリップボードから）\n[IO.File]::WriteAllBytes(\"$PWD\\JMeter_Scrn_Usage_Guide.xlsx\", [Convert]::FromBase64String((Get-Clipboard -Raw).Trim()))\n\n# PowerShell（貼り付けて保存したファイルから）\n[IO.File]::WriteAllBytes(\"$PWD\\JMeter_Scrn_Usage_Guide.xlsx\", [Convert]::FromBase64String((Get-Content .\\JMeter_Scrn_Usage_Guide_base64.txt -Raw).Trim()))\n\n# コマンドプロンプト\ncertutil -decode JMeter_Scrn_Usage_Guide_base64.txt JMeter_Scrn_Usage_Guide.xlsx\n```\n",
 "template_guide_md": "## 記入方法（画面定義テンプレート）\n\n### 基本的な使い方\n1. 「画面一覧」シートに、画面での操作を 1 行 = 1 リクエストで、操作する順に記入します（上の行から順に実行）。\n2. 画面ID・画面名・操作が同じ連続した行は、1 つの「画面操作」にまとめて応答時間を計測します（例: ログインボタン押下の POST と、表示されたメニュー画面が呼ぶ Ajax）。\n3. 「設定」シートで接続先（base_url）・スレッド数・ループ回数・思考時間・ログイン方式などを指定します（空欄は既定値）。\n4. 「差し込み要素」シートで、セッション維持・CSRF トークンの引継ぎ・セッション切れ検出・思考時間・埋め込みリソースなどの要素を、区分（必須 / 任意）と差し込み（ON / OFF / DISABLE）で付け外しします。\n5. `jmeter_scrn_tool.bat generate -i input\\scrn_definition.xlsx` で JMX を生成し、JMeter の GUI で開いて開始ボタンで実行します。\n\n### 画面一覧の列\n<!-- @COLUMNS_TABLE@ -->\n\n### 記入のポイント\n- 接続先は「設定」シートの base_url（例: `https://app.example.com/myapp`）に書き、URL 列には「/」で始まるパスを書くと、接続先を共通変数 PROTOCOL / HOST / PORT で切り替えられます。\n- ログインユーザーは `data\\users.csv`（1 行目 = 変数名 USER_ID,PASSWORD）に書き、送信データで `${USER_ID}` `${PASSWORD}` と参照します（差し込み要素 csv_data）。\n- CSRF トークン・ViewState などの hidden 項目は、差し込み要素 token_carry が画面から取り出して自動で送るため、送信データに書く必要はありません。\n- 処理区分「ログイン」でログイン後の画面を返す行の「画面検証文字列」には、ログイン後の画面にだけある文字列（例: `<title>メニュー</title>`）を書きます。ログイン区間のすべての有効なリクエストの成否で判定します。\n- 画面から取り出した値（例: 検索結果の ID）は、正規表現抽出・CSS抽出・JSON抽出で変数にし、次の行の URL・送信データで `${変数名}` として使います。\n- 思考時間は、その画面操作の後にユーザーが画面を見て次の操作をするまでの時間です（空欄 = 設定 think_time_ms + ばらつき）。\n- 1 つのセルに複数の値を書く場合は、セル内改行（Alt + Enter）で区切ります。\n- No が `#` で始まる行は読み飛ばします（4 行目の記入のヒントの行も読み込まれません）。\n\n### 差し込み要素の区分と差し込み\n| 指定 | 意味 |\n|---|---|\n| 区分 = 必須 | 画面テストの動作に必要な要素です。JMX の要素名が `[必須]` で始まり、差し込みを OFF / DISABLE にすると、generate が影響を警告します |\n| 区分 = 任意 | 必要に応じて使う要素です。JMX の要素名が `[任意]` で始まり、JMeter の GUI で削除しても他の要素に影響しません |\n| 差し込み = ON | 生成して有効にします |\n| 差し込み = OFF | 生成しません（JMX に入れません） |\n| 差し込み = DISABLE | 無効の状態で生成します（JMeter の GUI で右クリック → 有効（Enable）にすると使えます） |\n",
 "gui_bat": "@echo off\nrem ===========================================================================\nrem  @@STEM@@_gui.bat - opens @@JMX@@ in the JMeter GUI\nrem  (generated by jmeter_scrn_tool @@VERSION@@)\nrem\nrem  1. Check the User Defined Variables (THREADS / RAMP_UP / LOOPS / HOST ...)\nrem     in the GUI, then select Run > Clear All (Ctrl+E).\nrem  2. Press Start (green arrow icon, Ctrl+R).\nrem  3. Watch Summary Report / Aggregate Report / Response Time Graph /\nrem     View Results Tree while the test is running.\nrem  4. Stop with Stop (red STOP sign icon, Ctrl+.) or Shutdown (the next\nrem     icon, Ctrl+,). Shutdown waits for the running requests to finish.\nrem     (LOOPS = -1 repeats the screens until you stop the test.)\nrem  5. Results: results\\@@STEM@@_yyyyMMdd_HHmmss\\ next to this file.\nrem     Excel report: jmeter_report.bat -i <that folder>\nrem\nrem  JMeter folder: SCRN_JMETER_HOME below (setting jmeter_home), JMETER_HOME,\nrem  jmeter.bat on PATH, or the usual folders (C:\\apache-jmeter-5.6.3 ...).\nrem  JMeter options can be added: @@STEM@@_gui.bat -JTHREADS=10 -JLOOPS=1\nrem  The JMeter log of this GUI session: results\\jmeter_gui.log\nrem ===========================================================================\nsetlocal DisableDelayedExpansion\nset \"ERRORLEVEL=\"\nset \"SCRN_JMX=%~dp0@@JMX@@\"\nset \"SCRN_JMETER_HOME=@@JMETER_HOME@@\"\nset \"SCRN_JAVA_HOME=@@JAVA_HOME@@\"\nset \"SCRN_HEAP=@@HEAP@@\"\nif not exist \"%SCRN_JMX%\" (\n  echo [ERROR] JMX not found: \"%SCRN_JMX%\"\n  pause\n  exit /b 1\n)\nif not \"%SCRN_JMETER_HOME%\"==\"\" set \"JMETER_HOME=%SCRN_JMETER_HOME%\"\nif not \"%JMETER_HOME%\"==\"\" if exist \"%JMETER_HOME%\\bin\\jmeter.bat\" goto found\nset \"SCRN_PATH_JMETER=\"\nfor %%F in (jmeter.bat) do set \"SCRN_PATH_JMETER=%%~$PATH:F\"\nif not \"%SCRN_PATH_JMETER%\"==\"\" for %%B in (\"%SCRN_PATH_JMETER%\\..\\..\") do set \"JMETER_HOME=%%~fB\"\nif not \"%JMETER_HOME%\"==\"\" if exist \"%JMETER_HOME%\\bin\\jmeter.bat\" goto found\nfor %%D in (\"C:\\apache-jmeter-5.6.3\" \"C:\\tools\\apache-jmeter-5.6.3\" \"C:\\jmeter\\apache-jmeter-5.6.3\" \"D:\\apache-jmeter-5.6.3\" \"%USERPROFILE%\\apache-jmeter-5.6.3\" \"%ProgramFiles%\\apache-jmeter-5.6.3\") do (\n  if exist \"%%~D\\bin\\jmeter.bat\" (\n    set \"JMETER_HOME=%%~D\"\n    goto found\n  )\n)\necho [ERROR] JMeter not found. Set JMETER_HOME, or the setting jmeter_home in\necho         scrn_definition.xlsx and run generate again.\npause\nexit /b 1\n:found\nif not \"%SCRN_JAVA_HOME%\"==\"\" set \"JAVA_HOME=%SCRN_JAVA_HOME%\"\nif not \"%SCRN_JAVA_HOME%\"==\"\" set \"PATH=%SCRN_JAVA_HOME%\\bin;%PATH%\"\nif \"%HEAP%\"==\"\" set \"HEAP=%SCRN_HEAP%\"\nrem JMeter 5.6.3 remembers the selected look and feel in Java Preferences.\nrem For Windows, default to 100%% before Swing starts. JVM_ARGS can override DDRAW.\n\"%SystemRoot%\\System32\\reg.exe\" query \"HKCU\\Software\\JavaSoft\\Prefs\\org\\apache\\jmeter\\gui\\action\" /v laf.command 2>nul | \"%SystemRoot%\\System32\\find.exe\" /i \"laf:com.sun.java.swing.plaf.windows./Windows/Look/And/Feel\" >nul\nif not errorlevel 1 if not defined DDRAW set \"DDRAW=-Dsun.java2d.uiScale=1.0\"\nif not exist \"%~dp0results\" mkdir \"%~dp0results\"\ncd /d \"%~dp0\"\necho JMeter : %JMETER_HOME%\necho JMX    : %SCRN_JMX%\necho HEAP   : %HEAP%\necho Log    : %~dp0results\\jmeter_gui.log\necho Starting the JMeter GUI (it may take a while). Keep this window open.\ncall \"%JMETER_HOME%\\bin\\jmeter.bat\" -t \"%SCRN_JMX%\" -j \"%~dp0results\\jmeter_gui.log\" %*\nexit /b %ERRORLEVEL%\n",
 "gui_guide": "================================================================================\n  JMeter 画面テスト GUI での実行手順（@@JMX@@）\n  jmeter_scrn_tool @@VERSION@@ で生成（@@DATE@@ / 入力: @@INPUT@@）\n================================================================================\n\nこの JMX は、JMeter の GUI で開き、GUI の開始ボタンで実行する画面テストです。\n実行中は GUI のリスナー（集計レポートなど）で監視し、GUI の停止ボタンで止めます。\n\n--------------------------------------------------------------------------------\n■ この JMX の内容\n--------------------------------------------------------------------------------\n  スレッド数（同時ユーザー数） : @@THREADS@@        （共通変数 THREADS）\n  ランプアップ（秒）           : @@RAMP@@        （共通変数 RAMP_UP）\n  ループ回数                   : @@LOOPS@@        （共通変数 LOOPS。-1 = 停止ボタンで止めるまで無限）\n  実行時間                     : @@DURATION@@\n  思考時間の倍率（%）          : @@THINK@@        （共通変数 THINK_TIME_RATE。0 = 思考時間なし）\n  ログイン方式                 : @@LOGIN@@\n  結果の出力先                 : @@RESULT@@\\@@STEM@@_日時\\  （~ は JMX のフォルダ）\n\n  接続先（共通変数）:\n@@HOSTS@@\n\n  画面操作（上から順に実行。S01_～ の名前で応答時間を計測）:\n@@SCREENS@@\n\n  差し込み要素（[必須] / [任意] = 差し込み）:\n@@ELEMENTS@@\n\n--------------------------------------------------------------------------------\n■ 1. 実行前の準備\n--------------------------------------------------------------------------------\n  (1) Java 17 以上と Apache JMeter 5.6.3 をインストールします。\n  (2) テストデータ（ログインユーザーなど。data\\users.csv）を実際の値に書き換えます。\n      jmeter_csv_editor.bat で開くと、JMeter が読める形かを確かめながら編集できます。\n  (3) （任意）テスト用の LAN に接続した直後は、ウォームアップで接続先の名前解決を確かめます。\n        warmup\\warmup.bat -TargetFile warmup\\@@STEM@@_targets.txt\n      最後に「RESULT: OK」と表示されてから JMeter を起動してください。\n\n--------------------------------------------------------------------------------\n■ 2. JMeter の GUI で JMX を開く\n--------------------------------------------------------------------------------\n  次のどれかで開きます。\n    ・@@STEM@@_gui.bat をダブルクリック（JMeter の場所は設定 jmeter_home / 環境変数 JMETER_HOME）\n    ・jmeter_scrn_tool.bat gui -t @@JMX@@ のフォルダ\\@@JMX@@\n    ・JMeter の bin\\jmeter.bat を起動し、メニュー［ファイル］→［開く］で @@JMX@@ を選ぶ\n  GUI の左のツリーの「[必須] 共通変数」を選び、THREADS・RAMP_UP・LOOPS・HOST などを確認します。\n  値は ${__P(名前,既定値)} の形です。変える場合は、値の欄をそのまま数値・ホスト名に書き換えます\n  （例: ${__P(THREADS,5)} → 10）。動作確認だけなら THREADS = 1・LOOPS = 1・THINK_TIME_RATE = 0 にします。\n\n--------------------------------------------------------------------------------\n■ 3. 実行（開始ボタン）\n--------------------------------------------------------------------------------\n  (1) メニュー［実行］→［全て消去］（Clear All。Ctrl+E）で、前回の表示を消します。\n  (2) ツールバーの「開始」ボタン（Start。緑の右向き矢印。Ctrl+R）を押します。\n      右上の数字（例: @@THREADS@@/@@THREADS@@）が、動いているスレッド数 / 全スレッド数です。\n      ※「開始(タイマを無視)」（Start no pauses）は思考時間を飛ばすため、動作確認のときだけ使います。\n\n--------------------------------------------------------------------------------\n■ 4. 実行中の監視\n--------------------------------------------------------------------------------\n  ・[必須] 集計レポート（Summary Report）: 監視の中心。S01_～ が画面操作、S01-1_～ がリクエストです。\n      # Samples = 件数 / Average = 平均応答時間（ms）/ Max = 最大 / Error % = エラー率 /\n      Throughput = 1 秒（/sec）または 1 分（/min）あたりの件数\n@@GRAPHS@@\n  ・結果ツリー（View Results Tree）: 失敗したリクエストの送信内容・応答の画面（HTML）を確認\n  ・ログビューア: 右上の黄色い三角（警告・エラーの件数）をクリックすると jmeter.log（セッション切れ・ログイン失敗の警告）を表示\n  エラー率が増える・応答時間が伸び続ける場合は、停止して原因（サーバのログ・結果ツリー）を確認します。\n\n--------------------------------------------------------------------------------\n■ 5. 停止（ループ回数 -1 = 無限の場合）\n--------------------------------------------------------------------------------\n  ・「停止」ボタン（Stop。赤い STOP 標識のアイコン。Ctrl+.）: 実行中のリクエストを中断してすぐに止めます。\n    中断したリクエストはエラーとして記録されることがあります。\n  ・「シャットダウン」ボタン（Shutdown。停止ボタンの右隣。Ctrl+,）: 実行中のリクエストが終わってから止めます（推奨）。\n  右上の数字が 0/@@THREADS@@ になり、開始ボタンが押せる状態に戻ったら停止の完了です。\n  停止後も「テスト終了処理」が件数を記録し、jmeter.log の写しを結果フォルダに作ります。\n  ※ 実行時間（DURATION）を指定した場合・ループ回数が 1 以上の場合は、自動的に終了します。\n\n--------------------------------------------------------------------------------\n■ 6. 結果の確認と Excel レポート\n--------------------------------------------------------------------------------\n  開始ボタンを押すたびに、@@RESULT@@\\@@STEM@@_日時\\ のフォルダに次のファイルができます。\n    result.jtl        すべての画面操作・リクエストの結果（Excel レポートの元データ）\n    error_detail.xml  失敗したリクエストの送信内容・応答の全文\n    scrn_result.log   1 件 1 行の結果ログ（実行中もメモ帳で確認可）\n    run_info.txt      実行条件（スレッド数など）と終了時の件数\n    jmeter.log        jmeter.log のこのテストの分の写し\n  Excel レポート（画面別統計・時系列・エラー分析など）は次のコマンドで作成します。\n    jmeter_report.bat -i <結果フォルダ>\n    jmeter_report.bat                 （ダイアログで結果フォルダを選択）\n\n詳しい使い方: docs\\JMeter_Scrn_Usage_Guide.xlsx（jmeter_scrn_tool.bat manual で出力）\n"
}
'@

$script:Spec = $script:SpecJson | ConvertFrom-Json
$script:Tool = $script:Spec.tool
$script:Xl = $script:Spec.xlsx
$script:Tpl = $script:Spec.template
$script:U = $script:Xl.units
$script:UUpper = [int]$script:U.upper; $script:UDigit = [int]$script:U.digit; $script:ULower = [int]$script:U.lower
$script:UPunct = [int]$script:U.punct; $script:ULatin = [int]$script:U.latin; $script:UHankaku = [int]$script:U.hankaku
$script:UKana = [int]$script:U.kana; $script:UWide = [int]$script:U.wide
$script:NsMain = 'http://schemas.openxmlformats.org/spreadsheetml/2006/main'
$script:NsRel = 'http://schemas.openxmlformats.org/officeDocument/2006/relationships'
$script:Ord = [System.StringComparison]::Ordinal
$script:Inv = [System.Globalization.CultureInfo]::InvariantCulture

# ----------------------------------------------------------------------------- console / errors / text（jmeter_api_tool と同じ）
function Write-Info([string]$m) { Write-Host ('[INFO] ' + $m) }
# [WARN] の行を表示し、最後に件数を案内できるよう $script:Warnings に記録する
function Write-Warn([string]$m) {
    $script:Warnings.Add($m)
    Write-Host ('[WARN] ' + $m) -ForegroundColor Yellow
}
# 利用者に伝える入力・操作の誤り（[ERROR] として表示し、終了コード 1 で終了する）の例外を作る
function New-ToolError([string]$m) { return (New-Object System.InvalidOperationException $m) }
# JSON から読んだオブジェクトにプロパティがあるか
function Has-Prop($obj, [string]$name) {
    return ($null -ne $obj) -and ($null -ne $obj.PSObject.Properties[$name])
}
# プロパティの値（無ければ $default）
function Get-Prop($obj, [string]$name, $default) {
    if (Has-Prop $obj $name) { return $obj.PSObject.Properties[$name].Value }
    return $default
}
$script:BadXml = New-Object System.Text.RegularExpressions.Regex '[\x00-\x08\x0B\x0C\x0E-\x1F\uFFFE\uFFFF]'
# 改行コードを LF にそろえる（CRLF・CR → LF）
function NormNl([string]$s) { return $s.Replace("`r`n", "`n").Replace("`r", "`n") }
# 改行をそろえ、XML 1.0 に書けない制御文字を取り除く
function Clean([string]$s) { return $script:BadXml.Replace((NormNl $s), '') }
# XML の属性値・テキストに書けるようにエスケープする（& < > " '）
function XEsc([string]$s) {
    return (Clean $s).Replace('&', '&amp;').Replace('<', '&lt;').Replace('>', '&gt;').Replace('"', '&quot;').Replace("'", '&apos;')
}
# ひな形の @@キー@@ を値に置き換える（キーの昇順。sh 版と同じ順）
function Fill([string]$t, $values) {
    $s = $t
    $keys = New-Object System.Collections.Generic.List[string]
    foreach ($k in $values.Keys) { $keys.Add([string]$k) }
    $keys.Sort([System.StringComparer]::Ordinal)
    foreach ($k in $keys) { $s = $s.Replace('@@' + $k + '@@', [string]$values[$k]) }
    return $s
}
# 見出し・設定値の比較用に正規化する（NFKC で全角 / 半角をそろえ、空白を除いて小文字にする）
function NormalizeKey([string]$s) {
    $n = $s.Normalize([System.Text.NormalizationForm]::FormKC)
    return ([regex]::Replace($n, '\s+', '')).ToLowerInvariant()
}
# Java の String.hashCode() と同じ値（JMeter が検証文字列のプロパティ名に使う）
function JavaHash([string]$s) {
    [long]$h = 0
    foreach ($ch in $s.ToCharArray()) { $h = (31 * $h + [int]$ch) % 4294967296 }
    if ($h -ge 2147483648) { $h -= 4294967296 }
    return $h
}
# 文字列の幅（Excel の列幅の 1/20 単位。サロゲートペアは全角 1 文字として数える）
function TextUnits([string]$s) {
    $u = 0
    $i = 0
    $n = $s.Length
    while ($i -lt $n) {
        $c = [int]$s[$i]
        if ($c -ge 0xD800 -and $c -le 0xDBFF -and ($i + 1) -lt $n) { $u += $script:UWide; $i += 2; continue }
        if ($c -lt 0x80) {
            if ($c -ge 0x41 -and $c -le 0x5A) { $u += $script:UUpper }
            elseif ($c -ge 0x30 -and $c -le 0x39) { $u += $script:UDigit }
            elseif ($c -ge 0x61 -and $c -le 0x7A) { $u += $script:ULower }
            else { $u += $script:UPunct }
        }
        elseif ($c -lt 0x1100) { $u += $script:ULatin }
        elseif ($c -ge 0xFF61 -and $c -le 0xFF9F) { $u += $script:UHankaku }
        elseif ($c -ge 0x3040 -and $c -le 0x30FF) { $u += $script:UKana }
        else { $u += $script:UWide }
        $i++
    }
    return $u
}
# 列幅 $width のセルで折り返したときの行数（行の高さの計算に使う。5% の余裕を見込む）
function WrapLines([string]$text, [int]$width) {
    $usable = [long]([Math]::Max($script:UDigit, $width * 20 - 30)) * 100
    [long]$n = 0
    foreach ($line in (NormNl $text).Split([char]10)) {
        [long]$u = [long](TextUnits $line) * 105
        $k = [long][Math]::Floor(($u + $usable - 1) / $usable)
        if ($k -lt 1) { $k = 1 }
        $n += $k
    }
    return [int]$n
}
# 行数 → 行の高さ（0.1 ポイント単位。上限 max_h10）
function RowH10([int]$lines, $pad = $null) {
    if ($null -eq $pad) { $pad = [int]$script:Xl.pad_h10 }
    return [int][Math]::Min($lines * [int]$script:Xl.line_h10 + [int]$pad, [int]$script:Xl.max_h10)
}
# 今日の日付（yyyy-MM-dd）
function Get-Today { return (Get-Date).ToString('yyyy-MM-dd', $script:Inv) }
# 現在の日時（yyyyMMdd_HHmmss。退避ファイル・結果フォルダの名前に使う）
function Get-Stamp { return (Get-Date).ToString('yyyyMMdd_HHmmss', $script:Inv) }

# ----------------------------------------------------------------------------- files / csv（jmeter_api_tool と同じ）
function FullPath([string]$p) { return $ExecutionContext.SessionState.Path.GetUnresolvedProviderPathFromPSPath($p) }
# バイト列をデコードする（BOM → UTF-8 → Shift_JIS の順に判別）。戻り値: @(生文字列, 文字コード名, 厳密エンコーダ, BOMバイト数)
function Decode-TextBytes([byte[]]$bytes, [string]$path) {
    $n = $bytes.Length
    if ($n -ge 3 -and $bytes[0] -eq 0xEF -and $bytes[1] -eq 0xBB -and $bytes[2] -eq 0xBF) {
        $enc = New-Object System.Text.UTF8Encoding($false)
        return @([System.Text.Encoding]::UTF8.GetString($bytes, 3, $n - 3), 'UTF-8(BOM)', $enc, 3)
    }
    if ($n -ge 2 -and $bytes[0] -eq 0xFF -and $bytes[1] -eq 0xFE) {
        $enc = New-Object System.Text.UnicodeEncoding($false, $false)
        return @([System.Text.Encoding]::Unicode.GetString($bytes, 2, $n - 2), 'UTF-16LE', $enc, 2)
    }
    if ($n -ge 2 -and $bytes[0] -eq 0xFE -and $bytes[1] -eq 0xFF) {
        $enc = New-Object System.Text.UnicodeEncoding($true, $false)
        return @([System.Text.Encoding]::BigEndianUnicode.GetString($bytes, 2, $n - 2), 'UTF-16BE', $enc, 2)
    }
    try {
        $strict = New-Object System.Text.UTF8Encoding($false, $true)
        return @($strict.GetString($bytes), 'UTF-8', (New-Object System.Text.UTF8Encoding($false)), 0)
    } catch { }
    try {
        $sjis = [System.Text.Encoding]::GetEncoding(932, [System.Text.EncoderFallback]::ExceptionFallback, [System.Text.DecoderFallback]::ExceptionFallback)
        $sjisOut = [System.Text.Encoding]::GetEncoding(932, [System.Text.EncoderFallback]::ExceptionFallback, [System.Text.DecoderFallback]::ReplacementFallback)
        return @($sjis.GetString($bytes), 'Shift_JIS(CP932)', $sjisOut, 0)
    } catch {
        throw (New-ToolError ('文字コードを判別できません（UTF-8 または Shift_JIS で保存してください）: ' + $path))
    }
}
# テキストファイルを読む（BOM → UTF-8 → Shift_JIS の順に判別）。戻り値: @(内容, 文字コード名)
function Read-TextAuto([string]$path) {
    $bytes = [System.IO.File]::ReadAllBytes((FullPath $path))
    $dec = Decode-TextBytes $bytes $path
    return @((NormNl ([string]$dec[0])), [string]$dec[1])
}
# バイト列をファイルに書く（フォルダが無ければ作成。失敗はツールのエラー）
function Write-BytesFile([string]$path, [byte[]]$data) {
    $full = FullPath $path
    $dir = [System.IO.Path]::GetDirectoryName($full)
    if ($dir -and -not [System.IO.Directory]::Exists($dir)) { [void][System.IO.Directory]::CreateDirectory($dir) }
    try {
        [System.IO.File]::WriteAllBytes($full, $data)
    } catch {
        throw (New-ToolError ('ファイルに書き込めません（Excel 等で開いている場合は閉じてください）: ' + $full))
    }
}
# 文字列 → UTF-8 のバイト列（$bom = $true は BOM 付き）
function Get-TextBytes([string]$text, [bool]$bom = $false) {
    $enc = New-Object System.Text.UTF8Encoding($false)
    $body = $enc.GetBytes($text)
    if ($bom) {
        $ms = New-Object System.IO.MemoryStream
        $ms.Write([byte[]](0xEF, 0xBB, 0xBF), 0, 3)
        $ms.Write($body, 0, $body.Length)
        $body = $ms.ToArray()
    }
    return , $body
}
# 文字列を UTF-8 で書く（$bom = $true は BOM 付き。Excel で開く CSV 用）
function Write-TextFile([string]$path, [string]$text, [bool]$bom = $false) {
    Write-BytesFile $path (Get-TextBytes $text $bom)
}
# CSV → 行（セルの配列）の一覧。"..." の中の区切り文字・改行・"" に対応し、閉じていない引用符はエラーにする。
# $limit: 読む行の数の上限（0 = すべて。先頭の行だけを見る場合に、残りを読まずに返す）
function Parse-Csv([string]$text, [string]$delim = ',', [string]$source = 'CSV', [int]$limit = 0) {
    $rows = New-Object System.Collections.Generic.List[object]
    $row = New-Object System.Collections.Generic.List[string]
    $field = New-Object System.Text.StringBuilder
    $d = [int][char]$delim
    $inq = $false
    $started = $false
    $line = 1
    $qline = 1
    $i = 0
    $n = $text.Length
    while ($i -lt $n) {
        $c = [int]$text[$i]
        if ($c -eq 10) { $line++ }
        if ($inq) {
            if ($c -eq 34) {
                if ($i + 1 -lt $n -and [int]$text[$i + 1] -eq 34) { [void]$field.Append('"'); $i += 2; continue }
                $inq = $false
            } else {
                [void]$field.Append($text[$i])
            }
            $i++
            continue
        }
        if ($c -eq 34 -and $field.Length -eq 0) {
            $inq = $true; $started = $true; $qline = $line
        } elseif ($c -eq $d) {
            $row.Add($field.ToString()); [void]$field.Clear(); $started = $true
        } elseif ($c -eq 10) {
            $row.Add($field.ToString()); $rows.Add($row.ToArray())
            if ($limit -gt 0 -and $rows.Count -ge $limit) { return ,$rows }
            $row = New-Object System.Collections.Generic.List[string]
            [void]$field.Clear(); $started = $false
        } else {
            [void]$field.Append($text[$i]); $started = $true
        }
        $i++
    }
    if ($inq) {
        throw (New-ToolError ($source + ': ' + $qline + ' 行目の引用符（"）が閉じられていません（セルの値は "..." で囲み、値の中の " は "" と書いてください）'))
    }
    if ($started -or $field.Length -gt 0 -or $row.Count -gt 0) {
        $row.Add($field.ToString()); $rows.Add($row.ToArray())
    }
    return ,$rows
}
# CSV の 1 セル（, " 改行・前後の空白を含む値は "..." で囲む）
function CsvField([string]$s) {
    if ($s.Contains(',') -or $s.Contains('"') -or $s.Contains("`n") -or $s.Contains("`r") -or ($s -cne $s.Trim(' '))) {
        return '"' + $s.Replace('"', '""') + '"'
    }
    return $s
}
# 行の一覧 → CSV の文字列（改行は CRLF）。1 列だけの空の行は "" と書く（空行と区別するため）
function To-Csv($rows) {
    $sb = New-Object System.Text.StringBuilder
    foreach ($r in $rows) {
        $arr = @($r)
        if ($arr.Count -eq 1 -and ([string]$arr[0]) -ceq '') {
            [void]$sb.Append('""' + "`r`n")
            continue
        }
        $first = $true
        foreach ($f in $arr) {
            if (-not $first) { [void]$sb.Append(',') }
            [void]$sb.Append((CsvField ([string]$f)))
            $first = $false
        }
        [void]$sb.Append("`r`n")
    }
    return $sb.ToString()
}

# ----------------------------------------------------------------------------- xlsx reader（jmeter_api_tool と同じ）
function Get-Children($node, [string]$name) {
    $list = New-Object System.Collections.Generic.List[object]
    if ($null -eq $node) { return ,$list }
    foreach ($c in $node.ChildNodes) {
        if ($c.NodeType -eq [System.Xml.XmlNodeType]::Element -and $c.LocalName -ceq $name) { $list.Add($c) }
    }
    return ,$list
}
# Excel の文字列要素（si / is）の <t> を $sb に連結する（ふりがな rPh は除く）
function Add-XlText($el, $sb) {
    foreach ($c in $el.ChildNodes) {
        if ($c.NodeType -ne [System.Xml.XmlNodeType]::Element) { continue }
        if ($c.LocalName -ceq 'rPh') { continue }
        if ($c.LocalName -ceq 't') { [void]$sb.Append($c.InnerText) } else { Add-XlText $c $sb }
    }
}
function Xl-Unescape([string]$s) {
    # Excel の文字列の _xHHHH_（制御文字などのエスケープ。_x005F_ は _）を文字に戻す
    if (-not $s.Contains('_x')) { return $s }
    $s = [regex]::Replace($s, '_x([0-9A-Fa-f]{4})_', { param($m) [string][char][Convert]::ToInt32($m.Groups[1].Value, 16) })
    # 対になっていないサロゲートは U+FFFD にする
    $sb = New-Object System.Text.StringBuilder
    for ($i = 0; $i -lt $s.Length; $i++) {
        $ch = $s[$i]
        if ([char]::IsHighSurrogate($ch) -and $i + 1 -lt $s.Length -and [char]::IsLowSurrogate($s[$i + 1])) { [void]$sb.Append($ch).Append($s[$i + 1]); $i++ }
        elseif ([char]::IsSurrogate($ch)) { [void]$sb.Append([char]0xFFFD) }
        else { [void]$sb.Append($ch) }
    }
    return $sb.ToString()
}
function Xl-Escape([string]$s) {
    # 文字列の中の _xHHHH_ を Excel に文字として読ませるため、先頭の _ を _x005F_ にする
    if (-not $s.Contains('_x')) { return $s }
    return [regex]::Replace($s, '_x(?=[0-9A-Fa-f]{4}_)', '_x005F_x')
}
# Excel の文字列要素の文字列（_xHHHH_ を戻したもの）
function Get-XlText($el) {
    $sb = New-Object System.Text.StringBuilder
    Add-XlText $el $sb
    return (Xl-Unescape $sb.ToString())
}
# セル番地（例: AB12）→ 列番号（0 始まり。列の文字が無ければ -1）
function ColIndex([string]$ref) {
    $n = 0
    foreach ($ch in $ref.ToCharArray()) {
        $c = [int]$ch
        if ($c -ge 65 -and $c -le 90) { $n = $n * 26 + ($c - 64) }
        elseif ($c -ge 97 -and $c -le 122) { $n = $n * 26 + ($c - 96) }
        else { break }
    }
    return $n - 1
}
# ZIP 内の XML を読んでルート要素を返す（無ければ $null。DTD は読まない）
function Load-ZipXml($zip, [string]$name, [string]$path = '') {
    $entry = $zip.GetEntry($name)
    if ($null -eq $entry) { return $null }
    $stream = $entry.Open()
    try {
        $settings = New-Object System.Xml.XmlReaderSettings
        $settings.DtdProcessing = [System.Xml.DtdProcessing]::Prohibit
        $settings.XmlResolver = $null
        $reader = [System.Xml.XmlReader]::Create($stream, $settings)
        $doc = New-Object System.Xml.XmlDocument
        $doc.PreserveWhitespace = $true
        try { $doc.Load($reader) } catch [System.Xml.XmlException] {
            throw (New-ToolError ('Excel ファイルの XML が正しくありません: ' + $path + '（' + $name + ' / ' + $_.Exception.Message + '）'))
        }
        $reader.Close()
        return ,$doc.DocumentElement
    } finally {
        $stream.Dispose()
    }
}
function Get-XlPart([string]$target) {
    # ブックのリレーションの Target（xl/ からの相対パス、または / から始まるパス）→ ZIP 内のパス
    if ($target.StartsWith('/', $script:Ord)) { $p = $target.TrimStart('/') } else { $p = 'xl/' + $target }
    $out = New-Object System.Collections.Generic.List[string]
    foreach ($seg in $p.Split('/')) {
        if ($seg -ceq '' -or $seg -ceq '.') { continue }
        if ($seg -ceq '..') {
            if ($out.Count -gt 0 -and $out[$out.Count - 1] -cne '..') { $out.RemoveAt($out.Count - 1) } else { $out.Add('..') }
            continue
        }
        $out.Add($seg)
    }
    if ($out.Count -eq 0) { return '.' }
    return ($out.ToArray() -join '/')
}
$script:XlsxProblems = @{}    # Read-Xlsx で読み取れなかったセル @{ "ファイルの絶対パス`nシート名" = 説明の一覧 }
function Assert-XlsxSheet([string]$path, [string]$sheet) {
    # 使うシートに読み取れないセルがあればエラーにする（使わないシートの問題は無視する）
    $key = (FullPath $path) + "`n" + $sheet
    if (-not $script:XlsxProblems.ContainsKey($key)) { return }
    $problems = $script:XlsxProblems[$key]
    if ($problems.Count -eq 0) { return }
    $more = ''
    if ($problems.Count -gt 3) { $more = '（ほか ' + ($problems.Count - 3) + ' 件）' }
    $shown = New-Object System.Collections.Generic.List[string]
    for ($k = 0; $k -lt [Math]::Min(3, $problems.Count); $k++) { $shown.Add($problems[$k]) }
    throw (New-ToolError ('Excel の「' + $sheet + '」シートに読み取れないセルがあります: ' + ($shown.ToArray() -join '、') + $more + ' / ' + $path))
}
function Read-XlRows($root, $shared, $problems = $null) {
    # $problems: 値を読み取れないセル（計算結果の無い数式・エラー値・不正な共有文字列の参照）の説明を追加するリスト
    $rows = New-Object System.Collections.Generic.List[object]
    foreach ($sd in (Get-Children $root 'sheetData')) {
        $last = 0
        foreach ($row in (Get-Children $sd 'row')) {
            $r = $row.GetAttribute('r')
            if ([regex]::IsMatch($r, '^[0-9]+$')) { $rnum = [int]$r } else { $rnum = $last + 1 }
            $last = $rnum
            $cells = @{}
            $nextc = 0
            $maxc = -1
            foreach ($c in (Get-Children $row 'c')) {
                $ref = $c.GetAttribute('r')
                if ($ref) { $ci = ColIndex $ref } else { $ci = $nextc }
                if ($ci -lt 0) { $ci = $nextc }
                $nextc = $ci + 1
                $t = $c.GetAttribute('t')
                $val = ''
                if (-not $ref) { $ref = (ColLetter ($ci + 1)) + [string]$rnum }
                if ($t -ceq 'inlineStr') {
                    foreach ($x in (Get-Children $c 'is')) { $val = Get-XlText $x }
                } else {
                    $v = ''
                    $vs = Get-Children $c 'v'
                    foreach ($x in $vs) { $v = $x.InnerText }
                    if ((Get-Children $c 'f').Count -gt 0 -and $vs.Count -eq 0 -and $null -ne $problems) {
                        $problems.Add('セル ' + $ref + ' の数式に計算結果がありません（Excel で開いて保存し直してください）')
                    }
                    if ($t -ceq 's') {
                        $idx = 0
                        if ([int]::TryParse($v.Trim(), [ref]$idx) -and $idx -ge 0 -and $idx -lt $shared.Count) { $val = $shared[$idx] }
                        else {
                            if ($null -ne $problems) { $problems.Add('セル ' + $ref + ' の共有文字列の参照（' + $v.Trim() + '）が正しくありません') }
                            $val = ''
                        }
                    } elseif ($t -ceq 'b') {
                        if ($v.Trim() -ceq '1') { $val = 'TRUE' } else { $val = 'FALSE' }
                    } elseif ($t -ceq 'e') {
                        if ($null -ne $problems) { $problems.Add('セル ' + $ref + ' がエラー値（' + $v.Trim() + '）です') }
                        $val = $v
                    } elseif ($t -ceq 'str') {
                        $val = Xl-Unescape $v
                    } else {
                        $val = $v
                    }
                }
                $cells[$ci] = $val
                if ($ci -gt $maxc) { $maxc = $ci }
            }
            $arr = New-Object string[] ($maxc + 1)
            for ($k = 0; $k -le $maxc; $k++) { if ($cells.ContainsKey($k)) { $arr[$k] = [string]$cells[$k] } else { $arr[$k] = '' } }
            $rows.Add(@($rnum, $arr))
        }
    }
    return ,$rows
}
# xlsx（ZIP + XML）を読み、@(シート名, 行の一覧) の一覧を返す。読めないセルは $script:XlsxProblems に記録する
function Read-Xlsx([string]$path) {
    $full = FullPath $path
    $fs = $null
    $zip = $null
    try {
        $fs = New-Object System.IO.FileStream($full, [System.IO.FileMode]::Open, [System.IO.FileAccess]::Read, [System.IO.FileShare]::ReadWrite)
        $zip = New-Object System.IO.Compression.ZipArchive($fs, [System.IO.Compression.ZipArchiveMode]::Read)
    } catch {
        if ($null -ne $fs) { $fs.Dispose() }
        throw (New-ToolError ('Excel ファイルを開けません（.xlsx 形式で保存してください）: ' + $path))
    }
    try {
        $shared = New-Object System.Collections.Generic.List[string]
        $sst = Load-ZipXml $zip 'xl/sharedStrings.xml' $path
        foreach ($si in (Get-Children $sst 'si')) { $shared.Add((Get-XlText $si)) }
        $wb = Load-ZipXml $zip 'xl/workbook.xml' $path
        $rels = Load-ZipXml $zip 'xl/_rels/workbook.xml.rels' $path
        if ($null -eq $wb -or $null -eq $rels) { throw (New-ToolError ('Excel ファイルの形式が正しくありません: ' + $path)) }
        $relmap = New-Object 'System.Collections.Generic.Dictionary[string,string]'
        foreach ($r in (Get-Children $rels 'Relationship')) { $relmap[$r.GetAttribute('Id')] = $r.GetAttribute('Target') }
        $sheets = New-Object System.Collections.Generic.List[object]
        foreach ($sheetsEl in (Get-Children $wb 'sheets')) {
            foreach ($el in (Get-Children $sheetsEl 'sheet')) {
                $rid = ''
                foreach ($a in $el.Attributes) { if ($a.LocalName -ceq 'id' -and $a.NamespaceURI) { $rid = $a.Value } }
                $target = ''
                if ($relmap.ContainsKey($rid)) { $target = $relmap[$rid] }
                if (-not $target) { continue }
                $part = Get-XlPart $target
                $root = Load-ZipXml $zip $part $path
                $problems = New-Object System.Collections.Generic.List[string]
                if ($null -ne $root) { $rows = Read-XlRows $root $shared $problems }
                else { $rows = New-Object System.Collections.Generic.List[object]; $problems.Add('シートの XML（' + $part + '）がありません') }
                $sheets.Add(@($el.GetAttribute('name'), $rows))
                $script:XlsxProblems[$full + "`n" + $el.GetAttribute('name')] = $problems
            }
        }
        return ,$sheets
    } finally {
        $zip.Dispose()
        $fs.Dispose()
    }
}

# ----------------------------------------------------------------------------- xlsx writer（jmeter_api_tool と同じ。Meiryo UI・モノトーン）
$script:XfIndex = @{}
$script:XfFont = @{}
$xfi = 0
foreach ($x in $script:Spec.styles.xfs) { $script:XfIndex[[string]$x[0]] = $xfi; $script:XfFont[[string]$x[0]] = [int]$x[1]; $xfi++ }
# 列番号（1 始まり）→ 列の文字（1 → A、27 → AA）
function ColLetter([int]$c) {
    $s = ''
    while ($c -gt 0) {
        $rem = ($c - 1) % 26
        $c = [int][Math]::Floor(($c - 1) / 26)
        $s = [string][char](65 + $rem) + $s
    }
    return $s
}
# 行・列（1 始まり）→ セル番地（例: B3）
function CRef([int]$r, [int]$c) { return (ColLetter $c) + [string]$r }
# 行の高さ（0.1 ポイント単位の整数）→ XML に書く文字列（例: 144 → 14.4）
function FmtH10([int]$h) {
    $a = [int][Math]::Floor($h / 10)
    $b = $h % 10
    if ($b -eq 0) { return [string]$a }
    return [string]$a + '.' + [string]$b
}
# セルの値（文字列、または @(文字列, 太字か) の並び）→ 書式なしの文字列
function PlainOf($v) {
    if ($null -eq $v) { return '' }
    if ($v -is [string]) { return $v }
    $sb = New-Object System.Text.StringBuilder
    foreach ($run in $v) { [void]$sb.Append([string]$run[0]) }
    return $sb.ToString()
}
# 出力する xlsx の 1 シート（セル・行の高さ・列幅・結合・入力規則・リンク・ウィンドウ枠の固定）を作る
function New-Sheet([string]$name) {
    return @{
        Name = $name
        Cells = New-Object 'System.Collections.Generic.SortedDictionary[long,object]'
        H10 = New-Object 'System.Collections.Generic.SortedDictionary[int,int]'
        Widths = New-Object 'System.Collections.Generic.SortedDictionary[int,int]'
        Merges = New-Object System.Collections.Generic.List[object]
        Validations = New-Object System.Collections.Generic.List[object]
        Links = New-Object System.Collections.Generic.List[object]
        FreezeRows = 0
        FreezeCols = 0
        Selected = $false
        Paper = 9
        FitWidth = 1
    }
}
# セル (r, c) に値とスタイル名を設定する（キーは 行 × 20000 + 列）
function Put-Cell($sh, [int]$r, [int]$c, $value, [string]$style) {
    $sh.Cells[[long]$r * 20000 + $c] = @($value, $style)
}
# 行 r の列 c1～c2 を結合して値を設定する（罫線のため範囲内の全セルにスタイルを付ける）
function Put-Block($sh, [int]$r, [int]$c1, [int]$c2, $value, [string]$style) {
    Put-Cell $sh $r $c1 $value $style
    for ($c = $c1 + 1; $c -le $c2; $c++) { Put-Cell $sh $r $c $null $style }
    if ($c2 -gt $c1) { $sh.Merges.Add(@($r, $c1, $r, $c2)) }
}
# 共有文字列の <t> 要素（前後に空白・改行がある場合は xml:space="preserve" を付ける）
function T-Xml([string]$s, [bool]$force = $false) {
    $s = Clean $s
    $sp = ''
    if ($force -or ($s.Length -gt 0 -and (" `t`n".IndexOf($s[0]) -ge 0 -or " `t`n".IndexOf($s[$s.Length - 1]) -ge 0))) { $sp = ' xml:space="preserve"' }
    return '<t' + $sp + '>' + (XEsc (Xl-Escape $s)) + '</t>'
}
# 部分的に太字にする文字列（リッチテキスト）の書式 <rPr>
function RPr-Xml([int]$fontIdx, [bool]$bold) {
    $f = $script:Spec.styles.fonts[$fontIdx]
    $b = $bold -or [bool](Get-Prop $f 'b' $false)
    $bx = ''
    if ($b) { $bx = '<b/>' }
    return '<rPr>' + $bx + '<sz val="' + [string]$f.sz + '"/><color rgb="' + $f.color + '"/><rFont val="' + $script:Xl.font_name + '"/><family val="3"/><charset val="128"/></rPr>'
}
# ウィンドウ枠の固定（先頭の fr 行・fc 列）の <pane> と選択セル
function Pane-Xml([int]$fr, [int]$fc) {
    if ($fr -eq 0 -and $fc -eq 0) { return '' }
    $tl = CRef ($fr + 1) ($fc + 1)
    if ($fr -gt 0 -and $fc -gt 0) {
        return '<pane xSplit="' + $fc + '" ySplit="' + $fr + '" topLeftCell="' + $tl + '" activePane="bottomRight" state="frozen"/>' +
            '<selection pane="topRight"/><selection pane="bottomLeft"/>' +
            '<selection pane="bottomRight" activeCell="' + $tl + '" sqref="' + $tl + '"/>'
    }
    if ($fr -gt 0) {
        return '<pane ySplit="' + $fr + '" topLeftCell="' + $tl + '" activePane="bottomLeft" state="frozen"/>' +
            '<selection pane="bottomLeft" activeCell="' + $tl + '" sqref="' + $tl + '"/>'
    }
    return '<pane xSplit="' + $fc + '" topLeftCell="' + $tl + '" activePane="topRight" state="frozen"/>' +
        '<selection pane="topRight" activeCell="' + $tl + '" sqref="' + $tl + '"/>'
}
# シートの XML（列幅・行・結合・入力規則・シート内リンク・印刷設定）を作る
function Sheet-Xml($sh, $sst) {
    $rowsSet = New-Object 'System.Collections.Generic.SortedSet[int]'
    $maxr = 1
    $maxc = 1
    foreach ($key in $sh.Cells.Keys) {
        $r = [int][Math]::Floor($key / 20000)
        $c = [int]($key % 20000)
        [void]$rowsSet.Add($r)
        if ($r -gt $maxr) { $maxr = $r }
        if ($c -gt $maxc) { $maxc = $c }
    }
    foreach ($r in $sh.H10.Keys) { [void]$rowsSet.Add($r) }
    $o = New-Object System.Text.StringBuilder
    [void]$o.Append("<?xml version=`"1.0`" encoding=`"UTF-8`" standalone=`"yes`"?>`n")
    [void]$o.Append('<worksheet xmlns="' + $script:NsMain + '" xmlns:r="' + $script:NsRel + '">')
    [void]$o.Append('<sheetPr><pageSetUpPr fitToPage="1"/></sheetPr>')
    [void]$o.Append('<dimension ref="A1:' + (CRef $maxr $maxc) + '"/>')
    $sel = ''
    if ($sh.Selected) { $sel = ' tabSelected="1"' }
    [void]$o.Append('<sheetViews><sheetView showGridLines="0"' + $sel + ' workbookViewId="0">' + (Pane-Xml $sh.FreezeRows $sh.FreezeCols) + '</sheetView></sheetViews>')
    [void]$o.Append('<sheetFormatPr defaultRowHeight="14.4"/>')
    if ($sh.Widths.Count -gt 0) {
        [void]$o.Append('<cols>')
        foreach ($c in $sh.Widths.Keys) { [void]$o.Append('<col min="' + $c + '" max="' + $c + '" width="' + $sh.Widths[$c] + '" customWidth="1"/>') }
        [void]$o.Append('</cols>')
    }
    [void]$o.Append('<sheetData>')
    $byRow = @{}
    foreach ($key in $sh.Cells.Keys) {
        $r = [int][Math]::Floor($key / 20000)
        if (-not $byRow.ContainsKey($r)) { $byRow[$r] = New-Object System.Collections.Generic.List[long] }
        $byRow[$r].Add($key)
    }
    foreach ($r in $rowsSet) {
        $attrs = ' r="' + $r + '"'
        if ($sh.H10.ContainsKey($r)) { $attrs += ' ht="' + (FmtH10 $sh.H10[$r]) + '" customHeight="1"' }
        if (-not $byRow.ContainsKey($r)) { [void]$o.Append('<row' + $attrs + '/>'); continue }
        [void]$o.Append('<row' + $attrs + '>')
        foreach ($key in $byRow[$r]) {
            $c = [int]($key % 20000)
            $entry = $sh.Cells[$key]
            $value = $entry[0]
            $style = [string]$entry[1]
            $s = $script:XfIndex[$style]
            if ($null -eq $value -or (PlainOf $value) -ceq '') {
                [void]$o.Append('<c r="' + (CRef $r $c) + '" s="' + $s + '"/>')
            } else {
                $idx = Get-SstIndex $sst $value $script:XfFont[$style]
                [void]$o.Append('<c r="' + (CRef $r $c) + '" s="' + $s + '" t="s"><v>' + $idx + '</v></c>')
            }
        }
        [void]$o.Append('</row>')
    }
    [void]$o.Append('</sheetData>')
    if ($sh.Merges.Count -gt 0) {
        [void]$o.Append('<mergeCells count="' + $sh.Merges.Count + '">')
        foreach ($m in $sh.Merges) { [void]$o.Append('<mergeCell ref="' + (CRef $m[0] $m[1]) + ':' + (CRef $m[2] $m[3]) + '"/>') }
        [void]$o.Append('</mergeCells>')
    }
    if ($sh.Validations.Count -gt 0) {
        [void]$o.Append('<dataValidations count="' + $sh.Validations.Count + '">')
        foreach ($v in $sh.Validations) {
            [void]$o.Append('<dataValidation type="list" errorStyle="warning" allowBlank="1" showErrorMessage="1" sqref="' + $v[0] + '">' +
                '<formula1>' + (XEsc ('"' + $v[1] + '"')) + '</formula1></dataValidation>')
        }
        [void]$o.Append('</dataValidations>')
    }
    if ($sh.Links.Count -gt 0) {
        [void]$o.Append('<hyperlinks>')
        foreach ($l in $sh.Links) {
            [void]$o.Append('<hyperlink ref="' + $l[0] + '" location="' + (XEsc ("'" + ([string]$l[1]).Replace("'", "''") + "'!A1")) + '" display="' + (XEsc $l[1]) + '"/>')
        }
        [void]$o.Append('</hyperlinks>')
    }
    [void]$o.Append('<pageMargins left="0.4" right="0.4" top="0.5" bottom="0.5" header="0.3" footer="0.3"/>')
    [void]$o.Append('<pageSetup paperSize="' + $sh.Paper + '" orientation="landscape" fitToWidth="' + $sh.FitWidth + '" fitToHeight="0"/>')
    [void]$o.Append('<headerFooter><oddFooter>&amp;C&amp;P / &amp;N</oddFooter></headerFooter>')
    [void]$o.Append('</worksheet>')
    return $o.ToString()
}
# 共有文字列（sst）の入れ物を作る
function New-Sst {
    return @{
        Map = New-Object 'System.Collections.Generic.Dictionary[string,int]'
        Items = New-Object System.Collections.Generic.List[object]
        Refs = 0
    }
}
# 共有文字列の番号（同じ値・同じ書式は同じ番号）
function Get-SstIndex($sst, $value, [int]$font) {
    $sst.Refs++
    if ($value -is [string]) {
        $key = 'S' + [char]1 + $value
    } else {
        $sb = New-Object System.Text.StringBuilder
        [void]$sb.Append('R' + [char]1 + [string]$font + [char]1)
        $first = $true
        foreach ($run in $value) {
            if (-not $first) { [void]$sb.Append([char]2) }
            if ($run[1]) { [void]$sb.Append('1') } else { [void]$sb.Append('0') }
            [void]$sb.Append([string]$run[0])
            $first = $false
        }
        $key = $sb.ToString()
    }
    if ($sst.Map.ContainsKey($key)) { return $sst.Map[$key] }
    $i = $sst.Items.Count
    $sst.Map[$key] = $i
    $sst.Items.Add(@($value, $font))
    return $i
}
# styles.xml（SPEC styles のフォント・塗り・罫線・セルの書式）を作る
function Styles-Xml {
    $st = $script:Spec.styles
    $fn = $script:Xl.font_name
    $o = New-Object System.Text.StringBuilder
    [void]$o.Append("<?xml version=`"1.0`" encoding=`"UTF-8`" standalone=`"yes`"?>`n<styleSheet xmlns=`"" + $script:NsMain + "`">")
    [void]$o.Append('<fonts count="' + @($st.fonts).Count + '">')
    foreach ($f in $st.fonts) {
        $b = ''; $it = ''; $u = ''
        if ([bool](Get-Prop $f 'b' $false)) { $b = '<b/>' }
        if ([bool](Get-Prop $f 'i' $false)) { $it = '<i/>' }
        if ([bool](Get-Prop $f 'u' $false)) { $u = '<u/>' }
        [void]$o.Append('<font>' + $b + $it + $u + '<sz val="' + [string]$f.sz + '"/><color rgb="' + $f.color + '"/><name val="' + $fn + '"/><family val="3"/><charset val="128"/></font>')
    }
    [void]$o.Append('</fonts>')
    [void]$o.Append('<fills count="' + @($st.fills).Count + '">')
    $i = 0
    foreach ($color in $st.fills) {
        if ($i -eq 0) { [void]$o.Append('<fill><patternFill patternType="none"/></fill>') }
        elseif ($i -eq 1) { [void]$o.Append('<fill><patternFill patternType="gray125"/></fill>') }
        else { [void]$o.Append('<fill><patternFill patternType="solid"><fgColor rgb="' + $color + '"/><bgColor indexed="64"/></patternFill></fill>') }
        $i++
    }
    [void]$o.Append('</fills>')
    [void]$o.Append('<borders count="' + @($st.borders).Count + '">')
    foreach ($b in $st.borders) {
        [void]$o.Append('<border>')
        foreach ($side in @('left', 'right', 'top', 'bottom')) {
            if (Has-Prop $b $side) {
                $spec = $b.PSObject.Properties[$side].Value
                [void]$o.Append('<' + $side + ' style="' + $spec[0] + '"><color rgb="' + $spec[1] + '"/></' + $side + '>')
            } else {
                [void]$o.Append('<' + $side + '/>')
            }
        }
        [void]$o.Append('<diagonal/></border>')
    }
    [void]$o.Append('</borders>')
    [void]$o.Append('<cellStyleXfs count="1"><xf numFmtId="0" fontId="0" fillId="0" borderId="0"/></cellStyleXfs>')
    [void]$o.Append('<cellXfs count="' + @($st.xfs).Count + '">')
    foreach ($x in $st.xfs) {
        $attrs = 'numFmtId="' + [int]$x[8] + '" fontId="' + [int]$x[1] + '" fillId="' + [int]$x[2] + '" borderId="' + [int]$x[3] + '" xfId="0"'
        if ([int]$x[8] -ne 0) { $attrs += ' applyNumberFormat="1"' }
        $attrs += ' applyFont="1" applyFill="1" applyBorder="1"'
        $a = New-Object System.Collections.Generic.List[string]
        if ([string]$x[4]) { $a.Add('horizontal="' + $x[4] + '"') }
        if ([string]$x[5]) { $a.Add('vertical="' + $x[5] + '"') }
        if ([bool]$x[6]) { $a.Add('wrapText="1"') }
        if ([int]$x[7] -ne 0) { $a.Add('indent="' + [int]$x[7] + '"') }
        if ($a.Count -gt 0) {
            [void]$o.Append('<xf ' + $attrs + ' applyAlignment="1"><alignment ' + ($a -join ' ') + '/></xf>')
        } else {
            [void]$o.Append('<xf ' + $attrs + '/>')
        }
    }
    [void]$o.Append('</cellXfs>')
    [void]$o.Append('<cellStyles count="1"><cellStyle name="Normal" xfId="0" builtinId="0"/></cellStyles>')
    [void]$o.Append('<dxfs count="0"/><tableStyles count="0" defaultTableStyle="TableStyleMedium2" defaultPivotStyle="PivotStyleLight16"/>')
    [void]$o.Append('</styleSheet>')
    return $o.ToString()
}
# シートの一覧を xlsx（ZIP）にして保存する。同じ文字列は共有文字列（sst）で 1 つにまとめる
function Save-Book($sheets, [string]$path, [string]$title) {
    $sst = New-Sst
    $sheetParts = New-Object System.Collections.Generic.List[string]
    foreach ($sh in $sheets) { $sheetParts.Add((Sheet-Xml $sh $sst)) }
    $o = New-Object System.Text.StringBuilder
    [void]$o.Append("<?xml version=`"1.0`" encoding=`"UTF-8`" standalone=`"yes`"?>`n<sst xmlns=`"" + $script:NsMain + "`" count=`"" + $sst.Refs + "`" uniqueCount=`"" + $sst.Items.Count + "`">")
    foreach ($item in $sst.Items) {
        $value = $item[0]
        if ($value -is [string]) {
            [void]$o.Append('<si>' + (T-Xml $value) + '</si>')
        } else {
            [void]$o.Append('<si>')
            foreach ($run in $value) { [void]$o.Append('<r>' + (RPr-Xml $item[1] ([bool]$run[1])) + (T-Xml ([string]$run[0]) $true) + '</r>') }
            [void]$o.Append('</si>')
        }
    }
    [void]$o.Append('</sst>')
    $sstXml = $o.ToString()
    $active = 0
    $n = 0
    foreach ($sh in $sheets) { if ($sh.Selected) { $active = $n }; $n++ }
    $ct = New-Object System.Text.StringBuilder
    [void]$ct.Append("<?xml version=`"1.0`" encoding=`"UTF-8`" standalone=`"yes`"?>`n")
    [void]$ct.Append('<Types xmlns="http://schemas.openxmlformats.org/package/2006/content-types">')
    [void]$ct.Append('<Default Extension="rels" ContentType="application/vnd.openxmlformats-package.relationships+xml"/>')
    [void]$ct.Append('<Default Extension="xml" ContentType="application/xml"/>')
    [void]$ct.Append('<Override PartName="/xl/workbook.xml" ContentType="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet.main+xml"/>')
    for ($i = 1; $i -le $n; $i++) {
        [void]$ct.Append('<Override PartName="/xl/worksheets/sheet' + $i + '.xml" ContentType="application/vnd.openxmlformats-officedocument.spreadsheetml.worksheet+xml"/>')
    }
    [void]$ct.Append('<Override PartName="/xl/styles.xml" ContentType="application/vnd.openxmlformats-officedocument.spreadsheetml.styles+xml"/>')
    [void]$ct.Append('<Override PartName="/xl/sharedStrings.xml" ContentType="application/vnd.openxmlformats-officedocument.spreadsheetml.sharedStrings+xml"/>')
    [void]$ct.Append('<Override PartName="/docProps/core.xml" ContentType="application/vnd.openxmlformats-package.core-properties+xml"/>')
    [void]$ct.Append('<Override PartName="/docProps/app.xml" ContentType="application/vnd.openxmlformats-officedocument.extended-properties+xml"/>')
    [void]$ct.Append('</Types>')
    $rels = "<?xml version=`"1.0`" encoding=`"UTF-8`" standalone=`"yes`"?>`n" +
        '<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships">' +
        '<Relationship Id="rId1" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/officeDocument" Target="xl/workbook.xml"/>' +
        '<Relationship Id="rId2" Type="http://schemas.openxmlformats.org/package/2006/relationships/metadata/core-properties" Target="docProps/core.xml"/>' +
        '<Relationship Id="rId3" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/extended-properties" Target="docProps/app.xml"/>' +
        '</Relationships>'
    $now = [DateTime]::UtcNow.ToString('yyyy-MM-ddTHH:mm:ssZ', $script:Inv)
    $core = "<?xml version=`"1.0`" encoding=`"UTF-8`" standalone=`"yes`"?>`n" +
        '<cp:coreProperties xmlns:cp="http://schemas.openxmlformats.org/package/2006/metadata/core-properties" ' +
        'xmlns:dc="http://purl.org/dc/elements/1.1/" xmlns:dcterms="http://purl.org/dc/terms/" ' +
        'xmlns:dcmitype="http://purl.org/dc/dcmitype/" xmlns:xsi="http://www.w3.org/2001/XMLSchema-instance">' +
        '<dc:title>' + (XEsc $title) + '</dc:title><dc:creator>' + (XEsc ($script:Tool.name + ' ' + $script:ToolVersion)) + '</dc:creator>' +
        '<dcterms:created xsi:type="dcterms:W3CDTF">' + $now + '</dcterms:created>' +
        '<dcterms:modified xsi:type="dcterms:W3CDTF">' + $now + '</dcterms:modified>' +
        '</cp:coreProperties>'
    $app = "<?xml version=`"1.0`" encoding=`"UTF-8`" standalone=`"yes`"?>`n" +
        '<Properties xmlns="http://schemas.openxmlformats.org/officeDocument/2006/extended-properties" ' +
        'xmlns:vt="http://schemas.openxmlformats.org/officeDocument/2006/docPropsVTypes">' +
        '<Application>Microsoft Excel</Application></Properties>'
    $wb = New-Object System.Text.StringBuilder
    [void]$wb.Append("<?xml version=`"1.0`" encoding=`"UTF-8`" standalone=`"yes`"?>`n")
    [void]$wb.Append('<workbook xmlns="' + $script:NsMain + '" xmlns:r="' + $script:NsRel + '">')
    [void]$wb.Append('<bookViews><workbookView xWindow="0" yWindow="0" windowWidth="28800" windowHeight="15000" activeTab="' + $active + '"/></bookViews>')
    [void]$wb.Append('<sheets>')
    $i = 1
    foreach ($sh in $sheets) { [void]$wb.Append('<sheet name="' + (XEsc $sh.Name) + '" sheetId="' + $i + '" r:id="rId' + $i + '"/>'); $i++ }
    [void]$wb.Append('</sheets></workbook>')
    $wr = New-Object System.Text.StringBuilder
    [void]$wr.Append("<?xml version=`"1.0`" encoding=`"UTF-8`" standalone=`"yes`"?>`n")
    [void]$wr.Append('<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships">')
    for ($i = 1; $i -le $n; $i++) {
        [void]$wr.Append('<Relationship Id="rId' + $i + '" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/worksheet" Target="worksheets/sheet' + $i + '.xml"/>')
    }
    [void]$wr.Append('<Relationship Id="rId' + ($n + 1) + '" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/styles" Target="styles.xml"/>')
    [void]$wr.Append('<Relationship Id="rId' + ($n + 2) + '" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/sharedStrings" Target="sharedStrings.xml"/>')
    [void]$wr.Append('</Relationships>')
    $parts = New-Object System.Collections.Generic.List[object]
    $parts.Add(@('[Content_Types].xml', $ct.ToString()))
    $parts.Add(@('_rels/.rels', $rels))
    $parts.Add(@('docProps/app.xml', $app))
    $parts.Add(@('docProps/core.xml', $core))
    $parts.Add(@('xl/workbook.xml', $wb.ToString()))
    $parts.Add(@('xl/_rels/workbook.xml.rels', $wr.ToString()))
    $parts.Add(@('xl/styles.xml', (Styles-Xml)))
    $parts.Add(@('xl/sharedStrings.xml', $sstXml))
    for ($i = 0; $i -lt $sheetParts.Count; $i++) { $parts.Add(@(('xl/worksheets/sheet' + ($i + 1) + '.xml'), $sheetParts[$i])) }
    $ms = New-Object System.IO.MemoryStream
    try {
        $zip = New-Object System.IO.Compression.ZipArchive($ms, [System.IO.Compression.ZipArchiveMode]::Create, $true)
        try {
            $enc = New-Object System.Text.UTF8Encoding($false)
            foreach ($p in $parts) {
                $entry = $zip.CreateEntry([string]$p[0], [System.IO.Compression.CompressionLevel]::Optimal)
                $s = $entry.Open()
                try {
                    $bytes = $enc.GetBytes([string]$p[1])
                    $s.Write($bytes, 0, $bytes.Length)
                } finally {
                    $s.Dispose()
                }
            }
        } finally {
            $zip.Dispose()
        }
        $outBytes = $ms.ToArray()
    } finally {
        $ms.Dispose()
    }
    $fullX = FullPath $path
    $dirX = [System.IO.Path]::GetDirectoryName($fullX)
    $tmpX = $null
    try {
        if ($dirX -and -not (Test-Path -LiteralPath $dirX)) { [void][System.IO.Directory]::CreateDirectory($dirX) }
        $tmpDirX = if ($dirX) { $dirX } else { '.' }
        $tmpX = [System.IO.Path]::Combine($tmpDirX, '.' + [System.IO.Path]::GetFileName($fullX) + '.' + [Guid]::NewGuid().ToString('N') + '.tmp')
        $fsX = New-Object System.IO.FileStream($tmpX, [System.IO.FileMode]::CreateNew, [System.IO.FileAccess]::Write, [System.IO.FileShare]::None)
        try {
            $fsX.Write($outBytes, 0, $outBytes.Length)
            $fsX.Flush($true)
        } finally {
            $fsX.Dispose()
        }
        if ([System.IO.File]::Exists($fullX)) {
            try {
                [System.IO.File]::Replace($tmpX, $fullX, [NullString]::Value)
            } catch [System.PlatformNotSupportedException] {
                $bakX = $fullX + '.bak_' + [Guid]::NewGuid().ToString('N')
                [System.IO.File]::Move($fullX, $bakX)
                try {
                    [System.IO.File]::Move($tmpX, $fullX)
                    Remove-Item -LiteralPath $bakX -Force -ErrorAction SilentlyContinue
                } catch {
                    if (-not [System.IO.File]::Exists($fullX) -and [System.IO.File]::Exists($bakX)) {
                        try { [System.IO.File]::Move($bakX, $fullX) } catch { }
                    }
                    throw
                }
            }
        } else {
            [System.IO.File]::Move($tmpX, $fullX)
        }
        $tmpX = $null
    } catch {
        if ($tmpX -and [System.IO.File]::Exists($tmpX)) { Remove-Item -LiteralPath $tmpX -Force -ErrorAction SilentlyContinue }
        throw (New-ToolError ('ファイルに書き込めません（権限・空き容量・他のアプリで開いていないか確認してください）: ' + $path + ' (' + $_.Exception.Message + ')'))
    }
}

# ----------------------------------------------------------------------------- markdown -> sheets（jmeter_api_tool と同じ）
$script:ListRe = '^(\s*)([-*]|[0-9]+\.)\s+(.*)$'
# Markdown の表の 1 行をセルに分ける（\| はセルの中の | として残す）
function Md-SplitRow([string]$line) {
    $s = $line.Trim()
    if ($s.StartsWith('|', $script:Ord)) { $s = $s.Substring(1) }
    if ($s.EndsWith('|', $script:Ord) -and -not $s.EndsWith('\|', $script:Ord)) { $s = $s.Substring(0, $s.Length - 1) }
    $cells = New-Object System.Collections.Generic.List[string]
    $cur = New-Object System.Text.StringBuilder
    $i = 0
    while ($i -lt $s.Length) {
        if ($s[$i] -ceq '\' -and $i + 1 -lt $s.Length -and $s[$i + 1] -ceq '|') { [void]$cur.Append('\|'); $i += 2; continue }
        if ($s[$i] -ceq '|') { $cells.Add($cur.ToString().Trim()); [void]$cur.Clear() } else { [void]$cur.Append($s[$i]) }
        $i++
    }
    $cells.Add($cur.ToString().Trim())
    return ,($cells.ToArray())
}
# 行内の文字列の <br>（$br のとき）と \| を、改行と | に戻す
function Md-Fix([string]$t, [bool]$br) {
    if ($br) { $t = $t.Replace('<br>', "`n") }
    return $t.Replace('\|', '|')
}
# Markdown の行内の書式（`コード`・**太字**・リンク・<br>）を、文字列または @(文字列, 太字か) の並びにする
function Md-Inline([string]$text) {
    $text = [regex]::Replace($text, '\[([^\]]+)\]\(([^)]+)\)', '$1 ($2)')
    $runs = New-Object System.Collections.Generic.List[object]
    $pos = 0
    foreach ($m in [regex]::Matches($text, '`([^`]*)`|\*\*(.+?)\*\*')) {
        if ($m.Index -gt $pos) { $runs.Add(@((Md-Fix $text.Substring($pos, $m.Index - $pos) $true), $false)) }
        if ($m.Groups[1].Success) { $runs.Add(@((Md-Fix $m.Groups[1].Value $false), $false)) }
        else { $runs.Add(@((Md-Fix $m.Groups[2].Value $true), $true)) }
        $pos = $m.Index + $m.Length
    }
    if ($pos -lt $text.Length) { $runs.Add(@((Md-Fix $text.Substring($pos) $true), $false)) }
    $merged = New-Object System.Collections.Generic.List[object]
    $anyBold = $false
    foreach ($r in $runs) {
        if ([string]$r[0] -ceq '') { continue }
        if ($merged.Count -gt 0 -and $merged[$merged.Count - 1][1] -eq $r[1]) {
            $merged[$merged.Count - 1][0] = [string]$merged[$merged.Count - 1][0] + [string]$r[0]
        } else {
            $merged.Add(@([string]$r[0], [bool]$r[1]))
        }
        if ($r[1]) { $anyBold = $true }
    }
    if (-not $anyBold) {
        $sb = New-Object System.Text.StringBuilder
        foreach ($r in $merged) { [void]$sb.Append([string]$r[0]) }
        return $sb.ToString()
    }
    return ,($merged.ToArray())
}
# 種類 $t のブロック（見出し・段落・表など）を作る
function New-Block([string]$t) { return @{ t = $t } }
# Markdown（利用方法の本文）を、表紙・章（##）ごとのブロック（見出し・段落・箇条書き・コード・表・引用）に分ける
function Md-Parse([string]$md) {
    $lines = (NormNl $md).Split([char]10)
    $doc = @{ title = ''; cover = (New-Object System.Collections.Generic.List[object]); sections = (New-Object System.Collections.Generic.List[object]) }
    $blocks = $doc.cover
    $cols = $null
    $i = 0
    $n = $lines.Length
    while ($i -lt $n) {
        $line = $lines[$i]
        $s = $line.Trim()
        if ($s.StartsWith('```', $script:Ord)) {
            $code = New-Object System.Collections.Generic.List[string]
            $i++
            while ($i -lt $n -and -not $lines[$i].Trim().StartsWith('```', $script:Ord)) { $code.Add($lines[$i]); $i++ }
            $i++
            $b = New-Block 'code'; $b.lines = $code.ToArray(); $blocks.Add($b)
            continue
        }
        if ($s.StartsWith('<!--', $script:Ord)) {
            $text = $s
            while (-not $text.Contains('-->') -and $i + 1 -lt $n) { $i++; $text += "`n" + $lines[$i] }
            $i++
            $m = [regex]::Match($text, '^<!--\s*cols:\s*([0-9,\s]+?)\s*-->$')
            if ($m.Success) {
                $cl = New-Object System.Collections.Generic.List[int]
                foreach ($x in [regex]::Split($m.Groups[1].Value.Trim(), '[,\s]+')) { if ($x) { $cl.Add([int]$x) } }
                $cols = $cl.ToArray()
            }
            $m = [regex]::Match($text, '^<!--\s*summary:\s*([^\n]*?)\s*-->$')
            if ($m.Success -and $doc.sections.Count -gt 0) { $doc.sections[$doc.sections.Count - 1].summary = $m.Groups[1].Value }
            continue
        }
        if ($s -ceq '') { $i++; continue }
        if ($line.StartsWith('# ', $script:Ord)) { $doc.title = $line.Substring(2).Trim(); $i++; continue }
        if ($line.StartsWith('## ', $script:Ord)) {
            $sec = @{ title = $line.Substring(3).Trim(); summary = ''; blocks = (New-Object System.Collections.Generic.List[object]) }
            $doc.sections.Add($sec)
            $blocks = $sec.blocks
            $i++
            continue
        }
        if ($line.StartsWith('### ', $script:Ord)) { $b = New-Block 'h3'; $b.text = $line.Substring(4).Trim(); $blocks.Add($b); $i++; continue }
        if ($line.StartsWith('#### ', $script:Ord)) { $b = New-Block 'h4'; $b.text = $line.Substring(5).Trim(); $blocks.Add($b); $i++; continue }
        if ($s.StartsWith('|', $script:Ord)) {
            $rows = New-Object System.Collections.Generic.List[object]
            while ($i -lt $n -and $lines[$i].Trim().StartsWith('|', $script:Ord)) { $rows.Add((Md-SplitRow $lines[$i])); $i++ }
            $sep = $false
            if ($rows.Count -gt 1) {
                $sep = $true
                foreach ($c in $rows[1]) { if ($c -cne '' -and -not [regex]::IsMatch($c, '^:?-+:?$')) { $sep = $false } }
            }
            $b = New-Block 'table'
            $b.header = $rows[0]
            $body = New-Object System.Collections.Generic.List[object]
            $startAt = 1
            if ($sep) { $startAt = 2 }
            for ($k = $startAt; $k -lt $rows.Count; $k++) { $body.Add($rows[$k]) }
            $b.rows = $body
            $b.cols = $cols
            $blocks.Add($b)
            $cols = $null
            continue
        }
        if ([regex]::IsMatch($line, $script:ListRe)) {
            $items = New-Object System.Collections.Generic.List[object]
            while ($i -lt $n) {
                $m = [regex]::Match($lines[$i], $script:ListRe)
                if (-not $m.Success) { break }
                $items.Add(@{ level = [int][Math]::Floor($m.Groups[1].Value.Length / 2); mark = $m.Groups[2].Value; text = $m.Groups[3].Value.Trim() })
                $i++
            }
            $b = New-Block 'list'; $b.items = $items; $blocks.Add($b)
            continue
        }
        if ($s.StartsWith('>', $script:Ord)) {
            $q = New-Object System.Collections.Generic.List[string]
            while ($i -lt $n -and $lines[$i].Trim().StartsWith('>', $script:Ord)) { $q.Add([regex]::Replace($lines[$i], '^\s*>\s?', '')); $i++ }
            $b = New-Block 'quote'; $b.text = ($q.ToArray() -join "`n").Trim(); $blocks.Add($b)
            continue
        }
        if ([regex]::IsMatch($s, '^(-{3,}|\*{3,})$')) { $i++; continue }
        $para = New-Object System.Collections.Generic.List[string]
        while ($i -lt $n) {
            $s2 = $lines[$i].Trim()
            if ($s2 -ceq '' -or $s2.StartsWith('```', $script:Ord) -or $s2.StartsWith('<!--', $script:Ord) -or $s2.StartsWith('|', $script:Ord) -or
                $s2.StartsWith('>', $script:Ord) -or $s2.StartsWith('#', $script:Ord) -or [regex]::IsMatch($lines[$i], $script:ListRe)) { break }
            $para.Add($s2)
            $i++
        }
        $b = New-Block 'p'; $b.text = ($para.ToArray() -join "`n"); $blocks.Add($b)
    }
    return $doc
}
# 複数行の文字列のうち、最も長い行の幅
function Max-Units([string]$text) {
    $m = 0
    foreach ($x in (NormNl $text).Split([char]10)) { $u = TextUnits $x; if ($u -gt $m) { $m = $u } }
    return $m
}
# 章の中の表から、シートの列幅を決める（<!-- cols: --> の指定を優先。合計が最小幅に満たなければ最後の列を広げる）
function Section-Widths($blocks) {
    $tables = New-Object System.Collections.Generic.List[object]
    foreach ($b in $blocks) { if ($b.t -ceq 'table') { $tables.Add($b) } }
    $minTotal = [int]$script:Xl.min_total_width
    if ($tables.Count -eq 0) { return ,([int[]]@($minTotal)) }
    $n = 0
    foreach ($t in $tables) { if ($t.header.Length -gt $n) { $n = $t.header.Length } }
    $w = New-Object int[] $n
    foreach ($t in $tables) {
        $k = $t.header.Length
        for ($j = 0; $j -lt $k; $j++) {
            if ($j -eq $k - 1 -and $k -lt $n) { continue }
            if ($null -ne $t.cols -and $j -lt $t.cols.Length) {
                $cw = [int]$t.cols[$j]
            } else {
                $units = 0
                $all = New-Object System.Collections.Generic.List[object]
                $all.Add($t.header)
                foreach ($row in $t.rows) { $all.Add($row) }
                foreach ($row in $all) {
                    $cell = ''
                    if ($j -lt $row.Length) { $cell = $row[$j] }
                    $u = Max-Units (PlainOf (Md-Inline $cell))
                    if ($u -gt $units) { $units = $u }
                }
                $cw = [int][Math]::Min(60, [Math]::Max(8, [Math]::Floor(($units + 19) / 20) + 2))
            }
            if ($cw -gt $w[$j]) { $w[$j] = $cw }
        }
    }
    for ($j = 0; $j -lt $n; $j++) { if ($w[$j] -eq 0) { $w[$j] = 10 } }
    $total = 0
    foreach ($x in $w) { $total += $x }
    if ($total -lt $minTotal) { $w[$n - 1] += $minTotal - $total }
    return ,$w
}
# 値（文字列またはリッチテキスト）の先頭に $prefix（箇条書きの記号など）を付ける
function Add-Prefix([string]$prefix, $v) {
    if ($v -is [string]) { return $prefix + $v }
    $out = New-Object System.Collections.Generic.List[object]
    $arr = @($v)
    if ($arr.Count -gt 0 -and -not [bool]$arr[0][1]) {
        $out.Add(@(($prefix + [string]$arr[0][0]), $false))
        for ($k = 1; $k -lt $arr.Count; $k++) { $out.Add(@([string]$arr[$k][0], [bool]$arr[$k][1])) }
    } else {
        $out.Add(@($prefix, $false))
        foreach ($x in $arr) { $out.Add(@([string]$x[0], [bool]$x[1])) }
    }
    return ,($out.ToArray())
}
# 列幅の配列の $from～$to の合計
function Sum-Range($widths, [int]$from, [int]$to) {
    $s = 0
    for ($k = $from; $k -le $to; $k++) { $s += $widths[$k] }
    return $s
}
# 表をシートに書く（見出し行 + データ行。最後の列はシートの右端まで結合）。戻り値は次の行番号
function Render-Table($sh, $b, [int]$r, [int]$first, [int]$last, $widths) {
    $header = $b.header
    $ncol = $header.Length
    $lines = 1
    for ($j = 0; $j -lt $ncol; $j++) {
        $c1 = $first + $j
        $c2 = $c1
        if ($j -eq $ncol - 1) { $c2 = $last }
        $w = Sum-Range $widths ($c1 - $first) ($c2 - $first)
        $v = Md-Inline $header[$j]
        Put-Block $sh $r $c1 $c2 $v 'th'
        $l = WrapLines (PlainOf $v) $w
        if ($l -gt $lines) { $lines = $l }
    }
    $sh.H10[$r] = RowH10 $lines
    $r++
    $k = 0
    foreach ($row in $b.rows) {
        $style = 'td'
        if ($k % 2 -eq 1) { $style = 'td_alt' }
        $lines = 1
        for ($j = 0; $j -lt $ncol; $j++) {
            $c1 = $first + $j
            $c2 = $c1
            if ($j -eq $ncol - 1) { $c2 = $last }
            $w = Sum-Range $widths ($c1 - $first) ($c2 - $first)
            $cell = ''
            if ($j -lt $row.Length) { $cell = $row[$j] }
            $v = Md-Inline $cell
            Put-Block $sh $r $c1 $c2 $v $style
            $l = WrapLines (PlainOf $v) $w
            if ($l -gt $lines) { $lines = $l }
        }
        $sh.H10[$r] = RowH10 $lines
        $r++
        $k++
    }
    return $r
}
# ブロック（見出し・段落・引用・箇条書き・コード・表）を順にシートへ書く。戻り値は次の行番号
function Render-Blocks($sh, $blocks, [int]$r, [int]$first, [int]$last, $widths) {
    $total = 0
    foreach ($x in $widths) { $total += $x }
    $k = 0
    foreach ($b in $blocks) {
        $t = $b.t
        if ($t -ceq 'h3') {
            if ($k -gt 0) { $sh.H10[$r] = 80; $r++ }
            Put-Block $sh $r $first $last (PlainOf (Md-Inline $b.text)) 'h3'
            $sh.H10[$r] = 240; $r++
            $sh.H10[$r] = 40; $r++
            $k++
            continue
        }
        if ($t -ceq 'h4') {
            Put-Block $sh $r $first $last (PlainOf (Md-Inline $b.text)) 'h4'
            $sh.H10[$r] = 220; $r++
            $k++
            continue
        }
        if ($t -ceq 'p') {
            $v = Md-Inline $b.text
            Put-Block $sh $r $first $last $v 'p'
            $sh.H10[$r] = RowH10 (WrapLines (PlainOf $v) $total)
            $r++
        } elseif ($t -ceq 'quote') {
            $v = Md-Inline $b.text
            Put-Block $sh $r $first $last $v 'quote'
            $sh.H10[$r] = RowH10 (WrapLines (PlainOf $v) ($total - 2))
            $r++
        } elseif ($t -ceq 'list') {
            foreach ($it in $b.items) {
                if ($it.mark -ceq '-' -or $it.mark -ceq '*') { $mark = '・' } else { $mark = $it.mark + ' ' }
                $v = Add-Prefix (('　' * $it.level) + $mark) (Md-Inline $it.text)
                Put-Block $sh $r $first $last $v 'li'
                $sh.H10[$r] = RowH10 (WrapLines (PlainOf $v) ($total - 2))
                $r++
            }
        } elseif ($t -ceq 'code') {
            $code = @($b.lines)
            if ($code.Count -eq 0) { $code = @('') }
            for ($j = 0; $j -lt $code.Count; $j++) {
                if ($code.Count -eq 1) { $style = 'code_single' }
                elseif ($j -eq 0) { $style = 'code_first' }
                elseif ($j -eq $code.Count - 1) { $style = 'code_last' }
                else { $style = 'code_mid' }
                $text = [string]$code[$j]
                if ($text -ceq '') { $text = ' ' }
                Put-Block $sh $r $first $last $text $style
                $sh.H10[$r] = RowH10 (WrapLines $text ($total - 2)) 18
                $r++
            }
        } elseif ($t -ceq 'table') {
            $r = Render-Table $sh $b $r $first $last $widths
        }
        $sh.H10[$r] = 60
        $r++
        $k++
    }
    return $r
}
# 1 つの章を 1 シートにする
function Render-Section([string]$name, [string]$title, $blocks) {
    $sh = New-Sheet $name
    $widths = Section-Widths $blocks
    $sh.Widths[1] = 2
    for ($j = 0; $j -lt $widths.Length; $j++) { $sh.Widths[$j + 2] = $widths[$j] }
    $first = 2
    $last = 1 + $widths.Length
    Put-Block $sh 1 $first $last $title 'title'
    $sh.H10[1] = 300
    $sh.H10[2] = 60
    [void](Render-Blocks $sh $blocks 3 $first $last $widths)
    return $sh
}
# 章のタイトル → シート名（使えない文字を除いて 31 文字以内。重複は (2)・(3)… を付ける）
function Sheet-NameOf([string]$title, $used) {
    $name = [regex]::Replace($title, '[\\/?*\[\]:]', '').Trim()
    if ($name.Length -gt 31) { $name = $name.Substring(0, 31) }
    if (-not $name) { $name = 'Sheet' }
    $base = $name
    $k = 2
    while ($used.Contains($name.ToLowerInvariant())) {
        $suffix = '(' + $k + ')'
        $len = [Math]::Min($base.Length, 31 - $suffix.Length)
        $name = $base.Substring(0, $len) + $suffix
        $k++
    }
    [void]$used.Add($name.ToLowerInvariant())
    return $name
}
# 表紙シート（タイトル・概要・目次。目次のシート名は各シートへのリンク）を作る
function Render-Cover($doc, $names) {
    $sh = New-Sheet $script:Xl.cover_sheet
    $sh.Selected = $true
    $widths = [int[]]@($script:Xl.cover_widths)
    $sh.Widths[1] = 2
    for ($j = 0; $j -lt $widths.Length; $j++) { $sh.Widths[$j + 2] = $widths[$j] }
    $first = 2
    $last = 1 + $widths.Length
    $sh.H10[1] = 120
    Put-Block $sh 2 $first $last $doc.title 'cover_title'
    $sh.H10[2] = 420
    $sh.H10[3] = 120
    $r = Render-Blocks $sh $doc.cover 4 $first $last $widths
    $sh.H10[$r] = 80; $r++
    Put-Block $sh $r $first $last $script:Xl.toc_title 'h3'
    $sh.H10[$r] = 240; $r++
    $sh.H10[$r] = 40; $r++
    $j = 0
    foreach ($h in $script:Xl.toc_headers) { Put-Cell $sh $r ($first + $j) $h 'th'; $j++ }
    $sh.H10[$r] = RowH10 1
    $r++
    for ($k = 0; $k -lt $doc.sections.Count; $k++) {
        $sec = $doc.sections[$k]
        Put-Cell $sh $r $first ([string]($k + 1)) 'toc_no'
        Put-Cell $sh $r ($first + 1) $names[$k] 'toc_link'
        $sh.Links.Add(@((CRef $r ($first + 1)), $names[$k]))
        Put-Cell $sh $r ($first + 2) $sec.summary 'toc_td'
        $sh.H10[$r] = RowH10 (WrapLines $sec.summary $widths[2])
        $r++
    }
    return $sh
}
# Markdown の表のセルに書く文字列（| は \|、改行は <br>）
function Md-Cell([string]$s) { return $s.Replace('|', '\|').Replace("`n", '<br>') }
# 複数行の値を、行ごとの `コード` を <br> でつないだ形にする
function Md-Code([string]$s) {
    $parts = New-Object System.Collections.Generic.List[string]
    foreach ($x in (NormNl $s).Split([char]10)) { if ($x -cne '') { $parts.Add('`' + $x.Replace('|', '\|') + '`') } }
    return ($parts.ToArray() -join '<br>')
}

# ----------------------------------------------------------------------------- settings / url helpers（jmeter_api_tool と同じ）
# 設定の表（「設定キー」「設定値」の列）を読み、設定キー → 設定値 の辞書を返す
function Load-SettingsTable($rows, [string]$source) {
    $kc = -1
    $vc = -1
    $start = -1
    for ($idx = 0; $idx -lt $rows.Count; $idx++) {
        $cells = $rows[$idx][1]
        $kc = -1
        $vc = -1
        for ($ci = 0; $ci -lt $cells.Length; $ci++) {
            $nv = NormalizeKey $cells[$ci]
            if ($kc -lt 0 -and ($nv -ceq '設定キー' -or $nv -ceq 'key' -or $nv -ceq 'キー')) { $kc = $ci }
            if ($vc -lt 0 -and ($nv -ceq '設定値' -or $nv -ceq 'value' -or $nv -ceq '値')) { $vc = $ci }
        }
        if ($kc -ge 0 -and $vc -ge 0) { $start = $idx; break }
    }
    if ($start -lt 0) { throw (New-ToolError ($source + ': 見出し行（「設定キー」「設定値」）が見つかりません')) }
    $values = New-Object 'System.Collections.Generic.Dictionary[string,string]'
    for ($idx = $start + 1; $idx -lt $rows.Count; $idx++) {
        $cells = $rows[$idx][1]
        $key = ''
        if ($kc -lt $cells.Length) { $key = $cells[$kc].Trim() }
        if (-not [regex]::IsMatch($key, '^[A-Za-z_][A-Za-z0-9_]*$')) { continue }
        $val = ''
        if ($vc -lt $cells.Length) { $val = (Clean $cells[$vc]).Trim() }
        $values[$key] = $val
    }
    return ,$values
}
# 名前（全角 / 半角・大文字 / 小文字の違いは無視）が一致する最初のシート
function Find-Sheet($sheets, [string[]]$names) {
    $want = New-Object System.Collections.Generic.List[string]
    foreach ($x in $names) { $want.Add((NormalizeKey $x)) }
    foreach ($s in $sheets) { if ($want.Contains((NormalizeKey $s[0]))) { return ,$s } }
    return $null
}
# CSV の行の一覧に行番号（1 始まり）を付ける（Excel のシートと同じ形にそろえる）
function Rows-FromCsv($table) {
    $rows = New-Object System.Collections.Generic.List[object]
    for ($i = 0; $i -lt $table.Count; $i++) { $rows.Add(@(($i + 1), [string[]]$table[$i])) }
    return ,$rows
}
function Strip-OuterQuotes([string]$s) {
    $t = if ($null -eq $s) { '' } else { $s.Trim() }
    if ($t.Length -ge 2 -and (($t.StartsWith('"') -and $t.EndsWith('"')) -or ($t.StartsWith("'") -and $t.EndsWith("'")))) {
        $t = $t.Substring(1, $t.Length - 2).Trim()
    }
    return $t
}
# 真偽の設定値（true / yes / y / 1 / on / はい など）→ $true / $false（判別できなければ $null）
function Parse-Bool([string]$v) {
    $k = NormalizeKey $v
    if (@('true', 'yes', 'y', '1', 'on', 'はい', '有効', 'する') -ccontains $k) { return $true }
    if (@('false', 'no', 'n', '0', 'off', 'いいえ', '無効', 'しない') -ccontains $k) { return $false }
    return $null
}
# ON / OFF / DISABLE の設定値（日本語の書き方も可）。判別できなければ $null
function Parse-OnOff([string]$v) {
    $k = NormalizeKey $v
    if (@('on', 'y', 'yes', 'true', '1', '有効', '生成') -ccontains $k) { return 'ON' }
    if (@('off', 'n', 'no', 'false', '0', 'なし', '生成しない', '不要', 'none') -ccontains $k) { return 'OFF' }
    if (@('disable', 'disabled', '無効', '無効化') -ccontains $k) { return 'DISABLE' }
    return $null
}
function Test-IntRange([string]$v, $range) {
    # 範囲内の整数か（long に収まらない桁数も範囲外）
    $n = 0L
    if (-not [long]::TryParse($v, [System.Globalization.NumberStyles]::AllowLeadingSign, $script:Inv, [ref]$n)) { return $false }
    return ($n -ge $range[0] -and $n -le $range[1])
}
$script:UrlRe = '^([A-Za-z][A-Za-z0-9+.\-]*|\$\{[^}]+\})://([^/?#]*)([^?#]*)(?:\?([^#]*))?(?:#.*)?$'
$script:VarRe = '^[A-Za-z_][A-Za-z0-9_]*$'
$script:Unreserved = 'ABCDEFGHIJKLMNOPQRSTUVWXYZabcdefghijklmnopqrstuvwxyz0123456789-._~'
$script:PathSafe = $script:Unreserved + "/:@!`$&'()*+,;="
$script:QuerySafe = $script:Unreserved + "!`$'()*,;:@/?"
$script:PctRe = '%[0-9A-Fa-f]{2}'
$script:KnownMethods = @('GET', 'POST', 'PUT', 'PATCH', 'DELETE', 'HEAD', 'OPTIONS', 'TRACE')
# クエリを「Parameters」タブに置くメソッド（GET 以外はクエリを URL に付ける。jmeter_api_tool と同じ規則）
$script:QueryInArgs = @('GET')
$script:NoBody = @('GET', 'DELETE', 'OPTIONS', 'HEAD', 'TRACE')
$script:CookieHeaderNote = ('ヘッダの Cookie は、クッキー管理（HTTP Cookie Manager）がこの URL へ送るクッキー（設定 cookies・応答の Set-Cookie）を' +
    '持っていると置き換えられ、送信されません。クッキーは設定 cookies に記入するか、差し込み要素 cookie_manager を OFF にしてください')
function Parse-Url([string]$url) {
    # 戻り値: URL の各部分（error はスキップする理由、userinfo は取り除いた認証情報）。URL の形でなければ $null
    $m = [regex]::Match($url, $script:UrlRe)
    if (-not $m.Success) { return $null }
    $auth = $m.Groups[2].Value
    $hostName = $auth
    $port = ''
    $userinfo = ''
    $at = $auth.LastIndexOf('@')
    if ($at -ge 0) { $userinfo = $auth.Substring(0, $at); $hostName = $auth.Substring($at + 1) }
    $pm = [regex]::Match($hostName, '^(.*):([0-9]*|\$\{[^}]*\})$')
    if ($pm.Success) {
        $h0 = $pm.Groups[1].Value
        if (-not $h0.EndsWith(']', $script:Ord) -and $h0.Contains(':') -and -not $h0.StartsWith('[', $script:Ord)) { $pm = $null }    # 角かっこの無い IPv6 アドレス
    } else { $pm = $null }
    if ($null -ne $pm) { $hostName = $pm.Groups[1].Value; $port = $pm.Groups[2].Value }
    $scheme = $m.Groups[1].Value
    if (-not $scheme.StartsWith('${', $script:Ord)) { $scheme = $scheme.ToLowerInvariant() }
    $err = ''
    if (-not (@('http', 'https') -ccontains $scheme) -and -not $scheme.StartsWith('${', $script:Ord)) {
        $err = 'http / https 以外の URL には対応していません'
    } elseif (-not [regex]::IsMatch([regex]::Replace($hostName, '\$\{[^}]*\}', 'v'), '^(\[[0-9A-Fa-f:.]+\]|[^\s/?#\[\]@:]+)\z')) {
        $err = 'URL のホスト名が正しくありません'
    } elseif ([regex]::IsMatch($port, '^[0-9]+\z') -and -not (Test-PortRange $port)) {
        $err = 'URL のポート番号は 1～65535 で指定してください'
    }
    $path = $m.Groups[3].Value
    if ($path -ceq '') { $path = '/' }
    $query = ''
    if ($m.Groups[4].Success) { $query = $m.Groups[4].Value }
    return @{ scheme = $scheme; host = $hostName; port = $port; userinfo = $userinfo; error = $err; path = $path; query = $query }
}
# ポート番号（数字の文字列）が 1～65535 か
function Test-PortRange([string]$port) {
    $p = $port.TrimStart([char]'0')
    if ($p.Length -eq 0 -or $p.Length -gt 5) { return $false }
    $n = [int]$p
    return ($n -ge 1 -and $n -le 65535)
}
# $s[$i] から始まる ${ … } の閉じかっこの位置（入れ子に対応。無ければ -1）
function Close-Brace([string]$s, [int]$i) {
    $depth = 0
    $j = $i + 1
    while ($j -lt $s.Length) {
        if ($s[$j] -ceq '{') { $depth++ }
        elseif ($s[$j] -ceq '}') { $depth--; if ($depth -eq 0) { return $j } }
        $j++
    }
    return -1
}
# URL エンコード（$safe の文字・${...}・既にある %XX はそのまま残す）
function Pct-Encode([string]$s, [string]$safe) {
    $out = New-Object System.Text.StringBuilder
    $i = 0
    $n = $s.Length
    $utf8 = New-Object System.Text.UTF8Encoding($false)
    while ($i -lt $n) {
        $ch = $s[$i]
        if ($ch -ceq '$' -and $i + 1 -lt $n -and $s[$i + 1] -ceq '{') {
            $j = Close-Brace $s $i
            if ($j -gt 0) { [void]$out.Append($s.Substring($i, $j + 1 - $i)); $i = $j + 1; continue }
        }
        if ($ch -ceq '%' -and $i + 2 -lt $n + 0 -and [regex]::IsMatch($s.Substring($i, [Math]::Min(3, $n - $i)), '^%[0-9A-Fa-f]{2}')) {
            [void]$out.Append($s.Substring($i, 3)); $i += 3; continue
        }
        if ($safe.IndexOf($ch) -ge 0) { [void]$out.Append($ch); $i++; continue }
        $len = 1
        if ([char]::IsHighSurrogate($ch) -and $i + 1 -lt $n -and [char]::IsLowSurrogate($s[$i + 1])) { $len = 2 }
        foreach ($b in $utf8.GetBytes($s.Substring($i, $len))) { [void]$out.Append('%' + ([int]$b).ToString('X2', $script:Inv)) }
        $i += $len
    }
    return $out.ToString()
}
function Pct-Decode([string]$s) {
    # %XX（UTF-8）を戻す。UTF-8 として読めない場合は元の文字列のまま
    if (-not [regex]::IsMatch($s, $script:PctRe)) { return $s }
    $bytes = New-Object System.Collections.Generic.List[byte]
    $utf8 = New-Object System.Text.UTF8Encoding($false)
    $i = 0
    while ($i -lt $s.Length) {
        if ($s[$i] -ceq '%' -and $i + 2 -lt $s.Length + 0 -and [regex]::IsMatch($s.Substring($i, [Math]::Min(3, $s.Length - $i)), '^%[0-9A-Fa-f]{2}')) {
            $bytes.Add([Convert]::ToByte($s.Substring($i + 1, 2), 16)); $i += 3; continue
        }
        $len = 1
        if ([char]::IsHighSurrogate($s[$i]) -and $i + 1 -lt $s.Length -and [char]::IsLowSurrogate($s[$i + 1])) { $len = 2 }
        $bytes.AddRange($utf8.GetBytes($s.Substring($i, $len)))
        $i += $len
    }
    try { return (New-Object System.Text.UTF8Encoding($false, $true)).GetString($bytes.ToArray()) } catch { return $s }
}
function Plus-ToSpace([string]$s) {
    # URL のクエリの + は空白を表すため %20 にする（${...} の中はそのまま）
    $out = New-Object System.Text.StringBuilder
    $i = 0
    while ($i -lt $s.Length) {
        if ($s[$i] -ceq '$' -and $i + 1 -lt $s.Length -and $s[$i + 1] -ceq '{') {
            $j = Close-Brace $s $i
            if ($j -gt 0) { [void]$out.Append($s.Substring($i, $j + 1 - $i)); $i = $j + 1; continue }
        }
        if ($s[$i] -ceq '+') { [void]$out.Append('%20') } else { [void]$out.Append($s[$i]) }
        $i++
    }
    return $out.ToString()
}
function Get-RequestArguments($pairs, [bool]$multipart = $false) {
    # 名前・値の組 → JMeter の引数 @(名前, 値, always_encode)。JMeter は名前と値を同じ設定でエンコードするため、
    # 名前か値に %XX がある組はエンコード済みとして残りの文字だけをエンコードし、JMeter のエンコードを使わない。
    # multipart は %XX を戻した文字列をそのまま送る
    $out = New-Object System.Collections.Generic.List[object]
    foreach ($x in $pairs) {
        $k = [string]$x[0]
        $v = [string]$x[1]
        if ($multipart) { $out.Add(@((Pct-Decode $k), (Pct-Decode $v), $false)) }
        elseif ([regex]::IsMatch($k + $v, $script:PctRe)) { $out.Add(@((Pct-Encode $k $script:QuerySafe), (Pct-Encode $v $script:QuerySafe), $false)) }
        else { $out.Add(@($k, $v, $true)) }
    }
    return ,$out
}
function Get-QueryString($pairs) {
    # URL に付けるクエリ文字列（エンコード済みの組は構造の区切り文字をそのまま残す）
    $bits = New-Object System.Collections.Generic.List[string]
    foreach ($x in (Get-RequestArguments $pairs)) {
        if ($x[2]) { $bits.Add((Pct-Encode $x[0] $script:Unreserved) + '=' + (Pct-Encode $x[1] $script:Unreserved)) }
        else { $bits.Add($x[0] + '=' + $x[1]) }
    }
    return ($bits.ToArray() -join '&')
}
# 「名前=値」（改行または & 区切り）→ （名前, 値）の一覧。= が無いものは値を空にする
function Split-Pairs([string]$text) {
    $out = New-Object System.Collections.Generic.List[object]
    foreach ($line in (NormNl $text).Split([char]10)) {
        foreach ($part in $line.Split([char]'&')) {
            $p = $part.Trim()
            if (-not $p) { continue }
            $eq = $p.IndexOf('=')
            if ($eq -ge 0) { $out.Add(@($p.Substring(0, $eq).Trim(), $p.Substring($eq + 1).Trim())) } else { $out.Add(@($p, '')) }
        }
    }
    return ,$out
}
# 「名前: 値」（改行区切り）→ （名前, 値）の一覧。形式が違う行は警告して無視する
function Parse-Headers([string]$text, [string]$where) {
    $out = New-Object System.Collections.Generic.List[object]
    foreach ($line in (NormNl $text).Split([char]10)) {
        $s = $line.Trim()
        if (-not $s) { continue }
        $c = $s.IndexOf(':')
        if ($c -lt 0 -or -not $s.Substring(0, $c).Trim()) {
            Write-Warn ($where + ': ヘッダは「名前: 値」の形式で記入してください（無視します）: ' + $s)
            continue
        }
        $out.Add(@($s.Substring(0, $c).Trim(), $s.Substring($c + 1).Trim()))
    }
    return ,$out
}
# 「名前=値」（改行区切り）→ （名前, 値）の一覧。= が無い行・名前が空の行は警告して無視する
function Parse-PairsStrict([string]$text, [string]$where) {
    $out = New-Object System.Collections.Generic.List[object]
    foreach ($line in (NormNl $text).Split([char]10)) {
        $s = $line.Trim()
        if (-not $s) { continue }
        $eq = $s.IndexOf('=')
        if ($eq -lt 0) { Write-Warn ($where + ': 「名前=値」の形式で記入してください（無視します）: ' + $s); continue }
        $k = $s.Substring(0, $eq).Trim()
        if (-not $k) { Write-Warn ($where + ': 名前が空です（無視します）: ' + $s); continue }
        $out.Add(@($k, $s.Substring($eq + 1).Trim()))
    }
    return ,$out
}
# 「変数名=式」（改行区切り。正規表現抽出・JSON抽出）→ （変数名, 式）の一覧。形式が違う行は警告して無視する
function Parse-Assign([string]$text, [string]$where, [string]$what) {
    $out = New-Object System.Collections.Generic.List[object]
    foreach ($line in (NormNl $text).Split([char]10)) {
        $s = $line.Trim()
        if (-not $s) { continue }
        $eq = $s.IndexOf('=')
        $k = ''
        $v = ''
        if ($eq -ge 0) { $k = $s.Substring(0, $eq).Trim(); $v = $s.Substring($eq + 1).Trim() }
        if ($eq -lt 0 -or -not [regex]::IsMatch($k, $script:VarRe) -or -not $v) {
            Write-Warn ($where + ': ' + $what + 'は「変数名=式」の形式で記入してください（無視します）: ' + $s)
            continue
        }
        $out.Add(@($k, $v))
    }
    return ,$out
}
# ボディが「名前=値」の並び（フォーム）に見えるか（ボディ形式 auto の判定に使う）
function Is-Form([string]$body) {
    $segs = New-Object System.Collections.Generic.List[string]
    foreach ($x in [regex]::Split($body, '[\n&]')) { if ($x.Trim()) { $segs.Add($x.Trim()) } }
    if ($segs.Count -eq 0) { return $false }
    foreach ($x in $segs) { if (-not [regex]::IsMatch($x, '^[^=\s]+=')) { return $false } }
    return $true
}
# カスタムエラー文字列（カンマ区切り。\, は文字としてのカンマ）→ 重複を除いた文字列のリスト（出現順）
function Split-CustomErrorTexts([string]$text) {
    $s = NormNl $text
    $items = New-Object System.Collections.Generic.List[string]
    $cur = New-Object System.Text.StringBuilder
    $i = 0
    $n = $s.Length
    while ($i -lt $n) {
        $ch = $s[$i]
        if ($ch -ceq [char]'\' -and ($i + 1) -lt $n -and $s[$i + 1] -ceq [char]',') {
            [void]$cur.Append([char]',')
            $i += 2
            continue
        }
        if ($ch -ceq [char]',') {
            $tok = $cur.ToString().Trim()
            if ($tok -and -not $items.Contains($tok)) { $items.Add($tok) }
            $cur.Length = 0
        } else {
            [void]$cur.Append($ch)
        }
        $i++
    }
    $tok = $cur.ToString().Trim()
    if ($tok -and -not $items.Contains($tok)) { $items.Add($tok) }
    return ,$items
}
# 0 以上の整数の列の値（空欄・不正は -1。不正は警告する）
function Parse-Num([string]$v, [string]$label, [string]$where) {
    if ($v -ceq '') { return -1 }
    $lv = 0L
    if ([regex]::IsMatch($v, '^[0-9]+$') -and [long]::TryParse($v, [System.Globalization.NumberStyles]::None, $script:Inv, [ref]$lv)) { return $lv }
    Write-Warn ($where + ': ' + $label + '「' + $v + '」は数値で記入してください（無視します）')
    return -1
}

# ----------------------------------------------------------------------------- JMX writer（jmeter_api_tool と同じ）
function XEl([string]$tag, $attrs, $children, $text) {
    $a = New-Object System.Collections.Generic.List[object]
    if ($null -ne $attrs) { foreach ($x in $attrs) { $a.Add($x) } }
    $k = New-Object System.Collections.Generic.List[object]
    if ($null -ne $children) { foreach ($x in $children) { $k.Add($x) } }
    return @{ tag = $tag; attrs = $a; kids = $k; text = $text }
}
# JMX の stringProp
function PStr([string]$name, [string]$value) { return (XEl 'stringProp' @(, @('name', $name)) $null $value) }
# JMX の boolProp
function PBool([string]$name, [bool]$value) { $t = 'false'; if ($value) { $t = 'true' }; return (XEl 'boolProp' @(, @('name', $name)) $null $t) }
# JMX の intProp
function PInt([string]$name, $value) { return (XEl 'intProp' @(, @('name', $name)) $null ([string]$value)) }
# JMX の longProp
function PLong([string]$name, $value) { return (XEl 'longProp' @(, @('name', $name)) $null ([string]$value)) }
# JMX の collectionProp
function PColl([string]$name, $items) { return (XEl 'collectionProp' @(, @('name', $name)) $items $null) }
# JMX の elementProp
function PElem([string]$name, [string]$etype, $children, $extra) {
    $attrs = New-Object System.Collections.Generic.List[object]
    $attrs.Add(@('name', $name))
    $attrs.Add(@('elementType', $etype))
    if ($null -ne $extra) { foreach ($x in $extra) { $attrs.Add($x) } }
    return (XEl 'elementProp' $attrs $children $null)
}
# JMX のテスト要素（guiclass / testclass / testname / enabled の属性と、コメント・プロパティ）
function JObj([string]$tag, [string]$gui, [string]$cls, [string]$name, [bool]$enabled, $props, [string]$comment) {
    $kids = New-Object System.Collections.Generic.List[object]
    if ($comment) { $kids.Add((PStr 'TestPlan.comments' $comment)) }
    foreach ($p in $props) { $kids.Add($p) }
    $en = 'false'
    if ($enabled) { $en = 'true' }
    return (XEl $tag @(@('guiclass', $gui), @('testclass', $cls), @('testname', $name), @('enabled', $en)) $kids $null)
}
# 木のノード（要素 + 子ノードの一覧。JMX の「要素 + hashTree」の組）
function JNode($elem, $children) {
    $k = New-Object System.Collections.Generic.List[object]
    if ($null -ne $children) { foreach ($x in $children) { $k.Add($x) } }
    return @{ elem = $elem; kids = $k }
}
# __P() の既定値に書けるようにエスケープする（\ → \\、, → \,）
function PEsc([string]$v) { return $v.Replace('\', '\\').Replace(',', '\,') }
# プロパティ参照の式 ${__P(名前,既定値)}（実行時に -J名前=値 で変更できる）
function PFun([string]$name, [string]$default) { return '${__P(' + $name + ',' + (PEsc $default) + ')}' }
# 要素を XML の文字列にする（2 文字の字下げ）
function Ser-Elem($e, [int]$ind, $out) {
    $pad = '  ' * $ind
    $a = New-Object System.Text.StringBuilder
    foreach ($kv in $e.attrs) { [void]$a.Append(' ' + $kv[0] + '="' + (XEsc ([string]$kv[1])) + '"') }
    if ($e.kids.Count -gt 0) {
        [void]$out.Append($pad + '<' + $e.tag + $a.ToString() + ">`n")
        foreach ($c in $e.kids) { Ser-Elem $c ($ind + 1) $out }
        [void]$out.Append($pad + '</' + $e.tag + ">`n")
    } elseif ($null -eq $e.text) {
        [void]$out.Append($pad + '<' + $e.tag + $a.ToString() + "/>`n")
    } else {
        [void]$out.Append($pad + '<' + $e.tag + $a.ToString() + '>' + (XEsc ([string]$e.text)) + '</' + $e.tag + ">`n")
    }
}
# ノードの並びを「要素 + hashTree」の形で書く
function Ser-Nodes($nodes, [int]$ind, $out) {
    foreach ($nd in $nodes) {
        Ser-Elem $nd.elem $ind $out
        if ($nd.kids.Count -gt 0) {
            [void]$out.Append(('  ' * $ind) + "<hashTree>`n")
            Ser-Nodes $nd.kids ($ind + 1) $out
            [void]$out.Append(('  ' * $ind) + "</hashTree>`n")
        } else {
            [void]$out.Append(('  ' * $ind) + "<hashTree/>`n")
        }
    }
}
# テストプランの木から JMX（XML）全体の文字列を作る
function Jmx-Text($plan) {
    $out = New-Object System.Text.StringBuilder
    [void]$out.Append("<?xml version=`"1.0`" encoding=`"UTF-8`"?>`n")
    [void]$out.Append('<jmeterTestPlan version="1.2" properties="5.0" jmeter="' + $script:Tool.jmeter + "`">`n")
    [void]$out.Append("  <hashTree>`n")
    Ser-Nodes @(, $plan) 2 $out
    [void]$out.Append("  </hashTree>`n</jmeterTestPlan>`n")
    return $out.ToString()
}
# JSR223 の要素（Sampler / PreProcessor / PostProcessor / Listener。言語は Groovy、コンパイル結果をキャッシュ）
function Jsr223([string]$tag, [string]$name, [bool]$enabled, [string]$params, [string]$script, [string]$comment) {
    return (JObj $tag 'TestBeanGUI' $tag $name $enabled @((PStr 'scriptLanguage' 'groovy'), (PStr 'parameters' $params), (PStr 'filename' ''),
            (PStr 'cacheKey' 'true'), (PStr 'script' $script)) $comment)
}
# HTTP Header Manager
function Header-Manager([string]$name, $headers, [string]$comment) {
    $items = New-Object System.Collections.Generic.List[object]
    foreach ($h in $headers) { $items.Add((PElem '' 'Header' @((PStr 'Header.name' $h[0]), (PStr 'Header.value' $h[1])) $null)) }
    return (JObj 'HeaderManager' 'HeaderPanel' 'HeaderManager' $name $true @(, (PColl 'HeaderManager.headers' $items)) $comment)
}
# スレッドグループ（通常 / setUp / tearDown）。スレッド数・Ramp-Up・ループ回数・持続時間は文字列（式）で受け取る
function Thread-Group([string]$tag, [string]$gui, [string]$name, [bool]$enabled, [string]$threads, [string]$rampup, [string]$loops, [bool]$scheduler, [string]$duration, [string]$onError, [string]$comment, [string]$delay = '') {
    $loop = PElem 'ThreadGroup.main_controller' 'LoopController' @((PBool 'LoopController.continue_forever' $false), (PStr 'LoopController.loops' $loops)) @(@('guiclass', 'LoopControlPanel'), @('testclass', 'LoopController'), @('testname', 'Loop Controller'), @('enabled', 'true'))
    return (JObj $tag $gui $tag $name $enabled @((PStr 'ThreadGroup.on_sample_error' $onError), $loop, (PStr 'ThreadGroup.num_threads' $threads),
            (PStr 'ThreadGroup.ramp_time' $rampup), (PBool 'ThreadGroup.scheduler' $scheduler), (PStr 'ThreadGroup.duration' $duration),
            (PStr 'ThreadGroup.delay' $delay), (PBool 'ThreadGroup.same_user_on_next_iteration' $true)) $comment)
}
# 接続先（プロトコル・ホスト・ポート）ごとに共通変数 PROTOCOL / HOST / PORT（2 つ目以降は _2・_3…）を割り当てる
function Assign-Hosts($cfg, $apis) {
    $hosts = New-Object System.Collections.Generic.List[object]
    $add = {
        param($scheme, $hostName, $port)
        foreach ($h in $hosts) { if ($h.scheme -ceq $scheme -and $h.host -ceq $hostName -and $h.port -ceq $port) { return $h } }
        $sfx = ''
        if ($hosts.Count -gt 0) { $sfx = '_' + ($hosts.Count + 1) }
        $h = @{ scheme = $scheme; host = $hostName; port = $port; pv = 'PROTOCOL' + $sfx; hv = 'HOST' + $sfx; portv = 'PORT' + $sfx }
        $hosts.Add($h)
        return $h
    }
    if ($cfg['base_url']) {
        $p = Parse-Url $cfg['base_url']
        if ($null -ne $p -and -not $p.error -and -not ($p.scheme + $p.host + $p.port).Contains('${')) { [void](& $add $p.scheme $p.host $p.port) }
    }
    foreach ($a in $apis) {
        if (($a.scheme + $a.host + $a.port).Contains('${')) { $a.hostref = $null }
        else { $a.hostref = (& $add $a.scheme $a.host $a.port) }
    }
    return ,$hosts
}

# ----------------------------------------------------------------------------- files（jmeter_api_tool と同じ）
function Resolve-Data([string]$path, [string]$outDir) {
    # [System.IO.Path]::IsPathRooted は Windows PowerShell 5.1 で | < > " を含むと例外になるため、同じ規則を先頭の文字で判定する
    $rooted = $path.StartsWith('/', $script:Ord) -or (([System.IO.Path]::DirectorySeparatorChar -eq [char]'\') -and ($path -match '^(\\|[A-Za-z]:)'))
    if ($rooted) { return $path }
    return (Join-Path $outDir $path)
}
function Test-DataPath([string]$path, [string]$type = 'Any') {
    # Test-Path は Windows PowerShell 5.1 で | < > " を含むパスに例外を出すため、その場合は「存在しない」とする（sh 版と同じく警告して続行）
    try { return (Test-Path -LiteralPath $path -PathType $type) } catch { return $false }
}
function Safe-FileName([string]$name, [string]$default) {
    # [System.IO.Path]::GetFileName は Windows PowerShell 5.1 で | < > " を含むと例外になるため、/ で分割して最後の部分を使う
    $parts = $name.Replace('\', '/').Split([char]'/')
    $base = $parts[$parts.Length - 1]
    $s = [regex]::Replace($base, '[^A-Za-z0-9._-]', '_').Trim([char[]]@('.', '_'))
    if ($s -match '^(CON|PRN|AUX|NUL|COM[1-9]|LPT[1-9])(\.|$)') { $s = '_' + $s }    # Windows の予約名（CON.jmx など）は作れないため
    if (-not $s) { return $default }
    return $s
}
function Get-UniqueBackup([string]$path) {
    # 退避ファイルの名前「名前.日時.bak」（同じ秒の退避と重ならないよう、必要なら連番を付ける）
    $stamp = Get-Stamp
    $bak = $path + '.' + $stamp + '.bak'
    $k = 2
    while ([System.IO.File]::Exists((FullPath $bak))) { $bak = $path + '.' + $stamp + '_' + $k + '.bak'; $k++ }
    return $bak
}
function Replace-File([string]$path, [byte[]]$data, [string]$label) {
    # データを一時ファイルに書き終えてから、既存のファイルを「名前.日時.bak」に退避して置き換える
    # （書き込みに失敗しても既存のファイルはそのまま残る）。戻り値: 退避したファイル（無ければ $null）
    $full = FullPath $path
    $tmp = $full + '.' + $PID + '.tmp'
    $bak = $null
    try {
        Write-BytesFile $tmp $data
        try {
            if ([System.IO.File]::Exists($full)) {
                $bak = Get-UniqueBackup $path
                [System.IO.File]::Move($full, (FullPath $bak))
            }
            [System.IO.File]::Move($tmp, $full)
        } catch [System.IO.IOException], [System.UnauthorizedAccessException] {
            if ($bak -and -not [System.IO.File]::Exists($full)) { [System.IO.File]::Move((FullPath $bak), $full); $bak = $null }
            throw (New-ToolError ('ファイルを置き換えられません（他のアプリで開いていないか確認してください）: ' + $path + ' (' + $_.Exception.Message + ')'))
        }
    } finally {
        if ([System.IO.File]::Exists($tmp)) { [System.IO.File]::Delete($tmp) }
    }
    if ($bak) { Write-Info ($label + 'を退避しました: ' + $bak) }
    return $bak
}
# JMX を書き出す（既存のファイルは「.日時.bak」に退避）
function Write-Jmx([string]$path, [string]$text) {
    [void](Replace-File $path ((New-Object System.Text.UTF8Encoding($false)).GetBytes($text)) '既存の JMX ')
}
# ファイルが無いとき（または -Force のとき）だけ作成する
function Write-IfAbsent([string]$path, [bool]$force, [scriptblock]$builder) {
    if ((Test-Path -LiteralPath $path) -and -not $force) { Write-Warn ('既に存在するため作成しません（上書きは -Force）: ' + $path); return }
    & $builder $path
    Write-Info ('作成しました: ' + $path)
}

# ----------------------------------------------------------------------------- JMeter / Java の場所（jmeter_api_tool と同じ）
function Resolve-CleanJMeterDir([string]$raw) {
    if (-not $raw) { return '' }
    $clean = $raw.Trim(@('"', "'", ' ', "`t"))
    if (-not $clean) { return '' }
    if (-not (Test-Path -LiteralPath ([IO.Path]::Combine($clean, 'bin', 'ApacheJMeter.jar')))) { return '' }
    $resolved = (Resolve-Path -LiteralPath $clean).Path
    if ($resolved.Length -gt 1 -and $resolved -notmatch '^[A-Za-z]:[\\/]?$') {
        $resolved = $resolved.TrimEnd([IO.Path]::DirectorySeparatorChar, [IO.Path]::AltDirectorySeparatorChar)
    }
    return $resolved
}
function Find-JMeterHome([string]$explicit) {
    if ($explicit) {
        $found = Resolve-CleanJMeterDir $explicit
        if ($found) { return $found }
        throw (New-ToolError ('指定されたフォルダに JMeter がありません: ' + $explicit))
    }
    $cands = New-Object System.Collections.Generic.List[string]
    if ($env:JMETER_HOME) { $cands.Add($env:JMETER_HOME) }
    foreach ($jbinName in @('jmeter.bat', 'jmeter')) {
        $cmd = Get-Command $jbinName -ErrorAction SilentlyContinue
        if ($null -ne $cmd -and $cmd.Source) { $cands.Add((Split-Path -Parent (Split-Path -Parent $cmd.Source))) }
    }
    foreach ($x in @('C:\apache-jmeter-5.6.3', 'C:\tools\apache-jmeter-5.6.3', 'C:\jmeter\apache-jmeter-5.6.3', 'D:\apache-jmeter-5.6.3')) { $cands.Add($x) }
    if ($env:USERPROFILE) { $cands.Add((Join-Path $env:USERPROFILE 'apache-jmeter-5.6.3')) }
    if ($env:ProgramFiles) { $cands.Add((Join-Path $env:ProgramFiles 'apache-jmeter-5.6.3')) }
    if ($PSScriptRoot) { $cands.Add((Join-Path $PSScriptRoot 'apache-jmeter-5.6.3')) }
    foreach ($c in $cands) {
        $found = Resolve-CleanJMeterDir $c
        if ($found) { return $found }
    }
    return $null
}
# java.exe を探す（JAVA_HOME → PATH の順。無ければ $null）
function Find-Java {
    $jh = Strip-OuterQuotes ([string]$env:JAVA_HOME)
    if ($jh) {
        $jhBin = Join-Path $jh 'bin'
        foreach ($jn in @('java.exe', 'java', 'java.bat', 'java.cmd')) {
            $cand = Join-Path $jhBin $jn
            if (Test-Path -LiteralPath $cand -PathType Leaf) { return $cand }
        }
    }
    foreach ($jn in @('java.exe', 'java')) {
        $cmd = Get-Command $jn -ErrorAction SilentlyContinue
        if ($null -ne $cmd) { return $cmd.Source }
    }
    return $null
}
# java -version の出力から版数（例: 17.0.11）を読む（読めなければ空）
function Get-JavaVersion([string]$java) {
    $psi = New-Object System.Diagnostics.ProcessStartInfo
    $psi.FileName = $java
    $psi.Arguments = '-version'
    $psi.UseShellExecute = $false
    $psi.RedirectStandardError = $true
    $psi.RedirectStandardOutput = $true
    $psi.CreateNoWindow = $true
    $p = [System.Diagnostics.Process]::Start($psi)
    $text = $p.StandardError.ReadToEnd() + $p.StandardOutput.ReadToEnd()
    $p.WaitForExit()
    $m = [regex]::Match($text, 'version "([^"]+)"')
    if ($m.Success) { return $m.Groups[1].Value }
    return ''
}
# ApacheJMeter.jar のマニフェストから JMeter の版数を読む（読めなければ空）
function Get-JMeterVersion([string]$jar) {
    try {
        $fs = New-Object System.IO.FileStream($jar, [System.IO.FileMode]::Open, [System.IO.FileAccess]::Read, [System.IO.FileShare]::ReadWrite)
        try {
            $zip = New-Object System.IO.Compression.ZipArchive($fs, [System.IO.Compression.ZipArchiveMode]::Read)
            try {
                $e = $zip.GetEntry('META-INF/MANIFEST.MF')
                if ($null -eq $e) { return '' }
                $sr = New-Object System.IO.StreamReader($e.Open())
                try { $mf = $sr.ReadToEnd() } finally { $sr.Dispose() }
                $m = [regex]::Match($mf, 'Implementation-Version:\s*(\S+)')
                if ($m.Success) { return $m.Groups[1].Value }
                return ''
            } finally { $zip.Dispose() }
        } finally { $fs.Dispose() }
    } catch { return '' }
}
# 端末での表示幅（全角は 2、半角カナは 1）
function Disp-Width([string]$s) {
    $w = 0
    foreach ($ch in $s.ToCharArray()) { $c = [int]$ch; if ($c -ge 0x1100 -and -not ($c -ge 0xFF61 -and $c -le 0xFF9F)) { $w += 2 } else { $w += 1 } }
    return $w
}
# 表示幅をそろえて右側を空白で埋める
function Pad-Disp([string]$s, [int]$width) { return $s + (' ' * [Math]::Max(0, $width - (Disp-Width $s))) }

# =============================================================================
#  ここから画面テスト用の処理
# =============================================================================
$script:N = $script:Spec.names
$script:CM = $script:Spec.comments
$script:SC = $script:Spec.scripts
$script:StepLabels = @{ login = 'ログイン'; business = '業務'; logout = 'ログアウト' }
$script:TypeLabels = @{ page = '画面'; ajax = 'Ajax' }
$script:AjaxAccept = 'application/json, text/javascript, */*; q=0.01'
$script:BrowserAccept = 'text/html,application/xhtml+xml,application/xml;q=0.9,image/avif,image/webp,*/*;q=0.8'

# 設定の既定値
function Setting-Default([string]$key) {
    foreach ($s in $script:Spec.settings) { if ($s.key -ceq $key) { return [string]$s.default } }
    return ''
}
# 差し込み要素の SPEC
function Get-ElementSpec([string]$key) {
    foreach ($e in $script:Spec.elements) { if ($e.key -ceq $key) { return $e } }
    return $null
}

# ----------------------------------------------------------------------------- 画面一覧の読み込み
function Get-Aliases {
    $m = New-Object 'System.Collections.Generic.Dictionary[string,string]'
    foreach ($c in $script:Spec.columns) {
        $all = New-Object System.Collections.Generic.List[string]
        $all.Add($c.key)
        $all.Add($c.header)
        foreach ($a in $c.aliases) { $all.Add($a) }
        foreach ($a in $all) {
            $k = NormalizeKey $a
            if (-not $m.ContainsKey($k)) { $m[$k] = $c.key }
        }
    }
    return ,$m
}
# 画面一覧のセルの値。送信データは前後の空白・改行も送信する内容のため残す（空白だけの場合は空欄）
function Row-Cell([string]$key, [string]$value) {
    $value = Clean $value
    if ($key -ceq 'body' -and $value.Trim()) { return $value }
    return $value.Trim()
}
# 画面一覧の表（見出し行 = 「URL」列を含む行）を読み、行ごとのオブジェクトにする（空行・# で始まる行は読み飛ばす）
function Load-RowTable($rows, [string]$source) {
    $alias = Get-Aliases
    $headerAt = -1
    $colmap = $null
    for ($idx = 0; $idx -lt $rows.Count; $idx++) {
        $cells = $rows[$idx][1]
        $found = New-Object 'System.Collections.Generic.Dictionary[string,int]'
        for ($ci = 0; $ci -lt $cells.Length; $ci++) {
            $nk = NormalizeKey $cells[$ci]
            if ($alias.ContainsKey($nk)) {
                $k = $alias[$nk]
                if (-not $found.ContainsKey($k)) { $found[$k] = $ci }
            }
        }
        if ($found.ContainsKey('url')) { $headerAt = $idx; $colmap = $found; break }
    }
    if ($headerAt -lt 0) { throw (New-ToolError ($source + ': 見出し行（「URL」列を含む行）が見つかりません')) }
    $records = New-Object System.Collections.Generic.List[object]
    for ($idx = $headerAt + 1; $idx -lt $rows.Count; $idx++) {
        $rn = $rows[$idx][0]
        $cells = $rows[$idx][1]
        $first = ''
        foreach ($v in $cells) { if ($v.Trim()) { $first = $v.Trim(); break } }
        if ($first -ceq '' -or $first.StartsWith('#', $script:Ord)) { continue }
        $rec = @{ _row = $rn }
        foreach ($c in $script:Spec.columns) {
            $ci = -1
            if ($colmap.ContainsKey($c.key)) { $ci = $colmap[$c.key] }
            if ($ci -ge 0 -and $ci -lt $cells.Length) { $rec[$c.key] = Row-Cell $c.key $cells[$ci] } else { $rec[$c.key] = '' }
        }
        $records.Add($rec)
    }
    return ,$records
}
# 差し込み要素の表（「要素キー」「差し込み」の列。「区分」は任意）を読み、要素キー → @{ cls; mode; where } の辞書を返す
function Load-ElementsTable($rows, [string]$source) {
    $kc = -1; $mc = -1; $cc = -1; $start = -1
    for ($idx = 0; $idx -lt $rows.Count; $idx++) {
        $cells = $rows[$idx][1]
        $kc = -1; $mc = -1; $cc = -1
        for ($ci = 0; $ci -lt $cells.Length; $ci++) {
            $nv = NormalizeKey $cells[$ci]
            if ($kc -lt 0 -and ($nv -ceq '要素キー' -or $nv -ceq 'key' -or $nv -ceq 'element')) { $kc = $ci }
            if ($mc -lt 0 -and ($nv -ceq '差し込み' -or $nv -ceq '差込' -or $nv -ceq '差込み' -or $nv -ceq 'insert' -or $nv -ceq 'mode')) { $mc = $ci }
            if ($cc -lt 0 -and ($nv -ceq '区分' -or $nv -ceq 'class' -or $nv -ceq '必須/任意')) { $cc = $ci }
        }
        if ($kc -ge 0 -and $mc -ge 0) { $start = $idx; break }
    }
    if ($start -lt 0) { throw (New-ToolError ($source + ': 見出し行（「要素キー」「差し込み」）が見つかりません')) }
    $values = New-Object 'System.Collections.Generic.Dictionary[string,object]'
    for ($idx = $start + 1; $idx -lt $rows.Count; $idx++) {
        $cells = $rows[$idx][1]
        $key = ''
        if ($kc -lt $cells.Length) { $key = $cells[$kc].Trim() }
        if (-not [regex]::IsMatch($key, '^[A-Za-z_][A-Za-z0-9_]*$')) { continue }
        $mode = ''
        if ($mc -lt $cells.Length) { $mode = (Clean $cells[$mc]).Trim() }
        $cls = ''
        if ($cc -ge 0 -and $cc -lt $cells.Length) { $cls = (Clean $cells[$cc]).Trim() }
        $values[$key] = @{ cls = $cls; mode = $mode; where = ($source + ' ' + $rows[$idx][0] + '行目') }
    }
    return ,$values
}
# 設定ファイル（-SettingsFile。.xlsx は「設定」シート、それ以外は CSV）を読む
function Read-SettingsFile([string]$settingsPath) {
    if (-not (Test-Path -LiteralPath $settingsPath -PathType Leaf)) { throw (New-ToolError ('設定ファイルが見つかりません: ' + $settingsPath)) }
    $sext = [System.IO.Path]::GetExtension($settingsPath).ToLowerInvariant()
    $name = [System.IO.Path]::GetFileName($settingsPath)
    if ($sext -ceq '.xlsx' -or $sext -ceq '.xlsm') {
        $sheets = Read-Xlsx $settingsPath
        $sf = Find-Sheet $sheets @($script:Tpl.settings_sheet, 'settings')
        if ($null -eq $sf) { throw (New-ToolError ('「' + $script:Tpl.settings_sheet + '」シートが見つかりません: ' + $settingsPath)) }
        Assert-XlsxSheet $settingsPath $sf[0]
        return ,(Load-SettingsTable $sf[1] $name)
    }
    $tx = Read-TextAuto $settingsPath
    return ,(Load-SettingsTable (Rows-FromCsv (Parse-Csv $tx[0] ',' $name)) $name)
}
# 差し込み要素のファイル（-ElementsFile。.xlsx は「差し込み要素」シート、それ以外は CSV）を読む
function Read-ElementsFile([string]$path) {
    if (-not (Test-Path -LiteralPath $path -PathType Leaf)) { throw (New-ToolError ('差し込み要素のファイルが見つかりません: ' + $path)) }
    $ext = [System.IO.Path]::GetExtension($path).ToLowerInvariant()
    $name = [System.IO.Path]::GetFileName($path)
    if ($ext -ceq '.xlsx' -or $ext -ceq '.xlsm') {
        $sheets = Read-Xlsx $path
        $sf = Find-Sheet $sheets @($script:Tpl.elements_sheet, 'elements', '差込要素')
        if ($null -eq $sf) { throw (New-ToolError ('「' + $script:Tpl.elements_sheet + '」シートが見つかりません: ' + $path)) }
        Assert-XlsxSheet $path $sf[0]
        return ,(Load-ElementsTable $sf[1] $name)
    }
    $tx = Read-TextAuto $path
    return ,(Load-ElementsTable (Rows-FromCsv (Parse-Csv $tx[0] ',' $name)) $name)
}
# 入力ファイル（.xlsx / .csv）と設定・差し込み要素を読み込む。戻り値: @(設定の値, 画面一覧の行, 差し込み要素の値)
function Load-Input([string]$inputPath, [string]$settingsPath, [string]$elementsPath) {
    $ext = [System.IO.Path]::GetExtension($inputPath).ToLowerInvariant()
    $raw = $null
    $rawEl = $null
    $base = [System.IO.Path]::GetFileName($inputPath)
    if ($ext -ceq '.xlsx' -or $ext -ceq '.xlsm') {
        $sheets = Read-Xlsx $inputPath
        $found = Find-Sheet $sheets @($script:Tpl.rows_sheet, '画面', 'screens', 'scrn', '画面定義')
        if ($null -eq $found) {
            foreach ($s in $sheets) {
                try { [void](Load-RowTable $s[1] $s[0]); $found = $s; break } catch [System.InvalidOperationException] { continue }
            }
        }
        if ($null -eq $found) { throw (New-ToolError ('「' + $script:Tpl.rows_sheet + '」シートが見つかりません: ' + $inputPath)) }
        Assert-XlsxSheet $inputPath $found[0]
        $records = Load-RowTable $found[1] ($base + '（' + $found[0] + 'シート）')
        Write-Info ('画面一覧: 「' + $found[0] + '」シート（' + $records.Count + ' 行）')
        if (-not $settingsPath) {
            $sf = Find-Sheet $sheets @($script:Tpl.settings_sheet, 'settings')
            if ($null -ne $sf) {
                Assert-XlsxSheet $inputPath $sf[0]
                $raw = Load-SettingsTable $sf[1] ($base + '（' + $sf[0] + 'シート）')
                Write-Info ('設定: 「' + $sf[0] + '」シート')
            } else {
                Write-Warn ('「' + $script:Tpl.settings_sheet + '」シートが無いため、設定はすべて既定値を使用します')
            }
        }
        if (-not $elementsPath) {
            $ef = Find-Sheet $sheets @($script:Tpl.elements_sheet, 'elements', '差込要素')
            if ($null -ne $ef) {
                Assert-XlsxSheet $inputPath $ef[0]
                $rawEl = Load-ElementsTable $ef[1] ($base + '（' + $ef[0] + 'シート）')
                Write-Info ('差し込み要素: 「' + $ef[0] + '」シート')
            } else {
                Write-Warn ('「' + $script:Tpl.elements_sheet + '」シートが無いため、差し込み要素はすべて既定（区分・差し込み）を使用します')
            }
        }
    } elseif ($ext -ceq '.csv' -or $ext -ceq '.txt') {
        $tx = Read-TextAuto $inputPath
        $records = Load-RowTable (Rows-FromCsv (Parse-Csv $tx[0] ',' $base)) $base
        Write-Info ('画面一覧: CSV（文字コード ' + $tx[1] + '、' + $records.Count + ' 行）')
        $dir = [System.IO.Path]::GetDirectoryName($inputPath)
        $stem = [System.IO.Path]::GetFileNameWithoutExtension($inputPath)
        if (-not $settingsPath) {
            $cand = [System.IO.Path]::Combine($dir, $stem + '_settings.csv')
            if (Test-Path -LiteralPath $cand -PathType Leaf) { $settingsPath = $cand }
            else { Write-Warn ('設定 CSV（' + [System.IO.Path]::GetFileName($cand) + '）が無いため、設定はすべて既定値を使用します') }
        }
        if (-not $elementsPath) {
            $cand = [System.IO.Path]::Combine($dir, $stem + '_elements.csv')
            if (Test-Path -LiteralPath $cand -PathType Leaf) { $elementsPath = $cand }
            else { Write-Warn ('差し込み要素の CSV（' + [System.IO.Path]::GetFileName($cand) + '）が無いため、差し込み要素はすべて既定を使用します') }
        }
    } elseif ($ext -ceq '.xls') {
        throw (New-ToolError ('.xls 形式（Excel 97-2003）には対応していません。Excel で .xlsx 形式で保存し直してください: ' + $inputPath))
    } else {
        throw (New-ToolError ('対応していないファイル形式です（.xlsx / .csv）: ' + $inputPath))
    }
    if ($settingsPath) {
        $raw = Read-SettingsFile $settingsPath
        Write-Info ('設定: ' + $settingsPath)
    }
    if ($elementsPath) {
        $rawEl = Read-ElementsFile $elementsPath
        Write-Info ('差し込み要素: ' + $elementsPath)
    }
    if ($null -eq $raw) { $raw = New-Object 'System.Collections.Generic.Dictionary[string,string]' }
    if ($null -eq $rawEl) { $rawEl = New-Object 'System.Collections.Generic.Dictionary[string,object]' }
    return @($raw, $records, $rawEl)
}

# ----------------------------------------------------------------------------- 設定・差し込み要素の解決
$script:IntRanges = @{
    threads = @(1L, 2147483647L); throughput_per_min = @(1L, 2147483647L); loops = @(-1L, 2147483647L)
    counter_start = @([long]::MinValue, [long]::MaxValue); counter_increment = @([long]::MinValue, [long]::MaxValue)
    random_min = @([long]::MinValue, [long]::MaxValue); random_max = @([long]::MinValue, [long]::MaxValue)
    embedded_parallel = @(1L, 64L); think_time_rate = @(0L, 10000L)
}
# 設定の値を型（数値・真偽・選択肢）ごとに確かめて既定値を補い、ヘッダ・共通変数・クッキーなどを解析する
function Resolve-Settings($raw) {
    $known = New-Object 'System.Collections.Generic.HashSet[string]'
    foreach ($s in $script:Spec.settings) { [void]$known.Add($s.key) }
    $elKeys = New-Object 'System.Collections.Generic.HashSet[string]'
    foreach ($e in $script:Spec.elements) { [void]$elKeys.Add($e.key) }
    $rk = New-Object System.Collections.Generic.List[string]
    foreach ($k in $raw.Keys) { $rk.Add($k) }
    $rk.Sort([System.StringComparer]::Ordinal)
    foreach ($k in $rk) {
        if ($known.Contains($k)) { continue }
        if ($elKeys.Contains($k)) { Write-Warn ('設定: 「' + $k + '」は差し込み要素のキーです。「' + $script:Tpl.elements_sheet + '」シート（CSV は _elements.csv）で指定してください（無視します）') }
        else { Write-Warn ('設定: 不明な設定キー「' + $k + '」は無視します') }
    }
    $cfg = New-Object 'System.Collections.Generic.Dictionary[string,object]'
    foreach ($s in $script:Spec.settings) {
        $k = [string]$s.key
        $t = [string]$s.type
        $def = [string]$s.default
        $v = ''
        if ($raw.ContainsKey($k)) { $v = [string]$raw[$k] }
        if ($v -ceq '') { $v = $def }
        if ($t -ceq 'int') {
            if ($v -cne '' -and -not [regex]::IsMatch($v, '^-?[0-9]+$')) {
                Write-Warn ('設定 ' + $k + ': 「' + $v + '」は数値ではないため既定値「' + $def + '」を使用します')
                $v = $def
            }
            $range = @(0L, 2147483647L)
            if ($script:IntRanges.ContainsKey($k)) { $range = $script:IntRanges[$k] }
            if ($v -cne '' -and -not (Test-IntRange $v $range)) {
                Write-Warn ('設定 ' + $k + ': 「' + $v + '」は ' + $range[0].ToString($script:Inv) + '～' + $range[1].ToString($script:Inv) + ' の範囲ではないため既定値「' + $def + '」を使用します')
                $v = $def
            }
            $cfg[$k] = $v
        } elseif ($t -ceq 'bool') {
            $b = Parse-Bool $v
            if ($null -eq $b) {
                Write-Warn ('設定 ' + $k + ': 「' + $v + '」は true / false ではないため既定値「' + $def + '」を使用します')
                $b = Parse-Bool $def
            }
            $cfg[$k] = [bool]$b
        } elseif ($t -ceq 'enum') {
            $lv = $v.ToLowerInvariant()
            if (-not (@($s.choices) -ccontains $lv)) {
                Write-Warn ('設定 ' + $k + ': 「' + $v + '」は ' + (@($s.choices) -join ' / ') + ' のいずれでもないため既定値「' + $def + '」を使用します')
                $lv = $def
            }
            $cfg[$k] = $lv
        } else {
            $cfg[$k] = $v
        }
    }
    if ([long]$cfg['random_min'] -gt [long]$cfg['random_max']) {
        Write-Warn ('設定 random_min（' + $cfg['random_min'] + '）が random_max（' + $cfg['random_max'] + '）より大きいため、既定値を使用します')
        $cfg['random_min'] = Setting-Default 'random_min'
        $cfg['random_max'] = Setting-Default 'random_max'
    }
    $cfg['_common_headers'] = Parse-Headers $cfg['common_headers'] '設定 common_headers'
    $cfg['_user_vars'] = Parse-PairsStrict $cfg['user_variables'] '設定 user_variables'
    $cfg['_cookies'] = Parse-PairsStrict $cfg['cookies'] '設定 cookies'
    $names = New-Object System.Collections.Generic.List[string]
    foreach ($x in ([string]$cfg['token_names']).Split(',')) { $t = $x.Trim(); if ($t -and -not $names.Contains($t)) { $names.Add($t) } }
    $cfg['_token_names'] = $names
    foreach ($ek in @('jmeter_home', 'java_home', 'heap')) { $cfg[$ek] = Strip-OuterQuotes ([string]$cfg[$ek]) }
    if ($cfg['heap']) {
        $hv = [string]$cfg['heap']
        if ($hv.Contains("`n") -or $hv.Contains("`r") -or -not [regex]::IsMatch($hv, '^([0-9]+[mMgG]|-\S.*)$')) {
            Write-Warn ('設定 heap: 「' + $hv + '」はサイズ（例: 2g）または JVM 引数（例: -Xms2g -Xmx2g）ではないため既定値を使用します')
            $cfg['heap'] = Setting-Default 'heap'
        }
        if ([regex]::IsMatch([string]$cfg['heap'], '^[0-9]+[mMgG]$')) { $cfg['heap'] = '-Xms' + $cfg['heap'] + ' -Xmx' + $cfg['heap'] + ' -XX:MaxMetaspaceSize=256m' }
    }
    if ([string]$cfg['duration'] -cne '' -and [long]$cfg['duration'] -gt 0 -and [string]$cfg['loops'] -cne '-1') {
        Write-Warn ('設定: 実行時間（duration）を指定する場合は、ループ回数（loops）を -1 にしてください（現在: ' + $cfg['loops'] + '）')
    }
    foreach ($rk2 in @('embedded_include', 'embedded_exclude', 'session_login_url')) {
        $rv = [string]$cfg[$rk2]
        if (-not $rv) { continue }
        if ($rk2 -ceq 'session_login_url') { $isPattern = -not (Test-LoginLiteralPath $rv) }
        else { $isPattern = ($rv -cne '*' -and -not $rv.StartsWith('/', $script:Ord)) }
        if ($isPattern) {
            try { [void][regex]::new($rv) } catch { Write-Warn ('設定 ' + $rk2 + ': 「' + $rv + '」は正規表現として正しくない可能性があります（JMeter の実行時にエラーになる場合は直してください）') }
        }
    }
    return ,$cfg
}
# 差し込み要素の区分（必須 / 任意）
function Parse-ElementClass([string]$v) {
    $k = NormalizeKey $v
    if (@('必須', 'required', 'must', 'mandatory', '必') -ccontains $k) { return '必須' }
    if (@('任意', 'optional', 'option', '任') -ccontains $k) { return '任意' }
    return $null
}
# 差し込み要素の区分・差し込みを、既定値と入力（「差し込み要素」シート / _elements.csv）から決める
function Resolve-Elements($raw, [bool]$liveGraphs) {
    if (-not $liveGraphs) {
        Write-Info 'gui_live_graphs=false のため、長時間の GUI 実行でメモリ使用量を抑えるよう統計レポートと応答時間グラフの ON を DISABLE に変更します'
    }
    $known = New-Object 'System.Collections.Generic.HashSet[string]'
    foreach ($e in $script:Spec.elements) { [void]$known.Add($e.key) }
    $rk = New-Object System.Collections.Generic.List[string]
    foreach ($k in $raw.Keys) { $rk.Add($k) }
    $rk.Sort([System.StringComparer]::Ordinal)
    foreach ($k in $rk) { if (-not $known.Contains($k)) { Write-Warn ('差し込み要素: 不明な要素キー「' + $k + '」は無視します（' + $raw[$k].where + '）') } }
    $el = @{}
    foreach ($e in $script:Spec.elements) {
        $k = [string]$e.key
        $cls = [string]$e.cls
        $mode = [string]$e.mode
        $allowed = @($e.values)
        if ($raw.ContainsKey($k)) {
            $r = $raw[$k]
            if ($r.cls) {
                $c = Parse-ElementClass $r.cls
                if ($null -eq $c) { Write-Warn ('差し込み要素 ' + $k + ': 区分「' + $r.cls + '」は 必須 / 任意 のどちらかで記入してください（既定の「' + $cls + '」を使用します）') }
                else { $cls = $c }
            }
            if ($r.mode) {
                $o = Parse-OnOff $r.mode
                if ($null -eq $o) { Write-Warn ('差し込み要素 ' + $k + ': 差し込み「' + $r.mode + '」は ON / OFF / DISABLE のいずれかで記入してください（既定の「' + $mode + '」を使用します）') }
                elseif (-not ($allowed -ccontains $o)) {
                    Write-Warn ('差し込み要素 ' + $k + '（' + $e.name + '）は ' + ($allowed -join ' / ') + ' だけを指定できます（DISABLE で生成すると配下が動かないため OFF として扱います）')
                    $mode = 'OFF'
                } else { $mode = $o }
            }
        }
        if (-not $liveGraphs -and $mode -ceq 'ON' -and $k -in @('aggregate_report', 'response_time_graph')) { $mode = 'DISABLE' }
        $prefix = '[' + $cls + ']'
        $el[$k] = @{ key = $k; name = [string]$e.name; cls = $cls; mode = $mode; prefix = $prefix; on = ($mode -cne 'OFF'); enabled = ($mode -ceq 'ON') }
        if ($cls -ceq '必須' -and $mode -cne 'ON') {
            $impact = [string]$e.impact
            if ($mode -ceq 'OFF') { $what = 'OFF のため生成しません' } else { $what = 'DISABLE のため無効の状態で生成します（GUI で有効にしない限り動作しません）' }
            $msg = '差し込み要素 ' + $k + '（' + $e.name + '）は区分が必須ですが、' + $what
            if ($impact) { $msg += '。影響: ' + $impact }
            Write-Warn $msg
        }
    }
    return $el
}

# ----------------------------------------------------------------------------- 画面一覧の行を確かめる
function Get-StepType([string]$v) {
    $k = NormalizeKey $v
    if (@('', '業務', 'business', 'main', '通常', 'b') -ccontains $k) { return 'business' }
    if (@('ログイン', 'login', 'signin', 'ログオン', 'logon', 'l') -ccontains $k) { return 'login' }
    if (@('ログアウト', 'logout', 'signout', 'ログオフ', 'logoff') -ccontains $k) { return 'logout' }
    return $null
}
function Get-RequestType([string]$v) {
    $k = NormalizeKey $v
    if (@('', '画面', 'page', 'html', 'screen', 'web', 'p') -ccontains $k) { return 'page' }
    if (@('ajax', 'xhr', 'api', 'fetch', 'json', '非同期', 'a') -ccontains $k) { return 'ajax' }
    return $null
}
# 思考時間の列（空欄 / 数値 / 最小-最大）→ @(基本ms, ばらつきms) または $null（既定）
function Get-ThinkSpec([string]$v, [string]$where, $cfg) {
    $t = $v.Trim()
    if ($t -ceq '') { return $null }
    $m = [regex]::Match($t, '^([0-9]{1,9})\s*[-～~]\s*([0-9]{1,9})$')
    if ($m.Success) {
        $a = [long]$m.Groups[1].Value; $b = [long]$m.Groups[2].Value
        if ($b -lt $a) { Write-Warn ($where + ': 思考時間「' + $v + '」は 最小-最大 の順に記入してください（入れ替えて使います）'); $x = $a; $a = $b; $b = $x }
        return @($a, ($b - $a))
    }
    if ([regex]::IsMatch($t, '^[0-9]{1,9}$')) {
        $a = [long]$t
        if ($a -eq 0) { return @(0L, 0L) }
        return @($a, [long]$cfg['think_time_random_ms'])
    }
    Write-Warn ($where + ': 思考時間「' + $v + '」は 3000 / 2000-5000 / 0 の形で記入してください（既定値を使います）')
    return $null
}
# 画面一覧の 1 行を確かめて、JMX の生成に使う形にする。使えない行は $null
function Normalize-Row($rec, [int]$index, $cfg, $el) {
    $where = [string]$rec._row + '行目'
    $no = [string]$rec['no']
    if ($no) { $where += '（No ' + $no + '）' }
    $url = [string]$rec['url']
    if (-not $url) { Write-Warn ($where + ': URL が空のためスキップします'); return $null }
    $enabled = $true
    if ($rec['enabled']) {
        $e = Parse-Bool $rec['enabled']
        if ($null -eq $e) { Write-Warn ($where + ': 有効「' + $rec['enabled'] + '」は Y / N で記入してください（Y として扱います）') }
        else { $enabled = [bool]$e }
    }
    $step = Get-StepType ([string]$rec['step_type'])
    if ($null -eq $step) { Write-Warn ($where + ': 処理区分「' + $rec['step_type'] + '」は ログイン / 業務 / ログアウト のいずれかで記入してください（業務として扱います）'); $step = 'business' }
    $rtype = Get-RequestType ([string]$rec['request_type'])
    if ($null -eq $rtype) { Write-Warn ($where + ': 種別「' + $rec['request_type'] + '」は 画面 / Ajax のどちらかで記入してください（画面として扱います）'); $rtype = 'page' }
    $method = ([string]$rec['method']).ToUpperInvariant()
    if (-not $method) { Write-Warn ($where + ': メソッドが空のため GET として扱います'); $method = 'GET' }
    if (-not ($script:KnownMethods -ccontains $method)) {
        Write-Warn ($where + ': メソッド「' + $method + '」はそのまま設定します（' + ($script:KnownMethods -join ' / ') + ' 以外は動作を確認してください）')
    }
    $full = $url
    if ($url.StartsWith('/', $script:Ord)) {
        if (-not $cfg['base_url']) { Write-Warn ($where + ': URL が「/」で始まっていますが設定 base_url が空のためスキップします'); return $null }
        $full = ([string]$cfg['base_url']).TrimEnd('/') + $url
    }
    $p = Parse-Url $full
    if ($null -eq $p) {
        $p = Parse-Url ('http://' + $full)
        if ($null -eq $p) { Write-Warn ($where + ': URL の形式が正しくないためスキップします: ' + $url); return $null }
        Write-Warn ($where + ': URL にスキーム（http:// / https://）が無いため http として扱います')
        $full = 'http://' + $full
    }
    if ($p.error) { Write-Warn ($where + ': ' + $p.error + '（スキップします）: ' + $url); return $null }
    if ($p.userinfo) {
        Write-Warn ($where + ': URL の認証情報（ユーザー名:パスワード@）は送信されないため取り除きます。Basic 認証は差し込み要素 auth_manager を使ってください')
        $at = $full.IndexOf($p.userinfo + '@', $script:Ord)
        $full = $full.Substring(0, $at) + $full.Substring($at + $p.userinfo.Length + 1)
    }
    $pairs = New-Object System.Collections.Generic.List[object]
    foreach ($x in (Split-Pairs $p.query)) { $pairs.Add(@((Plus-ToSpace $x[0]), (Plus-ToSpace $x[1]))) }
    foreach ($x in (Split-Pairs $rec['query'])) { $pairs.Add($x) }
    $path = Pct-Encode $p.path $script:PathSafe
    $args2 = New-Object System.Collections.Generic.List[object]
    if ($script:QueryInArgs -ccontains $method) { $args2 = Get-RequestArguments $pairs }
    elseif ($pairs.Count -gt 0) { $path += '?' + (Get-QueryString $pairs) }
    $headers = Parse-Headers $rec['headers'] $where
    if ($el['cookie_manager'].on) {
        foreach ($h in $headers) { if (([string]$h[0]).ToLowerInvariant() -ceq 'cookie') { Write-Warn ($where + ': ' + $script:CookieHeaderNote); break } }
    }
    $body = [string]$rec['body']
    if (-not $body.Trim()) { $body = '' }
    $bt = ([string]$rec['body_type']).ToLowerInvariant()
    if (-not $bt) { $bt = 'auto' }
    if (-not (@('auto', 'json', 'form', 'raw', 'xml', 'multipart') -ccontains $bt)) {
        Write-Warn ($where + ': 送信形式「' + $rec['body_type'] + '」は auto / form / multipart / json / xml / raw のいずれかで記入してください（auto として扱います）')
        $bt = 'auto'
    }
    $kind = ''
    if ($body -and ($script:NoBody -ccontains $method)) {
        Write-Warn ($where + ': ' + $method + ' では送信データを使用できないため無視します（画面の入力を送る場合はクエリパラメータ列に書くか、メソッドを POST にしてください）')
        $body = ''
    }
    if ($body) {
        if ($bt -ceq 'auto') {
            $s = $body.TrimStart()
            if ($s.StartsWith('{', $script:Ord) -or $s.StartsWith('[', $script:Ord)) { $kind = 'json' }
            elseif ($s.StartsWith('<', $script:Ord)) { $kind = 'xml' }
            elseif (Is-Form $body) { $kind = 'form' }
            else { $kind = 'raw' }
        } else { $kind = $bt }
    }
    if ($kind -ceq 'form' -or $kind -ceq 'multipart') { $args2 = Get-RequestArguments (Split-Pairs $body) ($kind -ceq 'multipart') }
    # multipart の「名前=@ファイルのパス」（;type=MIME 可）は添付ファイル（HTTPsampler.Files）にする
    $files = New-Object System.Collections.Generic.List[object]
    if ($kind -ceq 'multipart') {
        $kept = New-Object System.Collections.Generic.List[object]
        foreach ($x in $args2) {
            $v = [string]$x[1]
            if ($v.StartsWith('@', $script:Ord) -and $v.Length -gt 1) {
                $fp = $v.Substring(1)
                $mime = ''
                $tm = [regex]::Match($fp, ';\s*type=([^;]+)$')
                if ($tm.Success) { $mime = $tm.Groups[1].Value.Trim(); $fp = $fp.Substring(0, $tm.Index) }
                $fp = $fp.Trim().Trim('"')
                if (-not $mime) { $mime = Get-MimeType $fp }
                $files.Add(@([string]$x[0], $fp, $mime))
            } else { $kept.Add($x) }
        }
        $args2 = $kept
    }
    if ($kind -ceq 'json') { $body = [regex]::Replace($body, '("(?:[^"\\]|\\.)*")|\u3000', { param($m) if ($m.Groups[1].Success) { $m.Value } else { ' ' } }) }
    $hasHeader = { param($name) foreach ($h in $headers) { if (([string]$h[0]).ToLowerInvariant() -ceq $name.ToLowerInvariant()) { return $true } }; return $false }
    $ctype = ''
    if ($kind -ceq 'json') { $ctype = 'application/json' } elseif ($kind -ceq 'xml') { $ctype = 'application/xml' }
    if ($ctype -and -not (& $hasHeader 'Content-Type')) {
        $inCommon = $false
        foreach ($h in $cfg['_common_headers']) { if (([string]$h[0]).ToLowerInvariant() -ceq 'content-type') { $inCommon = $true } }
        if (-not $inCommon) { $headers.Add(@('Content-Type', $ctype)) }
    }
    if ($rtype -ceq 'ajax') {
        if (-not (& $hasHeader 'X-Requested-With')) { $headers.Add(@('X-Requested-With', 'XMLHttpRequest')) }
        if (-not (& $hasHeader 'Accept')) { $headers.Add(@('Accept', $script:AjaxAccept)) }
        $th = [string]$cfg['token_header_name']
        if ($th -and $el['token_carry'].on -and (@('POST', 'PUT', 'PATCH', 'DELETE') -ccontains $method) -and -not (& $hasHeader $th)) { $headers.Add(@($th, '${CSRF_TOKEN}')) }
    }
    $embedded = $false
    if ($el['embedded_resources'].on) {
        if ($rec['embedded']) {
            $eb = Parse-Bool $rec['embedded']
            if ($null -eq $eb) { Write-Warn ($where + ': 埋め込みリソース「' + $rec['embedded'] + '」は Y / N で記入してください（空欄として扱います）'); $embedded = ($rtype -ceq 'page') }
            else { $embedded = [bool]$eb }
        } else { $embedded = ($rtype -ceq 'page') }
    } elseif ($rec['embedded'] -and (Parse-Bool $rec['embedded'])) {
        Write-Warn ($where + ': 埋め込みリソースが Y ですが、差し込み要素 embedded_resources が OFF のため取得しません')
    }
    $maxMs = Parse-Num $rec['max_time_ms'] '応答時間上限' $where
    $statuses = New-Object System.Collections.Generic.List[string]
    foreach ($c in [regex]::Split([string]$rec['expected_status'], '[,\s/]+')) {
        if (-not $c) { continue }
        if ([regex]::IsMatch($c, '^[1-5][0-9][0-9]$')) { if (-not $statuses.Contains($c)) { $statuses.Add($c) } }
        else { Write-Warn ($where + ': 期待ステータス「' + $c + '」は 3 桁の数字で記入してください（無視します）') }
    }
    $texts = New-Object System.Collections.Generic.List[string]
    foreach ($x in (NormNl $rec['expected_text']).Split([char]10)) { if ($x.Trim()) { $texts.Add($x) } }
    $errTexts = Split-CustomErrorTexts ([string]$rec['error_text'])
    $name = ([regex]::Replace([string]$rec['name'], '\s+', ' ')).Trim()
    if (-not $name) { $name = $method + ' ' + $p.path }
    $rawBody = ''
    if ($kind -ceq 'json' -or $kind -ceq 'xml' -or $kind -ceq 'raw') { $rawBody = $body }
    $css = New-Object System.Collections.Generic.List[object]
    foreach ($x in (Parse-Assign $rec['css_extract'] $where 'CSS抽出')) {
        $expr = [string]$x[1]
        $attr = ''
        $am = [regex]::Match($expr, '^(.*\S)\s*@([A-Za-z_:][-A-Za-z0-9_:.]*)$')
        if ($am.Success) { $expr = $am.Groups[1].Value; $attr = $am.Groups[2].Value }
        $css.Add(@($x[0], $expr, $attr))
    }
    return @{
        row = $rec._row; no = $no; where = $where; enabled = $enabled; step = $step; type = $rtype
        screen_id = ([regex]::Replace([string]$rec['screen_id'], '\s+', ' ')).Trim()
        screen_name = ([regex]::Replace([string]$rec['screen_name'], '\s+', ' ')).Trim()
        action = ([regex]::Replace([string]$rec['action'], '\s+', ' ')).Trim()
        name = $name; method = $method; url = $full; scheme = $p.scheme; host = $p.host; port = $p.port; path = $path; rawpath = $p.path
        args = $args2; files = $files; body = $rawBody; kind = $kind; headers = $headers; embedded = $embedded
        think = (Get-ThinkSpec ([string]$rec['think_ms']) $where $cfg)
        max_ms = $maxMs; statuses = $statuses; texts = $texts; error_texts = $errTexts
        regex = (Parse-Assign $rec['regex_extract'] $where '正規表現抽出'); css = $css; json = (Parse-Assign $rec['json_extract'] $where 'JSON抽出')
        pre = [string]$rec['pre_script']; post = [string]$rec['post_script']; comment = [string]$rec['comment']
        hostref = $null; id = ''; label = ''
    }
}
# ラベルに使う文字列（改行・タブ・連続した空白を 1 つの空白にする）
function Get-LabelPart([string]$s) { return ([regex]::Replace($s, '\s+', ' ')).Trim() }
# 画面一覧の行を画面操作（トランザクション）にまとめる。画面ID・画面名・操作が同じ連続した行が 1 つの画面操作
function Group-Rows($rows, $cfg, $el) {
    $groups = New-Object System.Collections.Generic.List[object]
    $cur = $null
    foreach ($r in $rows) {
        $key = $r.screen_id + [char]1 + $r.screen_name + [char]1 + $r.action
        $hasKey = [bool]($r.screen_id -or $r.screen_name -or $r.action)
        if ($null -ne $cur -and $hasKey -and $cur.key -ceq $key) {
            $cur.rows.Add($r)
            if ($r.step -cne $cur.step) { Write-Warn ($r.where + ': 同じ画面操作（' + $cur.label + '）の中で処理区分が違います（最初の行の「' + $script:StepLabels[$cur.step] + '」として扱います）') }
            continue
        }
        $gid = 'S' + ($groups.Count + 1).ToString('00', $script:Inv)
        $parts = New-Object System.Collections.Generic.List[string]
        $parts.Add($gid)
        foreach ($x in @($r.screen_id, $r.screen_name, $r.action)) { if ($x) { $parts.Add((Get-LabelPart $x)) } }
        if ($parts.Count -eq 1) { $parts.Add($r.name) }
        $cur = @{ gid = $gid; key = $key; label = ($parts.ToArray() -join '_'); rows = (New-Object System.Collections.Generic.List[object]); step = $r.step }
        $cur.rows.Add($r)
        $groups.Add($cur)
    }
    foreach ($g in $groups) {
        $k = 1
        $think = $null
        $anyOn = $false
        foreach ($r in $g.rows) {
            $r.id = $g.gid + '-' + $k
            $r.label = $r.id + '_' + $r.name
            if ($null -ne $r.think) { $think = $r.think }
            if ($r.enabled) { $anyOn = $true }
            $k++
        }
        if ($null -eq $think) { $think = @([long]$cfg['think_time_ms'], [long]$cfg['think_time_random_ms']) }
        $g.think = $think
        $g.enabled = $anyOn
        $desc = New-Object System.Collections.Generic.List[string]
        foreach ($x in @($g.rows[0].screen_id, $g.rows[0].screen_name, $g.rows[0].action)) { if ($x) { $desc.Add($x) } }
        if ($desc.Count -eq 0) { $desc.Add($g.rows[0].name) }
        $g.desc = ($desc.ToArray() -join ' / ')
        $rowsText = New-Object System.Collections.Generic.List[string]
        foreach ($r in $g.rows) { $rowsText.Add([string]$r.row) }
        $g.rows_text = ($rowsText.ToArray() -join '・') + ' 行目'
    }
    return ,$groups
}

# ----------------------------------------------------------------------------- JMX を作る（画面テスト）
# 要素名のひな形 → 名前（@@P@@ は差し込み要素の区分 [必須] / [任意]）
function Nm([string]$key, [string]$elKey, $el, $values = $null) {
    $t = [string]$script:N.$key
    $v = @{}
    if ($null -ne $values) { foreach ($k in $values.Keys) { $v[$k] = $values[$k] } }
    if ($elKey) { $v['P'] = $el[$elKey].prefix } else { $v['P'] = '[任意]' }
    return (Fill $t $v)
}
function Cm([string]$key, [string]$elKey, $el, $values = $null) {
    $t = [string]$script:CM.$key
    $v = @{}
    if ($null -ne $values) { foreach ($k in $values.Keys) { $v[$k] = $values[$k] } }
    if ($elKey) { $v['P'] = $el[$elKey].prefix } else { $v['P'] = '[任意]' }
    return (Fill $t $v)
}
# リスナーの保存項目（$detail = リクエスト・レスポンスの内容も保存 / $subresults = リダイレクト・埋め込みリソースの行も保存）
function Save-Config([bool]$detail, [bool]$subresults) {
    $fields = @(@('time', $true), @('latency', $true), @('timestamp', $true), @('success', $true), @('label', $true),
        @('code', $true), @('message', $true), @('threadName', $true), @('dataType', $true), @('encoding', $detail),
        @('assertions', $true), @('subresults', $subresults), @('responseData', $detail), @('samplerData', $detail),
        @('xml', $detail), @('fieldNames', $true), @('responseHeaders', $detail), @('requestHeaders', $detail),
        @('responseDataOnError', $false), @('saveAssertionResultsFailureMessage', $true),
        @('assertionsResultsToSave', '0'), @('bytes', $true), @('sentBytes', $true), @('url', $true),
        @('threadCounts', $true), @('idleTime', $true), @('connectTime', $true))
    $kids = New-Object System.Collections.Generic.List[object]
    foreach ($f in $fields) {
        $v = $f[1]
        if ($v -is [string]) { $t = $v } elseif ($v) { $t = 'true' } else { $t = 'false' }
        $kids.Add((XEl $f[0] $null $null $t))
    }
    return (XEl 'objProp' $null @((XEl 'name' $null $null 'saveConfig'), (XEl 'value' @(, @('class', 'SampleSaveConfiguration')) $kids $null)) $null)
}
function Collector([string]$gui, [string]$name, [bool]$enabled, [string]$filename, [string]$comment, [bool]$errorsOnly = $false, [bool]$detail = $false, [bool]$subresults = $true) {
    return (JObj 'ResultCollector' $gui 'ResultCollector' $name $enabled @((PBool 'ResultCollector.error_logging' $errorsOnly), (Save-Config $detail $subresults), (PStr 'filename' $filename)) $comment)
}
function Udv-Arg([string]$name, [string]$value, [string]$desc) {
    return (PElem $name 'Argument' @((PStr 'Argument.name' $name), (PStr 'Argument.value' $value), (PStr 'Argument.desc' $desc), (PStr 'Argument.metadata' '=')) $null)
}
# 埋め込みリソースの取得対象の URL の正規表現（設定 embedded_include。空欄 = 接続先と同じホスト）
function Get-EmbeddedInclude($cfg, $hosts) {
    $v = [string]$cfg['embedded_include']
    if ($v -ceq '*') { return '' }
    if ($v) { return $v }
    if ($hosts.Count -eq 0) { return '' }
    # ホストの値は JMeter の __escapeOroRegexpChars で正規表現のメタ文字（. や [ ] など）を逃がす。
    # JMeter 5.6.3 の既定の正規表現エンジン（jmeter.regex.engine=oro）は \Q...\E を解釈しないため使わない。
    # 逃がした結果（例: app\.example\.com）は Java の正規表現（jmeter.regex.engine=java）でも同じ意味になる。
    $names = New-Object System.Collections.Generic.List[string]
    foreach ($h in $hosts) { $names.Add('${__escapeOroRegexpChars(${' + $h.hv + '})}') }
    if ($names.Count -eq 1) { return 'https?://' + $names[0] + '(:[0-9]+)?(/.*)?' }
    return 'https?://(' + ($names.ToArray() -join '|') + ')(:[0-9]+)?(/.*)?'
}
# 期待ステータス・画面検証・エラー文字列・応答時間の検証
function Add-Assertions($kids, $r, $el) {
    if (-not $el['screen_assertion'].on) { return }
    $en = $el['screen_assertion'].enabled
    $ids = @{ ID = $r.id }
    if ($r.statuses.Count -gt 0) {
        $codes = $r.statuses.ToArray()
        $ignore = $false
        foreach ($c in $codes) { if ([int]$c -ge 400) { $ignore = $true } }
        $strs = New-Object System.Collections.Generic.List[object]
        foreach ($c in $codes) { $strs.Add((PStr ([string](JavaHash $c)) $c)) }
        $tt = 8
        if ($codes.Length -gt 1) { $tt = 40 }
        $cmt = Cm 'req_status' 'screen_assertion' $el @{ CODES = ($codes -join ' / ') }
        if ($ignore) { $cmt += $script:CM.req_status_ignore }
        $kids.Add((JNode (JObj 'ResponseAssertion' 'AssertionGui' 'ResponseAssertion' (Nm 'req_status' 'screen_assertion' $el @{ ID = $r.id; CODES = ($codes -join ',') }) $en @(
                        (PColl 'Asserion.test_strings' $strs), (PStr 'Assertion.custom_message' ''), (PStr 'Assertion.test_field' 'Assertion.response_code'),
                        (PBool 'Assertion.assume_success' $ignore), (PInt 'Assertion.test_type' $tt)) $cmt) $null))
    }
    if ($r.texts.Count -gt 0) {
        $strs = New-Object System.Collections.Generic.List[object]
        foreach ($t in $r.texts) { $strs.Add((PStr ([string](JavaHash $t)) $t)) }
        $kids.Add((JNode (JObj 'ResponseAssertion' 'AssertionGui' 'ResponseAssertion' (Nm 'req_text' 'screen_assertion' $el $ids) $en @(
                        (PColl 'Asserion.test_strings' $strs), (PStr 'Assertion.custom_message' ''), (PStr 'Assertion.test_field' 'Assertion.response_data'),
                        (PBool 'Assertion.assume_success' $false), (PInt 'Assertion.test_type' 16)) (Cm 'req_text' 'screen_assertion' $el)) $null))
    }
    if ($r.error_texts.Count -gt 0) {
        $strs = New-Object System.Collections.Generic.List[object]
        foreach ($t in $r.error_texts) { $strs.Add((PStr ([string](JavaHash $t)) $t)) }
        $kids.Add((JNode (JObj 'ResponseAssertion' 'AssertionGui' 'ResponseAssertion' (Nm 'req_error' 'screen_assertion' $el $ids) $en @(
                        (PColl 'Asserion.test_strings' $strs), (PStr 'Assertion.custom_message' ''), (PStr 'Assertion.test_field' 'Assertion.response_data'),
                        (PBool 'Assertion.assume_success' $false), (PInt 'Assertion.test_type' 20)) (Cm 'req_error' 'screen_assertion' $el @{ TEXTS = ($r.error_texts.ToArray() -join ', ') })) $null))
    }
    if ($r.max_ms -gt 0) {
        $ms = [string]$r.max_ms
        $kids.Add((JNode (JObj 'DurationAssertion' 'DurationAssertionGui' 'DurationAssertion' (Nm 'req_duration' 'screen_assertion' $el @{ ID = $r.id; MS = $ms }) $en @(
                        , (PStr 'DurationAssertion.duration' $ms)) (Cm 'req_duration' 'screen_assertion' $el @{ MS = $ms })) $null))
    }
}
# 1 リクエストの HTTP Request と配下の要素（ヘッダ・前処理・抽出・後処理・検証）
# 添付ファイルの拡張子 → MIME タイプ（multipart の送信）
function Get-MimeType([string]$path) {
    $ext = [System.IO.Path]::GetExtension($path).TrimStart('.').ToLowerInvariant()
    $map = @{ 'pdf' = 'application/pdf'; 'png' = 'image/png'; 'jpg' = 'image/jpeg'; 'jpeg' = 'image/jpeg'; 'gif' = 'image/gif'; 'bmp' = 'image/bmp'
        'webp' = 'image/webp'; 'svg' = 'image/svg+xml'; 'txt' = 'text/plain'; 'csv' = 'text/csv'; 'tsv' = 'text/tab-separated-values'; 'xml' = 'application/xml'
        'json' = 'application/json'; 'zip' = 'application/zip'; 'xls' = 'application/vnd.ms-excel'; 'doc' = 'application/msword'
        'xlsx' = 'application/vnd.openxmlformats-officedocument.spreadsheetml.sheet'; 'docx' = 'application/vnd.openxmlformats-officedocument.wordprocessingml.document'
        'pptx' = 'application/vnd.openxmlformats-officedocument.presentationml.presentation' }
    if ($map.ContainsKey($ext)) { return $map[$ext] }
    return 'application/octet-stream'
}
function Request-Node($r, $cfg, $el, $ctx) {
    $h = $r.hostref
    $props = New-Object System.Collections.Generic.List[object]
    if ($r.body) {
        $props.Add((PBool 'HTTPSampler.postBodyRaw' $true))
        $props.Add((PElem 'HTTPsampler.Arguments' 'Arguments' @(, (PColl 'Arguments.arguments' @(, (PElem '' 'HTTPArgument' @((PBool 'HTTPArgument.always_encode' $false), (PStr 'Argument.value' $r.body), (PStr 'Argument.metadata' '=')) $null)))) $null))
    } else {
        $items = New-Object System.Collections.Generic.List[object]
        foreach ($x in $r.args) {
            $items.Add((PElem $x[0] 'HTTPArgument' @((PBool 'HTTPArgument.always_encode' $x[2]), (PStr 'Argument.value' $x[1]), (PStr 'Argument.metadata' '='),
                        (PBool 'HTTPArgument.use_equals' $true), (PStr 'Argument.name' $x[0])) $null))
        }
        $props.Add((PElem 'HTTPsampler.Arguments' 'Arguments' @(, (PColl 'Arguments.arguments' $items)) @(@('guiclass', 'HTTPArgumentsPanel'), @('testclass', 'Arguments'), @('testname', 'User Defined Variables'), @('enabled', 'true'))))
    }
    if ($r.files -and $r.files.Count -gt 0) {
        # 添付ファイル。相対パスは JMeter が JMX のフォルダから解決する
        $fitems = New-Object System.Collections.Generic.List[object]
        foreach ($f in $r.files) { $fitems.Add((PElem ([string]$f[1]) 'HTTPFileArg' @((PStr 'File.mimetype' ([string]$f[2])), (PStr 'File.path' ([string]$f[1])), (PStr 'File.paramname' ([string]$f[0]))) $null)) }
        $props.Add((PElem 'HTTPsampler.Files' 'HTTPFileArgs' @(, (PColl 'HTTPFileArgs.files' $fitems)) $null))
    }
    if ($null -ne $h) { $dom = '${' + $h.hv + '}'; $prt = '${' + $h.portv + '}'; $pro = '${' + $h.pv + '}' }
    else { $dom = $r.host; $prt = $r.port; $pro = $r.scheme }
    foreach ($x in @((PStr 'HTTPSampler.domain' $dom), (PStr 'HTTPSampler.port' $prt), (PStr 'HTTPSampler.protocol' $pro),
            (PStr 'HTTPSampler.contentEncoding' $cfg['content_encoding']), (PStr 'HTTPSampler.path' $r.path), (PStr 'HTTPSampler.method' $r.method),
            (PBool 'HTTPSampler.follow_redirects' $cfg['follow_redirects']), (PBool 'HTTPSampler.auto_redirects' $false),
            (PBool 'HTTPSampler.use_keepalive' $cfg['keep_alive']), (PBool 'HTTPSampler.DO_MULTIPART_POST' ($r.kind -ceq 'multipart')))) { $props.Add($x) }
    if ($r.embedded) {
        $props.Add((PBool 'HTTPSampler.image_parser' $true))
        $props.Add((PBool 'HTTPSampler.concurrentDwn' $true))
        $props.Add((PStr 'HTTPSampler.concurrentPool' ([string]$cfg['embedded_parallel'])))
        $props.Add((PStr 'HTTPSampler.embedded_url_re' $ctx.embedded_include))
        $props.Add((PStr 'HTTPSampler.embedded_url_exclude_re' ([string]$cfg['embedded_exclude'])))
    } else {
        $props.Add((PStr 'HTTPSampler.embedded_url_re' ''))
    }
    $props.Add((PStr 'HTTPSampler.connect_timeout' ''))
    $props.Add((PStr 'HTTPSampler.response_timeout' ''))
    $noText = ''
    if ($r.no) { $noText = '・No ' + $r.no }
    $comment = Fill $script:CM.sampler @{ ID = $r.id; METHOD = $r.method; URL = $r.url; ROW = [string]$r.row; NO = $noText; STEP = $script:StepLabels[$r.step]; TYPE = $script:TypeLabels[$r.type] }
    if ($r.comment) { $comment += "`n" + $r.comment }
    $kids = New-Object System.Collections.Generic.List[object]
    $ids = @{ ID = $r.id }
    if ($r.headers.Count -gt 0) { $kids.Add((JNode (Header-Manager (Nm 'req_headers' '' $el $ids) $r.headers $script:CM.req_headers) $null)) }
    if ($r.pre) { $kids.Add((JNode (Jsr223 'JSR223PreProcessor' (Nm 'req_pre' '' $el $ids) $true '' $r.pre $script:CM.req_pre) $null)) }
    foreach ($x in $r.regex) {
        $template = '$0$'
        if ([regex]::IsMatch([string]$x[1], '(?<!\\)\((?!\?)')) { $template = '$1$' }
        $kids.Add((JNode (JObj 'RegexExtractor' 'RegexExtractorGui' 'RegexExtractor' (Nm 'req_regex' '' $el @{ ID = $r.id; VAR = $x[0] }) $true @(
                        (PStr 'RegexExtractor.useHeaders' 'false'), (PStr 'RegexExtractor.refname' $x[0]), (PStr 'RegexExtractor.regex' $x[1]),
                        (PStr 'RegexExtractor.template' $template), (PStr 'RegexExtractor.default' 'NOT_FOUND'),
                        (PBool 'RegexExtractor.default_empty_value' $false), (PStr 'RegexExtractor.match_number' '1')) (Fill $script:CM.req_regex @{ VAR = $x[0] })) $null))
    }
    foreach ($x in $r.css) {
        $shown = [string]$x[1]
        if ($x[2]) { $shown += ' の属性 ' + $x[2] } else { $shown += ' の文字列' }
        $kids.Add((JNode (JObj 'HtmlExtractor' 'HtmlExtractorGui' 'HtmlExtractor' (Nm 'req_css' '' $el @{ ID = $r.id; VAR = $x[0] }) $true @(
                        (PStr 'HtmlExtractor.refname' $x[0]), (PStr 'HtmlExtractor.expr' $x[1]), (PStr 'HtmlExtractor.attribute' $x[2]),
                        (PStr 'HtmlExtractor.default' 'NOT_FOUND'), (PBool 'HtmlExtractor.default_empty_value' $false), (PStr 'HtmlExtractor.match_number' '1'),
                        (PStr 'HtmlExtractor.extractor_impl' 'JSOUP')) (Fill $script:CM.req_css @{ VAR = $x[0]; EXPR = $shown })) $null))
    }
    foreach ($x in $r.json) {
        $kids.Add((JNode (JObj 'JSONPostProcessor' 'JSONPostProcessorGui' 'JSONPostProcessor' (Nm 'req_json' '' $el @{ ID = $r.id; VAR = $x[0] }) $true @(
                        (PStr 'JSONPostProcessor.referenceNames' $x[0]), (PStr 'JSONPostProcessor.jsonPathExprs' $x[1]),
                        (PStr 'JSONPostProcessor.match_numbers' '1'), (PStr 'JSONPostProcessor.defaultValues' 'NOT_FOUND')) (Fill $script:CM.req_json @{ VAR = $x[0]; PATH = $x[1] })) $null))
    }
    if ($r.post) { $kids.Add((JNode (Jsr223 'JSR223PostProcessor' (Nm 'req_post' '' $el $ids) $true '' $r.post $script:CM.req_post) $null)) }
    Add-Assertions $kids $r $el
    if ($r.ContainsKey('judge') -and $r.judge) {
        $act = [string]$cfg['login_failure_action']
        $kids.Add((JNode (Jsr223 'JSR223Assertion' (Nm 'login_judge' 'login_control' $el @{ ID = $r.id }) $el['login_control'].enabled ($act + '|' + $r.judge + '|' + $cfg['on_sample_error']) $script:SC.login_judge (Cm 'login_judge' 'login_control' $el @{ ACTION = $act })) $null))
    }
    return (JNode (JObj 'HTTPSamplerProxy' 'HttpTestSampleGui' 'HTTPSamplerProxy' $r.label ([bool]$r.enabled) $props $comment) $kids)
}
# 思考時間の表示（例: 3000～5000ms・2000ms）
function Get-ThinkText($think) {
    $a = [long]$think[0]; $b = [long]$think[1]
    if ($b -le 0) { return ([string]$a + 'ms') }
    return ([string]$a + '～' + [string]($a + $b) + 'ms')
}
# 画面操作 1 つ分のノード（Transaction Controller + 思考時間）
function Group-Nodes($g, $cfg, $el, $ctx) {
    $out = New-Object System.Collections.Generic.List[object]
    $reqs = New-Object System.Collections.Generic.List[object]
    foreach ($r in $g.rows) { $reqs.Add((Request-Node $r $cfg $el $ctx)) }
    if ($el['transaction'].on) {
        $cmt = Fill $script:CM.tx @{ ID = $g.gid; DESC = $g.desc; ROWS = $g.rows_text }
        $out.Add((JNode (JObj 'TransactionController' 'TransactionControllerGui' 'TransactionController' $g.label ([bool]$g.enabled) @(
                            (PBool 'TransactionController.parent' $false), (PBool 'TransactionController.includeTimers' $false)) $cmt) $reqs))
    } else {
        foreach ($x in $reqs) { $out.Add($x) }
    }
    if ($el['think_time'].on -and ([long]$g.think[0] -gt 0 -or [long]$g.think[1] -gt 0)) {
        $text = Get-ThinkText $g.think
        $en = $el['think_time'].enabled -and [bool]$g.enabled
        $rate = '${THINK_TIME_RATE}'
        $timer = JObj 'UniformRandomTimer' 'UniformRandomTimerGui' 'UniformRandomTimer' (Nm 'think_timer' 'think_time' $el @{ ID = $g.gid; TEXT = $text }) $true @(
            (PStr 'ConstantTimer.delay' ('${__jexl3(' + [string]$g.think[0] + '*' + $rate + '/100)}')),
            (PStr 'RandomTimer.range' ('${__jexl3(' + [string]$g.think[1] + '*' + $rate + '/100)}'))) ''
        $out.Add((JNode (JObj 'TestAction' 'TestActionGui' 'TestAction' (Nm 'think' 'think_time' $el @{ ID = $g.gid; TEXT = $text }) $en @(
                            (PInt 'ActionProcessor.action' 1), (PInt 'ActionProcessor.target' 0), (PStr 'ActionProcessor.duration' '0')) (Cm 'think' 'think_time' $el @{ ID = $g.gid; TEXT = $text })) @(, (JNode $timer $null))))
    }
    return ,$out
}
# session_login_url がパス（完全一致）として扱える値か。「/」で始まり、正規表現の記号 \ * ( ) [ ] { } | ^ $ を含まず、
# ? はクエリの区切りとして 1 回まで。ドット・+・日本語はパスの文字として残す（/login.html を部分一致の正規表現にしない）。
function Test-LoginLiteralPath([string]$v) {
    return [regex]::IsMatch($v, '^/[^\\*?()\[\]{}|^$]*(\?[^\\*?()\[\]{}|^$]*)?$')
}
# JSR223 のパラメータ欄の 1 項目を逃がす: \ → \\、| → \|（session_check が区切り 5 個まで読み戻す）
function Escape-ParamField([string]$s) {
    $sb = New-Object System.Text.StringBuilder
    foreach ($ch in $s.ToCharArray()) {
        if ($ch -eq [char]'\' -or $ch -eq [char]'|') { [void]$sb.Append([char]'\') }
        [void]$sb.Append($ch)
    }
    return $sb.ToString()
}
# ログイン画面のパス（セッション切れ検出に使う）: 設定 session_login_url → 処理区分「ログイン」の最初の GET の行のパス
#  パスとして扱える値（Test-LoginLiteralPath）は ? より前をパスの完全一致に、それ以外の値は全体を URL に対する正規表現にする。
function Get-LoginSpec($cfg, $rows) {
    $v = [string]$cfg['session_login_url']
    if ($v -and (Test-LoginLiteralPath $v)) { return @($v.Split([char]'?')[0], '', $v) }
    if ($v) { return @('', $v, $v) }
    foreach ($r in $rows) {
        if ($r.step -ceq 'login' -and $r.method -ceq 'GET' -and $r.type -ceq 'page') { return @([string]$r.rawpath, '', ([string]$r.rawpath + '（処理区分「ログイン」の最初の GET の行）')) }
    }
    return @('', '', '')
}
# JMX を作る。戻り値: @(JMX の文字列, 接続先の一覧)
function Build-ScrnJmx($cfg, $rows, $groups, $el, $ctx) {
    $hosts = Assign-Hosts $cfg $rows
    $ctx.embedded_include = Get-EmbeddedInclude $cfg $hosts
    $scheduler = ([string]$cfg['duration'] -cne '') -and ([long]$cfg['duration'] -gt 0)
    $hasLogin = $false
    foreach ($g in $groups) { if ($g.step -ceq 'login') { $hasLogin = $true } }
    $once = $hasLogin -and ([string]$cfg['login_mode'] -ceq 'once') -and $el['login_control'].on
    $clear = [string]$cfg['cookie_clear_each_iteration']
    if ($clear -ceq 'auto') { $clearB = -not $once } else { $clearB = ($clear -ceq 'true') }
    $top = New-Object System.Collections.Generic.List[object]
    # ---- 共通変数
    $args2 = New-Object System.Collections.Generic.List[object]
    foreach ($h in $hosts) {
        $args2.Add((Udv-Arg $h.pv (PFun $h.pv $h.scheme) (Fill $script:CM.udv_protocol @{ VAR = $h.pv })))
        $args2.Add((Udv-Arg $h.hv (PFun $h.hv $h.host) (Fill $script:CM.udv_host @{ VAR = $h.hv })))
        $args2.Add((Udv-Arg $h.portv (PFun $h.portv $h.port) (Fill $script:CM.udv_port @{ VAR = $h.portv })))
    }
    $args2.Add((Udv-Arg 'THREADS' (PFun 'THREADS' $cfg['threads']) $script:CM.udv_threads))
    $args2.Add((Udv-Arg 'RAMP_UP' (PFun 'RAMP_UP' $cfg['ramp_up']) $script:CM.udv_rampup))
    $args2.Add((Udv-Arg 'LOOPS' (PFun 'LOOPS' $cfg['loops']) $script:CM.udv_loops))
    if ($scheduler) { $args2.Add((Udv-Arg 'DURATION' (PFun 'DURATION' $cfg['duration']) $script:CM.udv_duration)) }
    if ($el['think_time'].on) { $args2.Add((Udv-Arg 'THINK_TIME_RATE' (PFun 'THINK_TIME_RATE' $cfg['think_time_rate']) $script:CM.udv_think)) }
    $args2.Add((Udv-Arg 'RESULT_DIR' (PFun 'RESULT_DIR' $cfg['result_dir']) $script:CM.udv_result))
    $args2.Add((Udv-Arg 'RUN_ID' ($ctx.jmx_stem + '_${__time(yyyyMMdd_HHmmss,)}') $script:CM.udv_runid))
    if ($el['token_carry'].on) { $args2.Add((Udv-Arg 'CSRF_TOKEN' '' $script:CM.udv_csrf)) }
    if ($el['auth_manager'].on) {
        $args2.Add((Udv-Arg 'AUTH_USER' (PFun 'AUTH_USER' $cfg['auth_user']) (Fill $script:CM.udv_user @{ VAR = 'AUTH_USER' })))
        $args2.Add((Udv-Arg 'AUTH_PASSWORD' (PFun 'AUTH_PASSWORD' $cfg['auth_password']) (Fill $script:CM.udv_user @{ VAR = 'AUTH_PASSWORD' })))
    }
    foreach ($uv in $cfg['_user_vars']) {
        $v = $uv[1]
        if (-not [regex]::IsMatch($v, '[${}()]')) { $v = PFun $uv[0] $uv[1] }
        $args2.Add((Udv-Arg $uv[0] $v (Fill $script:CM.udv_user @{ VAR = $uv[0] })))
    }
    $top.Add((JNode (JObj 'Arguments' 'ArgumentsPanel' 'Arguments' $script:N.udv $true @(, (PColl 'Arguments.arguments' $args2)) $script:CM.udv) $null))
    # ---- HTTP リクエスト初期値・ブラウザ共通ヘッダ・クッキー・キャッシュ・認証
    if ($el['http_defaults'].on) {
        $top.Add((JNode (JObj 'ConfigTestElement' 'HttpDefaultsGui' 'ConfigTestElement' (Nm 'http_defaults' 'http_defaults' $el) $el['http_defaults'].enabled @(
                        (PElem 'HTTPsampler.Arguments' 'Arguments' @(, (PColl 'Arguments.arguments' @())) @(@('guiclass', 'HTTPArgumentsPanel'), @('testclass', 'Arguments'), @('testname', 'User Defined Variables'), @('enabled', 'true'))),
                        (PStr 'HTTPSampler.domain' ''), (PStr 'HTTPSampler.port' ''), (PStr 'HTTPSampler.protocol' ''),
                        (PStr 'HTTPSampler.contentEncoding' $cfg['content_encoding']), (PStr 'HTTPSampler.path' ''),
                        (PStr 'HTTPSampler.implementation' 'HttpClient4'), (PStr 'HTTPSampler.concurrentPool' ([string]$cfg['embedded_parallel'])),
                        (PStr 'HTTPSampler.connect_timeout' (PFun 'CONNECT_TIMEOUT' $cfg['connect_timeout'])),
                        (PStr 'HTTPSampler.response_timeout' (PFun 'RESPONSE_TIMEOUT' $cfg['response_timeout']))) (Cm 'http_defaults' 'http_defaults' $el)) $null))
    }
    $common = $cfg['_common_headers']
    if ($el['browser_headers'].on) {
        $hdrs = New-Object System.Collections.Generic.List[object]
        foreach ($pair in @(@('User-Agent', [string]$cfg['user_agent']), @('Accept', $script:BrowserAccept), @('Accept-Language', [string]$cfg['accept_language']), @('Accept-Encoding', 'gzip, deflate'))) {
            $over = $false
            foreach ($c in $common) { if (([string]$c[0]).ToLowerInvariant() -ceq $pair[0].ToLowerInvariant()) { $over = $true } }
            if (-not $over -and $pair[1]) { $hdrs.Add($pair) }
        }
        foreach ($c in $common) { $hdrs.Add($c) }
        $hm = Header-Manager (Nm 'browser_headers' 'browser_headers' $el) $hdrs (Cm 'browser_headers' 'browser_headers' $el)
        $hm.attrs[3][1] = $(if ($el['browser_headers'].enabled) { 'true' } else { 'false' })
        $top.Add((JNode $hm $null))
    } elseif ($common.Count -gt 0) {
        Write-Warn '差し込み要素 browser_headers が OFF のため、設定 common_headers のヘッダだけを共通ヘッダとして生成します'
        $top.Add((JNode (Header-Manager '[任意] 共通ヘッダ (HTTP Header Manager)' $common '[任意] 設定 common_headers のヘッダ。') $null))
    }
    $clearText = $(if ($clearB) { 'true（反復ごとに新しいセッション）' } else { 'false（反復をまたいでセッションを続ける）' })
    if ($el['cookie_manager'].on) {
        $domain = [string]$cfg['cookie_domain']
        if (-not $domain -and $hosts.Count -gt 0) { $domain = '${' + $hosts[0].hv + '}' }
        $cookies = New-Object System.Collections.Generic.List[object]
        foreach ($ck in $cfg['_cookies']) {
            $cookies.Add((XEl 'elementProp' @(@('name', $ck[0]), @('elementType', 'Cookie'), @('testname', $ck[0])) @(
                        (PStr 'Cookie.value' $ck[1]), (PStr 'Cookie.domain' $domain), (PStr 'Cookie.path' '/'), (PBool 'Cookie.secure' $false),
                        (PLong 'Cookie.expires' 0), (PBool 'Cookie.path_specified' $true), (PBool 'Cookie.domain_specified' $true)) $null))
        }
        $top.Add((JNode (JObj 'CookieManager' 'CookiePanel' 'CookieManager' (Nm 'cookie' 'cookie_manager' $el) $el['cookie_manager'].enabled @(
                        (PColl 'CookieManager.cookies' $cookies), (PBool 'CookieManager.clearEachIteration' $clearB), (PBool 'CookieManager.controlledByThreadGroup' $false),
                        (PStr 'CookieManager.policy' 'standard')) (Cm 'cookie' 'cookie_manager' $el @{ CLEAR = $clearText })) $null))
    }
    if ($el['cache_manager'].on) {
        $top.Add((JNode (JObj 'CacheManager' 'CacheManagerGui' 'CacheManager' (Nm 'cache' 'cache_manager' $el) $el['cache_manager'].enabled @(
                        (PBool 'clearEachIteration' $clearB), (PBool 'useExpires' $true), (PInt 'maxSize' 5000), (PBool 'controlledByThread' $false)) (Cm 'cache' 'cache_manager' $el @{ CLEAR = $clearText })) $null))
    }
    if ($el['auth_manager'].on) {
        $aurl = [string]$cfg['auth_url']
        if (-not $aurl -and $hosts.Count -gt 0) { $aurl = '${' + $hosts[0].pv + '}://${' + $hosts[0].hv + '}' }
        $auth = PElem '' 'Authorization' @((PStr 'Authorization.url' $aurl), (PStr 'Authorization.username' '${AUTH_USER}'), (PStr 'Authorization.password' '${AUTH_PASSWORD}'),
            (PStr 'Authorization.domain' ''), (PStr 'Authorization.realm' '')) $null
        $top.Add((JNode (JObj 'AuthManager' 'AuthPanel' 'AuthManager' (Nm 'auth' 'auth_manager' $el) $el['auth_manager'].enabled @(, (PColl 'AuthManager.auth_list' @(, $auth))) (Cm 'auth' 'auth_manager' $el)) $null))
        if (-not $cfg['auth_user']) { Write-Warn '差し込み要素 auth_manager が ON ですが、設定 auth_user が空です（GUI の共通変数 AUTH_USER / AUTH_PASSWORD に記入してください）' }
    }
    # ---- 開始処理（setUp）
    $hostText = New-Object System.Collections.Generic.List[string]
    foreach ($hh in $hosts) { $hostText.Add('${' + $hh.pv + '}://${' + $hh.hv + '}:${' + $hh.portv + '}') }
    $loginMode = [string]$cfg['login_mode']
    if (-not $hasLogin) { $loginMode = 'none' }
    if ($el['setup_teardown'].on) {
        $dur = ''
        if ($scheduler) { $dur = '${DURATION}' }
        $rate = '100'
        if ($el['think_time'].on) { $rate = '${THINK_TIME_RATE}' }
        $params = '${RESULT_DIR}|${RUN_ID}|' + $ctx.jmx_name + '|${THREADS}|${RAMP_UP}|${LOOPS}|' + $dur + '|' + $rate + '|' + $loginMode + '|' + ($hostText.ToArray() -join ' ')
        $setup = JNode (Jsr223 'JSR223Sampler' (Nm 'setup_start' 'setup_teardown' $el) $el['setup_teardown'].enabled $params $script:SC.setup_start (Cm 'setup_start' 'setup_teardown' $el)) $null
        $top.Add((JNode (Thread-Group 'SetupThreadGroup' 'SetupThreadGroupGui' (Nm 'setup_tg' 'setup_teardown' $el) $el['setup_teardown'].enabled '1' '1' '1' $false '' 'continue' (Cm 'setup_tg' 'setup_teardown' $el)) @(, $setup)))
    }
    # ---- 画面操作（Thread Group）
    $main = New-Object System.Collections.Generic.List[object]
    if ($el['csv_data'].on) {
        $main.Add((JNode (JObj 'CSVDataSet' 'TestBeanGUI' 'CSVDataSet' (Nm 'csv' 'csv_data' $el) $el['csv_data'].enabled @(
                        (PStr 'delimiter' $cfg['csv_delimiter']), (PStr 'fileEncoding' $cfg['csv_encoding']), (PStr 'filename' (PFun 'CSV_FILE' $cfg['csv_file'])),
                        (PBool 'ignoreFirstLine' $ctx.csv_skip_header), (PBool 'quotedData' $true), (PBool 'recycle' $cfg['csv_recycle']),
                        (PStr 'shareMode' ('shareMode.' + $cfg['csv_share_mode'])), (PBool 'stopThread' $cfg['csv_stop_thread']),
                        (PStr 'variableNames' $ctx.csv_vars)) (Cm 'csv' 'csv_data' $el @{ VARS = $ctx.csv_vars })) $null))
    }
    if ($el['counter'].on) {
        $scope = $script:CM.counter_scope_global
        if ($cfg['counter_per_thread']) { $scope = $script:CM.counter_scope_thread }
        $main.Add((JNode (JObj 'CounterConfig' 'CounterConfigGui' 'CounterConfig' (Nm 'counter' 'counter' $el @{ NAME = $cfg['counter_name'] }) $el['counter'].enabled @(
                        (PStr 'CounterConfig.start' $cfg['counter_start']), (PStr 'CounterConfig.end' ''), (PStr 'CounterConfig.incr' $cfg['counter_increment']),
                        (PStr 'CounterConfig.name' $cfg['counter_name']), (PStr 'CounterConfig.format' $cfg['counter_format']),
                        (PBool 'CounterConfig.per_user' $cfg['counter_per_thread'])) (Cm 'counter' 'counter' $el @{ NAME = $cfg['counter_name']; SCOPE = $scope })) $null))
    }
    if ($el['random_variable'].on) {
        $main.Add((JNode (JObj 'RandomVariableConfig' 'TestBeanGUI' 'RandomVariableConfig' (Nm 'random' 'random_variable' $el @{ NAME = $cfg['random_name'] }) $el['random_variable'].enabled @(
                        (PStr 'maximumValue' $cfg['random_max']), (PStr 'minimumValue' $cfg['random_min']), (PStr 'outputFormat' ''),
                        (PBool 'perThread' $false), (PStr 'randomSeed' ''), (PStr 'variableName' $cfg['random_name'])) (Cm 'random' 'random_variable' $el @{ NAME = $cfg['random_name']; MIN = $cfg['random_min']; MAX = $cfg['random_max'] })) $null))
    }
    if ($el['common_preprocessor'].on) { $main.Add((JNode (Jsr223 'JSR223PreProcessor' (Nm 'common_pre' 'common_preprocessor' $el) $el['common_preprocessor'].enabled '' $script:SC.common_pre (Cm 'common_pre' 'common_preprocessor' $el)) $null)) }
    if ($el['token_carry'].on) {
        $tn = ($cfg['_token_names'].ToArray() -join ',')
        $main.Add((JNode (Jsr223 'JSR223PostProcessor' (Nm 'token_extract' 'token_carry' $el) $el['token_carry'].enabled $tn $script:SC.token_extract (Cm 'token_extract' 'token_carry' $el)) $null))
        $main.Add((JNode (Jsr223 'JSR223PreProcessor' (Nm 'token_inject' 'token_carry' $el) $el['token_carry'].enabled $tn $script:SC.token_inject (Cm 'token_inject' 'token_carry' $el)) $null))
    }
    if ($el['common_postprocessor'].on) { $main.Add((JNode (Jsr223 'JSR223PostProcessor' (Nm 'common_post' 'common_postprocessor' $el) $el['common_postprocessor'].enabled '' $script:SC.common_post (Cm 'common_post' 'common_postprocessor' $el)) $null)) }
    if ($el['session_check'].on) {
        $ls = Get-LoginSpec $cfg $rows
        $skip = New-Object System.Collections.Generic.List[string]
        foreach ($g in $groups) { if ($g.step -cne 'business') { foreach ($r in $g.rows) { $skip.Add($r.id + '_') } } }
        $act = [string]$cfg['session_expired_action']
        $texts = Split-CustomErrorTexts ([string]$cfg['session_expired_texts'])
        $tparts = New-Object System.Collections.Generic.List[string]
        foreach ($t in $texts) { $tparts.Add($t.Replace(',', '\,')) }
        # 先頭 5 項目は \ と | を \ で逃がしてから | でつなぐ（正規表現の | で項目がずれないように）。
        # 6 項目目の文言は逃がさない（\, を文字のカンマとして読むため）。session_check が同じ規則で読み戻す。
        $pf = New-Object System.Collections.Generic.List[string]
        foreach ($f in @($act, $ls[0], $ls[1], ($skip.ToArray() -join ','), $loginMode)) { $pf.Add((Escape-ParamField ([string]$f))) }
        $params = ($pf.ToArray() -join '|') + '|' + ($tparts.ToArray() -join ',')
        if ($params.Contains('${')) { Write-Warn '設定 session_login_url / session_expired_texts に ${ が含まれています（JMeter の変数として置き換えられます）' }
        $loginText = $ls[2]
        if (-not $loginText) { $loginText = 'ログイン画面の URL の指定なし（文言だけで判定）' }
        if (-not $ls[0] -and -not $ls[1] -and $texts.Count -eq 0) { Write-Warn 'セッション切れ検出: ログイン画面の URL（処理区分「ログイン」の GET の行・設定 session_login_url）もセッション切れの文言（設定 session_expired_texts）も無いため、何も検出しません' }
        $main.Add((JNode (Jsr223 'JSR223Assertion' (Nm 'session_check' 'session_check' $el) $el['session_check'].enabled $params $script:SC.session_check (Cm 'session_check' 'session_check' $el @{ LOGIN = $loginText; ACTION = $act })) $null))
    }
    if ($el['error_page_check'].on) {
        $ets = Split-CustomErrorTexts ([string]$cfg['error_texts'])
        if ($ets.Count -gt 0) {
            $strs = New-Object System.Collections.Generic.List[object]
            foreach ($t in $ets) { $strs.Add((PStr ([string](JavaHash $t)) $t)) }
            $main.Add((JNode (JObj 'ResponseAssertion' 'AssertionGui' 'ResponseAssertion' (Nm 'error_page' 'error_page_check' $el) $el['error_page_check'].enabled @(
                            (PColl 'Asserion.test_strings' $strs), (PStr 'Assertion.custom_message' ''), (PStr 'Assertion.test_field' 'Assertion.response_data'),
                            (PBool 'Assertion.assume_success' $false), (PInt 'Assertion.test_type' 20)) (Cm 'error_page' 'error_page_check' $el @{ TEXTS = ($ets.ToArray() -join ', ') })) $null))
        } else { Write-Info '差し込み要素 error_page_check: 設定 error_texts が空のため生成しません' }
    }
    if ($el['throughput_timer'].on) {
        $main.Add((JNode (JObj 'ConstantThroughputTimer' 'TestBeanGUI' 'ConstantThroughputTimer' (Nm 'throughput' 'throughput_timer' $el) $el['throughput_timer'].enabled @(
                        (PInt 'calcMode' 4), (PStr 'throughput' (PFun 'THROUGHPUT' $cfg['throughput_per_min']))) (Cm 'throughput' 'throughput_timer' $el @{ VALUE = $cfg['throughput_per_min'] })) $null))
    }
    # 画面操作: ログイン（初回のみログインは If Controller の中）→ 業務 → ログアウト（初回のみログインは無効の Simple Controller の中）
    $i = 0
    while ($i -lt $groups.Count) {
        $g = $groups[$i]
        $run = New-Object System.Collections.Generic.List[object]
        $run.Add($g)
        $j = $i + 1
        while ($j -lt $groups.Count -and $groups[$j].step -ceq $g.step) { $run.Add($groups[$j]); $j++ }
        if ($g.step -ceq 'login' -and $el['login_control'].on) {
            $loginRows = @($run | ForEach-Object { $_.rows } | Where-Object { $_.enabled })
            foreach ($r in $loginRows) { $r.judge = 'middle' }
            if ($loginRows.Count -eq 1) { $loginRows[0].judge = 'only' }
            elseif ($loginRows.Count -gt 1) {
                $loginRows[0].judge = 'first'
                $loginRows[-1].judge = 'last'
            }
            if ($loginRows.Count -gt 0 -and -not ($loginRows | Where-Object { $_.texts.Count -or $_.statuses.Count -or $_.error_texts.Count })) {
                Write-Warn ($loginRows[0].where + ': このログイン区間には画面検証文字列・期待ステータス・エラー検出文字列がなく、ログイン失敗を見逃す可能性があります')
            }
        }
        $nodes = New-Object System.Collections.Generic.List[object]
        foreach ($gg in $run) { foreach ($nd in (Group-Nodes $gg $cfg $el $ctx)) { $nodes.Add($nd) } }
        if ($g.step -ceq 'login' -and $once) {
            $main.Add((JNode (JObj 'IfController' 'IfControllerPanel' 'IfController' (Nm 'login_if' 'login_control' $el) $true @(
                                (PStr 'IfController.condition' '${__groovy(vars.get("SCRN_LOGGED_IN") != "true")}'), (PBool 'IfController.evaluateAll' $false),
                                (PBool 'IfController.useExpression' $true)) (Cm 'login_if' 'login_control' $el)) $nodes))
        } elseif ($g.step -ceq 'logout' -and $once) {
            $main.Add((JNode (JObj 'GenericController' 'LogicControllerGui' 'GenericController' $script:N.logout_off $false @() $script:CM.logout_off) $nodes))
        } else {
            foreach ($nd in $nodes) { $main.Add($nd) }
        }
        $i = $j
    }
    if ($el['debug_sampler'].on) {
        $main.Add((JNode (JObj 'DebugSampler' 'TestBeanGUI' 'DebugSampler' (Nm 'debug' 'debug_sampler' $el) $el['debug_sampler'].enabled @(
                        (PBool 'displayJMeterProperties' $false), (PBool 'displayJMeterVariables' $true), (PBool 'displaySystemProperties' $false)) (Cm 'debug' 'debug_sampler' $el)) $null))
    }
    $dur = ''
    $durNote = ''
    if ($scheduler) { $dur = '${DURATION}'; $durNote = $script:CM.main_tg_duration }
    $loginNote = $script:CM.login_none
    if ($hasLogin) { if ($once) { $loginNote = $script:CM.login_once } else { $loginNote = $script:CM.login_each } }
    $top.Add((JNode (Thread-Group 'ThreadGroup' 'ThreadGroupGui' $script:N.main_tg $true '${THREADS}' '${RAMP_UP}' '${LOOPS}' $scheduler $dur $cfg['on_sample_error'] (Fill $script:CM.main_tg @{ DURATION = $durNote; LOGIN = $loginNote })) $main))
    # ---- 終了処理（tearDown）
    if ($el['setup_teardown'].on) {
        $td = JNode (Jsr223 'JSR223Sampler' (Nm 'teardown_end' 'setup_teardown' $el) $el['setup_teardown'].enabled '${RESULT_DIR}|${RUN_ID}' $script:SC.teardown_end (Cm 'teardown_end' 'setup_teardown' $el)) $null
        $top.Add((JNode (Thread-Group 'PostThreadGroup' 'PostThreadGroupGui' (Nm 'teardown_tg' 'setup_teardown' $el) $el['setup_teardown'].enabled '1' '1' '1' $false '' 'continue' (Cm 'teardown_tg' 'setup_teardown' $el)) @(, $td)))
    }
    # ---- リスナー（GUI の監視・結果ファイル）
    $rd = '${RESULT_DIR}/${RUN_ID}'
    if ($el['summary_report'].on) { $top.Add((JNode (Collector 'SummaryReport' (Nm 'summary' 'summary_report' $el) $el['summary_report'].enabled '' (Cm 'summary' 'summary_report' $el)) $null)) }
    if ($el['aggregate_report'].on) { $top.Add((JNode (Collector 'StatVisualizer' (Nm 'aggregate' 'aggregate_report' $el) $el['aggregate_report'].enabled '' (Cm 'aggregate' 'aggregate_report' $el)) $null)) }
    if ($el['response_time_graph'].on) { $top.Add((JNode (Collector 'RespTimeGraphVisualizer' (Nm 'rtgraph' 'response_time_graph' $el) $el['response_time_graph'].enabled '' (Cm 'rtgraph' 'response_time_graph' $el)) $null)) }
    if ($el['view_results_tree'].on) {
        $errOnly = [bool]$cfg['view_tree_errors_only']
        $mode = $(if ($errOnly) { 'エラーのみ' } else { 'すべて' })
        $modeCm = $(if ($errOnly) { $script:CM.view_tree_errors } else { $script:CM.view_tree_all })
        $top.Add((JNode (Collector 'ViewResultsFullVisualizer' (Nm 'view_tree' 'view_results_tree' $el @{ MODE = $mode }) $el['view_results_tree'].enabled '' (Cm 'view_tree' 'view_results_tree' $el @{ MODE = $modeCm }) $errOnly) $null))
    }
    if ($el['jtl_writer'].on) { $top.Add((JNode (Collector 'SimpleDataWriter' (Nm 'jtl' 'jtl_writer' $el) $el['jtl_writer'].enabled ($rd + '/result.jtl') (Cm 'jtl' 'jtl_writer' $el @{ DIR = $cfg['result_dir']; STEM = $ctx.jmx_stem })) $null)) }
    if ($el['error_writer'].on) { $top.Add((JNode (Collector 'SimpleDataWriter' (Nm 'error_xml' 'error_writer' $el) $el['error_writer'].enabled ($rd + '/error_detail.xml') (Cm 'error_xml' 'error_writer' $el) $true $true $true) $null)) }
    if ($el['result_log'].on) {
        $params = '${RESULT_DIR}|${RUN_ID}|' + (PFun 'LOG_RESPONSE' $cfg['log_response']) + '|' + (PFun 'LOG_MAX_CHARS' $cfg['log_max_chars'])
        $top.Add((JNode (Jsr223 'JSR223Listener' (Nm 'result_log' 'result_log' $el) $el['result_log'].enabled $params $script:SC.result_listener (Cm 'result_log' 'result_log' $el)) $null))
    }
    if ($el['summariser'].on) { $top.Add((JNode (JObj 'Summariser' 'SummariserGui' 'Summariser' (Nm 'summariser' 'summariser' $el) $el['summariser'].enabled @() (Cm 'summariser' 'summariser' $el)) $null)) }
    $plan = JObj 'TestPlan' 'TestPlanGui' 'TestPlan' $ctx.plan_name $true @(
        (PBool 'TestPlan.functional_mode' $false), (PBool 'TestPlan.tearDown_on_shutdown' $true), (PBool 'TestPlan.serialize_threadgroups' $false),
        (PElem 'TestPlan.user_defined_variables' 'Arguments' @(, (PColl 'Arguments.arguments' @())) @(@('guiclass', 'ArgumentsPanel'), @('testclass', 'Arguments'), @('testname', 'User Defined Variables'), @('enabled', 'true'))),
        (PStr 'TestPlan.user_define_classpath' '')) (Fill $script:CM.test_plan @{ VERSION = $script:ToolVersion; DATE = $ctx.date; INPUT = $ctx.input; RESULT = $cfg['result_dir']; STEM = $ctx.jmx_stem })
    $ctx.once = $once
    $ctx.has_login = $hasLogin
    $ctx.clear = $clearB
    $ctx.login_mode = $loginMode
    return @((Jmx-Text (JNode $plan $top)), $hosts)
}

# ----------------------------------------------------------------------------- テストデータ
# ログインユーザーのサンプル（data\users.csv。BOM 付き UTF-8）
function Build-UsersCsv([string]$path) {
    $d = $script:Spec.sample_users
    $rows = New-Object System.Collections.Generic.List[object]
    $rows.Add([string[]]@($d.header))
    foreach ($r in $d.rows) { $rows.Add([string[]]@($r)) }
    Write-TextFile $path (To-Csv $rows) $true
}
# テストデータ（設定 csv_file）が既定のパスで無い場合は、サンプルを作る（-Force で作り直す）
function Prepare-Data($cfg, $el, [string]$outDir, [bool]$force) {
    if (-not $el['csv_data'].on) { return }
    $rel = [string]$cfg['csv_file']
    $full = Resolve-Data $rel $outDir
    if ($rel.Replace('\', '/') -ceq (Setting-Default 'csv_file') -and ($force -or -not (Test-DataPath $full))) {
        Build-UsersCsv $full
        Write-Info ('テストデータのサンプルを作成しました: ' + $full + '（ログインユーザー。実際のユーザーに書き換えてください）')
    } elseif (-not (Test-DataPath $full)) {
        Write-Warn ('テストデータが見つかりません: ' + $full + '（JMX のフォルダからの相対パス。実行前に配置してください）')
    }
}
# CSV の変数名と、1 行目を読み飛ばすかを決める（設定 csv_variables → CSV の 1 行目 → サンプルの列名）
function Get-CsvVariables($cfg, $el, [string]$outDir) {
    if (-not $el['csv_data'].on) { return @('', $true) }
    $delim = [string]$cfg['csv_delimiter']
    if ($delim -ceq '\t') { $delim = "`t" } elseif ($delim.Length -gt 0) { $delim = $delim.Substring(0, 1) } else { $delim = ',' }
    $full = Resolve-Data $cfg['csv_file'] $outDir
    $first = $null
    if (Test-DataPath $full 'Leaf') {
        $tx = Read-TextAuto $full
        try { $rows = Parse-Csv $tx[0] $delim $full 1 } catch [System.InvalidOperationException] {
            Write-Warn ('CSV の 1 行目（変数名）を読み取れません: ' + $_.Exception.Message)
            $rows = New-Object System.Collections.Generic.List[object]
        }
        if ($rows.Count -gt 0) {
            $first = New-Object System.Collections.Generic.List[string]
            foreach ($c in $rows[0]) { $first.Add($c.Trim()) }
        }
    }
    $names = New-Object System.Collections.Generic.List[string]
    foreach ($x in ([string]$cfg['csv_variables']).Split(',')) { if ($x.Trim()) { $names.Add($x.Trim()) } }
    if ($names.Count -gt 0) {
        $skip = $true
        if ($null -ne $first) {
            $skip = ($first.Count -eq $names.Count)
            if ($skip) { for ($k = 0; $k -lt $names.Count; $k++) { if ($first[$k].ToLowerInvariant() -cne $names[$k].ToLowerInvariant()) { $skip = $false } } }
        }
        return @(($names.ToArray() -join ','), $skip)
    }
    if ($null -ne $first) {
        $any = $false; $all = $true
        foreach ($c in $first) { if ($c) { $any = $true } else { $all = $false } }
        if ($any) {
            if (-not $all) { Write-Warn ('CSV の 1 行目に空の列名があります: ' + $full) }
            return @(($first.ToArray() -join ','), $true)
        }
    }
    Write-Warn 'CSV の変数名を決められないため、サンプルの列名（USER_ID,PASSWORD）を使用します（設定 csv_variables で指定してください）'
    return @((@($script:Spec.sample_users.header) -join ','), $true)
}

# ----------------------------------------------------------------------------- ウォームアップ（warmup\。Windows 用のスクリプトと JMX の接続先）
$script:Wup = $script:Spec.warmup
$script:WuBlock = New-Object System.Text.RegularExpressions.Regex('<(HTTPSamplerProxy|ConfigTestElement)\b([^>]*?)(?<!/)>(.*?)</\1>',
    [System.Text.RegularExpressions.RegexOptions]::Singleline)
$script:WuArg = New-Object System.Text.RegularExpressions.Regex('<elementProp\b[^>]*?\belementType="Argument"[^>]*?(?<!/)>(.*?)</elementProp>',
    [System.Text.RegularExpressions.RegexOptions]::Singleline)
$script:WuPropRx = New-Object System.Text.RegularExpressions.Regex('\$\{__P\(\s*([A-Za-z0-9_.\-]+)\s*(?:,((?:\\.|[^()\\])*))?\)\}')
$script:WuVarRx = New-Object System.Text.RegularExpressions.Regex('\$\{([A-Za-z0-9_.\-]+)\}')
$script:JxEnt = New-Object System.Text.RegularExpressions.Regex('&(lt|gt|amp|quot|apos|#[0-9]+|#[xX][0-9A-Fa-f]+);')
# XML の文字参照（&lt; &amp; &#10; など）を文字に戻す
function ConvertFrom-JxText([string]$s) {
    return $script:JxEnt.Replace($s, [System.Text.RegularExpressions.MatchEvaluator] {
            param($m)
            $e = $m.Groups[1].Value
            if ($e[0] -cne '#') {
                switch -CaseSensitive ($e) { 'lt' { return '<' } 'gt' { return '>' } 'amp' { return '&' } 'quot' { return '"' } default { return "'" } }
            }
            try {
                if ($e[1] -ceq 'x' -or $e[1] -ceq 'X') { $c = [Convert]::ToInt64($e.Substring(2), 16) } else { $c = [long]::Parse($e.Substring(1), $script:Inv) }
                if ($c -le 0x10FFFF -and -not ($c -ge 0xD800 -and $c -le 0xDFFF)) { return [char]::ConvertFromUtf32([int]$c) }
            } catch { }
            return $m.Value
        })
}
# 要素の中の <stringProp name="名前">値</stringProp> の値（XML の文字参照を戻す。無い・空の要素は ''）
function Get-WuProp([string]$block, [string]$name) {
    $m = [regex]::Match($block, '<stringProp name="' + [regex]::Escape($name) + '"(?:\s*/>|>([^<]*)</stringProp>)')
    if (-not $m.Success) { return '' }
    return (ConvertFrom-JxText $m.Groups[1].Value)
}
# ${__P(名前,既定値)} → 既定値、${名前} → 共通変数の値（共通変数の値の中の参照も、10 回まで置き換える）
function Get-WuResolved([string]$v, $uv) {
    $pEval = [System.Text.RegularExpressions.MatchEvaluator] { param($m) [regex]::Replace($m.Groups[2].Value, '\\([$,\\])', '$1') }
    $vEval = [System.Text.RegularExpressions.MatchEvaluator] {
        param($m)
        if ($uv.ContainsKey($m.Groups[1].Value)) { return [string]$uv[$m.Groups[1].Value] }
        return $m.Value
    }
    for ($i = 0; $i -lt 10; $i++) {
        $s = $script:WuVarRx.Replace($script:WuPropRx.Replace($v, $pEval), $vEval)
        if ($s -ceq $v) { break }
        $v = $s
    }
    return $v.Trim()
}
# JMX の HTTP リクエスト（空欄は HTTP リクエストの既定値）の接続先 → ウォームアップの対象（無効な HTTP リクエストは除く）。
# 戻り値: @(対象の一覧 @(ホスト:ポート, JMX の書き方), 接続先を決められなかったものの JMX の書き方の一覧)。どちらも重複なし・出現順
function Get-WuTargets([string]$text) {
    $uv = New-Object 'System.Collections.Generic.Dictionary[string,string]'
    $enabledText = [regex]::Replace($text, '<Arguments\b[^>]*\benabled="false"[^>]*>.*?</Arguments>', '', [System.Text.RegularExpressions.RegexOptions]::Singleline)
    foreach ($m in $script:WuArg.Matches($enabledText)) {
        $name = Get-WuProp $m.Groups[1].Value 'Argument.name'
        if ($name -and -not $uv.ContainsKey($name)) { $uv[$name] = Get-WuProp $m.Groups[1].Value 'Argument.value' }
    }
    $keys = @('domain', 'port', 'protocol')
    $dflt = @{ domain = ''; port = ''; protocol = '' }
    $reqs = New-Object System.Collections.Generic.List[object]
    foreach ($m in $script:WuBlock.Matches($text)) {
        $body = $m.Groups[3].Value
        if (-not $body.Contains('HTTPSampler.domain') -or $m.Groups[2].Value -cmatch '\benabled="false"') { continue }
        $vals = @{}
        foreach ($k in $keys) { $vals[$k] = (Get-WuProp $body ('HTTPSampler.' + $k)).Trim() }
        if ($m.Groups[1].Value -ceq 'ConfigTestElement') {
            foreach ($k in $keys) { if (-not $dflt[$k]) { $dflt[$k] = $vals[$k] } }
        } else {
            $reqs.Add($vals)
        }
    }
    $targets = New-Object System.Collections.Generic.List[object]
    $unresolved = New-Object System.Collections.Generic.List[string]
    $seen = New-Object 'System.Collections.Generic.HashSet[string]'
    foreach ($r in $reqs) {
        $v = @{}
        foreach ($k in $keys) { $v[$k] = $r[$k]; if (-not $v[$k]) { $v[$k] = $dflt[$k] } }
        if (-not $v.domain) { continue }
        $src = [string]$v.protocol
        if (-not $src) { $src = 'http' }
        $src += '://' + $v.domain
        if ($v.port) { $src += ':' + $v.port }
        $hostName = Get-WuResolved $v.domain $uv
        if ($hostName.StartsWith('[', $script:Ord) -and $hostName.EndsWith(']', $script:Ord)) { $hostName = $hostName.Substring(1, $hostName.Length - 2) }
        if (-not $hostName -or $hostName.Contains('${') -or $hostName -cmatch '[\s/?#@,\[\]]') {    # , は warmup.ps1 が区切りとして読むため
            if (-not $unresolved.Contains($src)) { $unresolved.Add($src) }
            continue
        }
        $p = Get-WuResolved $v.port $uv
        $pr = (Get-WuResolved $v.protocol $uv).ToLowerInvariant()
        if (-not $pr) { $pr = 'http' }
        if (-not $p -and ($pr -ceq 'http' -or $pr -ceq 'https')) { if ($pr -ceq 'https') { $p = '443' } else { $p = '80' } }
        $pn = 0
        if (-not ($p -cmatch '^[0-9]{1,5}$') -or -not [int]::TryParse($p, [ref]$pn) -or $pn -lt 1 -or $pn -gt 65535) { $p = '' }    # ポートを決められない場合は、名前解決だけを確かめる
        $label = $hostName
        if ($p) {
            if ($hostName.Contains(':')) { $label = '[' + $hostName + ']:' + $p } else { $label = $hostName + ':' + $p }
        }
        if ($seen.Add($label)) { $targets.Add(@($label, $src)) }
    }
    return , @($targets, $unresolved)
}
# ウォームアップの対象の一覧（warmup/JMX名_targets.txt）の内容。ASCII で書く（warmup.ps1 は BOM の無いファイルを
# ANSI で読むため）。対象の後ろの # には、JMX の書き方（接続先を変えるときに書き換える設定）を書く
function Get-WuTargetsText([string]$jmxPath, [string]$text) {
    $cut = [Math]::Max($jmxPath.LastIndexOf('\'), $jmxPath.LastIndexOf('/'))
    $jmx = $jmxPath.Substring($cut + 1)
    $stem = $jmx
    if ($jmx.Contains('.')) { $stem = $jmx.Substring(0, $jmx.LastIndexOf('.')) }
    $res = Get-WuTargets $text
    $w = 0
    foreach ($t in $res[0]) { $dw = Disp-Width $t[0]; if ($dw -gt $w) { $w = $dw } }
    $w += 4
    $lines = New-Object System.Collections.Generic.List[string]
    foreach ($t in $res[0]) { $lines.Add((Pad-Disp $t[0] $w) + '# ' + $t[1]) }
    if ($lines.Count -eq 0) { $lines.Add([string]$script:Wup.targets_none) }
    if ($res[1].Count -gt 0) {
        $lines.Add('')
        $lines.Add([string]$script:Wup.targets_unresolved)
        foreach ($s in $res[1]) { $lines.Add('#   ' + $s) }
    }
    $body = Fill $script:Wup.targets @{ JMX = $jmx; STEM = $stem; VERSION = $script:ToolVersion; TARGETS = [string]::Join("`n", $lines) }
    return $body.TrimEnd([char]10) + "`n"
}
# ウォームアップのファイル（JMX のフォルダの warmup\ に warmup.bat / warmup.ps1 と、JMX の接続先を書いた JMX名_targets.txt）を出力する。
# 既にあるファイルは上書きしない（-Force で作り直す）。どれも ASCII だけのため BOM は付けない（.bat・.ps1 は CRLF）
function Write-Warmup([string]$jmxPath, [bool]$force = $false) {
    $dir = [System.IO.Path]::GetDirectoryName((FullPath $jmxPath))
    $jmx = [System.IO.Path]::GetFileName($jmxPath)
    $stem = [System.IO.Path]::GetFileNameWithoutExtension($jmxPath)
    $text = (New-Object System.Text.UTF8Encoding($false)).GetString([System.IO.File]::ReadAllBytes((FullPath $jmxPath)))
    $wd = [string]$script:Wup.dir
    $sfx = [string]$script:Wup.targets_suffix
    $msg = $script:Wup.msg
    $files = New-Object System.Collections.Generic.List[object]
    $files.Add(@('warmup.bat', ([string]$script:Wup.bat).Replace("`n", "`r`n")))
    $files.Add(@('warmup.ps1', ([string]$script:Wup.ps1).Replace("`n", "`r`n")))
    $files.Add(@(($stem + $sfx), (Get-WuTargetsText $jmxPath $text)))
    $created = New-Object System.Collections.Generic.List[string]
    $kept = New-Object System.Collections.Generic.List[string]
    $old = New-Object System.Collections.Generic.List[string]
    foreach ($f in $files) {
        $rel = $wd + '\' + [string]$f[0]
        $full = [System.IO.Path]::Combine($dir, $wd, [string]$f[0])
        $data = Get-TextBytes ([string]$f[1])
        if ([System.IO.File]::Exists($full) -and -not $force) {
            if ($rel.EndsWith($sfx, $script:Ord)) { $kept.Add($rel); continue }
            try {
                $cur = [System.IO.File]::ReadAllBytes($full)
                if ([System.Convert]::ToBase64String($cur) -cne [System.Convert]::ToBase64String($data)) { $old.Add($rel) }
            } catch { }
            continue
        }
        Write-BytesFile $full $data
        $created.Add($rel)
    }
    if ($created.Count -gt 0) { Write-Info (Fill $msg.created @{ FILES = [string]::Join(', ', $created) }) }
    if ($kept.Count -gt 0) { Write-Info (Fill $msg.kept @{ FILES = [string]::Join(', ', $kept) }) }
    if ($old.Count -gt 0) { Write-Info (Fill $msg.kept_old @{ FILES = [string]::Join(', ', $old); VERSION = $script:ToolVersion }) }
}

# ----------------------------------------------------------------------------- GUI 起動用のバッチと手順書
# バッチの中に書く値（" と % を使えないため、使っている場合は空欄にして警告する）
function Get-BatValue([string]$v, [string]$key) {
    if ($v.Contains('"') -or $v.Contains('%') -or $v.Contains("`n")) {
        Write-Warn ('設定 ' + $key + ' の値に " % または改行が含まれるため、GUI 起動用のバッチには書きません')
        return ''
    }
    return $v
}
# 「JMX名_gui.bat」（JMeter の GUI で JMX を開くバッチ）を出力する。日本語を含むパスは ANSI（CP932）で書く
function Write-GuiBat([string]$jmxPath, $cfg) {
    $jmx = [System.IO.Path]::GetFileName($jmxPath)
    $stem = [System.IO.Path]::GetFileNameWithoutExtension($jmxPath)
    $text = Fill $script:Spec.gui_bat @{ JMX = $jmx; STEM = $stem; VERSION = $script:ToolVersion
        JMETER_HOME = (Get-BatValue ([string]$cfg['jmeter_home']) 'jmeter_home'); JAVA_HOME = (Get-BatValue ([string]$cfg['java_home']) 'java_home')
        HEAP = (Get-BatValue ([string]$cfg['heap']) 'heap') }
    $text = $text.Replace("`r`n", "`n").Replace("`n", "`r`n")
    $path = [System.IO.Path]::Combine([System.IO.Path]::GetDirectoryName((FullPath $jmxPath)), $stem + '_gui.bat')
    $ascii = $true
    foreach ($ch in $text.ToCharArray()) { if ([int]$ch -gt 127) { $ascii = $false; break } }
    if ($ascii) { $bytes = [System.Text.Encoding]::ASCII.GetBytes($text) }
    else { $bytes = [System.Text.Encoding]::GetEncoding(932).GetBytes($text) }
    Write-BytesFile $path $bytes
    Write-Info ('GUI 起動用のバッチを出力しました: ' + $path)
    return $path
}
# 「JMX名_gui_guide.txt」（この JMX の GUI での実行手順）を出力する（BOM 付き UTF-8・CRLF）
function Write-GuiGuide([string]$jmxPath, $cfg, $el, $groups, $hosts, $ctx) {
    $jmx = [System.IO.Path]::GetFileName($jmxPath)
    $stem = [System.IO.Path]::GetFileNameWithoutExtension($jmxPath)
    $lines = New-Object System.Collections.Generic.List[string]
    foreach ($g in $groups) {
        $state = ''
        if (-not $g.enabled) { $state = '（無効）' }
        elseif ($g.step -ceq 'logout' -and $ctx.once) { $state = '（初回のみログインのため無効）' }
        $think = '思考時間なし'
        if ($el['think_time'].on -and ([long]$g.think[0] -gt 0 -or [long]$g.think[1] -gt 0)) { $think = '思考時間 ' + (Get-ThinkText $g.think) }
        $lines.Add('  ' + $g.label + '  [' + $script:StepLabels[$g.step] + '] ' + $g.rows.Count + ' リクエスト・' + $think + $state)
    }
    $hostLines = New-Object System.Collections.Generic.List[string]
    foreach ($h in $hosts) {
        $p = $h.port
        if (-not $p) { $p = '（既定）' }
        $hostLines.Add('  ' + $h.pv + ' = ' + $h.scheme + ' / ' + $h.hv + ' = ' + $h.host + ' / ' + $h.portv + ' = ' + $p)
    }
    if ($hostLines.Count -eq 0) { $hostLines.Add('  （共通変数の接続先なし）') }
    $elLines = New-Object System.Collections.Generic.List[string]
    foreach ($e in $script:Spec.elements) {
        $x = $el[[string]$e.key]
        $elLines.Add('  ' + $x.prefix + ' ' + $e.name + ' = ' + $x.mode)
    }
    $loginText = $script:CM.login_none
    if ($ctx.has_login) { if ($ctx.once) { $loginText = $script:CM.login_once } else { $loginText = $script:CM.login_each } }
    $dur = '（なし。停止ボタンで止める）'
    if ([string]$cfg['duration'] -cne '' -and [long]$cfg['duration'] -gt 0) { $dur = [string]$cfg['duration'] + ' 秒で自動終了' }
    if ($cfg['gui_live_graphs']) {
        $graphs = @(
            if ($el['aggregate_report'].enabled) { '  ・統計レポート（Aggregate Report）: 90% Line・95% Line・99% Line（全体の 90% などがこの値以下）' }
            if ($el['response_time_graph'].enabled) { '  ・応答時間グラフ（Response Time Graph）: ［設定］で間隔を選び、［グラフを表示］で応答時間の推移を表示' }
            '  ※ 統計レポートと応答時間グラフは集計・描画用のデータを保持します。長時間の実行では gui_live_graphs=false にして終了後の Excel レポートで確認してください。'
        ) -join "`n"
    } else {
        $graphs = '  ・長時間の無限ループ実行向けに統計レポートと応答時間グラフを無効にしています（gui_live_graphs=false）。90% Line に相当する値は終了後の Excel レポートで確認してください。'
    }
    $text = Fill $script:Spec.gui_guide @{ GRAPHS = $graphs; JMX = $jmx; STEM = $stem; VERSION = $script:ToolVersion; DATE = $ctx.date; INPUT = $ctx.input
        THREADS = [string]$cfg['threads']; RAMP = [string]$cfg['ramp_up']; LOOPS = [string]$cfg['loops']; DURATION = $dur
        THINK = [string]$cfg['think_time_rate']; RESULT = [string]$cfg['result_dir']; LOGIN = $loginText
        SCREENS = ($lines.ToArray() -join "`n"); HOSTS = ($hostLines.ToArray() -join "`n"); ELEMENTS = ($elLines.ToArray() -join "`n") }
    $path = [System.IO.Path]::Combine([System.IO.Path]::GetDirectoryName((FullPath $jmxPath)), $stem + '_gui_guide.txt')
    Write-TextFile $path ($text.Replace("`r`n", "`n").Replace("`n", "`r`n")) $true
    Write-Info ('GUI での実行手順を出力しました: ' + $path)
    return $path
}

# ----------------------------------------------------------------------------- テンプレート（scrn_definition.xlsx / CSV）
function Get-RowValue($row, [string]$key) { return [string](Get-Prop $row $key '') }
# 画面一覧の CSV テンプレートの行（見出し・記入のヒント・記入例）
function Template-Rows {
    $rows = New-Object System.Collections.Generic.List[object]
    $h = New-Object System.Collections.Generic.List[string]
    $hint = New-Object System.Collections.Generic.List[string]
    foreach ($c in $script:Spec.columns) { $h.Add($c.header); $hint.Add($c.hint) }
    $rows.Add($h.ToArray())
    $rows.Add($hint.ToArray())
    foreach ($s in $script:Spec.sample_rows) {
        $r = New-Object System.Collections.Generic.List[string]
        foreach ($c in $script:Spec.columns) { $r.Add((Get-RowValue $s $c.key)) }
        $rows.Add($r.ToArray())
    }
    return ,$rows
}
# テンプレートの「設定値」欄に入れる値（記入例 template があればそれ、無ければ既定値）
function Setting-TemplateValue($s) {
    if (Has-Prop $s 'template') { return [string]$s.template }
    return [string]$s.default
}
# 設定 CSV のテンプレートの行（見出し + 区分の行「#■ 区分」+ 設定キーごとの行）
function Template-SettingsRows {
    $rows = New-Object System.Collections.Generic.List[object]
    $rows.Add([string[]]@($script:Tpl.settings_headers))
    $cat = $null
    foreach ($s in $script:Spec.settings) {
        if ($s.category -cne $cat) { $cat = $s.category; $rows.Add([string[]]@(('#■ ' + $cat), '', '', '', '')) }
        $d = [string]$s.default
        if ($d -ceq '') { $d = $script:Tpl.empty_default }
        $rows.Add([string[]]@($s.key, $s.label, (Setting-TemplateValue $s), $d, $s.desc))
    }
    return ,$rows
}
# 差し込み要素 CSV のテンプレートの行
function Template-ElementsRows {
    $rows = New-Object System.Collections.Generic.List[object]
    $rows.Add([string[]]@($script:Tpl.elements_headers))
    $k = 1
    foreach ($e in $script:Spec.elements) {
        $rows.Add([string[]]@([string]$k, $e.key, $e.name, $e.cls, $e.mode, $e.jmeter, $e.settings, (Get-ElementDesc $e)))
        $k++
    }
    return ,$rows
}
# 差し込み要素の説明（説明 + 指定できる値 + OFF の影響）
function Get-ElementDesc($e) {
    $d = [string]$e.desc
    if (@($e.values).Count -lt 3) { $d += '（差し込みは ' + (@($e.values) -join ' / ') + ' のどちらか）' }
    if ([string]$e.impact) { $d += ' ／ 外した場合: ' + $e.impact }
    return $d
}
# 入力テンプレート（scrn_definition.xlsx）: 「画面一覧」「設定」「差し込み要素」「記入方法」の 4 シートを作る
function Build-TemplateXlsx([string]$path) {
    $cols = @($script:Spec.columns)
    $n = $cols.Count
    $sh = New-Sheet $script:Tpl.rows_sheet
    $sh.Selected = $true
    $total = 0
    for ($j = 0; $j -lt $n; $j++) { $sh.Widths[$j + 1] = [int]$cols[$j].width; $total += [int]$cols[$j].width }
    Put-Block $sh 1 1 $n $script:Tpl.rows_title 'title'
    $sh.H10[1] = 300
    Put-Block $sh 2 1 $n $script:Tpl.rows_note 'note'
    $sh.H10[2] = RowH10 (WrapLines $script:Tpl.rows_note $total)
    $lines = 1
    for ($j = 0; $j -lt $n; $j++) {
        $style = 'api_hdr'
        if ([bool]$cols[$j].required) { $style = 'api_hdr_req' }
        Put-Cell $sh 3 ($j + 1) $cols[$j].header $style
        $l = WrapLines $cols[$j].header ([int]$cols[$j].width)
        if ($l -gt $lines) { $lines = $l }
    }
    $sh.H10[3] = RowH10 $lines
    $lines = 1
    for ($j = 0; $j -lt $n; $j++) {
        Put-Cell $sh 4 ($j + 1) $cols[$j].hint 'hint'
        $l = WrapLines $cols[$j].hint ([int]$cols[$j].width)
        if ($l -gt $lines) { $lines = $l }
    }
    $sh.H10[4] = RowH10 $lines
    $r = 5
    foreach ($s in $script:Spec.sample_rows) {
        $lines = 1
        for ($j = 0; $j -lt $n; $j++) {
            $v = Get-RowValue $s $cols[$j].key
            Put-Cell $sh $r ($j + 1) $v 'cell'
            $l = WrapLines $v ([int]$cols[$j].width)
            if ($l -gt $lines) { $lines = $l }
        }
        $sh.H10[$r] = RowH10 $lines
        $r++
    }
    for ($k = 0; $k -lt [int]$script:Tpl.blank_rows; $k++) {
        for ($j = 0; $j -lt $n; $j++) { Put-Cell $sh $r ($j + 1) $null 'cell' }
        $sh.H10[$r] = RowH10 1
        $r++
    }
    $sh.FreezeRows = 4
    $sh.FreezeCols = 5
    $sh.Paper = 8
    $sh.FitWidth = 2
    $keys = New-Object System.Collections.Generic.List[string]
    foreach ($c in $cols) { $keys.Add($c.key) }
    $last = [int]$script:Tpl.validation_rows
    foreach ($pair in @(@('enabled', 'Y,N'), @('step_type', 'ログイン,業務,ログアウト'), @('request_type', '画面,Ajax'),
            @('method', 'GET,POST,PUT,PATCH,DELETE,HEAD,OPTIONS'), @('body_type', 'auto,form,multipart,json,xml,raw'), @('embedded', 'Y,N'))) {
        $cl = ColLetter ($keys.IndexOf($pair[0]) + 1)
        $sh.Validations.Add(@(($cl + '5:' + $cl + $last), $pair[1]))
    }
    # 設定
    $st = New-Sheet $script:Tpl.settings_sheet
    $widths = [int[]]@($script:Tpl.settings_widths)
    $wsum = 0
    for ($j = 0; $j -lt $widths.Length; $j++) { $st.Widths[$j + 1] = $widths[$j]; $wsum += $widths[$j] }
    Put-Block $st 1 1 5 $script:Tpl.settings_title 'title'
    $st.H10[1] = 300
    Put-Block $st 2 1 5 $script:Tpl.settings_note 'note'
    $st.H10[2] = RowH10 (WrapLines $script:Tpl.settings_note $wsum)
    $j = 0
    foreach ($h in $script:Tpl.settings_headers) { Put-Cell $st 3 ($j + 1) $h 'th'; $j++ }
    $st.H10[3] = RowH10 1
    $r = 4
    $cat = $null
    foreach ($s in $script:Spec.settings) {
        if ($s.category -cne $cat) {
            $cat = $s.category
            Put-Block $st $r 1 5 ('■ ' + $cat) 'cat'
            $st.H10[$r] = 220
            $r++
        }
        $d = [string]$s.default
        if ($d -ceq '') { $d = $script:Tpl.empty_default }
        $cells = @(@($s.key, 'key'), @($s.label, 'key'), @((Setting-TemplateValue $s), 'input'), @($d, 'key'), @($s.desc, 'td'))
        $lines = 1
        for ($j = 0; $j -lt 5; $j++) {
            Put-Cell $st $r ($j + 1) ([string]$cells[$j][0]) ([string]$cells[$j][1])
            $l = WrapLines ([string]$cells[$j][0]) $widths[$j]
            if ($l -gt $lines) { $lines = $l }
        }
        $st.H10[$r] = RowH10 $lines
        if (Has-Prop $s 'choices') { $st.Validations.Add(@(('C' + $r), (@($s.choices) -join ','))) }
        $r++
    }
    $st.FreezeRows = 3
    # 差し込み要素
    $se = New-Sheet $script:Tpl.elements_sheet
    $ew = [int[]]@($script:Tpl.elements_widths)
    $esum = 0
    for ($j = 0; $j -lt $ew.Length; $j++) { $se.Widths[$j + 1] = $ew[$j]; $esum += $ew[$j] }
    $nc = $ew.Length
    Put-Block $se 1 1 $nc $script:Tpl.elements_title 'title'
    $se.H10[1] = 300
    Put-Block $se 2 1 $nc $script:Tpl.elements_note 'note'
    $se.H10[2] = RowH10 (WrapLines $script:Tpl.elements_note $esum)
    $j = 0
    foreach ($h in $script:Tpl.elements_headers) { Put-Cell $se 3 ($j + 1) $h 'th'; $j++ }
    $se.H10[3] = RowH10 1
    $r = 4
    $k = 1
    foreach ($e in $script:Spec.elements) {
        $cells = @(@([string]$k, 'td_center'), @($e.key, 'key'), @($e.name, 'key'), @($e.cls, 'input'), @($e.mode, 'input'), @($e.jmeter, 'td'), @($e.settings, 'td'), @((Get-ElementDesc $e), 'td'))
        $lines = 1
        for ($j = 0; $j -lt $nc; $j++) {
            Put-Cell $se $r ($j + 1) ([string]$cells[$j][0]) ([string]$cells[$j][1])
            $l = WrapLines ([string]$cells[$j][0]) $ew[$j]
            if ($l -gt $lines) { $lines = $l }
        }
        $se.H10[$r] = RowH10 $lines
        $se.Validations.Add(@(('D' + $r), '必須,任意'))
        $se.Validations.Add(@(('E' + $r), (@($e.values) -join ',')))
        $r++
        $k++
    }
    $se.FreezeRows = 3
    $se.FreezeCols = 3
    $gdoc = Md-Parse (Expand-Md $script:Spec.template_guide_md)
    $sec = $gdoc.sections[0]
    $guide = Render-Section $script:Tpl.guide_sheet $sec.title $sec.blocks
    Save-Book @($sh, $st, $se, $guide) $path $script:Tpl.rows_title
}
# xlsx と同じ内容の Base64 文字列（ファイル名_base64.txt。改行なしの 1 行）を出力する
function Write-Base64Of([string]$xlsxPath) {
    $full = FullPath $xlsxPath
    $b64Path = [System.IO.Path]::Combine([System.IO.Path]::GetDirectoryName($full), [System.IO.Path]::GetFileNameWithoutExtension($full) + '_base64.txt')
    $b64 = [System.Convert]::ToBase64String([System.IO.File]::ReadAllBytes($full))
    Write-BytesFile $b64Path ([System.Text.Encoding]::ASCII.GetBytes($b64))
    return $b64Path
}

# ----------------------------------------------------------------------------- 利用方法（Markdown → Excel）
# 設定項目の一覧を Markdown の表にする
function Settings-TableMd {
    $out = New-Object System.Collections.Generic.List[string]
    $out.Add('<!-- cols: 14,26,22,18,62 -->')
    $out.Add('| 区分 | 設定キー | 設定項目 | 既定値 | 説明 |')
    $out.Add('|---|---|---|---|---|')
    foreach ($s in $script:Spec.settings) {
        $d = [string]$s.default
        if ($d -ceq '') { $d = $script:Tpl.empty_default }
        $desc = [string]$s.desc
        if (Has-Prop $s 'template') { $desc += '（テンプレートの記入例: ' + ([string]$s.template).Replace("`n", ' / ') + '）' }
        $out.Add('| ' + (Md-Cell $s.category) + ' | ' + (Md-Code $s.key) + ' | ' + (Md-Cell $s.label) + ' | ' + (Md-Cell $d) + ' | ' + (Md-Cell $desc) + ' |')
    }
    return ($out.ToArray() -join "`n")
}
# 画面一覧の列の説明を Markdown の表にする
function Columns-TableMd {
    $out = New-Object System.Collections.Generic.List[string]
    $out.Add('<!-- cols: 16,6,64,34 -->')
    $out.Add('| 列名 | 必須 | 説明 | 記入例 |')
    $out.Add('|---|---|---|---|')
    foreach ($c in $script:Spec.columns) {
        $req = ''
        if ([bool]$c.required) { $req = '○' }
        $out.Add('| ' + (Md-Cell $c.header) + ' | ' + $req + ' | ' + (Md-Cell $c.desc) + ' | ' + (Md-Code $c.example) + ' |')
    }
    return ($out.ToArray() -join "`n")
}
# 差し込み要素の一覧を Markdown の表にする
function Elements-TableMd {
    $out = New-Object System.Collections.Generic.List[string]
    $out.Add('<!-- cols: 20,24,7,9,58,40 -->')
    $out.Add('| 要素キー | 要素名（JMeter の要素） | 既定の区分 | 既定の差し込み | 内容 | 外した（OFF）場合の影響 |')
    $out.Add('|---|---|---|---|---|---|')
    foreach ($e in $script:Spec.elements) {
        $impact = [string]$e.impact
        if (-not $impact) { $impact = '（なし）' }
        $desc = [string]$e.desc
        if ([string]$e.settings) { $desc += '（関連する設定: ' + $e.settings + '）' }
        if (@($e.values).Count -lt 3) { $desc += '（差し込みは ' + (@($e.values) -join ' / ') + ' のどちらか）' }
        $out.Add('| ' + (Md-Code $e.key) + ' | ' + (Md-Cell ([string]$e.name + '（' + $e.jmeter + '）')) + ' | ' + $e.cls + ' | ' + $e.mode + ' | ' + (Md-Cell $desc) + ' | ' + (Md-Cell $impact) + ' |')
    }
    return ($out.ToArray() -join "`n")
}
# 利用方法のひな形の @@VERSION@@・@@DATE@@ と、表の埋め込み位置を置き換える
function Expand-Md([string]$md) {
    $md = $md.Replace('@@VERSION@@', $script:ToolVersion).Replace('@@DATE@@', (Get-Today))
    $md = $md.Replace('<!-- @SETTINGS_TABLE@ -->', (Settings-TableMd))
    $md = $md.Replace('<!-- @ELEMENTS_TABLE@ -->', (Elements-TableMd))
    return $md.Replace('<!-- @COLUMNS_TABLE@ -->', (Columns-TableMd))
}
# 利用方法（JMeter_Scrn_Usage_Guide.xlsx）と、同じ内容の Base64 文字列（_base64.txt）を出力する。戻り値: 出力したファイルの一覧
function Build-Manual([string]$outDir) {
    $md = Expand-Md $script:Spec.manual_md
    $base = Join-Path $outDir $script:Xl.manual_file
    $doc = Md-Parse $md
    $used = New-Object 'System.Collections.Generic.HashSet[string]'
    [void]$used.Add(([string]$script:Xl.cover_sheet).ToLowerInvariant())
    $names = New-Object System.Collections.Generic.List[string]
    foreach ($sec in $doc.sections) { $names.Add((Sheet-NameOf $sec.title $used)) }
    $sheets = New-Object System.Collections.Generic.List[object]
    $sheets.Add((Render-Cover $doc $names))
    for ($k = 0; $k -lt $doc.sections.Count; $k++) {
        $sec = $doc.sections[$k]
        $sheets.Add((Render-Section $names[$k] $sec.title $sec.blocks))
    }
    Save-Book $sheets ($base + '.xlsx') $doc.title
    $b64 = Write-Base64Of ($base + '.xlsx')
    return @(($base + '.xlsx'), $b64)
}

# ----------------------------------------------------------------------------- commands
# generate: 画面定義から JMX（と GUI 起動用バッチ・手順書・ウォームアップ・テストデータのサンプル）を生成する
function Invoke-Generate {
    if (-not $InputFile) { throw (New-ToolError '入力ファイルを -InputFile（-i）で指定してください（例: -i input\scrn_definition.xlsx）') }
    if (-not (Test-Path -LiteralPath $InputFile -PathType Leaf)) { throw (New-ToolError ('入力ファイルが見つかりません: ' + $InputFile)) }
    $out = $OutDir
    if (-not $out) { $out = 'output' }
    Write-Info ('入力ファイル: ' + $InputFile)
    $loaded = Load-Input $InputFile $SettingsFile $ElementsFile
    $cfg = Resolve-Settings $loaded[0]
    $el = Resolve-Elements $loaded[2] $cfg['gui_live_graphs']
    if ($JmxName) { $cfg['output_file'] = $JmxName }
    $rows = New-Object System.Collections.Generic.List[object]
    $i = 0
    foreach ($rec in $loaded[1]) {
        $r = Normalize-Row $rec $i $cfg $el
        if ($null -ne $r) { $rows.Add($r) }
        $i++
    }
    if ($rows.Count -eq 0) { throw (New-ToolError '有効な画面の定義が 1 行もありません') }
    $groups = Group-Rows $rows $cfg $el
    $loginGroups = @($groups | Where-Object { $_.step -ceq 'login' })
    if ($loginGroups.Count -eq 0 -and [string]$cfg['login_mode'] -ceq 'once') {
        Write-Info '設定 login_mode = once ですが、処理区分「ログイン」の行が無いため、すべての行を毎回実行します'
    }
    if (-not $el['cookie_manager'].on -and $loginGroups.Count -gt 0) { Write-Warn '処理区分「ログイン」の行がありますが、差し込み要素 cookie_manager（クッキー管理）が OFF です。ログインのセッションが保たれません' }
    if (-not (Test-Path -LiteralPath $out)) { [void](New-Item -ItemType Directory -Path $out) }
    Prepare-Data $cfg $el $out ([bool]$Force)
    $cv = Get-CsvVariables $cfg $el $out
    $outName = Safe-FileName $cfg['output_file'] 'scrn_test.jmx'
    if (-not $outName.ToLowerInvariant().EndsWith('.jmx', $script:Ord)) { $outName += '.jmx' }
    if ($outName -cne $cfg['output_file']) { Write-Info ('出力ファイル名: ' + $outName + '（指定値「' + $cfg['output_file'] + '」から変換）') }
    $ctx = @{ input = [System.IO.Path]::GetFileName($InputFile); date = (Get-Date).ToString('yyyy-MM-dd HH:mm:ss', $script:Inv)
        csv_vars = [string]$cv[0]; csv_skip_header = [bool]$cv[1]; plan_name = [string]$cfg['test_plan_name']
        jmx_name = $outName; jmx_stem = $outName.Substring(0, $outName.Length - 4); embedded_include = ''; once = $false; has_login = $false; clear = $true; login_mode = '' }
    $res = Build-ScrnJmx $cfg $rows $groups $el $ctx
    $path = Join-Path $out $outName
    Write-Jmx $path $res[0]
    Write-Warmup $path ([bool]$Force)
    $bat = Write-GuiBat $path $cfg
    $guide = Write-GuiGuide $path $cfg $el $groups $res[1] $ctx
    $nOn = 0
    foreach ($r in $rows) { if ($r.enabled) { $nOn++ } }
    Write-Info ('画面操作: ' + $groups.Count + ' 件 / リクエスト: ' + $rows.Count + ' 件（有効 ' + $nOn + ' / 無効 ' + ($rows.Count - $nOn) + '）')
    $elOff = New-Object System.Collections.Generic.List[string]
    $elDis = New-Object System.Collections.Generic.List[string]
    foreach ($e in $script:Spec.elements) { $x = $el[[string]$e.key]; if ($x.mode -ceq 'OFF') { $elOff.Add($e.key) } elseif ($x.mode -ceq 'DISABLE') { $elDis.Add($e.key) } }
    $elText = '差し込み要素: ' + ($script:Spec.elements.Count - $elOff.Count) + ' 件を生成'
    if ($elDis.Count -gt 0) { $elText += '（無効: ' + ($elDis.ToArray() -join ', ') + '）' }
    if ($elOff.Count -gt 0) { $elText += ' / 生成しない: ' + ($elOff.ToArray() -join ', ') }
    Write-Info $elText
    $loginText = $script:CM.login_none
    if ($ctx.has_login) { if ($ctx.once) { $loginText = $script:CM.login_once } else { $loginText = $script:CM.login_each } }
    Write-Info ('ログイン方式: ' + $loginText)
    Write-Info ('JMX を生成しました: ' + $path)
    Write-Host ''
    Write-Host '次の手順（JMeter の GUI で実行）:'
    Write-Host ('  1. GUI で開く   : ' + $bat + '（ダブルクリック）')
    Write-Host ('                    または .\jmeter_scrn_tool.bat gui -t "' + $path + '"')
    Write-Host '  2. 共通変数（THREADS・RAMP_UP・LOOPS・HOST など）を確認し、メニュー［実行］→［全て消去］（Ctrl+E）'
    Write-Host '  3. 「開始」ボタン（緑の右向き矢印。Ctrl+R）で実行し、集計レポートなど有効なリスナーで監視'
    Write-Host '  4. 「停止」（Ctrl+.）または「シャットダウン」（Ctrl+,）で停止（ループ回数 -1 = 無限の場合）'
    Write-Host ('  5. 結果フォルダ（' + ([string]$cfg['result_dir']).TrimEnd('/', '\') + '/' + $ctx.jmx_stem + '_日時/。~ は JMX のフォルダ）を .\jmeter_report.bat -i で Excel レポートに')
    Write-Host ('  手順の詳細: ' + $guide)
    if ($script:Warnings.Count -gt 0) { Write-Host ''; Write-Host ('警告が ' + $script:Warnings.Count + ' 件あります（[WARN] を確認してください）') -ForegroundColor Yellow }
    return 0
}
# init: 入力テンプレート（Excel・CSV・設定 CSV・差し込み要素 CSV）を作成する
function Invoke-Init {
    $out = $OutDir
    if (-not $out) { $out = 'input' }
    if (-not (Test-Path -LiteralPath $out)) { [void](New-Item -ItemType Directory -Path $out) }
    $xlsx = Join-Path $out 'scrn_definition.xlsx'
    Write-IfAbsent $xlsx ([bool]$Force) { param($p) Build-TemplateXlsx $p; $b = Write-Base64Of $p; Write-Info ('同じ内容の Base64 文字列を作成しました: ' + $b) }
    Write-IfAbsent (Join-Path $out 'scrn_definition.csv') ([bool]$Force) { param($p) Write-TextFile $p (To-Csv (Template-Rows)) $true }
    Write-IfAbsent (Join-Path $out 'scrn_definition_settings.csv') ([bool]$Force) { param($p) Write-TextFile $p (To-Csv (Template-SettingsRows)) $true }
    Write-IfAbsent (Join-Path $out 'scrn_definition_elements.csv') ([bool]$Force) { param($p) Write-TextFile $p (To-Csv (Template-ElementsRows)) $true }
    Write-Host ''
    Write-Host '次の手順: テンプレートに画面の操作を記入し、generate コマンドで JMX を生成します。'
    Write-Host ('  .\jmeter_scrn_tool.bat generate -i ' + $xlsx)
    return 0
}
# manual: 利用方法（Excel）と、同じ内容の Base64 文字列を出力する
function Invoke-Manual {
    $out = $OutDir
    if (-not $out) { $out = 'docs' }
    if (-not (Test-Path -LiteralPath $out)) { [void](New-Item -ItemType Directory -Path $out) }
    foreach ($p in (Build-Manual $out)) { Write-Info ('作成しました: ' + $p) }
    return 0
}
# 環境の設定（jmeter_home / java_home / heap）を読むファイル（-SettingsFile → input\scrn_definition.xlsx → input\scrn_definition_settings.csv）
function Get-EnvSettings {
    $path = $SettingsFile
    if (-not $path) {
        $bases = New-Object System.Collections.Generic.List[string]
        $bases.Add((Get-Location).ProviderPath)
        if ($PSScriptRoot) { $bases.Add($PSScriptRoot) }
        foreach ($b in $bases) {
            foreach ($rel in @('input\scrn_definition.xlsx', 'input\scrn_definition_settings.csv')) {
                $c = Join-Path $b $rel
                if (Test-Path -LiteralPath $c -PathType Leaf) { $path = $c; break }
            }
            if ($path) { break }
        }
    }
    $raw = New-Object 'System.Collections.Generic.Dictionary[string,string]'
    if ($path) {
        try { $raw = Read-SettingsFile $path; Write-Info ('環境の設定: ' + $path) } catch [System.InvalidOperationException] { Write-Warn ('環境の設定を読めません（既定値を使います）: ' + $_.Exception.Message) }
    }
    $env2 = @{}
    foreach ($k in @('jmeter_home', 'java_home', 'heap')) {
        $v = ''
        if ($raw.ContainsKey($k)) { $v = Strip-OuterQuotes ([string]$raw[$k]) }
        $env2[$k] = $v
    }
    return $env2
}
# gui: JMeter の GUI を起動して JMX を開く（開始ボタンで実行するのは利用者）
function Invoke-Gui {
    $jmxPath = $Jmx
    if (-not $jmxPath) {
        $cands = @(Get-ChildItem -LiteralPath 'output' -Filter '*.jmx' -File -ErrorAction SilentlyContinue | Sort-Object LastWriteTime -Descending)
        if ($cands.Count -eq 0) { throw (New-ToolError 'JMX を -Jmx（-t）で指定してください（例: -t output\scrn_test.jmx）') }
        $jmxPath = $cands[0].FullName
        Write-Info ('JMX を指定していないため、output の最も新しい JMX を開きます: ' + $jmxPath)
    }
    if (-not (Test-Path -LiteralPath $jmxPath -PathType Leaf)) { throw (New-ToolError ('JMX ファイルが見つかりません: ' + $jmxPath)) }
    $full = FullPath $jmxPath
    $envs = Get-EnvSettings
    $jh = $JMeterHome
    if (-not $jh) { $jh = $envs['jmeter_home'] }
    $home2 = Find-JMeterHome $jh
    if (-not $home2) { throw (New-ToolError 'JMeter が見つかりません。設定 jmeter_home・環境変数 JMETER_HOME・-JMeterHome のどれかで JMeter のフォルダを指定してください') }
    if ($envs['java_home']) {
        if (-not (Test-Path -LiteralPath (Join-Path $envs['java_home'] 'bin'))) { Write-Warn ('設定 java_home のフォルダに bin がありません: ' + $envs['java_home']) }
        $env:JAVA_HOME = $envs['java_home']
        $env:PATH = (Join-Path $envs['java_home'] 'bin') + ';' + $env:PATH
    }
    $java = Find-Java
    if (-not $java) { throw (New-ToolError 'Java が見つかりません。Java 17 以上をインストールし、設定 java_home または環境変数 JAVA_HOME を指定してください') }
    $jv = Get-JavaVersion $java
    $heapV = $Heap
    if (-not $heapV -and $env:HEAP) { $heapV = $env:HEAP }
    if (-not $heapV) { $heapV = $envs['heap'] }
    if (-not $heapV) { $heapV = Setting-Default 'heap' }
    if ([regex]::IsMatch($heapV, '^[0-9]+[mMgG]$')) { $heapV = '-Xms' + $heapV + ' -Xmx' + $heapV + ' -XX:MaxMetaspaceSize=256m' }
    $env:HEAP = $heapV
    $dir = [System.IO.Path]::GetDirectoryName($full)
    $logDir = Join-Path $dir 'results'
    if (-not (Test-Path -LiteralPath $logDir)) { [void](New-Item -ItemType Directory -Path $logDir) }
    $log = Join-Path $logDir 'jmeter_gui.log'
    $argList = New-Object System.Collections.Generic.List[string]
    $argList.Add('-t'); $argList.Add('"' + $full + '"')
    $argList.Add('-j'); $argList.Add('"' + $log + '"')
    foreach ($p in $Prop) {
        foreach ($kv in ([string]$p).Split(',')) {
            $t = $kv.Trim()
            if (-not $t) { continue }
            if (-not [regex]::IsMatch($t, '^[A-Za-z_][A-Za-z0-9_.\-]*=')) { throw (New-ToolError ('-Prop は「名前=値」で指定してください: ' + $t)) }
            $argList.Add('"-J' + $t + '"')
        }
    }
    $bat = Join-Path $home2 'bin\jmeter.bat'
    Write-Info ('JMeter : ' + $home2 + '（' + (Get-JMeterVersion (Join-Path $home2 'bin\ApacheJMeter.jar')) + '）')
    Write-Info ('Java   : ' + $java + '（' + $jv + '）')
    Write-Info ('HEAP   : ' + $heapV)
    Write-Info ('JMX    : ' + $full)
    Write-Info ('ログ   : ' + $log)
    if ($DryRun) { Write-Info ('起動するコマンド: "' + $bat + '" ' + ($argList.ToArray() -join ' ')); return 0 }
    [void](Start-Process -FilePath $bat -ArgumentList ($argList.ToArray() -join ' ') -WorkingDirectory $dir)
    Write-Host ''
    Write-Host 'JMeter の GUI を起動しました（表示まで数十秒かかることがあります）。'
    Write-Host '  1. 共通変数（THREADS・RAMP_UP・LOOPS・HOST など）を確認し、メニュー［実行］→［全て消去］（Ctrl+E）'
    Write-Host '  2. 「開始」ボタン（緑の右向き矢印。Ctrl+R）で実行し、集計レポートなど有効なリスナーで監視'
    Write-Host '  3. 「停止」（Ctrl+.）または「シャットダウン」（Ctrl+,）で停止'
    Write-Host ('  4. 結果: ' + $dir + '\results\（JMX名_日時のフォルダ）→ .\jmeter_report.bat -i で Excel レポート')
    return 0
}
function Show-Usage {
    Write-Host @'
jmeter_scrn_tool.ps1 - 画面テスト用 JMX の生成ツール（JMeter の GUI で実行・監視・停止する画面テスト）
（.ps1 の実行が禁止されている環境では jmeter_scrn_tool.bat から実行してください）

使い方:
  jmeter_scrn_tool.bat init     [-OutDir フォルダ] [-Force]
      入力テンプレート（scrn_definition.xlsx と同じ内容の _base64.txt・scrn_definition.csv・
      _settings.csv・_elements.csv）を作成します（既定: input）

  jmeter_scrn_tool.bat generate -InputFile 入力ファイル [-SettingsFile 設定] [-ElementsFile 差し込み要素] [-OutDir フォルダ] [-JmxName ファイル名] [-Force]
      画面定義（Excel / CSV）から、JMeter の GUI で実行する画面テストの JMX を生成します（既定: output）
        -InputFile（-i）     入力ファイル（.xlsx = 「画面一覧」「設定」「差し込み要素」シート / .csv = 画面一覧）
        -SettingsFile（-s）  設定（.xlsx の「設定」シート / CSV。省略時: Excel は「設定」シート、CSV は「入力ファイル名_settings.csv」）
        -ElementsFile（-e）  差し込み要素（.xlsx の「差し込み要素」シート / CSV。省略時: Excel は「差し込み要素」シート、
                             CSV は「入力ファイル名_elements.csv」。無ければ既定の区分・差し込み）
        -OutDir（-o）        出力先フォルダ
        -JmxName（-n）       出力する JMX のファイル名（設定 output_file より優先。例: -n order_scrn.jmx）
        -Force（-f）         テストデータのサンプル（data\users.csv）・ウォームアップ（warmup\）を作り直す
      出力: JMX・JMX名_gui.bat（GUI で開くバッチ）・JMX名_gui_guide.txt（GUI での実行手順）・warmup\・data\

  jmeter_scrn_tool.bat gui [-Jmx JMX] [-SettingsFile 設定] [-JMeterHome DIR] [-Heap SIZE] [-Prop 名前=値,...] [-DryRun]
      JMeter の GUI を起動して JMX を開きます（開始ボタンで実行・停止ボタンで停止するのは GUI の操作です）
        -Jmx（-t）           開く JMX（省略時: output の最も新しい JMX）
        -SettingsFile（-s）  環境の設定（jmeter_home / java_home / heap）を読むファイル（既定: input\scrn_definition.xlsx）
        -JMeterHome DIR      JMeter のフォルダ（省略時: 設定 jmeter_home → JMETER_HOME → PATH → C:\apache-jmeter-5.6.3 等）
        -Heap SIZE           JVM ヒープ（例: 2g / "-Xms2g -Xmx2g"。省略時: 環境変数 HEAP → 設定 heap）
        -Prop 名前=値,...    JMeter のプロパティ（例: -Prop THREADS=10,LOOPS=1。共通変数の ${__P(名前,既定値)} に入ります）
        -DryRun              起動するコマンドを表示するだけで起動しない

  jmeter_scrn_tool.bat manual   [-OutDir フォルダ]
      利用方法（JMeter_Scrn_Usage_Guide.xlsx。Meiryo UI・モノトーン）と、まったく同じ内容の
      Base64 文字列（JMeter_Scrn_Usage_Guide_base64.txt）を出力します（既定: docs）

  jmeter_scrn_tool.bat help | version

例:
  jmeter_scrn_tool.bat init
  jmeter_scrn_tool.bat generate -i input\scrn_definition.xlsx
  jmeter_scrn_tool.bat generate -i input\scrn_definition.csv -n order_scrn.jmx
  jmeter_scrn_tool.bat gui -t output\scrn_test.jmx
  jmeter_scrn_tool.bat gui -t output\scrn_test.jmx -Prop THREADS=1,LOOPS=1,THINK_TIME_RATE=0
  jmeter_report.bat -i output\results\scrn_test_20261218_100000
  jmeter_base64_decode.bat docs\JMeter_Scrn_Usage_Guide_base64.txt
'@
}

# ----------------------------------------------------------------------------- main
$exitCode = 0
try {
    if ($DryRun -and $Command -notin @('gui')) { throw (New-ToolError ($Command + ' では -DryRun を指定できません')) }
    switch ($Command.ToLowerInvariant()) {
        'init' { $exitCode = Invoke-Init }
        'generate' { $exitCode = Invoke-Generate }
        'gui' { $exitCode = Invoke-Gui }
        'manual' { $exitCode = Invoke-Manual }
        'help' { Show-Usage }
        '-h' { Show-Usage }
        '--help' { Show-Usage }
        'version' { Write-Host ('jmeter_scrn_tool ' + $script:ToolVersion) }
        default { Write-Host ('[ERROR] 不明なコマンドです: ' + $Command) -ForegroundColor Red; Show-Usage; $exitCode = 1 }
    }
} catch [System.InvalidOperationException] {
    Write-Host ('[ERROR] ' + $_.Exception.Message) -ForegroundColor Red
    $exitCode = 1
} catch {
    Write-Host ('[ERROR] ' + $_.Exception.Message) -ForegroundColor Red
    Write-Host ('        (' + $_.InvocationInfo.PositionMessage.Trim() + ')') -ForegroundColor DarkGray
    $exitCode = 1
}
exit $exitCode
