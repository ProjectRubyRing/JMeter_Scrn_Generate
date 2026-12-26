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
  .\jmeter_scrn_tool.bat controller-guide
#>
param(
    [Parameter(Position = 0)][string]$Command = 'help',
    [Alias('i')][string]$InputFile = '',
    [Alias('s')][string]$SettingsFile = '',
    [Alias('e')][string]$ElementsFile = '',
    [Alias('c')][string]$ControllersFile = '',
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
$script:SpecReady = $false
$script:Utf8NoBom = New-Object System.Text.UTF8Encoding($false)
[System.Text.RegularExpressions.Regex]::CacheSize = 256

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
   "key": "startup_delay",
   "label": "開始遅延(秒)",
   "default": "",
   "type": "int",
   "desc": "スレッドグループの開始を遅らせる秒数（指定するとスケジューラを有効化します。空欄 = すぐ開始）。共通変数 STARTUP_DELAY（-JSTARTUP_DELAY）"
  },
  {
   "category": "負荷",
   "key": "same_user_on_next_iteration",
   "label": "反復ごとに同一ユーザー扱い",
   "default": "true",
   "type": "bool",
   "choices": [
    "true",
    "false"
   ],
   "desc": "true = スレッドグループの各ループを同一ユーザーとして扱う（既定）/ false = 反復ごとに別ユーザーとして扱う（JMeter 5.6.3 の Thread Group 設定）"
  },
  {
   "category": "負荷",
   "key": "delay_thread_creation",
   "label": "必要時までスレッド作成を遅延",
   "default": "false",
   "type": "bool",
   "choices": [
    "true",
    "false"
   ],
   "desc": "true = スレッドを必要になるまで作成しない（Delay Thread creation until needed。ランプアップが長い大規模試験で初期メモリ消費を抑えます）"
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
   "desc": "差し込み要素 throughput_timer（スループット制御）の目標値（全スレッドの HTTP リクエストの合計。思考時間は数えません。-JTHROUGHPUT）"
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
   "allow_empty": true,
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
   "category": "非同期・Ajax",
   "key": "ajax_requested_with",
   "label": "AjaxにX-Requested-Withを付与",
   "default": "true",
   "type": "bool",
   "choices": [
    "true",
    "false"
   ],
   "desc": "true = 種別「Ajax」（非同期）の行に X-Requested-With: XMLHttpRequest ヘッダを自動付与（既定）/ false = 自動付与しない（fetch API 等で不要な場合）。行のヘッダや common_headers の指定がある場合はそちらを優先"
  },
  {
   "category": "非同期・Ajax",
   "key": "ajax_accept",
   "label": "AjaxのAcceptヘッダ",
   "default": "application/json, text/javascript, */*; q=0.01",
   "type": "text",
   "allow_empty": true,
   "desc": "種別「Ajax」（非同期）の行に自動付与する Accept ヘッダ。空欄 = 自動付与しない（ブラウザ共通ヘッダのまま）。行のヘッダや common_headers の指定がある場合はそちらを優先"
  },
  {
   "category": "非同期・Ajax",
   "key": "required_extract_failure_action",
   "label": "必須抽出(!)失敗時の動作",
   "default": "next_iteration",
   "type": "enum",
   "choices": [
    "next_iteration",
    "continue",
    "stop_thread"
   ],
   "desc": "抽出の変数名先頭に「!」を付けた必須抽出（非同期 DOM の後続 GET で使う ID 等の取得）が失敗したときの動作。next_iteration = 失敗として記録し、この反復の残りを飛ばす（既定）/ continue = 失敗として記録して続行 / stop_thread = 失敗にしてスレッドを停止"
  },
  {
   "category": "非同期・Ajax",
   "key": "async_poll_interval_ms",
   "label": "非同期ポーリング間隔(ms)",
   "default": "1000",
   "type": "int",
   "desc": "ロジックコントローラ「poll」（非同期完了待ちポーリング）で interval_ms を省略したときの既定の待機時間（ms）。0 = 待機なし"
  },
  {
   "category": "非同期・Ajax",
   "key": "async_poll_max_count",
   "label": "非同期ポーリング最大回数",
   "default": "10",
   "type": "int",
   "desc": "ロジックコントローラ「poll」（非同期完了待ちポーリング）で max_count を省略したときの既定の最大確認回数（無限ループ防止の上限）"
  },
  {
   "category": "画面検証",
   "key": "error_texts",
   "label": "共通エラー文字列",
   "default": "システムエラー,Internal Server Error",
   "type": "text",
   "allow_empty": true,
   "desc": "差し込み要素 error_page_check（共通エラー画面検出）: すべての画面の応答にこの文字列のどれかが含まれていれば失敗にします（カンマ区切り。文字としてのカンマは \\,）。空欄 = 生成しない"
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
   "allow_empty": true,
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
   "default": "false",
   "type": "bool",
   "choices": [
    "true",
    "false"
   ],
   "desc": "false = 結果ツリーに正常・エラーをすべて表示（既定）/ true = 失敗したリクエストだけを表示（長時間・多スレッド実行で GUI の負担を抑えたい場合）"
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
   "key": "controller",
   "header": "コントローラ",
   "aliases": [
    "controller",
    "controller_id",
    "コントローラid",
    "ロジックコントローラ",
    "logic_controller",
    "制御"
   ],
   "required": false,
   "width": 18,
   "hint": "LC01 / loop:3 / req:poll:STATUS=DONE 等（空欄可）",
   "desc": "この画面操作（またはリクエスト）を囲むロジックコントローラ。「ロジックコントローラ」シートのコントローラID（例: LC01）、または簡易指定（例: loop:3 / loop:3|検索ループ / if:${__jexl3(...)} / once / foreach:ITEM_ID->CUR_ID / throughput:30% / req:poll:JOB_STATUS=DONE;max_count=10;interval_ms=1000 / req:while:${__groovy(...)};interval_ms=1000）。入れ子は親コントローラIDまたは「>」/改行で連結（例: LC01 > LC02）。同じ指定の連続する行を 1 つのコントローラにまとめます",
   "example": "LC01"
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
   "hint": "画面 / Ajax / デバッグ",
   "desc": "画面 = 画面（HTML）の取得・フォームの送信（埋め込みリソースを取得）/ Ajax（非同期も可）= 画面内の非同期通信（XMLHttpRequest・fetch。設定「非同期・Ajax」に従いヘッダを付与し、埋め込みリソースは取得しない）/ デバッグ = URL 空欄の単独行として Debug Sampler（変数確認）を挿入。空欄 = 画面",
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
   "key": "pre_wait_ms",
   "header": "リクエスト前待機(ms)",
   "aliases": [
    "pre_wait_ms",
    "request_wait_ms",
    "async_wait_ms",
    "非同期待機(ms)",
    "リクエスト待機(ms)",
    "前待機(ms)",
    "リクエスト前待機"
   ],
   "required": false,
   "width": 11,
   "hint": "1000 / 500-1500（空欄可）",
   "desc": "このリクエストを送る直前に待つ時間（ms）。非同期 Ajax の実行間隔や While ポーリング内の待機に使います（HTTP リクエストの直下に Constant Timer / Uniform Random Timer を生成）。空欄・0 = 待機なし",
   "example": "1000"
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
   "hint": "変数名=正規表現（必須は !変数名=式 / 全件は 変数名[-1]=式）",
   "desc": "応答から ( ) 内を抽出して変数に設定（見つからない場合は NOT_FOUND）。必須抽出（非同期 DOM の後続 GET 等で値が取れないときに失敗にして残りを飛ばす）は先頭に「!」を付けて「!変数名=正規表現」。全件抽出（ForEach Controller 用）は「変数名[-1]=正規表現」（または 変数名[*]=正規表現）、ランダム 1 件は 変数名[0]=正規表現、N 番目は 変数名[N]=正規表現",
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
   "hint": "変数名=CSSセレクタ@属性（必須は !変数名=式 / 全件は 変数名[-1]=...）",
   "desc": "画面の HTML から CSS セレクタで値を取り出して変数に設定（CSS Selector Extractor）。@属性 を付けると属性値、付けないと要素の文字列（例: ITEM_ID=input[name=itemId]@value / TITLE=h1）。必須抽出は !変数名=式、全件抽出は 変数名[-1]=式。見つからない場合は NOT_FOUND",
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
   "hint": "変数名=JSONPath（必須は !変数名=式 / 全件は 変数名[-1]=...）",
   "desc": "Ajax の応答 JSON から値を抽出して変数に設定（見つからない場合は NOT_FOUND）。必須抽出は !変数名=JSONPath、全件抽出（ForEach Controller 用）は 変数名[-1]=JSONPath",
   "example": "NOTICE_COUNT=$.count"
  },
  {
   "key": "add_vars",
   "header": "変数加算",
   "aliases": [
    "add_vars",
    "add",
    "increment",
    "加算",
    "加算変数"
   ],
   "required": false,
   "width": 24,
   "hint": "加算後の変数=加算する変数+数値",
   "desc": "変数の値に数値を加算し、別の変数（同じ変数でも可）に設定します。このリクエストの抽出の後に実行するため、次の行から ${加算後の変数} で使えます。引く場合は「-数値」、複数はセル内改行で区切ります。0 埋めの値は桁数を保ちます（00099 に +1 → 00100）。+001 のように数値を 0 埋めで書くと、その桁数にそろえます。値が整数でない場合は NOT_FOUND",
   "example": "NEXT_ID=ITEM_ID+1"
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
   "key": "debug_sampler",
   "header": "デバッグサンプラー",
   "aliases": [
    "debug_sampler",
    "debug",
    "デバッグ",
    "デバッグサンプラ",
    "変数確認"
   ],
   "required": false,
   "width": 16,
   "hint": "Y / N / 前 / 後 / 前後 / DISABLE",
   "desc": "このリクエストの位置に Debug Sampler（変数確認）を追加します。空欄・N = 追加しない / Y・後 = リクエスト直後に追加（抽出後の変数確認に便利）/ 前 = リクエスト直前に追加 / 前後 = 直前と直後の両方に追加 / DISABLE = 無効状態で直後に追加（GUI で有効化可）。末尾に「;props=true」「;sys=true」「;vars=false」で表示項目、「|表示名」で任意の名前を指定できます。URL を空欄にして Y 等を指定（または種別=デバッグ）すると、その位置に単独の Debug Sampler を挿入します",
   "example": "Y"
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
   "key": "logic_controller",
   "name": "ロジックコントローラ",
   "jmeter": "Loop / If / While / ForEach / Once Only / Simple 等",
   "cls": "任意",
   "mode": "ON",
   "values": [
    "ON",
    "OFF"
   ],
   "settings": "（「ロジックコントローラ」シート・画面一覧の「コントローラ」列）",
   "desc": "「ロジックコントローラ」シートと画面一覧の「コントローラ」列で指定した Loop / If / While / ForEach / Once Only / Throughput / Switch / Random / Random Order / Interleave / Runtime / Critical Section / Simple / Transaction / Include コントローラを生成します",
   "impact": "画面一覧に指定したロジックコントローラを生成せず、配下の画面操作をそのまま 1 回ずつ順番に実行します（1 回通しの動作確認に使えます）"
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
   "jmeter": "JSR223 Timer",
   "cls": "任意",
   "mode": "DISABLE",
   "values": [
    "ON",
    "OFF",
    "DISABLE"
   ],
   "settings": "throughput_per_min",
   "desc": "全スレッドの HTTP リクエストの合計を、1 分あたり一定の件数以下に抑えます（無効で生成するため、使う場合は GUI で有効にします）",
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
   "desc": "正常・エラーを含むすべてのリクエストの送信内容・応答（画面の HTML）を GUI で確かめます（既定はすべて表示。エラーのみにする場合は設定 view_tree_errors_only = true）",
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
   "desc": "反復の最後に全変数を結果ツリーに表示します（無効で生成するため、使う場合は GUI で有効にします。特定の画面操作・リクエストの位置に追加する場合は画面一覧の「デバッグサンプラー」列を使用します）",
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
   "css_extract": "SEARCH_ID=input[name=searchId]@value",
   "add_vars": "NEXT_ID=ITEM_ID+1",
   "comment": "抽出した ${ITEM_ID} に 1 を加算した値は、次の行から ${NEXT_ID} で使えます（変数加算の記入例）"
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
  },
  {
   "no": "#非同期1",
   "enabled": "Y",
   "screen_id": "SC05",
   "screen_name": "商品プレビュー",
   "action": "表示ボタン押下",
   "request_type": "画面",
   "name": "表示準備",
   "method": "POST",
   "url": "/prepare",
   "expected_status": "200",
   "css_extract": "!TICKET=#slot@data-ticket",
   "comment": "非同期 DOM 書き換えの記入例（使う場合は No の「#」を消す）。画面から必須抽出（!）で一時チケットを取得"
  },
  {
   "no": "#非同期2",
   "enabled": "Y",
   "screen_id": "SC05",
   "screen_name": "商品プレビュー",
   "action": "表示ボタン押下",
   "request_type": "Ajax",
   "name": "選択データ",
   "method": "GET",
   "url": "/api/selection",
   "query": "ticket=${TICKET}",
   "expected_status": "200",
   "json_extract": "!ITEM_ID=$.item.id\n!LABEL=$.item.label",
   "comment": "非同期通信（Ajax）の応答 JSON から後続 GET に使う値を必須抽出（!）。未取得なら後続 GET を送らず失敗にします"
  },
  {
   "no": "#非同期3",
   "enabled": "Y",
   "screen_id": "SC05",
   "screen_name": "商品プレビュー",
   "action": "表示ボタン押下",
   "request_type": "画面",
   "name": "プレビュー",
   "method": "GET",
   "url": "/preview",
   "query": "key=ITEM-${ITEM_ID}&label=${LABEL}",
   "expected_status": "200",
   "expected_text": "プレビュー完了",
   "comment": "JavaScript が非同期 DOM 書き換えで生成する iframe / リンクの GET を同じ画面操作にまとめて再現"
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
  "throughput": "@@P@@ スループット制御 (JSR223 Timer)",
  "login_if": "@@P@@ ログイン・未ログインのときだけ実行 (If Controller)",
  "logout_off": "[任意] ログアウト・初回のみログインのため無効 (Simple Controller)",
  "login_judge": "@@P@@ @@ID@@ ログイン結果の判定 (JSR223 Assertion)",
  "think": "@@P@@ @@ID@@ 思考時間 @@TEXT@@ (Flow Control Action)",
  "think_timer": "@@P@@ @@ID@@ 思考時間 @@TEXT@@ (Uniform Random Timer)",
  "req_headers": "[任意] @@ID@@ ヘッダ (HTTP Header Manager)",
  "req_pre_wait": "[任意] @@ID@@ リクエスト前待機 @@TEXT@@ (Constant Timer)",
  "req_pre_wait_rand": "[任意] @@ID@@ リクエスト前待機 @@TEXT@@ (Uniform Random Timer)",
  "req_pre": "[任意] @@ID@@ 前処理 (JSR223 PreProcessor)",
  "req_regex": "[任意] @@ID@@ 正規表現抽出 @@VAR@@ (Regular Expression Extractor)",
  "req_css": "[任意] @@ID@@ CSS抽出 @@VAR@@ (CSS Selector Extractor)",
  "req_json": "[任意] @@ID@@ JSON抽出 @@VAR@@ (JSON Extractor)",
  "req_reset": "[任意] @@ID@@ 必須抽出の初期化 (JSR223 PostProcessor)",
  "req_required": "[任意] @@ID@@ 必須抽出の確認 (JSR223 Assertion)",
  "poll_init": "[任意] @@NAME@@ ポーリング初期化 (JSR223 Sampler)",
  "poll_while": "[任意] @@NAME@@ ポーリング反復 (While Controller)",
  "poll_timer": "[任意] @@NAME@@ ポーリング間隔 @@MS@@ms (JSR223 Timer)",
  "poll_ctimer": "[任意] @@NAME@@ ポーリング待機 @@MS@@ms (Constant Timer)",
  "poll_check": "[任意] @@NAME@@ ポーリング回数・状態確認 (JSR223 Assertion)",
  "ctrl_timer": "[任意] @@NAME@@ 待機間隔 @@MS@@ms (Constant Timer)",
  "req_add": "[任意] @@ID@@ 変数加算 @@VAR@@ (JSR223 PostProcessor)",
  "req_post": "[任意] @@ID@@ 後処理 (JSR223 PostProcessor)",
  "req_status": "@@P@@ @@ID@@ ステータス検証 @@CODES@@ (Response Assertion)",
  "req_text": "@@P@@ @@ID@@ 画面検証 (Response Assertion)",
  "req_error": "@@P@@ @@ID@@ エラー文字列検出 (Response Assertion)",
  "req_duration": "@@P@@ @@ID@@ 応答時間検証 @@MS@@ms (Duration Assertion)",
  "req_debug": "[任意] @@ID@@ 変数確認@@SUFFIX@@ (Debug Sampler)",
  "req_debug_custom": "[任意] @@ID@@ @@LABEL@@@@SUFFIX@@ (Debug Sampler)",
  "standalone_debug": "[任意] @@LABEL@@ (Debug Sampler)",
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
  "throughput": "@@P@@ スループット制御。全スレッドの HTTP リクエストの合計を 1 分あたり -JTHROUGHPUT 件（既定 @@VALUE@@。パラメータ欄）以下に抑えます。思考時間・デバッグサンプラーは件数に数えません。\n無効の場合は、使うときに右クリック → 有効（Enable）にしてください。",
  "login_if": "@@P@@ 初回のみログイン（設定 login_mode = once）: 未ログイン（変数 SCRN_LOGGED_IN が true でない）のときだけ、配下のログインの画面操作を実行します。\nログインに成功すると SCRN_LOGGED_IN = true になり、次の反復からはログインを飛ばします。セッション切れを検出すると false に戻り、ログインし直します。",
  "logout_off": "[任意] 初回のみログイン（login_mode = once）では反復のたびにログアウトしないため、ログアウトの画面操作を無効で生成しています。\n無限ループを停止ボタンで止めるため、ログアウトは送信されません。必要な場合は右クリック → 有効（Enable）にしてください。",
  "login_judge": "@@P@@ 各 HTTP リクエストの成否を記録し、区間の最後ですべて成功ならログイン成功（${SCRN_LOGGED_IN} = true）。失敗の場合の動作: @@ACTION@@（設定 login_failure_action）。\nログインの行の「画面検証文字列」に、ログイン後の画面にだけある文字列を書いてください。",
  "tx": "画面操作 @@ID@@: @@DESC@@（画面一覧の @@ROWS@@）。配下のリクエストの応答時間の合計を、この名前で計測します（思考時間は含みません）。",
  "tx_plain": "画面操作 @@ID@@: @@DESC@@（画面一覧の @@ROWS@@）",
  "think": "@@P@@ 画面操作 @@ID@@ の後の思考時間（ユーザーが画面を見て次の操作をするまでの時間）: @@TEXT@@ × 共通変数 THINK_TIME_RATE（%）。\nFlow Control Action はサンプルを記録しないため、レポートの件数・応答時間に影響しません。",
  "sampler": "@@ID@@: @@METHOD@@ @@URL@@（画面一覧 @@ROW@@ 行目@@NO@@・処理区分 @@STEP@@・種別 @@TYPE@@）",
  "req_headers": "[任意] このリクエストだけに付けるヘッダ。",
  "req_pre_wait": "[任意] 画面一覧の「リクエスト前待機(ms)」で指定した待機時間（@@TEXT@@）。このリクエストの送信直前に待機します。",
  "req_pre": "[任意] このリクエストの直前に実行（Groovy）。",
  "poll_init": "[任意] 非同期ポーリング開始前に回数変数と状態変数を初期化します（SampleResult.setIgnore() により JTL・レポートには記録されません）。",
  "poll_timer": "[任意] ポーリングの 2 回目以降に @@MS@@ ミリ秒待機します（1 回目は待機せず即座に確認します）。",
  "poll_ctimer": "[任意] ポーリングの各回の送信前に @@MS@@ ミリ秒待機します。",
  "poll_check": "[任意] ポーリング回数を加算し、エラー状態の検出または最大回数超過（タイムアウト）時にリクエストを失敗にします。",
  "ctrl_timer": "[任意] コントローラのオプション interval_ms で指定した待機時間（@@MS@@ ミリ秒）。各反復のリクエスト送信前に待機します。",
  "req_add": "[任意] ${@@SRC@@} の値に @@NUM@@ を加算して ${@@VAR@@} に設定します（0 埋めの桁数を保ちます。値が整数でない場合は NOT_FOUND）。\n抽出の後に実行されます。パラメータ欄: 加算後の変数=加算する変数+数値（引く場合は -数値）",
  "req_post": "[任意] このリクエストの直後に実行（Groovy）。抽出と変数加算の後に実行されます。",
  "req_regex": "[任意] 応答から正規表現で抽出し ${@@VAR@@} に設定します（見つからない場合は NOT_FOUND）。",
  "req_css": "[任意] 画面の HTML から CSS セレクタ @@EXPR@@ で抽出し ${@@VAR@@} に設定します（見つからない場合は NOT_FOUND）。",
  "req_json": "[任意] 応答 JSON から @@PATH@@ を抽出し ${@@VAR@@} に設定します（見つからない場合は NOT_FOUND）。",
  "req_reset": "前回の値を使わないよう、応答の受信後、抽出の直前に必須変数を消します。",
  "req_required": "変数名の先頭に ! を付けた抽出を確認します。値がない場合は失敗とし、この反復の残りのリクエストを送りません。",
  "req_status": "@@P@@ HTTP ステータス（リダイレクト後の最終の応答）が @@CODES@@ であることを検証します。",
  "req_status_ignore": "（4xx / 5xx を期待するため「ステータスを無視」を有効にしています）",
  "req_text": "@@P@@ 応答（画面の HTML）に指定した文字列がすべて含まれることを検証します（正しい画面が表示されたか）。",
  "req_error": "@@P@@ 応答にエラー検出文字列（@@TEXTS@@）のどれかが含まれていれば失敗にします。",
  "req_duration": "@@P@@ 応答時間（埋め込みリソースを含む）が @@MS@@ ミリ秒以内であることを検証します。",
  "req_debug": "[任意] 画面一覧の「デバッグサンプラー」列で追加（@@POS@@）。変数の値を結果ツリーに表示します。",
  "standalone_debug": "[任意] 画面一覧 @@ROW@@ 行目@@NO@@ で追加した単独の Debug Sampler。この時点の変数の値を結果ツリーに表示します。",
  "debug": "@@P@@ デバッグ用。全変数を結果ツリーに表示します。無効の場合は、使うときに右クリック → 有効（Enable）にしてください（設定 view_tree_errors_only = true の場合は結果ツリーの「エラーのみ」を外す必要があります）。",
  "teardown_tg": "@@P@@ 全スレッドの終了後（「停止」「シャットダウン」で止めた場合も）に 1 回だけ実行されます。",
  "teardown_end": "@@P@@ 件数を jmeter.log と run_info.txt に書き、結果ログを閉じて、jmeter.log のこのテストの分を結果フォルダに写します。",
  "summary": "@@P@@ 実行中の監視の中心。画面操作（S01_～）・リクエスト（S01-1_～）ごとの件数・平均・最小・最大・標準偏差・エラー率・スループットを表示します。",
  "aggregate": "@@P@@ 実行中の中央値・90% / 95% / 99% の応答時間（パーセンタイル）を表示します。",
  "rtgraph": "@@P@@ 応答時間の推移のグラフ。［設定］タブで表示する間隔・ラベルを選び、［グラフを表示］で表示します。",
  "view_tree": "@@P@@ リクエストの送信内容・応答（画面の HTML。「Response data」タブの HTML 表示）を確かめます。@@MODE@@。",
  "view_tree_errors": "失敗したリクエストだけを表示します（設定 view_tree_errors_only = true）",
  "view_tree_all": "正常・エラーを含むすべてのリクエストを表示します（設定 view_tree_errors_only = false。大量に実行して GUI が重くなる場合は view_tree_errors_only = true でエラーのみにできます）",
  "jtl": "@@P@@ すべての画面操作・リクエストの結果を result.jtl（CSV）に書きます（jmeter_report の Excel レポートの元データ）。\n出力先: ${RESULT_DIR}/${RUN_ID}/result.jtl（既定 @@DIR@@/@@STEM@@_日時/。~/ は JMX のフォルダ）。開始ボタンを押すたびに新しいフォルダになります。",
  "error_xml": "@@P@@ 失敗したリクエストだけを、送信内容・応答の全文付きで error_detail.xml に書きます（結果ツリーの「ファイル名」に指定すると読み込めます）。",
  "result_log": "@@P@@ 画面操作・リクエストの結果を 1 件 1 行で scrn_result.log に書きます。パラメータ欄: 結果フォルダ|RUN_ID|本文出力(none/error/all)|最大文字数。\n実行中もメモ帳などで開いて確認できます。",
  "summariser": "@@P@@ 定期サマリー（Generate Summary Results）。一定間隔（jmeter.properties の summariser.interval。既定 30 秒）ごとの件数・平均・エラー率を、この名前で jmeter.log に書きます（GUI のログビューアで確認できます。jmeter_report のログ分析で推移を表示します）。",
  "udv_startup_delay": "開始遅延（秒。スレッドグループがこの秒数だけ待ってから開始）。-JSTARTUP_DELAY=値",
  "udv_ctrl_prop": "ロジックコントローラ @@ID@@（@@TYPE@@）の@@PARAM@@。-J@@VAR@@=値 で変更"
 },
 "scripts": {
  "reset_required": "args.each { vars.remove(it) }",
  "check_required": "import org.apache.jmeter.threads.JMeterContext.TestLogicalAction\n\nString raw = (Parameters ?: '').trim()\nString action = 'next_iteration'\nint bar = raw.indexOf('|')\nif (bar >= 0) {\n    action = raw.substring(0, bar).trim() ?: 'next_iteration'\n    raw = raw.substring(bar + 1).trim()\n}\ndef names = raw ? raw.split(/\\s+/).findAll { it } : []\ndef missing = names.findAll { name ->\n    String value = vars.get(name)\n    value == null || value.isBlank() || value == 'NOT_FOUND'\n}\nif (missing) {\n    AssertionResult.setFailure(true)\n    AssertionResult.setFailureMessage('必須抽出に失敗しました: ' + missing.join(', '))\n}\nif (missing || !SampleResult.isSuccessful()) {\n    if (action == 'next_iteration') {\n        SampleResult.setTestLogicalAction(TestLogicalAction.START_NEXT_ITERATION_OF_THREAD)\n    } else if (action == 'stop_thread') {\n        SampleResult.setStopThread(true)\n    }\n}",
  "poll_init": "// [任意] 非同期ポーリング開始前の初期化（JTL には記録しない）\nSampleResult.setIgnore()\nString[] p = (Parameters ?: '').split('\\\\|', -1)\nif (p.length > 0 && p[0].trim()) { vars.put(p[0].trim(), '0') }\nif (p.length > 1 && p[1].trim()) { vars.remove(p[1].trim()) }\n",
  "poll_timer": "// [任意] 非同期ポーリングの待機間隔（1 回目は待機なし、2 回目以降は指定 ms 待機）\nString[] p = (Parameters ?: '').split('\\\\|', -1)\nString cv = p.length > 0 ? p[0].trim() : ''\nString rawMs = p.length > 1 ? p[1].trim() : '0'\nlong ms = rawMs.isLong() ? Math.max(0L, rawMs.toLong()) : 0L\nint cnt = (cv && (vars.get(cv) ?: '').isInteger()) ? vars.get(cv).toInteger() : 0\nreturn cnt > 0 ? ms : 0L\n",
  "poll_check": "// [任意] 非同期ポーリング回数加算・エラー状態検出・最大回数超過チェック\n// パラメータ欄: 回数変数|最大回数|状態変数|完了値(カンマ区切り)|エラー値(カンマ区切り)|タイムアウト失敗(true/false)|失敗時動作(空/next_iteration/continue/stop_thread)|反転判定(true/false)\nimport org.apache.jmeter.protocol.http.sampler.HTTPSampleResult\nimport org.apache.jmeter.threads.JMeterContext.TestLogicalAction\n\nif (!(SampleResult instanceof HTTPSampleResult)) {\n    return\n}\nString[] p = (Parameters ?: '').split('\\\\|', -1)\ndef at = { int i -> p.length > i ? p[i].trim() : '' }\nString cv = at(0)\nint maxCnt = at(1).isInteger() ? at(1).toInteger() : 10\nString sv = at(2)\nList<String> doneVals = at(3) ? at(3).split(',').collect { it.trim() }.findAll { it } : []\nList<String> failVals = at(4) ? at(4).split(',').collect { it.trim() }.findAll { it } : []\nboolean failOnTimeout = at(5).equalsIgnoreCase('true')\nString failAction = at(6)\nboolean invert = at(7).equalsIgnoreCase('true')\nint cnt = ((vars.get(cv) ?: '0').isInteger() ? (vars.get(cv) ?: '0').toInteger() : 0) + 1\nvars.put(cv, String.valueOf(cnt))\nString cur = sv ? vars.get(sv) : null\nboolean isDone = !sv ? false : (invert ? (cur != null && !cur.isBlank() && cur != 'NOT_FOUND' && !doneVals.contains(cur)) : (cur != null && doneVals.contains(cur)))\nboolean isFailVal = sv && cur != null && failVals.contains(cur)\nboolean failed = false\nif (isFailVal) {\n    AssertionResult.setFailure(true)\n    AssertionResult.setFailureMessage('非同期ポーリングでエラー状態を検出しました: ' + sv + '=' + cur)\n    failed = true\n} else if (failOnTimeout && cnt >= maxCnt && !isDone && sv) {\n    AssertionResult.setFailure(true)\n    AssertionResult.setFailureMessage('非同期ポーリングが最大回数（' + maxCnt + ' 回）に達しても完了しませんでした（' + sv + '=' + (cur ?: '未設定') + '）')\n    failed = true\n}\nif (failed) {\n    if (failAction == 'next_iteration') {\n        SampleResult.setTestLogicalAction(TestLogicalAction.START_NEXT_ITERATION_OF_THREAD)\n    } else if (failAction == 'stop_thread') {\n        SampleResult.setStopThread(true)\n    }\n}\n",
  "setup_start": "// ============================================================\n// [任意] テスト開始処理（setUp Thread Group / JSR223 Sampler）\n//  GUI の開始ボタンを押すたびに、画面操作より前に 1 回だけ実行されます。\n//  ・実行条件を jmeter.log と結果フォルダの run_info.txt に書きます\n//    （jmeter_report の「試験情報」シートに表示されます）。\n//  ・前回の実行（GUI で続けて実行した場合）の件数・状態をリセットします。\n//  パラメータ欄: 結果フォルダ|RUN_ID|JMX名|スレッド数|ランプアップ秒|ループ回数|実行時間秒|思考時間の倍率(%)|ログイン方式|接続先\n//  削除しても他の要素の動作には影響しません（run_info.txt が作られなくなります）。\n//  ※ JMeter の変数置換と衝突しないよう、このスクリプトでは「ドル記号+波括弧」を使いません。\n// ============================================================\nimport java.text.SimpleDateFormat\nimport org.apache.jmeter.services.FileServer\nimport org.apache.jmeter.util.JMeterUtils\n\nSampleResult.setIgnore()   // この処理は結果（JTL・集計）に含めない\n\nString[] p = (Parameters ?: '').split('\\\\|', -1)\ndef at = { int i -> p.length > i ? p[i].trim() : '' }\ndef resolveDir = { String base, String runId ->\n    String b = (base ?: '~/results').replace('\\\\', '/')\n    File d = b.startsWith('~/') ? new File(FileServer.getFileServer().getBaseDir(), b.substring(2)) : new File(b)\n    return runId ? new File(d, runId) : d\n}\n\n// 前回の実行の集計・状態を消す（GUI では JMeter を終了するまで props が残るため）\nsynchronized (props) {\n    def keys = props.keySet().findAll { String.valueOf(it).startsWith('SCRN_') }\n    keys.each { k ->\n        def v = props.remove(k)\n        if (v instanceof Closeable) {\n            try {\n                v.close()\n            } catch (Exception ignored) {\n            }\n        }\n    }\n}\nlong now = System.currentTimeMillis()\nprops.put('SCRN_TEST_START_MS', String.valueOf(now))\nprops.put('SCRN_RUN_ID', at(1))\n\nString stamp = new SimpleDateFormat('yyyy-MM-dd HH:mm:ss').format(new Date(now))\nboolean gui = !org.apache.jmeter.JMeter.isNonGUI()\nString hostName = ''\ntry {\n    hostName = InetAddress.getLocalHost().getHostName()\n} catch (Exception ignored) {\n}\ndef lines = [\n        '# jmeter_scrn_tool 実行情報（テスト開始処理・テスト終了処理が出力。jmeter_report が読み込みます）',\n        'run_id=' + at(1),\n        'jmx=' + at(2),\n        'jmx_dir=' + FileServer.getFileServer().getBaseDir(),\n        'start=' + stamp,\n        'start_ms=' + now,\n        'mode=' + (gui ? 'GUI' : 'CLI'),\n        'threads=' + at(3),\n        'ramp_up=' + at(4),\n        'loops=' + at(5),\n        'duration=' + at(6),\n        'think_time_rate=' + at(7),\n        'login_mode=' + at(8),\n        'hosts=' + at(9),\n        'jmeter_version=' + JMeterUtils.getJMeterVersion(),\n        'java_version=' + System.getProperty('java.version'),\n        'os=' + System.getProperty('os.name') + ' ' + System.getProperty('os.version'),\n        'client_host=' + hostName\n]\ntry {\n    File dir = resolveDir(at(0), at(1))\n    dir.mkdirs()\n    File info = new File(dir, 'run_info.txt')\n    info.withWriter('UTF-8') { w -> lines.each { w.println(it) } }\n    log.info('[画面テスト] 結果フォルダ: ' + dir.getAbsolutePath())\n} catch (Exception e) {\n    log.warn('[画面テスト] run_info.txt を書けません: ' + e.getMessage())\n}\nlog.info('==== 画面テスト開始: RUN_ID=' + at(1) + ' スレッド数=' + at(3) + ' ランプアップ秒=' + at(4) +\n        ' ループ回数=' + at(5) + (at(6) ? ' 実行時間秒=' + at(6) : '') + ' 思考時間の倍率=' + at(7) + '% ログイン方式=' + at(8) +\n        ' 接続先=' + at(9) + ' 実行方法=' + (gui ? 'GUI' : 'CLI'))\n",
  "teardown_end": "// ============================================================\n// [任意] テスト終了処理（tearDown Thread Group / JSR223 Sampler）\n//  全スレッドの終了後に 1 回だけ実行されます。GUI の「停止」「シャットダウン」ボタンで止めた場合も実行されます\n//  （テストプランの「メインスレッドの終了後に tearDown スレッドグループを実行」が有効なため）。\n//  ・画面操作・リクエストの件数（成功 / 失敗）と経過時間を jmeter.log と run_info.txt に書きます。\n//  ・結果ログ（scrn_result.log）を閉じます。\n//  ・jmeter.log のうち、このテストの開始以降の行を結果フォルダに写します（jmeter_report のログ分析に使用）。\n//  パラメータ欄: 結果フォルダ|RUN_ID\n//  ※ JMeter の変数置換と衝突しないよう、このスクリプトでは「ドル記号+波括弧」を使いません。\n// ============================================================\nimport java.nio.charset.CharacterCodingException\nimport java.nio.charset.Charset\nimport java.nio.charset.CharsetDecoder\nimport java.nio.charset.CodingErrorAction\nimport java.nio.charset.StandardCharsets\nimport java.text.SimpleDateFormat\nimport org.apache.jmeter.services.FileServer\nimport org.apache.jmeter.util.JMeterUtils\n\nSampleResult.setIgnore()   // この処理は結果（JTL・集計）に含めない\n\nString[] p = (Parameters ?: '').split('\\\\|', -1)\ndef at = { int i -> p.length > i ? p[i].trim() : '' }\ndef resolveDir = { String base, String runId ->\n    String b = (base ?: '~/results').replace('\\\\', '/')\n    File d = b.startsWith('~/') ? new File(FileServer.getFileServer().getBaseDir(), b.substring(2)) : new File(b)\n    return runId ? new File(d, runId) : d\n}\ndef num = { String key -> props.get(key)?.get() ?: 0L }\n\nlong now = System.currentTimeMillis()\nlong start = now\ntry {\n    start = Long.parseLong(String.valueOf(props.get('SCRN_TEST_START_MS') ?: now))\n} catch (Exception ignored) {\n}\nlong elapsed = Math.max(0L, (long) ((now - start) / 1000))\nboolean counted = props.get('SCRN_RESULT_TOTAL') != null || props.get('SCRN_TX_TOTAL') != null\nString counts = counted ?\n        ('画面操作=' + num('SCRN_TX_TOTAL') + '（失敗 ' + num('SCRN_TX_NG') + '） リクエスト=' + num('SCRN_RESULT_TOTAL') + '（失敗 ' + num('SCRN_RESULT_NG') + '）') :\n        '件数=集計なし（結果ログ出力が無効）'\nString session = 'セッション切れ検出=' + num('SCRN_SESSION_EXPIRED') + ' ログイン成功=' + num('SCRN_LOGIN_OK') + ' ログイン失敗=' + num('SCRN_LOGIN_NG')\nString summary = '==== 画面テスト終了: ' + counts + ' ' + session + ' 経過秒=' + elapsed\nlog.info(summary)\n\n// 結果ログを閉じる\ndef writer = props.remove('SCRN_RESULT_LOG_WRITER')\nprops.remove('SCRN_RESULT_LOG_RUN')\nif (writer != null) {\n    synchronized (writer) {\n        writer.println('# ' + summary)\n        writer.close()\n    }\n}\n\nFile dir = resolveDir(at(0), at(1))\ntry {\n    dir.mkdirs()\n    File info = new File(dir, 'run_info.txt')\n    String stamp = new SimpleDateFormat('yyyy-MM-dd HH:mm:ss').format(new Date(now))\n    def lines = ['end=' + stamp, 'end_ms=' + now, 'elapsed_sec=' + elapsed,\n                 'tx_total=' + num('SCRN_TX_TOTAL'), 'tx_ng=' + num('SCRN_TX_NG'),\n                 'req_total=' + num('SCRN_RESULT_TOTAL'), 'req_ng=' + num('SCRN_RESULT_NG'),\n                 'session_expired=' + num('SCRN_SESSION_EXPIRED'), 'login_ok=' + num('SCRN_LOGIN_OK'), 'login_ng=' + num('SCRN_LOGIN_NG')]\n    info.withWriterAppend('UTF-8') { w -> lines.each { w.println(it) } }\n} catch (Exception e) {\n    log.warn('[画面テスト] run_info.txt に書けません: ' + e.getMessage())\n}\n\n// jmeter.log のうち、このテストの開始以降の行を結果フォルダに写す（GUI では 1 つの jmeter.log に複数回の実行が書かれるため）\ntry {\n    List<File> cands = []\n    String lf = System.getProperty('jmeter.logfile')\n    if (lf) {\n        File f = new File(lf)\n        cands << (f.isAbsolute() ? f : new File(System.getProperty('user.dir'), lf))\n    }\n    cands << new File(System.getProperty('user.dir'), 'jmeter.log')\n    try {\n        cands << new File(JMeterUtils.getJMeterBinDir(), 'jmeter.log')\n    } catch (Exception ignored) {\n    }\n    File src = cands.find { it.isFile() && it.lastModified() >= start - 60000L }\n    if (src == null) {\n        log.info('[画面テスト] jmeter.log が見つからないため、結果フォルダへの写しは作りません')\n        return\n    }\n    File out = new File(dir, 'jmeter.log')\n    if (src.getCanonicalPath() == out.getCanonicalPath()) {\n        return\n    }\n    // 長時間の試験で jmeter.log が大きくなってもメモリを使い切らないよう、1 行ずつ読んで書く\n    String from = new SimpleDateFormat('yyyy-MM-dd HH:mm:ss,SSS').format(new Date(start - 2000L))\n    def copyLog = { CharsetDecoder decoder ->\n        src.withInputStream { is ->\n            BufferedReader reader = new BufferedReader(new InputStreamReader(is, decoder))\n            out.withWriter('UTF-8') { w ->\n                // JMeter の起動時の行（バージョン・Java・OS・ホスト・-J のプロパティ）は、最後の起動の分を先頭に付ける。\n                // JMX の読み込みに時間がかかると、起動時の行はテストの開始の 2 秒より前になるため\n                List<String> boot = []\n                int since = -1\n                boolean started = false\n                String line\n                while ((line = reader.readLine()) != null) {\n                    if (!started) {\n                        // 行の先頭の時刻（yyyy-MM-dd HH:mm:ss,SSS）は、文字列のまま比べられる\n                        started = line.length() >= 23 && Character.isDigit(line.charAt(0)) && line.charAt(4) == ('-' as char) &&\n                                line.charAt(10) == (' ' as char) && line.substring(0, 23).compareTo(from) >= 0\n                        if (!started) {\n                            if (line.contains(' o.a.j.JMeter: Version ')) {\n                                boot.clear()\n                                since = 0\n                            }\n                            if (since >= 0 && since < 120) {\n                                since++\n                                if (line.contains(' o.a.j.JMeter: ')) {\n                                    boot << line\n                                }\n                            }\n                            continue\n                        }\n                        boot.each { w.write(it + '\\n') }\n                    }\n                    w.write(line)\n                    w.write('\\n')\n                }\n            }\n        }\n    }\n    try {\n        copyLog(StandardCharsets.UTF_8.newDecoder().onMalformedInput(CodingErrorAction.REPORT).onUnmappableCharacter(CodingErrorAction.REPORT))\n    } catch (CharacterCodingException ignored) {\n        copyLog(Charset.defaultCharset().newDecoder().onMalformedInput(CodingErrorAction.REPLACE).onUnmappableCharacter(CodingErrorAction.REPLACE))\n    }\n    log.info('[画面テスト] jmeter.log の写しを作成しました: ' + out.getAbsolutePath())\n} catch (Exception e) {\n    log.warn('[画面テスト] jmeter.log の写しを作成できません: ' + e.getMessage())\n}\n",
  "result_listener": "// ============================================================\n// [任意] 結果ログ出力（JSR223 Listener）\n//  画面操作（Transaction Controller）とリクエストの結果を 1 件 1 行（タブ区切り）で scrn_result.log に書きます。\n//  実行中もメモ帳などで開いて確認できます（1 行ごとに書き出します）。\n//  パラメータ欄: 結果フォルダ|RUN_ID|本文出力|最大文字数\n//   ・結果フォルダ: -JRESULT_DIR で変更（~/ は JMX のフォルダ）。RUN_ID ごとのフォルダに出力します\n//   ・本文出力  : none = 出力しない / error = 失敗時のみ / all = 全件（-JLOG_RESPONSE）\n//   ・最大文字数: リクエスト・レスポンス本文の最大文字数（-JLOG_MAX_CHARS）\n//  件数の集計（画面操作・リクエストの成功 / 失敗）は、テスト終了処理が jmeter.log と run_info.txt に書きます。\n//  ※ JMeter の変数置換と衝突しないよう、このスクリプトでは「ドル記号+波括弧」を使いません。\n// ============================================================\nimport groovy.transform.Field\nimport java.time.Instant\nimport java.time.ZoneId\nimport java.time.format.DateTimeFormatter\nimport java.util.concurrent.atomic.AtomicLong\nimport java.util.function.Function\nimport java.util.regex.Pattern\nimport org.apache.jmeter.services.FileServer\n\n@Field static final DateTimeFormatter TIME_FORMAT = DateTimeFormatter.ofPattern('yyyy-MM-dd HH:mm:ss.SSS').withZone(ZoneId.systemDefault())\n@Field static final Pattern FAILING_TX_RE = Pattern.compile('failing samples : [1-9]')\n\ndef res = sampleResult\nif (res == null) {\n    return\n}\nString[] p = (Parameters ?: '').split('\\\\|', -1)\ndef at = { int i -> p.length > i ? p[i].trim() : '' }\nString runId = at(1)\nString mode = (at(2) ?: 'error').toLowerCase()\nint maxChars = at(3).isInteger() ? at(3).toInteger() : 1000\nString message = res.getResponseMessage() ?: ''\nboolean isTx = message.startsWith('Number of samples in transaction')\n// 途中で次の反復へ移った画面操作は、JMeter が最後のリクエストの成否だけを記録する。失敗したリクエストの件数が 1 以上なら失敗とする\nboolean ok = res.isSuccessful() && !(isTx && FAILING_TX_RE.matcher(message).find())\n\n// 件数の集計（テスト終了処理で出力）\ndef count = { String key -> ((AtomicLong) (props.get(key) ?: props.computeIfAbsent(key, { k -> new AtomicLong(0) } as Function))).incrementAndGet() }\nif (isTx) {\n    count('SCRN_TX_TOTAL')\n    if (!ok) {\n        count('SCRN_TX_NG')\n    }\n} else {\n    count('SCRN_RESULT_TOTAL')\n    count(ok ? 'SCRN_RESULT_OK' : 'SCRN_RESULT_NG')\n}\n\n// 出力ファイル（RUN_ID ごとに作成し、全スレッドで共有。GUI で続けて実行すると新しい RUN_ID のフォルダに切り替える）\ndef writer = props.get('SCRN_RESULT_LOG_WRITER')\nif (writer == null || props.get('SCRN_RESULT_LOG_RUN') != runId) {\n    synchronized (props) {\n        writer = props.get('SCRN_RESULT_LOG_WRITER')\n        if (writer == null || props.get('SCRN_RESULT_LOG_RUN') != runId) {\n            if (writer != null) {\n                try {\n                    writer.close()\n                } catch (Exception ignored) {\n                }\n            }\n            String b = (at(0) ?: '~/results').replace('\\\\', '/')\n            File base = b.startsWith('~/') ? new File(FileServer.getFileServer().getBaseDir(), b.substring(2)) : new File(b)\n            File dir = runId ? new File(base, runId) : base\n            dir.mkdirs()\n            File file = new File(dir, 'scrn_result.log')\n            boolean isNew = !file.exists() || file.length() == 0\n            writer = new PrintWriter(new OutputStreamWriter(new FileOutputStream(file, true), 'UTF-8'), true)\n            if (isNew) {\n                writer.println(['日時', '種別', '結果', 'ステータス', '応答時間ms', '受信バイト', 'ラベル', 'リクエスト', 'スレッド', 'メッセージ'].join('\\t'))\n            }\n            props.put('SCRN_RESULT_LOG_WRITER', writer)\n            props.put('SCRN_RESULT_LOG_RUN', runId)\n            log.info('[結果ログ] 出力先: ' + file.getAbsolutePath())\n        }\n    }\n}\n\n// 最大文字数で切り詰め、改行・タブを除く（長い本文を丸ごと置き換えないよう、先に切り詰める）\ndef oneLine = { String s, int limit ->\n    if (s == null) {\n        return ''\n    }\n    boolean cut = limit > 0 && s.length() > limit\n    String t = (cut ? s.substring(0, limit) : s).replace('\\r', '').replace('\\n', '\\\\n').replace('\\t', ' ')\n    return cut ? t + '...(全' + s.length() + '文字)' : t\n}\nString request = ''\nif (res instanceof org.apache.jmeter.protocol.http.sampler.HTTPSampleResult) {\n    request = (res.getHTTPMethod() ?: '') + ' ' + (res.getUrlAsString() ?: '')\n}\ndef failures = res.getAssertionResults().findAll { it.isFailure() || it.isError() }\nif (failures) {\n    message += ' / ' + failures.collect { it.getName() + ': ' + it.getFailureMessage() }.join(' / ')\n}\nString time = TIME_FORMAT.format(Instant.ofEpochMilli(res.getTimeStamp()))\ndef cols = [time, isTx ? '画面操作' : 'リクエスト', ok ? 'OK' : 'NG', res.getResponseCode(), String.valueOf(res.getTime()),\n            String.valueOf(res.getBytesAsLong()), res.getSampleLabel(), request, res.getThreadName(), oneLine(message, 500)]\nboolean withBody = !isTx && (mode == 'all' || (mode == 'error' && !ok))\nsynchronized (writer) {\n    writer.println(cols.collect { oneLine(String.valueOf(it), 0) }.join('\\t'))\n    if (withBody) {\n        writer.println('    >> リクエスト: ' + oneLine(res.getSamplerData(), maxChars))\n        writer.println('    << レスポンス: ' + oneLine(res.getResponseDataAsString(), maxChars))\n    }\n}\n",
  "token_extract": "// ============================================================\n// トークン取得（JSR223 PostProcessor。スレッドグループ直下 = すべてのリクエストの直後に実行）\n//  画面（HTML）の応答から、CSRF トークン・ViewState などの hidden 項目（type が hidden または省略の input。同名は最後の値）と\n//  <meta name=\"...\" content=\"...\"> の値を取り出して変数に保存します。\n//  保存した値は「トークン送信」が次のフォーム送信（POST など）に自動で付けます\n//  （ブラウザがフォームの hidden 項目を一緒に送るのと同じ動きです）。\n//  パラメータ欄: 取り出す項目の名前（カンマ区切り。設定 token_names で変更できます）\n//  変数: SCRN_TOKEN_<名前> = 値（見つかった項目だけ更新し、見つからない画面では前の値のまま）\n//        CSRF_TOKEN = 設定順で最初に見つかった CSRF 系トークン（ViewState 系以外）の値。ヘッダ・送信データで参照できます\n//  ※ JMeter の変数置換と衝突しないよう、このスクリプトでは「ドル記号+波括弧」を使いません。\n// ============================================================\nimport groovy.transform.Field\nimport java.util.regex.Matcher\nimport java.util.regex.Pattern\nimport org.apache.jmeter.protocol.http.sampler.HTTPSampleResult\n\n@Field static final Class JSOUP_CLASS = { try { Class.forName('org.jsoup.Jsoup') } catch (ClassNotFoundException missing) { null } }()\n@Field static final Pattern ENTITY_RE = Pattern.compile('&(amp|lt|gt|quot|apos|#[0-9]+|#[xX][0-9A-Fa-f]+);')\n@Field static final Pattern ATTR_RE = Pattern.compile('([A-Za-z_:][-A-Za-z0-9_:.]*)\\\\s*=\\\\s*(?:\"([^\"]*)\"|\\'([^\\']*)\\'|([^\\\\s\"\\'>]+))')\n@Field static final Pattern TAG_RE = Pattern.compile('<(input|meta)\\\\b[^>]*>', Pattern.CASE_INSENSITIVE)\n\ndef res = prev\nif (!(res instanceof HTTPSampleResult)) {\n    return\n}\nString ct = (res.getContentType() ?: '').toLowerCase(Locale.ROOT)\nif (ct && !(ct.contains('html') || ct.contains('xml'))) {\n    return    // JSON・画像などは対象外\n}\nif (res.getResponseData().length > 20000000) {\n    return\n}\nList<String> names = (Parameters ?: '').split(',').collect { it.trim() }.findAll { it }\nif (names.isEmpty()) {\n    return\n}\nString body = res.getResponseDataAsString()\nif (!body || body.length() > 20000000 || !names.any { body.contains(it) }) {\n    return    // 項目の名前がどこにも出てこない画面は、HTML を解析しない（負荷をかける側の CPU を使わないため）\n}\nMap<String, String> found = [:]\ndef collectToken = { String name, String type, String value ->\n    String n = name?.trim()\n    if (n && names.contains(n) && value != null && (type == null || type.equalsIgnoreCase('hidden'))) {\n        found[n] = value\n    }\n}\n// Jsoup は属性値の文字参照を復元する。静的 import すると未同梱の環境ではコンパイルできない。\nif (JSOUP_CLASS != null) {\n    for (def tag : JSOUP_CLASS.parse(body).select('input[name][value], meta[name][content]')) {\n        boolean input = tag.normalName() == 'input'\n        collectToken(tag.attr('name'), input && tag.hasAttr('type') ? tag.attr('type') : null,\n                tag.attr(input ? 'value' : 'content'))\n    }\n} else {\n    // HTML の文字参照（&amp; &quot; &#43; &#x2F; など）を文字に戻す\n    def unescape = { String s ->\n        if (s == null || s.indexOf('&') < 0) {\n            return s\n        }\n        def m = ENTITY_RE.matcher(s)\n        StringBuffer sb = new StringBuffer()\n        while (m.find()) {\n            String e = m.group(1)\n            String r\n            if (e == 'amp') { r = '&' }\n            else if (e == 'lt') { r = '<' }\n            else if (e == 'gt') { r = '>' }\n            else if (e == 'quot') { r = '\"' }\n            else if (e == 'apos') { r = \"'\" }\n            else {\n                int code\n                try {\n                    code = (e.charAt(1) == ('x' as char) || e.charAt(1) == ('X' as char)) ? Integer.parseInt(e.substring(2), 16) : Integer.parseInt(e.substring(1))\n                    r = new String(Character.toChars(code))\n                } catch (IllegalArgumentException invalidReference) {\n                    r = m.group(0)\n                }\n            }\n            m.appendReplacement(sb, Matcher.quoteReplacement(r))\n        }\n        m.appendTail(sb)\n        return sb.toString()\n    }\n    def tags = TAG_RE.matcher(body)\n    while (tags.find()) {\n        String tag = tags.group(0)\n        String kind = tags.group(1).toLowerCase(Locale.ROOT)\n        Map<String, String> a = [:]\n        def m = ATTR_RE.matcher(tag)\n        while (m.find()) {\n            String k = m.group(1).toLowerCase(Locale.ROOT)\n            if (!a.containsKey(k)) {\n                a[k] = unescape(m.group(2) != null ? m.group(2) : (m.group(3) != null ? m.group(3) : m.group(4)))\n            }\n        }\n        collectToken(a['name'], kind == 'input' ? a['type'] : null, kind == 'meta' ? a['content'] : a['value'])\n    }\n}\nif (found.isEmpty()) {\n    return\n}\nfound.each { k, v -> vars.put('SCRN_TOKEN_' + k, v) }\nvars.put('SCRN_TOKEN_PAGE', res.getSampleLabel())\n// CSRF・トークン系の名前を優先して CSRF_TOKEN に設定（業務の hidden 項目を token_names に足しても上書きしない）\nString csrf = names.find { n ->\n    if (!found.containsKey(n)) { return false }\n    String ln = n.toLowerCase(Locale.ROOT)\n    return (ln.contains('csrf') || ln.contains('xsrf') || ln.contains('token') || ln.contains('nonce')) && !ln.contains('viewstate')\n}\nif (csrf == null) {\n    csrf = names.find { found.containsKey(it) && !it.toLowerCase(Locale.ROOT).contains('viewstate') && it != '__EVENTVALIDATION' }\n}\nif (csrf != null) {\n    vars.put('CSRF_TOKEN', found[csrf])\n}\n",
  "token_inject": "// ============================================================\n// トークン送信（JSR223 PreProcessor。スレッドグループ直下 = すべてのリクエストの直前に実行）\n//  POST / PUT / PATCH / DELETE でフォームを送信する直前に、「トークン取得」が保存した\n//  CSRF トークン・ViewState などの値（変数 SCRN_TOKEN_<名前>）を送信データに追加します。\n//  ・送信データ（画面一覧の「送信データ」列）に同じ名前の項目がある場合は追加しません\n//    （例: _csrf=値 と書いた場合はその値を送ります）。\n//  ・JSON などの本文（送信形式 json / xml / raw）には追加しません（ヘッダの CSRF_TOKEN 変数を使います）。\n//  ・まだ画面からトークンを取り出していない場合は何もしません。\n//  パラメータ欄: 追加する項目の名前（カンマ区切り。設定 token_names で変更できます）\n//  ※ JMeter の変数置換と衝突しないよう、このスクリプトでは「ドル記号+波括弧」を使いません。\n// ============================================================\nimport org.apache.jmeter.protocol.http.sampler.HTTPSamplerBase\nimport org.apache.jmeter.protocol.http.util.HTTPArgument\n\nif (!(sampler instanceof HTTPSamplerBase)) {\n    return    // 思考時間（Flow Control Action）などは対象外\n}\nString method = (sampler.getMethod() ?: '').toUpperCase(Locale.ROOT)\nif (!(method in ['POST', 'PUT', 'PATCH', 'DELETE'])) {\n    return\n}\nif (sampler.getPostBodyRaw()) {\n    return\n}\nif (sampler.getArguments().getArgumentCount() == 0 && !sampler.getDoMultipart()) {\n    def hm = sampler.getHeaderManager()\n    if (hm != null) {\n        for (int hi = 0; hi < hm.size(); hi++) {\n            def h = hm.get(hi)\n            String hn = (h?.getName() ?: '').toLowerCase(Locale.ROOT)\n            String hv = (h?.getValue() ?: '').toLowerCase(Locale.ROOT)\n            if ((hn == 'x-requested-with' && hv == 'xmlhttprequest') || (hn == 'content-type' && (hv.contains('json') || hv.contains('xml')))) {\n                return    // 空ボディの Ajax / JSON / XML リクエストにはフォーム引数を自動追加しない（CSRF はヘッダで送信）\n            }\n        }\n    }\n}\nList<String> names = (Parameters ?: '').split(',').collect { it.trim() }.findAll { it }\nif (names.isEmpty()) {\n    return\n}\nSet<String> existing = new HashSet<String>()\nsampler.getArguments().getArguments().each { prop ->\n    def arg = prop.getObjectValue()\n    if (arg instanceof org.apache.jmeter.config.Argument) {\n        existing.add(arg.getName())\n    }\n}\nboolean encodeArg = !sampler.getDoMultipart()\nList<String> added = []\nnames.each { n ->\n    String v = vars.get('SCRN_TOKEN_' + n)\n    if (v != null && !existing.contains(n)) {\n        HTTPArgument a = new HTTPArgument(n, v)\n        a.setAlwaysEncoded(encodeArg)\n        a.setUseEquals(true)\n        sampler.getArguments().addArgument(a)\n        added << n\n    }\n}\nif (added && log.isDebugEnabled()) {\n    log.debug('[トークン送信] ' + sampler.getName() + ': ' + added.join(', '))\n}\n",
  "session_check": "// ============================================================\n// セッション切れ検出（JSR223 Assertion。スレッドグループ直下 = すべての画面のリクエストに適用）\n//  処理区分が「業務」の画面で、次のどちらかのときに「セッション切れ」とします。\n//   1. 応答の最終 URL（リダイレクト後）がログイン画面（パラメータの「ログイン画面のパス」または「正規表現」）\n//   2. 応答の本文に「セッション切れの文言」（設定 session_expired_texts）のどれかが含まれる\n//  セッション切れのときの動作（設定 session_expired_action）:\n//   next_iteration = 失敗として記録し、この反復の残りの画面を飛ばして次の反復へ\n//                    （初回のみログインの場合は、次の反復でログインし直す）\n//   fail           = 失敗として記録して続行 / log = jmeter.log に警告を書くだけ（成功のまま）/ stop_thread = 失敗にしてスレッドを停止\n//  パラメータ欄: 動作|ログイン画面のパス|ログイン画面の正規表現|対象外のラベルの先頭（カンマ区切り）|ログイン方式|セッション切れの文言（カンマ区切り。\\, は文字のカンマ）\n//   先頭 5 項目の中の \\ と | は、\\\\ と \\| と書きます（正規表現の | で項目がずれないように）。\n//  ※ JMeter の変数置換と衝突しないよう、このスクリプトでは「ドル記号+波括弧」を使いません。\n// ============================================================\nimport groovy.transform.Field\nimport java.util.concurrent.ConcurrentHashMap\nimport java.util.concurrent.atomic.AtomicLong\nimport java.util.function.Function\nimport java.util.regex.Pattern\nimport org.apache.jmeter.protocol.http.sampler.HTTPSampleResult\nimport org.apache.jmeter.threads.JMeterContext.TestLogicalAction\n\n@Field static final ConcurrentHashMap<String, Pattern> LOGIN_RE_CACHE = new ConcurrentHashMap<>()\n\ndef res = SampleResult\nif (!(res instanceof HTTPSampleResult)) {\n    return\n}\n// 区切りの | で 6 項目に分ける。先頭 5 項目の \\\\ と \\| は文字の \\ と | に戻す（6 項目目の文言はそのまま）\nList<String> p = []\nString raw = Parameters ?: ''\nStringBuilder pc = new StringBuilder()\nint seps = 0\nfor (int i = 0; i < raw.length(); i++) {\n    char ch = raw.charAt(i)\n    if (seps < 5 && ch == ('\\\\' as char) && i + 1 < raw.length() && (raw.charAt(i + 1) == ('\\\\' as char) || raw.charAt(i + 1) == ('|' as char))) {\n        pc.append(raw.charAt(i + 1))\n        i++\n    } else if (seps < 5 && ch == ('|' as char)) {\n        p << pc.toString()\n        pc.setLength(0)\n        seps++\n    } else {\n        pc.append(ch)\n    }\n}\np << pc.toString()\ndef at = { int i -> p.size() > i ? p[i].trim() : '' }\nString action = at(0) ?: 'next_iteration'\nString loginPath = at(1)\nString loginRegex = at(2)\nString label = res.getSampleLabel() ?: ''\nfor (String s : at(3).split(',')) {\n    if (s && label.startsWith(s)) {\n        return    // ログイン・ログアウトの画面は対象外\n    }\n}\n// 5 項目目は互換性維持のログイン方式（未使用）\nList<String> texts = []\nStringBuilder cur = new StringBuilder()\nString src = at(5)\nfor (int i = 0; i < src.length(); i++) {\n    char ch = src.charAt(i)\n    if (ch == ('\\\\' as char) && i + 1 < src.length() && src.charAt(i + 1) == (',' as char)) {\n        cur.append(',')\n        i++\n    } else if (ch == (',' as char)) {\n        if (cur.toString().trim()) {\n            texts << cur.toString().trim()\n        }\n        cur.setLength(0)\n    } else {\n        cur.append(ch)\n    }\n}\nif (cur.toString().trim()) {\n    texts << cur.toString().trim()\n}\n\nString url = res.getUrlAsString() ?: ''\nString reason = null\nif (loginPath) {\n    try {\n        URL u = res.getURL()\n        // %XX は大文字・小文字の違いをなくすために戻し、;jsessionid=... などのパラメータは除いて比べる\n        def norm = { String s -> URLDecoder.decode(s.replace('+', '%2B'), 'ISO-8859-1') }\n        if (u != null) {\n            String path = u.getPath() ?: '/'\n            int semi = path.indexOf(';')\n            if (norm(path) == norm(loginPath) || (semi >= 0 && norm(path.substring(0, semi)) == norm(loginPath))) {\n                reason = 'ログイン画面に戻されました（' + url + '）'\n            }\n        }\n    } catch (Exception ignored) {\n    }\n}\nif (reason == null && loginRegex) {\n    try {\n        Pattern compiled = LOGIN_RE_CACHE.computeIfAbsent(loginRegex, { k -> Pattern.compile(k) } as Function)\n        if (compiled.matcher(url).find()) {\n            reason = 'ログイン画面に戻されました（' + url + '）'\n        }\n    } catch (Exception e) {\n        log.warn('[セッション切れ検出] ログイン画面の正規表現（設定 session_login_url）が正しくありません: ' + loginRegex)\n    }\n}\nif (reason == null && !texts.isEmpty()) {\n    String body = res.getResponseDataAsString() ?: ''\n    String hit = texts.find { body.contains(it) }\n    if (hit != null) {\n        reason = '「' + hit + '」を検出しました'\n    }\n}\nif (reason == null) {\n    return\n}\nvars.put('SCRN_LOGGED_IN', 'false')\nprops.computeIfAbsent('SCRN_SESSION_EXPIRED', { k -> new AtomicLong(0) } as Function).incrementAndGet()\nString where = label + '（スレッド ' + ctx.getThread().getThreadName() + '）'\nif (action == 'log') {\n    log.warn('[セッション切れ検出] ' + where + ': ' + reason)\n    return\n}\nAssertionResult.setFailure(true)\nAssertionResult.setFailureMessage('セッション切れ: ' + reason)\nif (action == 'next_iteration') {\n    // 初回のみログイン（loginMode = once）は、SCRN_LOGGED_IN = false により次の反復でログインし直す\n    res.setTestLogicalAction(TestLogicalAction.START_NEXT_ITERATION_OF_THREAD)\n    log.warn('[セッション切れ検出] ' + where + ': ' + reason + ' → 次の反復へ進みます')\n} else if (action == 'stop_thread') {\n    res.setStopThread(true)\n    log.warn('[セッション切れ検出] ' + where + ': ' + reason + ' → スレッドを停止します')\n} else {\n    log.warn('[セッション切れ検出] ' + where + ': ' + reason)\n}\n",
  "throughput_timer": "// ============================================================\n// [任意] スループット制御（JSR223 Timer。スレッドグループ直下 = すべてのリクエストの直前に実行）\n//  全スレッドの HTTP リクエストの合計が、1 分あたりの目標件数を超えないように、送信の間隔をそろえます。\n//  ・思考時間（Flow Control Action）とデバッグサンプラーは、件数に数えず待ち時間も入れません\n//    （Constant Throughput Timer はこれらも 1 件と数えるため、リクエストの件数が目標より少なくなります）。\n//  ・待った時間は応答時間に含みません。応答が遅い・スレッドが足りない場合は、目標の件数に届きません。\n//  パラメータ欄: 1 分あたりの目標件数（-JTHROUGHPUT で変更できます）\n//  ※ JMeter の変数置換と衝突しないよう、このスクリプトでは「ドル記号+波括弧」を使いません。\n// ============================================================\nimport java.util.concurrent.atomic.AtomicLong\nimport java.util.function.Function\nimport org.apache.jmeter.protocol.http.sampler.HTTPSamplerBase\n\nif (!(sampler instanceof HTTPSamplerBase)) {\n    return 0L\n}\nString target = (Parameters ?: '').trim()\ndouble perMinute = target.isNumber() ? target.toDouble() : 0d\nif (perMinute <= 0d) {\n    return 0L    // 目標の指定がない場合は待たない\n}\nlong interval = Math.round(60000000000d / perMinute)    // 1 件あたりの間隔（ナノ秒）\nlong now = System.nanoTime()\nAtomicLong next = (AtomicLong) props.get('SCRN_THROUGHPUT_NEXT')\nif (next == null) {\n    next = (AtomicLong) props.computeIfAbsent('SCRN_THROUGHPUT_NEXT', { k -> new AtomicLong(now) } as Function)\n}\n// 次に送ってよい時刻を 1 件分ずつ予約する（遅れた分はまとめて送らず、今の時刻から数え直す）\nlong slot\nwhile (true) {\n    long reserved = next.get()\n    slot = (reserved - now) > 0L ? reserved : now\n    if (next.compareAndSet(reserved, slot + interval)) {\n        break\n    }\n}\nreturn Math.round((slot - now) / 1000000d)\n",
  "login_judge": "// ============================================================\n// ログイン結果の判定（JSR223 Assertion。ログイン区間の各 HTTP リクエストの検証後に実行）\n//  ここまでの検証（期待ステータス・画面検証文字列・エラー検出文字列など）がすべて成功していれば\n//  ログイン成功とし、変数 SCRN_LOGGED_IN を true にします（初回のみログインの場合、次の反復からログインを飛ばします）。\n//  失敗している場合の動作（設定 login_failure_action）:\n//   next_iteration = この反復の業務の画面を飛ばして次の反復へ（次の反復でログインし直す）\n//   continue       = そのまま業務の画面へ進む / stop_thread = スレッドを停止\n//  ログイン後の画面にだけある文字列（例: <title>メニュー</title>・ログアウト）を、ログインの行の「画面検証文字列」に書いてください。\n//  パラメータ欄: ログイン失敗時の動作|区間内の位置|エラー時の動作\n//  ※ JMeter の変数置換と衝突しないよう、このスクリプトでは「ドル記号+波括弧」を使いません。\n// ============================================================\nimport java.util.concurrent.atomic.AtomicLong\nimport java.util.function.Function\nimport org.apache.jmeter.threads.JMeterContext.TestLogicalAction\n\ndef res = SampleResult\nString[] p = (Parameters ?: '').split('\\\\|', -1)\nString action = (p.length > 0 && p[0].trim()) ? p[0].trim() : 'next_iteration'\n// スレッドごとに最初の失敗だけを保持。途中で反復が打ち切られた場合も次回に持ち越さない。\nString key = 'SCRN_LOGIN_FAILURE'\nif (p[1] == 'first' || p[1] == 'only') {\n    vars.remove(key)\n}\nif (!res.isSuccessful() && vars.get(key) == null) {\n    String why = res.getAssertionResults().findAll { it.isFailure() || it.isError() }.collect { it.getFailureMessage() }.join(' / ')\n    if (!why) {\n        why = 'HTTP ' + res.getResponseCode() + ' ' + (res.getResponseMessage() ?: '')\n    }\n    vars.put(key, res.getSampleLabel() + '（スレッド ' + ctx.getThread().getThreadName() + '）: ' + why)\n}\n// on_sample_error で区間の途中で止まる場合は、その失敗をここで数える。\nif (p[1] != 'last' && p[1] != 'only' && (res.isSuccessful() || p[2] == 'continue')) {\n    return\n}\nString failure = vars.get(key)\nvars.remove(key)\ndef count = { String name -> props.computeIfAbsent(name, { k -> new AtomicLong(0) } as Function).incrementAndGet() }\nif (failure == null) {\n    vars.put('SCRN_LOGGED_IN', 'true')\n    count('SCRN_LOGIN_OK')\n    return\n}\nvars.put('SCRN_LOGGED_IN', 'false')\ncount('SCRN_LOGIN_NG')\nif (action == 'next_iteration') {\n    res.setTestLogicalAction(TestLogicalAction.START_NEXT_ITERATION_OF_THREAD)\n    log.warn('[ログイン失敗] ' + failure + ' → 次の反復へ進みます')\n} else if (action == 'stop_thread') {\n    res.setStopThread(true)\n    log.warn('[ログイン失敗] ' + failure + ' → スレッドを停止します')\n} else {\n    log.warn('[ログイン失敗] ' + failure)\n}\n",
  "var_add": "// ============================================================\n// [任意] 変数加算（JSR223 PostProcessor。画面一覧の「変数加算」列）\n//  変数の値に数値を加算し、別の変数（同じ変数でも可）に設定します。抽出の後、後処理スクリプトの前に実行されます。\n//  パラメータ欄: 加算後の変数=加算する変数+数値（引く場合は -数値）\n//   ・0 埋めの値は桁数を保ちます（00099 に +1 → 00100）。桁が足りない場合は桁を増やします（999 に +1 → 1000）\n//   ・数値を 0 埋めで書くと、その桁数にそろえます（7 に +001 → 008）\n//   ・値が整数でない場合（未設定・NOT_FOUND など）は NOT_FOUND を設定し、jmeter.log に警告を書きます\n//  ※ JMeter の変数置換と衝突しないよう、このスクリプトでは「ドル記号+波括弧」を使いません。\n// ============================================================\nimport groovy.transform.Field\nimport java.util.regex.Pattern\n\n@Field static final Pattern RULE_RE = Pattern.compile('\\\\s*(\\\\w+)\\\\s*=\\\\s*(\\\\w+)\\\\s*([+-])\\\\s*([0-9]+)\\\\s*')\n@Field static final Pattern VAL_RE = Pattern.compile('([+-]?)([0-9]+)')\n\ndef rule = RULE_RE.matcher(Parameters ?: '')\nif (!rule.matches()) {\n    log.warn('[変数加算] ' + prev.getSampleLabel() + ': パラメータ欄は「加算後の変数=加算する変数+数値」の形で書いてください: ' + Parameters)\n    return\n}\nString target = rule.group(1)\nString source = rule.group(2)\nboolean minus = rule.group(3) == '-'\nString number = rule.group(4)\n\nString text = vars.get(source)\ndef value = VAL_RE.matcher((text ?: '').trim())\nif (!value.matches()) {\n    String shown = text == null ? '未設定' : '「' + text.take(50).replaceAll(/\\s+/, ' ') + '」'\n    log.warn('[変数加算] ' + prev.getSampleLabel() + ': ' + source + ' の値が整数ではないため加算できません（' + shown + '）。' + target + ' は NOT_FOUND にします')\n    vars.put(target, 'NOT_FOUND')\n    return\n}\nBigInteger base = new BigInteger(value.group(2))\nBigInteger step = new BigInteger(number)\nBigInteger result = (value.group(1) == '-' ? base.negate() : base).add(minus ? step.negate() : step)\n\n// 0 埋めの桁数: 値と数値のうち、0 埋めで書かれているものの長いほう\nint width = 0\n[value.group(2), number].each { String s ->\n    if (s.length() > 1 && s.startsWith('0')) {\n        width = Math.max(width, s.length())\n    }\n}\nvars.put(target, (result.signum() < 0 ? '-' : '') + result.abs().toString().padLeft(width, '0'))\n",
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
  "validation_rows": 300,
  "controllers_sheet": "ロジックコントローラ",
  "controllers_title": "ロジックコントローラ定義（ループ・条件分岐・反復・割合制御）",
  "controllers_note": "ループ（Loop）・条件分岐（If）・条件反復（While）・全件反復（ForEach）・一度だけ（Once Only）・割合実行（Throughput）などのロジックコントローラを定義し、「画面一覧」シートの「コントローラ」列にコントローラIDを書いて紐付けます。「親コントローラID」を指定すると入れ子（ネスト）にできます。No が # で始まる行は記入例（読み込まれません）のため、使う場合は # を消してください。",
  "controllers_blank_rows": 15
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
  ],
  "controller_guide_file": "JMeter_Manual_Controller_Guide"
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
  }
 },
 "controller_columns": [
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
   "desc": "番号（# で始まる行はコメント・記入例として読み飛ばします）",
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
   "desc": "Y = 有効、N = 無効化した状態で生成（配下の画面操作も無効になります。GUI で有効にできます）。空欄 = Y",
   "example": "Y"
  },
  {
   "key": "id",
   "header": "コントローラID",
   "aliases": [
    "id",
    "controller_id",
    "コントローラid",
    "cid",
    "キー"
   ],
   "required": true,
   "width": 14,
   "hint": "必須（例: LC01）",
   "desc": "画面一覧の「コントローラ」列や、子コントローラの「親コントローラID」から参照する一意の ID",
   "example": "LC01"
  },
  {
   "key": "parent_id",
   "header": "親コントローラID",
   "aliases": [
    "parent_id",
    "parent",
    "親id",
    "親コントローラ"
   ],
   "required": false,
   "width": 16,
   "hint": "入れ子時の親ID（空欄=最上位）",
   "desc": "このコントローラを別のコントローラの中に入れ子（ネスト）にする場合、親となるコントローラIDを記入します。最上位に置く場合は空欄",
   "example": "LC01"
  },
  {
   "key": "type",
   "header": "コントローラ種別",
   "aliases": [
    "type",
    "controller_type",
    "種別",
    "種類"
   ],
   "required": true,
   "width": 16,
   "hint": "loop / if / while / poll / foreach / once / simple / throughput / switch / random / random_order / interleave / runtime / critical / transaction / include",
   "desc": "生成する JMeter ロジックコントローラの種類。loop（ループ）/ if（条件）/ while（条件反復）/ poll（非同期完了待ちポーリング）/ foreach（全件反復）/ once（一度だけ）/ simple（グループ化）/ throughput（割合・回数）/ switch（切替）/ random（ランダム1件）/ random_order（順不同）/ interleave（交互）/ runtime（秒数反復）/ critical（排他制御）/ transaction（トランザクション）/ include（外部JMX読込）。日本語名（ループ・条件・ポーリング・一度だけ 等）も可",
   "example": "loop"
  },
  {
   "key": "name",
   "header": "コントローラ名",
   "aliases": [
    "name",
    "名前",
    "表示名",
    "ラベル"
   ],
   "required": false,
   "width": 24,
   "hint": "任意（GUI ツリー表示名）",
   "desc": "JMeter の GUI ツリーに表示する名前。空欄の場合は「[任意] ID 種別 設定値 (Controller名)」を自動命名します（Switch Controller で名前一致させたい場合は一致する名前を明記してください）",
   "example": "検索～詳細ループ"
  },
  {
   "key": "value",
   "header": "設定値",
   "aliases": [
    "value",
    "設定",
    "条件",
    "回数",
    "パラメータ",
    "設定値/条件"
   ],
   "required": false,
   "width": 34,
   "hint": "回数 / 条件式 / 変数=完了値 / 入力->出力 / 割合% / 秒数 / ロック名 / パス",
   "desc": "コントローラ種別ごとの主設定。loop: ループ回数（正の整数 / -1=無限 / ${変数}）/ if・while: 条件式（${__jexl3(...)} や ${__groovy(...)}）/ poll: 変数名=完了値（例: JOB_STATUS=DONE、複数値はカンマ区切り、継続値は JOB_STATUS!=PENDING）/ foreach: 入力変数->出力変数（例: ITEM_ID->CUR_ITEM_ID）/ throughput: 割合（30%）または回数（5）/ switch: 選択値（0, 1, 要素名, ${VAR}）/ runtime: 秒数 / critical: ロック名 / include: 外部JMXのパス",
   "example": "3"
  },
  {
   "key": "options",
   "header": "オプション",
   "aliases": [
    "options",
    "option",
    "詳細オプション",
    "詳細設定"
   ],
   "required": false,
   "width": 28,
   "hint": "キー=値（改行 / ; 区切り）",
   "desc": "追加オプション（「キー=値」を改行または ; 区切り）。共通: prop=変数名（共通変数と -J プロパティを自動登録。loop/poll/runtime/throughput/switch で有効）、interval_ms=待機ms（while/loop/foreach/poll で待機タイマーを自動生成）。poll: max_count=10, interval_ms=1000, fail_values=ERROR,FAILED, count_var=POLL_CNT, wait_first=false, fail_on_timeout=true, fail_action=next_iteration。if: use_expression=true, evaluate_all=false。foreach: start=0, end=5, separator=true。throughput: style=percent|total, per_thread=false。random/interleave: ignore_sub_controllers=false, across_threads=false。transaction: parent=false, include_timers=false",
   "example": "prop=SEARCH_LOOPS"
  },
  {
   "key": "scope",
   "header": "適用単位",
   "aliases": [
    "scope",
    "対象",
    "対象範囲",
    "単位"
   ],
   "required": false,
   "width": 12,
   "hint": "画面操作 / リクエスト",
   "desc": "画面操作（poll 以外の既定）= Transaction Controller とその思考時間の外側を囲む / リクエスト（poll の既定）= Transaction Controller の内側で個別 HTTP リクエストを囲む（画面表示中の Ajax ポーリング等）",
   "example": "画面操作"
  },
  {
   "key": "comment",
   "header": "備考",
   "aliases": [
    "comment",
    "コメント",
    "メモ",
    "説明"
   ],
   "required": false,
   "width": 26,
   "hint": "任意",
   "desc": "JMeter のコントローラ要素のコメント欄に追記するメモ",
   "example": "検索から詳細閲覧までを 3 回繰り返す"
  }
 ],
 "sample_controllers": [
  {
   "no": "#例1",
   "enabled": "Y",
   "id": "LC01",
   "parent_id": "",
   "type": "loop",
   "name": "検索～詳細ループ",
   "value": "3",
   "options": "prop=SEARCH_LOOPS",
   "scope": "画面操作",
   "comment": "使う場合は No の「#」を消し、画面一覧の「コントローラ」列に LC01 と記入（-JSEARCH_LOOPS で回数変更可）"
  },
  {
   "no": "#例2",
   "enabled": "Y",
   "id": "LC02",
   "parent_id": "LC01",
   "type": "if",
   "name": "商品ID取得時のみ詳細表示",
   "value": "${__jexl3(\"${ITEM_ID}\" != \"NOT_FOUND\")}",
   "options": "use_expression=true;evaluate_all=false",
   "scope": "画面操作",
   "comment": "親コントローラID=LC01 を指定しているため、LC01 の内側に入れ子で生成されます"
  },
  {
   "no": "#例3",
   "enabled": "Y",
   "id": "LC03",
   "parent_id": "",
   "type": "foreach",
   "name": "検索結果の全商品詳細を表示",
   "value": "ITEM_ID->CUR_ITEM_ID",
   "options": "separator=true",
   "scope": "画面操作",
   "comment": "前の画面の正規表現抽出で ITEM_ID[-1]=/detail\\?id=([0-9]+) と全件抽出した値を ${CUR_ITEM_ID} で順に参照"
  },
  {
   "no": "#例4",
   "enabled": "Y",
   "id": "LC04",
   "parent_id": "",
   "type": "throughput",
   "name": "詳細画面を30%の割合で実行",
   "value": "30%",
   "options": "per_thread=false",
   "scope": "画面操作",
   "comment": "全スレッド合計の 30% の反復だけで配下を実行します（per_thread=true でスレッド別）"
  },
  {
   "no": "#例5",
   "enabled": "Y",
   "id": "LC05",
   "parent_id": "",
   "type": "poll",
   "name": "集計完了待ちAjaxポーリング",
   "value": "JOB_STATUS=DONE",
   "options": "max_count=10;interval_ms=1000;fail_values=ERROR,FAILED",
   "scope": "リクエスト",
   "comment": "非同期処理の完了待ちポーリング（初期化・回数上限・待機タイマー・タイムアウト/エラー検出を自動生成。max_count や interval_ms 省略時は設定シートの値を使用）"
  },
  {
   "no": "#例6",
   "enabled": "Y",
   "id": "LC06",
   "parent_id": "",
   "type": "while",
   "name": "カスタム条件ポーリング（待機間隔指定）",
   "value": "${__groovy(vars.get('STATE') == 'PENDING' && ((vars.get('COUNT') ?: '0') as int) < 10)}",
   "options": "interval_ms=1000",
   "scope": "リクエスト",
   "comment": "独自の While 条件に interval_ms=1000 を指定すると、待機用の Constant Timer も自動生成されます"
  }
 ]
}
'@

$script:WarmupBatText = @'
@echo off
rem ===========================================================================
rem  warmup.bat - launcher for warmup.ps1 (Windows 11)
rem  Warm-up before running JMeter: resolves each target host (and connects to
rem  its TCP port, if one is given) with retries, then checks all targets once
rem  more. Then, if requests.txt (or -RequestFile) is given, sends each HTTP
rem  request in it once with curl.exe and checks that it returns status 200.
rem  Exit code: 0 = all checks OK, 1 = a check failed, 2 = usage error.
rem  Runs the PowerShell script with "-ExecutionPolicy Bypass" for this process
rem  only, so it works even when running .ps1 files is restricted.
rem  Usage: warmup.bat app.test.local api.test.local:8443
rem         warmup.bat -TargetFile targets.txt -MaxAttempts 20
rem         warmup.bat -RequestFile requests.txt -SkipCertificateCheck
rem         warmup.bat -Help
rem ===========================================================================
setlocal DisableDelayedExpansion
set "ERRORLEVEL="
set "WU_PS1=%~dp0warmup.ps1"
if not exist "%WU_PS1%" (
  echo [ERROR] warmup.ps1 not found: "%WU_PS1%"
  exit /b 2
)
:scan_args
if "%~1"=="" goto scan_empty
if /i "%~1"=="-Help" goto help
if /i "%~1"=="-h" goto help
if /i "%~1"=="--help" goto help
if "%~1"=="-?" goto help
if "%~1"=="/?" goto help
shift
goto scan_args
:scan_empty
if [%1]==[] goto scan_done
shift
goto scan_args
:scan_done
powershell.exe -NoLogo -NoProfile -ExecutionPolicy Bypass -File "%WU_PS1%" %*
exit /b %ERRORLEVEL%

:help
powershell.exe -NoLogo -NoProfile -ExecutionPolicy Bypass -Command "Get-Help -Detailed -Name $env:WU_PS1"
exit /b 0

'@

$script:WarmupPs1Text = @'
<#
.SYNOPSIS
    Warm-up before running JMeter (Windows 11 / PowerShell 5.1 or later).

.DESCRIPTION
    Right after the PC is connected to the test LAN (static IP + DNS server set
    by hand), the first name resolution is slow and JMeter fails with an
    "unknown host" error. This script resolves every target host (and connects
    to its TCP port, if one is given), retrying until it succeeds, then checks
    all targets once more.

    After that, it sends each HTTP request in the request file (requests.txt)
    once with curl.exe and checks that the response status is 200. All requests
    are sent, even if some of them (or the warm-up above) failed. The hosts of
    the requests are warmed up as targets, too.

    Exit code: 0 = every check is OK, 1 = a check failed, 2 = usage error
    (bad option value, unreadable target or request file, curl.exe not found).

    Name resolution uses System.Net.Dns, which goes through the Windows resolver
    (hosts file + DNS client), the same path JMeter (Java) uses.

    If running .ps1 files is restricted by the execution policy, run this
    script with warmup.bat in the same folder (it starts this script with
    "-ExecutionPolicy Bypass" for that process only).

    NOTE: This file is intentionally ASCII only. Windows PowerShell 5.1 reads a
    script without BOM as ANSI (CP932), so Japanese text could break it.

.PARAMETER Target
    Targets to warm up. Formats:
      host                 name resolution only
      host:port            name resolution + TCP connect
      http[s]://host/...   name resolution + TCP connect (port 80/443 if omitted)

.PARAMETER TargetFile
    Text file with targets (one per line, '#' starts a comment).
    Default: targets.txt next to this script, if no -Target is given.

.PARAMETER RequestFile
    Text file (UTF-8) with the HTTP requests to send after the warm-up.
    Default: requests.txt next to this script, if it exists.
    Format (see requests.sample.txt):
      [GET|POST] URL       start of a request (GET if the method is omitted)
      Name: value          request header
      (blank line)
      body                 request body (POST only, may span several lines)
    A request ends at the next request line or at a line starting with "###".
    Lines starting with '#' are comments.

.PARAMETER MaxAttempts
    Max attempts per target (default: 10).

.PARAMETER IntervalSec
    Wait between attempts in seconds (default: 3).

.PARAMETER TimeoutSec
    Timeout of a single check in seconds (default: 5).

.PARAMETER HttpTimeoutSec
    Timeout of a single HTTP request in seconds (default: 30).

.PARAMETER SkipCertificateCheck
    Do not verify the server certificate of HTTPS requests
    (e.g. for a test server with a self-signed certificate).

.PARAMETER NoFlushDns
    Do not run "ipconfig /flushdns" before a retry.

.EXAMPLE
    .\warmup.bat app.test.local db.test.local:5432

.EXAMPLE
    .\warmup.bat -TargetFile .\targets.txt -MaxAttempts 20

.EXAMPLE
    .\warmup.bat -RequestFile .\requests.txt -SkipCertificateCheck

.EXAMPLE
    powershell -NoProfile -ExecutionPolicy Bypass -File .\warmup.ps1 -TargetFile .\targets.txt
#>
[CmdletBinding()]
param(
    [Parameter(Position = 0, ValueFromRemainingArguments = $true)]
    [string[]]$Target,
    [string]$TargetFile,
    [string]$RequestFile,
    # The numeric options are bound as strings and checked below, so that a value
    # that is not an integer (abc, 1.5) is a usage error (exit code 2), not a
    # parameter binding error (exit code 1, which means "a check failed").
    [string]$MaxAttempts = '10',
    [string]$IntervalSec = '3',
    [string]$TimeoutSec = '5',
    [string]$HttpTimeoutSec = '30',
    [switch]$SkipCertificateCheck,
    [switch]$NoFlushDns
)

$ErrorActionPreference = 'Stop'
if ($PSVersionTable.PSVersion.Major -ge 7) { $PSNativeCommandUseErrorActionPreference = $false }

function Exit-Usage([string]$Message) {
    Write-Host "ERROR: $Message" -ForegroundColor Red
    Write-Host "Try 'warmup.bat -Help' (or 'Get-Help .\warmup.ps1 -Detailed') for help."
    exit 2
}

# Parses an integer option (decimal digits with an optional sign only) or exits with code 2.
function ConvertTo-IntOption([string]$Name, [string]$Value, [int]$Min, [int]$Max) {
    $n = 0
    $ok = [int]::TryParse($Value, [System.Globalization.NumberStyles]::Integer,
        [System.Globalization.CultureInfo]::InvariantCulture, [ref]$n)
    if (-not $ok -or $n -lt $Min -or $n -gt $Max) { Exit-Usage ('-{0} must be an integer between {1} and {2}' -f $Name, $Min, $Max) }
    return $n
}

# Replace the string parameters with untyped integer variables (a [string]
# parameter keeps its type, so "$TimeoutSec * 1000" would repeat the text).
foreach ($opt in @(@('MaxAttempts', 1, 1000), @('IntervalSec', 0, 3600), @('TimeoutSec', 1, 300), @('HttpTimeoutSec', 1, 3600))) {
    $n = ConvertTo-IntOption $opt[0] ([string](Get-Variable -Name $opt[0] -ValueOnly)) $opt[1] $opt[2]
    Remove-Variable -Name $opt[0] -Force
    Set-Variable -Name $opt[0] -Value $n
}

# ---- Build the target list ---------------------------------------------------

# Split "host", "host:port", "[v6]:port" or "http(s)://host[:port]/path".
function ConvertTo-TargetInfo([string]$Raw) {
    $rest = $Raw
    $port = $null
    if ($rest -match '^https://') { $port = 443; $rest = $rest.Substring(8) }
    elseif ($rest -match '^http://') { $port = 80; $rest = $rest.Substring(7) }
    $rest = ($rest -split '[/?#]', 2)[0]                    # drop path / query / fragment
    $rest = $rest.Substring($rest.LastIndexOf('@') + 1)     # drop user:pass@

    $hostName = $null
    $portText = $null
    if ($rest -match '^\[([^\]]+)\](?::(\d+))?$') {          # [IPv6]:port
        $hostName = $Matches[1]; $portText = $Matches[2]
    }
    elseif ($rest -match '^([^:]+)(?::(\d+))?$') {           # host:port
        $hostName = $Matches[1]; $portText = $Matches[2]
    }
    elseif ($rest -match '^[0-9A-Fa-f:.]*:[0-9A-Fa-f:.]*:[0-9A-Fa-f:.]*$') { # bare IPv6
        $hostName = $rest
    }
    else {
        Exit-Usage "invalid target: $Raw"
    }
    if ($hostName.StartsWith('-')) {
        Exit-Usage "invalid target: $Raw"
    }
    if ($portText) {
        $parsedPort = 0
        if (-not [int]::TryParse($portText, [ref]$parsedPort) -or $parsedPort -lt 1 -or $parsedPort -gt 65535) {
            Exit-Usage "invalid port in target: $Raw"
        }
        $port = $parsedPort
    }
    if ($null -ne $port -and ($port -lt 1 -or $port -gt 65535)) {
        Exit-Usage "invalid port in target: $Raw"
    }

    $label = $hostName
    if ($null -ne $port) {
        if ($hostName.Contains(':')) { $label = "[$hostName]:$port" } else { $label = "${hostName}:$port" }
    }
    # LastDetail keeps the error of the last failed check (for the result).
    return New-Object PSObject -Property @{ Host = $hostName; Port = $port; Label = $label; LastDetail = '' }
}

$rawTargets = New-Object System.Collections.Generic.List[string]

# "-File warmup.ps1 -Target a,b" passes "a,b" as ONE string, so split non-URL tokens on commas.
if ($Target) {
    foreach ($item in $Target) {
        foreach ($chunk in ($item -split '\s+')) {
            if (-not $chunk) { continue }
            if ($chunk -match '^https?://') {
                foreach ($word in ($chunk -split ',(?=https?://)')) {
                    if ($word) { $rawTargets.Add($word) }
                }
            }
            else {
                foreach ($word in ($chunk -split ',')) {
                    if ($word) { $rawTargets.Add($word) }
                }
            }
        }
    }
}

if ($rawTargets.Count -eq 0 -and -not $TargetFile) {
    $defaultFile = Join-Path $PSScriptRoot 'targets.txt'
    if (Test-Path -LiteralPath $defaultFile -PathType Leaf) { $TargetFile = $defaultFile }
}

if ($TargetFile) {
    if (-not (Test-Path -LiteralPath $TargetFile -PathType Leaf)) {
        Exit-Usage "cannot read target file: $TargetFile"
    }
    # Resolve the path first: .NET methods do not follow Set-Location.
    $targetPath = (Resolve-Path -LiteralPath $TargetFile).ProviderPath
    $targetText = [System.IO.File]::ReadAllText($targetPath, (New-Object System.Text.UTF8Encoding($false, $false)))
    if ($targetText.Length -gt 0 -and $targetText[0] -eq [char]0xFEFF) { $targetText = $targetText.Substring(1) }
    foreach ($line in ($targetText -split "`r?`n")) {
        $line = $line -replace '#.*$', ''
        foreach ($word in ($line -split '\s+')) {
            if ($word) { $rawTargets.Add($word) }
        }
    }
}

# ---- Read the HTTP requests --------------------------------------------------
#
# Format (see requests.sample.txt):
#   [GET|POST] URL    start of a request (GET if the method is omitted)
#   Name: value       request header
#   (blank line)
#   body              request body (POST only, may span several lines)
# A request ends at the next request line or at a "###" line. '#' = comment.

$requests = New-Object System.Collections.Generic.List[object]

if (-not $RequestFile) {
    $defaultFile = Join-Path $PSScriptRoot 'requests.txt'
    if (Test-Path -LiteralPath $defaultFile -PathType Leaf) { $RequestFile = $defaultFile }
}

function Exit-RequestFileError([int]$LineNo, [string]$Message) {
    $where = $RequestFile
    if ($LineNo -gt 0) { $where = '{0} line {1}' -f $RequestFile, $LineNo }
    Write-Host ('ERROR: {0}: {1}' -f $where, $Message) -ForegroundColor Red
    Write-Host 'See requests.sample.txt for the format.'
    exit 2
}

# "[METHOD] http(s)://..." starts a new request. Unsupported methods (PUT, ...)
# are matched here too, so that they can be reported as errors.
$RequestLinePattern = '^\s*(?:(GET|POST|PUT|DELETE|PATCH|HEAD|OPTIONS|TRACE|CONNECT)\s+)?(https?://\S+)(?:\s+HTTP/[\d.]+)?\s*$'
$HeaderPattern = '^[A-Za-z0-9!#$%&*+.^_|~-]+:'

# Finish the request being read and add it to $requests.
function Add-Request($Current) {
    if ($null -eq $Current) { return }
    $lines = $Current.Body.ToArray()
    $first = 0
    $last = $lines.Count - 1
    # Blank lines before and after the body are ignored.
    while ($first -le $last -and $lines[$first].Trim() -eq '') { $first++ }
    while ($last -ge $first -and $lines[$last].Trim() -eq '') { $last-- }
    $body = ''
    if ($first -le $last) { $body = $lines[$first..$last] -join "`n" }
    $requests.Add((New-Object PSObject -Property @{
        Method  = $Current.Method
        Url     = $Current.Url
        Headers = $Current.Headers.ToArray()
        Body    = $body
        Label   = '{0,-4} {1}' -f $Current.Method, $Current.Url
    }))
}

function Read-RequestFile([string]$Path) {
    # The body is sent as UTF-8, so the file must be UTF-8. (Get-Content of
    # Windows PowerShell 5.1 would read a file without BOM as CP932.)
    $bytes = [System.IO.File]::ReadAllBytes($Path)
    try {
        $text = (New-Object System.Text.UTF8Encoding($false, $true)).GetString($bytes)
    }
    catch {
        Exit-RequestFileError 0 'the file is not UTF-8 text. Save it in UTF-8.'
    }
    $text = $text.TrimStart([char]0xFEFF)       # BOM

    $current = $null
    $state = 'none'
    $lines = $text -split '\r?\n'
    for ($i = 0; $i -lt $lines.Count; $i++) {
        $line = $lines[$i]
        $lineNo = $i + 1
        if ($line -match '^\s*###') {           # separator
            Add-Request $current
            $current = $null
            $state = 'none'
            continue
        }
        if ($line -match '^\s*#') { continue }  # comment
        if ($line -match $RequestLinePattern) { # start of a new request
            $method = 'GET'
            if ($Matches[1]) { $method = $Matches[1].ToUpperInvariant() }
            $url = $Matches[2]
            $schemeEnd = $url.IndexOf('://')                # "HTTPS://..." is accepted, too
            $url = $url.Substring(0, $schemeEnd).ToLowerInvariant() + $url.Substring($schemeEnd)
            if ($method -ne 'GET' -and $method -ne 'POST') {
                Exit-RequestFileError $lineNo ("unsupported method '{0}' (use GET or POST)" -f $method)
            }
            Add-Request $current
            $current = @{
                Method  = $method
                Url     = $url
                Headers = (New-Object System.Collections.Generic.List[string])
                Body    = (New-Object System.Collections.Generic.List[string])
            }
            $state = 'headers'
            continue
        }
        $trimmed = $line.Trim()
        if ($state -eq 'none') {
            if ($trimmed -eq '') { continue }
            Exit-RequestFileError $lineNo ("expected a request line like 'GET https://host/path': {0}" -f $trimmed)
        }
        elseif ($state -eq 'headers') {         # headers, up to a blank line
            if ($trimmed -eq '') {
                $state = 'body'
                continue
            }
            if ($trimmed -notmatch $HeaderPattern) {
                Exit-RequestFileError $lineNo ("invalid header (write 'Name: value'; put a blank line before the body): {0}" -f $trimmed)
            }
            $current.Headers.Add($trimmed)
        }
        else {                                  # body, after the blank line
            if ($current.Method -eq 'GET') {
                if ($trimmed -eq '') { continue }
                Exit-RequestFileError $lineNo ("a GET request cannot have a body (use POST): {0}" -f $trimmed)
            }
            $current.Body.Add($line)
        }
    }
    Add-Request $current
}

if ($RequestFile) {
    if (-not (Test-Path -LiteralPath $RequestFile -PathType Leaf)) {
        Exit-Usage "cannot read request file: $RequestFile"
    }
    # Resolve the path first: .NET methods do not follow Set-Location.
    Read-RequestFile (Resolve-Path -LiteralPath $RequestFile).ProviderPath
}

# ---- Split the targets ---------------------------------------------------------

$targets = New-Object System.Collections.Generic.List[object]
$seen = @{}
function Add-Target([string]$Raw) {
    $info = ConvertTo-TargetInfo $Raw
    if (-not $seen.ContainsKey($info.Label)) {      # ignore duplicates
        $seen[$info.Label] = $true
        $targets.Add($info)
    }
}
foreach ($raw in $rawTargets) { Add-Target $raw }
# The hosts of the HTTP requests are warmed up, too.
foreach ($request in $requests) { Add-Target $request.Url }

if ($targets.Count -eq 0) { Exit-Usage 'no targets given' }

# Call curl.exe explicitly: in Windows PowerShell, "curl" is an alias of
# Invoke-WebRequest. (curl.exe comes with Windows 10 1803 or later.)
$CurlPath = $null
if ($requests.Count -gt 0) {
    $curlCommand = Get-Command -Name 'curl.exe', 'curl' -CommandType Application -ErrorAction SilentlyContinue |
        Select-Object -First 1
    if (-not $curlCommand) { Exit-Usage "curl.exe is required for the HTTP requests in $RequestFile" }
    $CurlPath = $curlCommand.Path
}

# ---- Checks ------------------------------------------------------------------

function New-CheckResult([bool]$Ok, [string]$Detail, [string]$Excerpt = '') {
    return New-Object PSObject -Property @{ Ok = $Ok; Detail = $Detail; Excerpt = $Excerpt }
}

# Check one target: resolve the name, then connect to the port (if any).
function Test-Target($Info) {
    $timeoutMs = $TimeoutSec * 1000
    $sw = [System.Diagnostics.Stopwatch]::StartNew()

    $addresses = @()
    try {
        $task = [System.Net.Dns]::GetHostAddressesAsync($Info.Host)
        if (-not $task.Wait($timeoutMs)) {
            return New-CheckResult $false "DNS timeout (${TimeoutSec}s)"
        }
        $addresses = @($task.Result)
    }
    catch {
        $message = $_.Exception.GetBaseException().Message
        return New-CheckResult $false ("DNS: {0} ({1} ms)" -f $message, $sw.ElapsedMilliseconds)
    }
    if ($addresses.Count -eq 0) {
        return New-CheckResult $false ("DNS: no address returned ({0} ms)" -f $sw.ElapsedMilliseconds)
    }
    $detail = "DNS {0} ({1} ms)" -f (($addresses | ForEach-Object { $_.ToString() }) -join ','), $sw.ElapsedMilliseconds

    if ($null -eq $Info.Port) { return New-CheckResult $true $detail }

    # Try IPv4 addresses first, like Java does by default.
    $ordered = @($addresses | Where-Object { $_.AddressFamily -eq [System.Net.Sockets.AddressFamily]::InterNetwork }) +
               @($addresses | Where-Object { $_.AddressFamily -ne [System.Net.Sockets.AddressFamily]::InterNetwork })
    $sw.Restart()
    $lastError = 'connect failed'
    foreach ($address in $ordered) {
        $client = New-Object System.Net.Sockets.TcpClient($address.AddressFamily)
        try {
            $task = $client.ConnectAsync($address, [int]$Info.Port)
            if ($task.Wait($timeoutMs)) {
                return New-CheckResult $true ("{0}, TCP {1} connected ({2} ms)" -f $detail, $Info.Port, $sw.ElapsedMilliseconds)
            }
            $lastError = "timeout (${TimeoutSec}s)"
        }
        catch {
            $lastError = $_.Exception.GetBaseException().Message
        }
        finally {
            $client.Close()
        }
    }
    return New-CheckResult $false ("{0}, TCP {1} {2}" -f $detail, $Info.Port, $lastError)
}

# Windows caches failed lookups for a while; clear the cache so that a retry
# really asks the DNS server again. (Does not require administrator rights.)
function Clear-DnsCache {
    if ($NoFlushDns -or $env:OS -ne 'Windows_NT') { return }
    try { & ipconfig.exe /flushdns | Out-Null } catch { }
}

$Utf8NoBom = New-Object System.Text.UTF8Encoding($false)

# Reason phrases of HTTP status codes (for the messages).
$HttpReasons = @{
    201 = 'Created'; 202 = 'Accepted'; 204 = 'No Content'
    301 = 'Moved Permanently'; 302 = 'Found'; 303 = 'See Other'; 304 = 'Not Modified'
    307 = 'Temporary Redirect'; 308 = 'Permanent Redirect'
    400 = 'Bad Request'; 401 = 'Unauthorized'; 403 = 'Forbidden'; 404 = 'Not Found'
    405 = 'Method Not Allowed'; 408 = 'Request Timeout'; 409 = 'Conflict'
    413 = 'Content Too Large'; 415 = 'Unsupported Media Type'; 422 = 'Unprocessable Content'
    429 = 'Too Many Requests'; 500 = 'Internal Server Error'; 501 = 'Not Implemented'
    502 = 'Bad Gateway'; 503 = 'Service Unavailable'; 504 = 'Gateway Timeout'
}

# Quote a value for a curl config file ("curl.exe -K FILE").
function ConvertTo-CurlConfigString([string]$Value) {
    return '"' + ($Value -replace '\\', '\\' -replace '"', '\"') + '"'
}

# The ANSI code page of Windows (CP932 on Japanese Windows).
function Get-AnsiEncoding {
    try { return [System.Text.Encoding]::GetEncoding([System.Globalization.CultureInfo]::CurrentCulture.TextInfo.ANSICodePage) }
    catch { return [System.Text.Encoding]::Default }
}

# Read an error message file of curl.exe. It is UTF-8 or ANSI text, depending
# on how curl.exe was built (Windows error messages can be in Japanese).
function Read-CurlMessage([string]$Path) {
    if (-not (Test-Path -LiteralPath $Path -PathType Leaf)) { return '' }
    $bytes = [System.IO.File]::ReadAllBytes($Path)
    try { return (New-Object System.Text.UTF8Encoding($false, $true)).GetString($bytes) }
    catch { return (Get-AnsiEncoding).GetString($bytes) }
}

# The beginning of the response body as one line (for a failed request).
function Get-ResponseExcerpt([string]$Path) {
    if (-not (Test-Path -LiteralPath $Path -PathType Leaf)) { return '' }
    $buffer = New-Object byte[] 2000
    $stream = [System.IO.File]::OpenRead($Path)
    try { $count = $stream.Read($buffer, 0, $buffer.Length) }
    finally { $stream.Dispose() }
    $text = [System.Text.Encoding]::UTF8.GetString($buffer, 0, $count)
    $text = ($text -replace '[\x00-\x1F\x7F\uFEFF]', ' ' -replace '\s+', ' ').TrimEnd([char]0xFFFD).Trim()
    if ($text.Length -gt 120) { $text = $text.Substring(0, 120) + '...' }
    return $text
}

# Send one HTTP request with curl.exe. Ok is $true when the status is 200.
# The URL and the headers are passed in a curl config file, not as arguments,
# so that double quotes in them reach the server exactly as written (Windows
# PowerShell 5.1 drops them from the arguments of a native command). The body
# is passed in a file for the same reason.
function Invoke-HttpCheck($Request) {
    $configFile = Join-Path $WorkDir 'curl.cfg'
    $bodyFile = Join-Path $WorkDir 'body.bin'
    $responseFile = Join-Path $WorkDir 'response.bin'
    $stderrFile = Join-Path $WorkDir 'stderr.txt'
    foreach ($file in $responseFile, $stderrFile) {
        if (Test-Path -LiteralPath $file) { Remove-Item -LiteralPath $file -Force }
    }

    $config = New-Object System.Collections.Generic.List[string]
    $config.Add('silent')
    $config.Add('show-error')
    $config.Add('max-time = ' + $HttpTimeoutSec)
    $config.Add('write-out = "%{http_code}|%{time_total}|%{redirect_url}"')
    if ($SkipCertificateCheck) { $config.Add('insecure') }
    # Skip the certificate revocation check (Schannel): a test LAN usually
    # cannot reach the CRL servers. Java (JMeter) does not check it either.
    if ($env:OS -eq 'Windows_NT') { $config.Add('ssl-no-revoke') }
    $config.Add('url = ' + (ConvertTo-CurlConfigString $Request.Url))
    foreach ($header in $Request.Headers) {
        $config.Add('header = ' + (ConvertTo-CurlConfigString $header))
    }
    [System.IO.File]::WriteAllText($configFile, ($config.ToArray() -join "`n") + "`n", $Utf8NoBom)

    # File paths are passed as arguments, not in the config file, so that a
    # TEMP path with a Japanese user name works with any build of curl.exe.
    # -q must come first to ignore user curl settings (redirects, retries, etc.).
    $curlArgs = @('-q', '--globoff', '--stderr', $stderrFile, '-K', $configFile, '-o', $responseFile)
    if ($Request.Method -eq 'POST') {
        [System.IO.File]::WriteAllText($bodyFile, $Request.Body, $Utf8NoBom)
        $curlArgs += @('--data-binary', ('@' + $bodyFile))
    }
    $writeOut = & $CurlPath @curlArgs
    $exitCode = $LASTEXITCODE

    $code = '000'
    $seconds = ''
    $location = ''
    if ((@($writeOut) -join '') -match '^(\d{3})\|([^|]*)\|(.*)$') {
        $code = $Matches[1]
        $seconds = $Matches[2]
        $location = $Matches[3]
    }
    $elapsed = ''
    if ($seconds -match '^(\d+)[.,](\d{3})') {
        $elapsed = ' ({0} ms)' -f ([int]$Matches[1] * 1000 + [int]$Matches[2])
    }

    if ($exitCode -ne 0) {
        # No HTTP response: name resolution, connection, timeout, TLS error, ...
        $lines = @((Read-CurlMessage $stderrFile) -split '\r?\n' | Where-Object { $_.Trim() -ne '' })
        $errorLines = @($lines | Where-Object { $_ -match '^curl: \(' })
        if ($errorLines.Count -gt 0) { $message = $errorLines[-1].Trim() }
        elseif ($lines.Count -gt 0) { $message = ($lines -join ' ').Trim() }
        else { $message = 'curl.exe exit code {0}' -f $exitCode }
        if (($exitCode -eq 51 -or $exitCode -eq 60) -and -not $SkipCertificateCheck) {
            $message += ' (to skip the certificate check, run with -SkipCertificateCheck)'
        }
        return New-CheckResult $false $message
    }
    if ($code -eq '200') { return New-CheckResult $true ('HTTP 200' + $elapsed) }
    if ($code -eq '000') { return New-CheckResult $false 'no HTTP response' }

    $detail = 'HTTP ' + $code
    $reason = $HttpReasons[[int]$code]
    if ($reason) { $detail += ' ' + $reason }
    $detail += ', expected 200' + $elapsed
    if ($location) { $detail += ', Location: ' + $location }
    return New-CheckResult $false $detail (Get-ResponseExcerpt $responseFile)
}

Write-Host ("=== JMeter warm-up: {0} target(s), max {1} attempts, interval {2}s, timeout {3}s ===" -f `
    $targets.Count, $MaxAttempts, $IntervalSec, $TimeoutSec)
if (Get-Command Get-DnsClientServerAddress -ErrorAction SilentlyContinue) {
    try {
        Get-DnsClientServerAddress -AddressFamily IPv4 |
            Where-Object { $_.ServerAddresses } |
            ForEach-Object { Write-Host ("DNS servers: {0} [{1}]" -f ($_.ServerAddresses -join ', '), $_.InterfaceAlias) }
    }
    catch { }
}

# Retry only the targets that have not succeeded yet, until all of them are OK
# or MaxAttempts is reached.
# NOTE: do not write "@($targets)" here. Windows PowerShell 5.1 fails with
# "Argument types do not match" when @() is applied to a generic List.
$pending = $targets.ToArray()
$attempt = 1
while ($true) {
    $failed = @()
    foreach ($info in $pending) {
        $result = Test-Target $info
        if ($result.Ok) {
            Write-Host ("[ OK ] {0,-30} {1} (attempt {2})" -f $info.Label, $result.Detail, $attempt) -ForegroundColor Green
        }
        else {
            Write-Host ("[FAIL] {0,-30} {1} (attempt {2}/{3})" -f $info.Label, $result.Detail, $attempt, $MaxAttempts) -ForegroundColor Yellow
            $info.LastDetail = $result.Detail
            $failed += $info
        }
    }
    $pending = $failed
    if ($pending.Count -eq 0 -or $attempt -ge $MaxAttempts) { break }
    $attempt++
    Write-Host ("  ... {0} target(s) not ready, retrying in {1}s" -f $pending.Count, $IntervalSec)
    Start-Sleep -Seconds $IntervalSec
    Clear-DnsCache
}

# Final verification: check every target once more in the warmed-up state.
$ng = @()
if ($pending.Count -eq 0) {
    Write-Host '--- verify ---'
    foreach ($info in $targets) {
        $result = Test-Target $info
        if ($result.Ok) {
            Write-Host ("[ OK ] {0,-30} {1}" -f $info.Label, $result.Detail) -ForegroundColor Green
        }
        else {
            Write-Host ("[FAIL] {0,-30} {1}" -f $info.Label, $result.Detail) -ForegroundColor Red
            $info.LastDetail = $result.Detail
            $ng += $info
        }
    }
}
else {
    $ng = $pending
}

# HTTP check: send every request once, even if some of them (or the warm-up
# above) failed.
$httpNg = New-Object System.Collections.Generic.List[object]
if ($requests.Count -gt 0) {
    $width = 30                                 # column width (max 60)
    foreach ($request in $requests) {
        if ($request.Label.Length -gt $width) { $width = $request.Label.Length }
    }
    if ($width -gt 60) { $width = 60 }

    Write-Host ("--- HTTP check: {0} request(s), timeout {1}s ---" -f $requests.Count, $HttpTimeoutSec)
    $WorkDir = Join-Path ([System.IO.Path]::GetTempPath()) ('warmup-' + [System.IO.Path]::GetRandomFileName())
    [System.IO.Directory]::CreateDirectory($WorkDir) | Out-Null
    try {
        foreach ($request in $requests) {
            $result = Invoke-HttpCheck $request
            $line = '{0} {1}' -f $request.Label.PadRight($width), $result.Detail
            if ($result.Ok) {
                Write-Host ('[ OK ] ' + $line) -ForegroundColor Green
            }
            else {
                Write-Host ('[FAIL] ' + $line) -ForegroundColor Red
                if ($result.Excerpt) { Write-Host ('       response: ' + $result.Excerpt) }
                $httpNg.Add((New-Object PSObject -Property @{
                    Label  = '{0} {1}' -f $request.Method, $request.Url
                    Detail = $result.Detail
                }))
            }
        }
    }
    finally {
        Remove-Item -LiteralPath $WorkDir -Recurse -Force -ErrorAction SilentlyContinue
    }
}

if ($ng.Count -eq 0 -and $httpNg.Count -eq 0) {
    $summary = 'all {0} target(s) are ready' -f $targets.Count
    if ($requests.Count -gt 0) { $summary += ', all {0} HTTP request(s) returned 200' -f $requests.Count }
    Write-Host ("=== RESULT: OK - {0}. You can start JMeter. ===" -f $summary) -ForegroundColor Green
    exit 0
}

$parts = @()
if ($ng.Count -gt 0) { $parts += '{0} of {1} target(s)' -f $ng.Count, $targets.Count }
if ($httpNg.Count -gt 0) { $parts += '{0} of {1} HTTP request(s)' -f $httpNg.Count, $requests.Count }
Write-Host ("=== RESULT: NG - {0} failed: ===" -f ($parts -join ' and ')) -ForegroundColor Red
foreach ($info in $ng) { Write-Host ("  - {0}: {1}" -f $info.Label, $info.LastDetail) -ForegroundColor Red }
foreach ($item in $httpNg) { Write-Host ("  - {0}: {1}" -f $item.Label, $item.Detail) -ForegroundColor Red }
if ($ng.Count -gt 0) {
    Write-Host 'Check the LAN cable / IP address / DNS server settings, then run again.'
}
if ($httpNg.Count -gt 0) {
    Write-Host ("Check the server status and the HTTP requests in {0}, then run again." -f $RequestFile)
}
exit 1

'@

$script:GuiBatText = @'
@echo off
rem ===========================================================================
rem  @@STEM@@_gui.bat - opens @@JMX@@ in the JMeter GUI
rem  (generated by jmeter_scrn_tool @@VERSION@@)
rem
rem  1. Check the User Defined Variables (THREADS / RAMP_UP / LOOPS / HOST ...)
rem     in the GUI, then select Run > Clear All (Ctrl+E).
rem  2. Press Start (green arrow icon, Ctrl+R).
rem  3. Watch Summary Report / Aggregate Report / Response Time Graph /
rem     View Results Tree while the test is running.
rem  4. Stop with Stop (red STOP sign icon, Ctrl+.) or Shutdown (the next
rem     icon, Ctrl+,). Shutdown waits for the running requests to finish.
rem     (LOOPS = -1 repeats the screens until you stop the test.)
rem  5. Results: results\@@STEM@@_yyyyMMdd_HHmmss\ next to this file.
rem     Excel report: jmeter_report.bat -i <that folder>
rem
rem  JMeter folder: SCRN_JMETER_HOME below (setting jmeter_home), JMETER_HOME,
rem  jmeter.bat on PATH, or the usual folders (C:\apache-jmeter-5.6.3 ...).
rem  JMeter options can be added: @@STEM@@_gui.bat -JTHREADS=10 -JLOOPS=1
rem  The JMeter log of this GUI session: results\jmeter_gui.log
rem ===========================================================================
setlocal DisableDelayedExpansion
set "ERRORLEVEL="
set "SCRN_JMX=%~dp0@@JMX@@"
set "SCRN_JMETER_HOME=@@JMETER_HOME@@"
set "SCRN_JAVA_HOME=@@JAVA_HOME@@"
set "SCRN_HEAP=@@HEAP@@"
if not exist "%SCRN_JMX%" (
  echo [ERROR] JMX not found: "%SCRN_JMX%"
  pause
  exit /b 1
)
if not "%SCRN_JMETER_HOME%"=="" set "JMETER_HOME=%SCRN_JMETER_HOME%"
if not "%JMETER_HOME%"=="" if exist "%JMETER_HOME%\bin\jmeter.bat" goto found
set "SCRN_PATH_JMETER="
for %%F in (jmeter.bat) do set "SCRN_PATH_JMETER=%%~$PATH:F"
if not "%SCRN_PATH_JMETER%"=="" for %%B in ("%SCRN_PATH_JMETER%\..\..") do set "JMETER_HOME=%%~fB"
if not "%JMETER_HOME%"=="" if exist "%JMETER_HOME%\bin\jmeter.bat" goto found
for %%D in ("C:\apache-jmeter-5.6.3" "C:\tools\apache-jmeter-5.6.3" "C:\jmeter\apache-jmeter-5.6.3" "D:\apache-jmeter-5.6.3" "%USERPROFILE%\apache-jmeter-5.6.3" "%ProgramFiles%\apache-jmeter-5.6.3") do (
  if exist "%%~D\bin\jmeter.bat" (
    set "JMETER_HOME=%%~D"
    goto found
  )
)
echo [ERROR] JMeter not found. Set JMETER_HOME, or the setting jmeter_home in
echo         scrn_definition.xlsx and run generate again.
pause
exit /b 1
:found
if not "%SCRN_JAVA_HOME%"=="" set "JAVA_HOME=%SCRN_JAVA_HOME%"
if not "%SCRN_JAVA_HOME%"=="" set "PATH=%SCRN_JAVA_HOME%\bin;%PATH%"
if "%HEAP%"=="" set "HEAP=%SCRN_HEAP%"
rem JMeter 5.6.3 remembers the selected look and feel in Java Preferences.
rem For Windows, default to 100%% before Swing starts. JVM_ARGS can override DDRAW.
"%SystemRoot%\System32\reg.exe" query "HKCU\Software\JavaSoft\Prefs\org\apache\jmeter\gui\action" /v laf.command 2>nul | "%SystemRoot%\System32\find.exe" /i "laf:com.sun.java.swing.plaf.windows./Windows/Look/And/Feel" >nul
if not errorlevel 1 if not defined DDRAW set "DDRAW=-Dsun.java2d.uiScale=1.0"
if not exist "%~dp0results" mkdir "%~dp0results"
cd /d "%~dp0"
echo JMeter : %JMETER_HOME%
echo JMX    : %SCRN_JMX%
echo HEAP   : %HEAP%
echo Log    : %~dp0results\jmeter_gui.log
echo Starting the JMeter GUI (it may take a while). Keep this window open.
call "%JMETER_HOME%\bin\jmeter.bat" -t "%SCRN_JMX%" -j "%~dp0results\jmeter_gui.log" %*
exit /b %ERRORLEVEL%

'@

$script:GuiGuideText = @'
================================================================================
  JMeter 画面テスト GUI での実行手順（@@JMX@@）
  jmeter_scrn_tool @@VERSION@@ で生成（@@DATE@@ / 入力: @@INPUT@@）
================================================================================

この JMX は、JMeter の GUI で開き、GUI の開始ボタンで実行する画面テストです。
実行中は GUI のリスナー（集計レポートなど）で監視し、GUI の停止ボタンで止めます。

--------------------------------------------------------------------------------
■ この JMX の内容
--------------------------------------------------------------------------------
  スレッド数（同時ユーザー数） : @@THREADS@@        （共通変数 THREADS）
  ランプアップ（秒）           : @@RAMP@@        （共通変数 RAMP_UP）
  ループ回数                   : @@LOOPS@@        （共通変数 LOOPS。-1 = 停止ボタンで止めるまで無限）
  実行時間                     : @@DURATION@@
  思考時間の倍率（%）          : @@THINK@@        （共通変数 THINK_TIME_RATE。0 = 思考時間なし）
  ログイン方式                 : @@LOGIN@@
  結果の出力先                 : @@RESULT@@\@@STEM@@_日時\  （~ は JMX のフォルダ）

  接続先（共通変数）:
@@HOSTS@@

  画面操作（上から順に実行。S01_～ の名前で応答時間を計測）:
@@SCREENS@@

  差し込み要素（[必須] / [任意] = 差し込み）:
@@ELEMENTS@@

--------------------------------------------------------------------------------
■ 1. 実行前の準備
--------------------------------------------------------------------------------
  (1) Java 17 以上と Apache JMeter 5.6.3 をインストールします。
  (2) テストデータ（ログインユーザーなど。data\users.csv）を実際の値に書き換えます。
      jmeter_csv_editor.bat で開くと、JMeter が読める形かを確かめながら編集できます。
  (3) （任意）テスト用の LAN に接続した直後は、ウォームアップで接続先の名前解決を確かめます。
        warmup\warmup.bat -TargetFile warmup\@@STEM@@_targets.txt
      最後に「RESULT: OK」と表示されてから JMeter を起動してください。

--------------------------------------------------------------------------------
■ 2. JMeter の GUI で JMX を開く
--------------------------------------------------------------------------------
  次のどれかで開きます。
    ・@@STEM@@_gui.bat をダブルクリック（JMeter の場所は設定 jmeter_home / 環境変数 JMETER_HOME）
    ・jmeter_scrn_tool.bat gui -t <JMX のフォルダ>\@@JMX@@
    ・JMeter の bin\jmeter.bat を起動し、メニュー［ファイル］→［開く］で @@JMX@@ を選ぶ
  GUI の左のツリーの「[必須] 共通変数」を選び、THREADS・RAMP_UP・LOOPS・HOST などを確認します。
  値は ${__P(名前,既定値)} の形です。変える場合は、値の欄をそのまま数値・ホスト名に書き換えます
  （例: ${__P(THREADS,5)} → 10）。動作確認だけなら THREADS = 1・LOOPS = 1・THINK_TIME_RATE = 0 にします。

--------------------------------------------------------------------------------
■ 3. 実行（開始ボタン）
--------------------------------------------------------------------------------
  (1) メニュー［実行］→［全て消去］（Clear All。Ctrl+E）で、前回の表示を消します。
  (2) ツールバーの「開始」ボタン（Start。緑の右向き矢印。Ctrl+R）を押します。
      右上の数字（例: @@THREADS@@/@@THREADS@@）が、動いているスレッド数 / 全スレッド数です。
      ※「開始(タイマを無視)」（Start no pauses）は思考時間を飛ばすため、動作確認のときだけ使います。

--------------------------------------------------------------------------------
■ 4. 実行中の監視
--------------------------------------------------------------------------------
  ・[必須] 集計レポート（Summary Report）: 監視の中心。S01_～ が画面操作、S01-1_～ がリクエストです。
      # Samples = 件数 / Average = 平均応答時間（ms）/ Max = 最大 / Error % = エラー率 /
      Throughput = 1 秒（/sec）または 1 分（/min）あたりの件数
@@GRAPHS@@
@@VIEW_TREE@@
  ・ログビューア: 右上の黄色い三角（警告・エラーの件数）をクリックすると jmeter.log（セッション切れ・ログイン失敗の警告）を表示
  エラー率が増える・応答時間が伸び続ける場合は、停止して原因（サーバのログ・結果ツリー）を確認します。

--------------------------------------------------------------------------------
■ 5. 停止（ループ回数 -1 = 無限の場合）
--------------------------------------------------------------------------------
  ・「停止」ボタン（Stop。赤い STOP 標識のアイコン。Ctrl+.）: 実行中のリクエストを中断してすぐに止めます。
    中断したリクエストはエラーとして記録されることがあります。
  ・「シャットダウン」ボタン（Shutdown。停止ボタンの右隣。Ctrl+,）: 実行中のリクエストが終わってから止めます（推奨）。
  右上の数字が 0/@@THREADS@@ になり、開始ボタンが押せる状態に戻ったら停止の完了です。
  停止後も「テスト終了処理」が件数を記録し、jmeter.log の写しを結果フォルダに作ります。
  ※ 実行時間（DURATION）を指定した場合・ループ回数が 1 以上の場合は、自動的に終了します。

--------------------------------------------------------------------------------
■ 6. 結果の確認と Excel レポート
--------------------------------------------------------------------------------
  開始ボタンを押すたびに、@@RESULT@@\@@STEM@@_日時\ のフォルダに次のファイルができます。
    result.jtl        すべての画面操作・リクエストの結果（Excel レポートの元データ）
    error_detail.xml  失敗したリクエストの送信内容・応答の全文
    scrn_result.log   1 件 1 行の結果ログ（実行中もメモ帳で確認可）
    run_info.txt      実行条件（スレッド数など）と終了時の件数
    jmeter.log        jmeter.log のこのテストの分の写し
  Excel レポート（画面別統計・時系列・エラー分析など）は次のコマンドで作成します。
    jmeter_report.bat -i <結果フォルダ>
    jmeter_report.bat                 （ダイアログで結果フォルダを選択）

詳しい使い方: docs\JMeter_Scrn_Usage_Guide.xlsx（jmeter_scrn_tool.bat manual で出力）

'@

$script:TemplateGuideMd = @'
## 記入方法

### 入力の流れ
1. **画面一覧**シートに、ブラウザで操作する順に 1 行 = 1 リクエストで記入します（URL とメソッドが必須）。
2. ループ・条件分岐・割合実行などを使いたい場合は、**ロジックコントローラ**シートにコントローラを定義し、画面一覧の「コントローラ」列にコントローラID（例: `LC01`）を記入します（簡易指定 `loop:3` 等を直接書くこともできます）。
3. **設定**シートで、接続先（`base_url`）・スレッド数・ループ回数・ログイン方式・思考時間・JMeter のフォルダなどを記入します。
4. **差し込み要素**シートで、必要な要素の区分（必須 / 任意）と差し込み（ON / OFF / DISABLE）を確認します。
5. 次のコマンドで JMX を生成し、出力された `JMX名_gui.bat` で JMeter の GUI を開いて実行します。
```
.\jmeter_scrn_tool.bat generate -i input\scrn_definition.xlsx
```

### 画面一覧の記入のポイント
- **画面ID・画面名・操作**が同じ連続した行は、1 つの「画面操作」（Transaction Controller）にまとめ、画面の応答時間（リダイレクト・埋め込みリソース・Ajax を含む）を計測します。
- **処理区分**は、ログイン画面の表示・ログイン送信を「ログイン」、ログアウトを「ログアウト」、それ以外は空欄（業務）にします。
- **コントローラ**列に「ロジックコントローラ」シートの ID（例: `LC01`）または簡易書式（例: `loop:3`・`if:${__jexl3("${ITEM_ID}" != "NOT_FOUND")}`・`req:poll:STATUS=DONE;interval_ms=1000;max=10`・`once`・`foreach:ITEM_ID->CUR_ID`・`throughput:30%`）を記入すると、同じ指定の連続する画面操作（またはリクエスト）をまとめてそのコントローラで囲みます。入れ子は親コントローラIDまたは `>`（例: `LC01 > LC02`）で指定します。
- **種別**は、画面（HTML）を「画面」（空欄）、画面から呼ぶ非同期通信（XHR / Fetch）を「Ajax」にします。Ajax の自動ヘッダ（`X-Requested-With` / `Accept`）や非同期ポーリングの既定値は「設定」シートの「■ 非同期・Ajax」で変更できます。
- **送信データ**の CSRF トークン・ViewState などの hidden 項目は、差し込み要素 `token_carry` が画面から自動で取り出して送るため書かなくてかまいません。
- **画面検証文字列**には、正しい画面が表示されたことが分かる文字列（例: `<title>メニュー</title>`）を記入します。
- **正規表現抽出 / CSS抽出 / JSON抽出**で後続の非同期 GET やフォーム送信に必須の値を取る場合は、`!ITEM_ID=$.item.id` のように先頭に `!` を付けます（失敗時の動作は設定 `required_extract_failure_action` で変更可能）。全件抽出（ForEach Controller 用）を行う場合は、`ITEM_ID[-1]=/detail\?id=([0-9]+)` のように `[-1]`（または `[*]`）を付けます。
- **変数加算**に `NEXT_ID=ITEM_ID+1`（加算後の変数=加算する変数+数値）と書くと、抽出した値に数値を加算し、次の行から `${NEXT_ID}` で使えます。0 埋めの値（例: `00099`）は、加算後も桁数を保ちます（`00100`）。
- **リクエスト前待機(ms)**は、そのリクエストを送る直前の待ち時間です（非同期ポーリングの待機間隔や直前ディレイなど。例: `1000`・`500-1500`）。**思考時間(ms)**は、その画面操作の後にユーザーが画面を見て次の操作をするまでの時間です（空欄 = 設定 `think_time_ms` + ばらつき）。
- **デバッグサンプラー**列に `Y`（または `後` / `前` / `前後` / `DISABLE`）を記入すると、そのリクエストの直後・直前に変数確認用の Debug Sampler を追加します（URL 空欄の行に `Y` 等、または種別=`デバッグ` で単独行として挿入することもできます）。
- 1 つのセルに複数の値を書く場合は、セル内改行（Alt + Enter）で区切ります。
- No が `#` で始まる行は読み飛ばします（4 行目の記入のヒントや、非同期 DOM → 後続 GET のサンプル行 `#非同期1`～`#非同期3` もコメント扱いですが、`#` を外すとそのまま使えます）。

### 差し込み要素の区分と差し込み
| 指定 | 意味 |
|---|---|
| 区分 = 必須 | 画面テストの動作に必要な要素です。JMX の要素名が `[必須]` で始まり、差し込みを OFF / DISABLE にすると、generate が影響を警告します |
| 区分 = 任意 | 必要に応じて使う要素です。JMX の要素名が `[任意]` で始まり、JMeter の GUI で削除しても他の要素に影響しません |
| 差し込み = ON | 生成して有効にします |
| 差し込み = OFF | 生成しません（JMX に入れません） |
| 差し込み = DISABLE | 無効の状態で生成します（JMeter の GUI で右クリック → 有効（Enable）にすると使えます） |

詳しい使い方: `docs\JMeter_Scrn_Usage_Guide.xlsx`（`jmeter_scrn_tool.bat manual` で出力）
手動でコントローラを追加する手順: `docs\JMeter_Manual_Controller_Guide.xlsx`（`jmeter_scrn_tool.bat controller-guide` で出力）

'@

$script:ManualMd = @'
# JMeter 画面テスト 利用方法

> 対象: Apache JMeter 5.6.3 ／ Windows 11（Windows PowerShell 5.1）／ ツール: jmeter_scrn_tool v@@VERSION@@（@@DATE@@ 出力）

本書は、Web アプリケーションの画面での操作（画面の表示・ボタンの押下・入力項目の送信）を Excel（scrn_definition.xlsx）または CSV に記入して、JMeter の画面テスト用のテスト計画ファイル（JMX）を自動生成し、JMeter の GUI で実行・監視・停止して、結果を Excel レポートにするまでの手順をまとめたものです。

## 1.概要
<!-- summary: ツールでできること・ファイル構成・作業の流れ・画面操作とリクエストの考え方 -->

### このツールでできること
- 画面での操作を 1 行 = 1 リクエストで記入した Excel（scrn_definition.xlsx）または CSV から、JMeter 5.6.3 の GUI で実行する画面テストの JMX を生成します。
- 画面ID・画面名・操作が同じ行を 1 つの「画面操作」（JMeter の Transaction Controller）にまとめ、画面の応答時間（リダイレクト・画像 / CSS / JavaScript の取得・Ajax を含む）を計測します。
- 画面テストに必要な要素（セッションを保つクッキー管理・CSRF トークンや ViewState の自動引継ぎ・セッション切れの検出・ログインの制御・思考時間・埋め込みリソースの取得・キャッシュ・画面の検証・結果の出力など）を、scrn_definition.xlsx の「差し込み要素」シートで、区分（必須 / 任意）と差し込み（ON / OFF / DISABLE）を指定して付け外しできます。
- 生成した JMX は JMeter の GUI で開き、ツールバーの「開始」ボタンで実行します。実行中は GUI の集計レポート・統計レポート・応答時間グラフ・結果ツリーで監視し、ループ回数が無限（-1）の場合は GUI の「停止」「シャットダウン」ボタンで止めます。
- JMX と一緒に、GUI で開くためのバッチ（JMX名_gui.bat）と、その JMX の GUI での実行手順（JMX名_gui_guide.txt）を出力します。
- 実行の結果（result.jtl・error_detail.xml・scrn_result.log・run_info.txt・jmeter.log の写し）は、開始ボタンを押すたびに「results\JMX名_日時」のフォルダにまとめて出力されます。
- 結果から、画面テストの Excel レポート（総合判定・問題点と推奨対応・画面別統計・リクエスト別統計・埋め込みリソース・時系列・エラー分析など）を作成できます（jmeter_report.bat。「12.結果確認」参照）。
- 本書と Excel の入力テンプレートは、まったく同じ内容の Base64 文字列（xlsx名_base64.txt）でも出力します。Base64 から xlsx に戻すスクリプト（jmeter_base64_decode.bat）を同梱しています（「16.Base64からの復元」参照）。
- スクリプトはすべて Windows 11 の Windows PowerShell 5.1 で動作します（PowerShell 7 でも動作します）。Excel・追加モジュールは不要です。

### ファイル構成
<!-- cols: 40,78 -->
| パス | 内容 |
|---|---|
| jmeter_scrn_tool.ps1 | 画面テスト用 JMX の生成ツール（Windows PowerShell 5.1 / PowerShell 7） |
| jmeter_scrn_tool.bat | jmeter_scrn_tool.ps1 の起動ファイル（実行ポリシーを一時的に回避して .ps1 を起動） |
| jmeter_report.ps1 / jmeter_report.bat | 実行結果から画面テストの Excel レポートを作成するスクリプト / 起動ファイル |
| jmeter_csv_editor.ps1 / jmeter_csv_editor.bat | テストデータの CSV（data\users.csv など）を、JMeter が読める形かを確かめながら編集するツール / 起動ファイル |
| jmeter_base64_decode.ps1 / jmeter_base64_decode.bat | xlsx名_base64.txt（Base64 文字列）から xlsx を復元するスクリプト / 起動ファイル |
| input/scrn_definition.xlsx | 入力テンプレート（Excel）：「画面一覧」「ロジックコントローラ」「設定」「差し込み要素」「記入方法」シート |
| input/scrn_definition_controllers.csv | 入力テンプレート（CSV）：ロジックコントローラ定義 |
| input/scrn_definition.csv | 入力テンプレート（CSV）：画面一覧 |
| input/scrn_definition_settings.csv | 入力テンプレート（CSV）：設定 |
| input/scrn_definition_elements.csv | 入力テンプレート（CSV）：差し込み要素 |
| input/async_dom.csv | 非同期 DOM 更新と後続 GET の記入例（CSV。scrn_definition.xlsx にもコメント行 `#非同期1`～`#非同期3` として収録） |
| output/scrn_test.jmx | 生成された JMX（サンプル） |
| output/scrn_test_gui.bat | JMeter の GUI で scrn_test.jmx を開くバッチ（サンプル） |
| output/scrn_test_gui_guide.txt | scrn_test.jmx の GUI での実行手順（サンプル） |
| output/data/users.csv | テストデータ（ログインユーザー）のサンプル |
| output/warmup/ | JMeter の前に接続先の名前解決・接続を確かめるウォームアップのスクリプトと対象の一覧 |
| output/results/JMX名_日時/ | 実行の結果（開始ボタンを押すたびに作られます） |
| warmup/ | ウォームアップのスクリプトの元のファイルと説明（README.md） |
| docs/JMeter_Scrn_Usage_Guide.xlsx | 本書（jmeter_scrn_tool.bat manual で出力） |
| docs/JMeter_Manual_Controller_Guide.xlsx | 自動生成 JMX に手動で独自コントローラを追加する詳細手順書（manual / controller-guide で出力） |
| docs/JMeter_Report_Metrics_Guide.xlsx | Excel レポートの各数値項目の説明書（jmeter_report.bat -Guide で出力） |
| xlsx名_base64.txt | 同じフォルダにある xlsx とまったく同じ内容の Base64 文字列（改行なしの 1 行） |

### 作業の流れ
1. Java 17 と JMeter 5.6.3 をインストールします（「2.環境構築」）。
2. 入力テンプレートを作成します（`jmeter_scrn_tool.bat init`）。
3. 「画面一覧」シートに画面での操作を記入し、「設定」シートで接続先・スレッド数などを、「差し込み要素」シートで使う要素を指定します（「3.画面定義の作成」～「6.差し込み要素」）。
4. JMX を生成します（`jmeter_scrn_tool.bat generate -i input\scrn_definition.xlsx`。「7.JMX生成」）。
5. テストデータ（data\users.csv）を実際のユーザーに書き換えます（「11.テストデータ」）。
6. JMeter の GUI で JMX を開き、1 スレッド・1 ループで動作を確かめてから、本番の条件で「開始」ボタンを押します（「8.GUIでの実行」）。
7. 実行中は GUI のリスナーで監視し、「停止」または「シャットダウン」ボタンで止めます。
8. 結果フォルダから Excel レポートを作成します（`jmeter_report.bat -i <結果フォルダ>`。「12.結果確認」）。

### 画面操作とリクエストの考え方
画面での 1 回の操作は、複数の HTTP リクエストになることがあります。例えば「ログインボタン押下」は、ログインの送信（POST）→ メニュー画面へのリダイレクト（GET）→ 画面の画像・CSS・JavaScript の取得 → メニュー画面が表示時に呼ぶ Ajax、と続きます。このツールでは次の 3 つの単位で結果を記録します。

<!-- cols: 18,34,66 -->
| 単位 | JMeter での名前（ラベル） | 内容 |
|---|---|---|
| 画面操作 | S02_SC01_ログイン_ログインボタン押下 | 画面一覧の 画面ID・画面名・操作 が同じ連続した行のまとまり（Transaction Controller）。応答時間は中のリクエストの合計で、利用者が操作してから画面が表示されるまでの待ち時間の目安です。番号 S01・S02 … は画面操作の順番です |
| リクエスト | S02-1_ログイン認証 | 画面一覧の 1 行（1 つの HTTP リクエスト）。リダイレクトの各段と埋め込みリソースの取得の時間を含みます |
| サブリクエスト | S02-1_ログイン認証-0、-1 … | リクエストの中で取得したリダイレクト先・埋め込みリソース。結果ファイル（result.jtl）にだけ記録され、Excel レポートの「埋め込みリソース」シートで集計します |

思考時間（利用者が画面を見て次の操作をするまでの時間）は、画面操作の後に待ちます。応答時間には含みません。

## 2.環境構築
<!-- summary: Java 17・JMeter 5.6.3 のインストールと、ツールの配置・動作確認（Windows 11） -->

### 必要なソフトウェア
<!-- cols: 30,22,66 -->
| ソフトウェア | バージョン | 用途・入手先 |
|---|---|---|
| Windows 11 | - | Windows PowerShell 5.1（標準で入っています）でツールを実行します |
| Java（JDK / JRE） | 17 以上 | JMeter の実行に使います。Eclipse Temurin（https://adoptium.net/）・Oracle JDK など |
| Apache JMeter | 5.6.3 | https://jmeter.apache.org/download_jmeter.cgi の Binaries（apache-jmeter-5.6.3.zip） |
| Microsoft Excel | 任意 | scrn_definition.xlsx・Excel レポートの閲覧と編集（無い場合は CSV で記入できます） |

### Java と JMeter のインストール
1. Java 17 をインストールします（インストーラで「JAVA_HOME を設定」「PATH に追加」を選ぶと簡単です）。
2. apache-jmeter-5.6.3.zip を展開し、例えば `C:\apache-jmeter-5.6.3` に置きます（フォルダ名に日本語・空白を含まない場所を推奨します）。
3. 環境変数 JMETER_HOME に JMeter のフォルダを設定します（設定しない場合は、「設定」シートの jmeter_home、PATH、よく使うフォルダの順に探します）。
4. PowerShell を開き直し、次のコマンドで確かめます。

```
# 環境変数 JMETER_HOME を設定する（ユーザー環境変数。PowerShell を開き直すと有効）
[Environment]::SetEnvironmentVariable('JMETER_HOME', 'C:\apache-jmeter-5.6.3', 'User')

# 開き直した PowerShell で確認する
java -version
& "$env:JMETER_HOME\bin\jmeter.bat" -v
```

### ツールの配置と動作確認
1. このフォルダ（jmeter_scrn_tool.bat などがあるフォルダ）を、日本語・空白を含まない場所（例: `C:\work\JMeter_Scrn_Generate`）に置きます。
2. PowerShell またはコマンドプロンプトでこのフォルダに移動し、次のコマンドでバージョンと使い方が表示されることを確かめます。

```
cd C:\work\JMeter_Scrn_Generate
.\jmeter_scrn_tool.bat version
.\jmeter_scrn_tool.bat help
```

- .bat は、実行ポリシーをそのプロセスの間だけ回避（-ExecutionPolicy Bypass）して .ps1 を起動します。.ps1 の実行が禁止されている環境でも、.bat から実行できます。
- インターネットからダウンロードした zip を展開した場合は、展開する前に zip のプロパティで「許可する」（ブロックの解除）にしておくと、警告が表示されません。

## 3.画面定義の作成
<!-- summary: テンプレートの作成、画面一覧・設定・差し込み要素の記入の手順と記入例 -->

### 手順1：テンプレートを作成する
```
.\jmeter_scrn_tool.bat init
```
input フォルダに次のファイルができます（既にある場合は上書きしません。作り直す場合は -Force）。
- scrn_definition.xlsx（「画面一覧」「ロジックコントローラ」「設定」「差し込み要素」「記入方法」シート）と、まったく同じ内容の scrn_definition_base64.txt
- scrn_definition.csv（画面一覧）・scrn_definition_controllers.csv（ロジックコントローラ）・scrn_definition_settings.csv（設定）・scrn_definition_elements.csv（差し込み要素）

テンプレートには、ログイン → 検索 → 詳細 → ログアウトの記入例（7 行）が入っています。記入例を書き換えて使います。

### 手順2：画面での操作を調べる
画面一覧に書く URL・メソッド・送信データは、ブラウザの開発者ツールで調べます。
1. ブラウザ（Chrome / Edge）で F12 を押して開発者ツールを開き、「ネットワーク」タブを選びます。「ログを保持」にチェックを入れます（画面の移動・リダイレクトでも記録が消えないように）。
2. テストする画面の操作を、実際の利用者と同じ順に行います。
3. 一覧の「ドキュメント」（Doc）の行が画面の表示・フォームの送信、「Fetch/XHR」の行が Ajax です。行を選び、「ヘッダー」タブで URL とメソッド、「ペイロード」タブでフォームの入力項目（送信データ）を確かめます。
4. リダイレクト（302 など）の行は書く必要がありません（JMeter が自動で追います）。画像・CSS・JavaScript の行も書く必要がありません（差し込み要素 embedded_resources が HTML から取得します）。
5. フォームの hidden 項目のうち、CSRF トークン・ViewState などの毎回変わる値は書かなくてかまいません（差し込み要素 token_carry が画面から取り出して自動で送ります）。

### 手順3：画面一覧を記入する
1 行 = 1 リクエストで、操作する順に上から記入します。主な列は次のとおりです（全部の列は「4.入力項目_画面一覧」）。
- 画面ID・画面名・操作: 同じ値が続く行が 1 つの画面操作になります。
- 処理区分: ログイン画面の表示とログインの送信は「ログイン」、ログアウトは「ログアウト」、それ以外は空欄（業務）にします。
- 種別: 画面の表示・フォームの送信は「画面」（空欄）、画面の中から呼ばれる非同期通信は「Ajax」にします。
- メソッド・URL・送信データ: 開発者ツールで調べた値を書きます。URL は「/」で始まるパスにすると、接続先を共通変数で切り替えられます。
- 画面検証文字列: 正しい画面が表示されたことが分かる文字列（例: `<title>メニュー</title>`）を書きます。
- 思考時間(ms): その画面操作の後に待つ時間です。空欄は設定 think_time_ms の値です。

### 手順4：設定を記入する
「設定」シートで、少なくとも次の項目を確かめます（空欄は既定値。全項目は「5.入力項目_設定」）。
- base_url: 接続先（例: `https://app.example.com/myapp`）
- threads・ramp_up・loops・duration: スレッド数・ランプアップ秒・ループ回数（-1 = 無限）・実行時間
- login_mode: each（毎回ログイン）/ once（初回のみログイン）
- think_time_ms・think_time_random_ms: 思考時間とばらつき
- jmeter_home・heap: JMeter のフォルダ・ヒープ（GUI の起動に使います）

### 手順5：差し込み要素を選ぶ
「差し込み要素」シートで、要素ごとに区分（必須 / 任意）と差し込み（ON / OFF / DISABLE）を指定します。既定のままで、一般的な画面テストに必要な要素が入ります（「6.差し込み要素」）。

### CSV で記入する場合
- 画面一覧（scrn_definition.csv）・ロジックコントローラ（scrn_definition_controllers.csv）・設定（scrn_definition_settings.csv）・差し込み要素（scrn_definition_elements.csv）を、Excel またはテキストエディタで編集します（UTF-8。1 行目は列名）。
- generate の -i に画面一覧の CSV を指定すると、同じフォルダの「入力ファイル名_controllers.csv」「入力ファイル名_settings.csv」「入力ファイル名_elements.csv」を読み込みます（-c・-s・-e で別のファイルも指定できます）。
- 1 つのセルに複数の値を書く場合は、セルを " で囲んで改行します。

### 記入例
<!-- cols: 8,10,16,10,8,8,18,40 -->
| No | 画面ID | 操作 | 処理区分 | 種別 | メソッド | URL | 送信データ・検証など |
|---|---|---|---|---|---|---|---|
| 1 | SC01 | 初期表示 | ログイン | 画面 | GET | /login | 画面検証文字列 `<title>ログイン</title>` |
| 2 | SC01 | ログインボタン押下 | ログイン | 画面 | POST | /login | userId=${USER_ID}<br>password=${PASSWORD}<br>画面検証文字列 `<title>メニュー</title>` |
| 3 | SC01 | ログインボタン押下 | ログイン | Ajax | GET | /api/notice | JSON抽出 NOTICE_COUNT=$.count（No.2 と同じ画面操作） |
| 4 | SC02 | 初期表示 |  | 画面 | GET | /search | 画面検証文字列 `<title>検索</title>` |
| 5 | SC02 | 検索ボタン押下 |  | 画面 | POST | /search | keyword=りんご<br>正規表現抽出 ITEM_ID=/detail\?id=([0-9]+) |
| 6 | SC03 | 初期表示 |  | 画面 | GET | /detail?id=${ITEM_ID} | 前の画面で取り出した ITEM_ID を使う |
| 7 | SC04 | ログアウト | ログアウト | 画面 | GET | /logout | 思考時間 0 |

この例から、6 つの画面操作（S01～S06）と 7 つのリクエストを持つ JMX ができます。

## 4.入力項目_画面一覧
<!-- summary: 「画面一覧」シート（画面一覧 CSV）の列と記入のルール -->

### 画面一覧の列
<!-- @COLUMNS_TABLE@ -->

### 記入のルール
- 上の行から順に実行します。No が `#` で始まる行は読み飛ばします（テンプレートの 4 行目の記入のヒントも読み込みません）。
- 有効を N にした行は、無効の状態で JMX に入ります（GUI で右クリック → 有効にすると使えます）。
- 画面ID・画面名・操作がすべて空欄の行は、それぞれ 1 行で 1 つの画面操作になります（名前はリクエスト名）。
- 1 つのセルに複数の値を書く場合は、セル内改行（Alt + Enter）で区切ります。
- URL・クエリパラメータ・送信データ・ヘッダには `${変数名}` を書けます（「13.変数と関数」）。
- エラー検出文字列はカンマ区切りです。文字としてのカンマは `\,` と書きます。
- 送信データ（form）・クエリパラメータは「&」でも区切ります。値に「&」を含む場合は `%26` と書きます（%XX の形の値はそのまま送ります）。

### 送信形式と送信データ
<!-- cols: 14,40,64 -->
| 送信形式 | 送信データの書き方 | 送信の内容 |
|---|---|---|
| auto（空欄） | 「名前=値」の行なら form、`{` や `[` で始まれば json として扱います | 内容から判定 |
| form | 名前=値 を改行区切り（例: userId=${USER_ID}） | application/x-www-form-urlencoded（画面のフォームの送信） |
| multipart | 名前=値 を改行区切り。ファイルは 名前=@ファイルのパス（JMX のフォルダからの相対パスまたは絶対パス。末尾に ;type=MIME タイプ を付けると種類を指定。省略時は拡張子から判定） | multipart/form-data（ファイルを添付するフォーム） |
| json | JSON の本文 | application/json（Ajax） |
| xml | XML の本文 | application/xml |
| raw | 本文をそのまま | Content-Type はヘッダ列で指定 |

### 画面から値を取り出して次の画面で使う
検索結果の ID など、前の画面の応答にある値を次の画面で使う場合は、取り出す列に「変数名=式」を書き、次の行で `${変数名}` を使います。見つからない場合、変数の値は NOT_FOUND になります。必須の値には !ITEM_ID=$.item.id のように先頭に ! を付けます。非同期で DOM を書き換える画面の例と失敗時の動作は「18.非同期DOMと後続GET」を参照してください。
<!-- cols: 16,44,58 -->
| 列 | 書き方の例 | 意味 |
|---|---|---|
| 正規表現抽出 | ITEM_ID=/detail\?id=([0-9]+) | 応答の中で正規表現に一致した部分の ( ) の中 |
| CSS抽出 | SEARCH_ID=input[name=searchId]@value | CSS セレクタに一致した要素の属性（@属性）。@ が無ければ要素の文字列 |
| CSS抽出 | ITEM_NAME=#itemName | id が itemName の要素の文字列 |
| JSON抽出 | NOTICE_COUNT=$.count | Ajax の応答 JSON の値（JSONPath） |

### 取り出した値に加算して次の画面で使う
「取り出した番号の次の番号で画面を開く」ような場合は、変数加算の列に「加算後の変数=加算する変数+数値」を書き、次の行で `${加算後の変数}` を使います。同じ行の抽出の後に計算するため、抽出と同じ行に書けます。
<!-- cols: 34,30,54 -->
| 書き方の例 | 値の例 | 説明 |
|---|---|---|
| NEXT_ID=ITEM_ID+1 | 101 → 102 | ${ITEM_ID} に 1 を加算して ${NEXT_ID} に設定します（${ITEM_ID} は変わりません） |
| NEXT_NO=ORDER_NO+1 | 00099 → 00100 | 0 埋めの値は、加算後も同じ桁数で 0 埋めします。桁が足りない場合は桁を増やします（999 → 1000） |
| NEXT_NO=ORDER_NO+001 | 7 → 008 | 数値を 0 埋めで書くと、その桁数にそろえます（値と数値の両方が 0 埋めの場合は、長いほうの桁数） |
| PREV_ID=ITEM_ID-1 | 101 → 100 | 引く場合は「-数値」と書きます |
| PAGE=PAGE+1 | 1 → 2 → 3 | 同じ変数を指定すると、この行を実行するたびに加算します（最初の値は、前の行の抽出やテストデータなどで設定しておきます） |

- 複数の加算はセル内改行（Alt + Enter）で区切ります。上から順に計算するため、前の行の結果を次の行で使えます。
- 使えるのは整数です。抽出、テストデータ、連番など、どの変数にも加算できます。全件抽出（`ITEM_ID[-1]=…`）の値は `ITEM_ID_1` のように番号を付けて指定します。
- 値が整数でない場合（抽出できず NOT_FOUND の場合など）、加算後の変数も NOT_FOUND になり、jmeter.log に `[変数加算]` の警告を書きます。この警告は Excel レポートのログ分析シートで確認できます。
- 後処理スクリプトは変数加算の後に実行するため、加算後の値を使えます。

### 画面の検証
<!-- cols: 18,100 -->
| 列 | 検証の内容 |
|---|---|
| 期待ステータス | リダイレクトの後の最終の応答の HTTP ステータス（例: 200）。空欄は検証しません（JMeter は 400 以上を失敗にします） |
| 画面検証文字列 | 応答にすべて含まれていれば成功（正しい画面が表示された）。ログイン画面に戻された応答・エラー画面を失敗として記録するために、できるだけ全部の画面の行に書きます |
| エラー検出文字列 | どれかが含まれていれば失敗（HTTP 200 で返るエラー画面・入力エラー）。全画面に共通の文字列は、設定 error_texts（差し込み要素 error_page_check）に書きます |
| 応答時間上限(ms) | 埋め込みリソースを含む応答時間がこの時間を超えたら失敗 |

共通エラー文字列には、正常な画面の HTML に通常は含まれない文言だけを指定してください。
ログイン失敗などの業務上のエラー文言を共通にすると、再表示後に同じ文言を含む応答も失敗になるため、画面一覧の該当行の「エラー検出文字列」に書いてください。

## 5.入力項目_設定
<!-- summary: 「設定」シート（設定 CSV）の全項目と既定値 -->

「設定」シートの値は、空欄にすると既定値になります。共通変数（THREADS など）になる項目は、生成した後でも JMeter の GUI の「[必須] 共通変数」で変更でき、gui コマンドの -Prop・JMeter の -J でも変更できます。

<!-- @SETTINGS_TABLE@ -->

## 6.差し込み要素
<!-- summary: セッション・トークン・検証・思考時間などの要素の区分（必須 / 任意）と差し込み（ON / OFF / DISABLE） -->

### 区分と差し込み
画面テストに必要な要素は、「差し込み要素」シートで 1 行ずつ付け外しします。
<!-- cols: 22,96 -->
| 指定 | 意味 |
|---|---|
| 区分 = 必須 | 画面テストの動作に必要な要素です。JMX の要素名が [必須] で始まります。差し込みを OFF / DISABLE にすると、generate が影響を警告します（生成は行います） |
| 区分 = 任意 | 必要に応じて使う要素です。JMX の要素名が [任意] で始まり、JMeter の GUI で削除しても他の要素に影響しません |
| 差し込み = ON | 生成して有効にします |
| 差し込み = OFF | 生成しません（JMX に入れません） |
| 差し込み = DISABLE | 無効の状態で生成します（JMeter の GUI で右クリック →「有効」（Enable）にすると使えます。Ctrl+T で有効 / 無効を切り替え） |

- 区分は、その要素を自分たちの試験で必須とするかの指定です。既定の区分を変えると、JMX の要素名の [必須] / [任意] と、OFF にしたときの警告が変わります。
- 「差し込み要素」シートが無い入力（古い CSV など）や、シートに無い要素は、既定の区分・差し込みになります。
- 「画面操作の計測（transaction）」「ログイン制御（login_control）」「埋め込みリソースの取得（embedded_resources）」「ロジックコントローラ（logic_controller）」は、ON / OFF だけを指定できます。

### 差し込み要素の一覧
<!-- @ELEMENTS_TABLE@ -->

### 目的別の設定例
<!-- cols: 30,88 -->
| 目的 | 差し込み要素・設定 |
|---|---|
| 画面の動作確認（1 人で 1 回） | GUI の共通変数で THREADS=1・LOOPS=1・THINK_TIME_RATE=0（既定の view_tree_errors_only=false のまま、結果ツリーで正常・エラーをすべて確認） |
| 実際の利用者に近い負荷 | 既定のまま（思考時間・埋め込みリソース・キャッシュ・クッキー管理を ON）。threads と think_time_ms で業務量を合わせる |
| サーバの処理だけを測る | embedded_resources を OFF（HTML・Ajax だけを取得）、cache_manager は ON のまま |
| ログインの無い画面 | 処理区分「ログイン」の行を書かない（login_control・session_check はログインの行が無ければ何もしません） |
| 1 時間あたりの操作件数を一定にする | throughput_timer を ON（設定 throughput_per_min） |
| Basic 認証がかかった環境 | auth_manager を ON（設定 auth_url・auth_user・auth_password） |
| 外部のサイトのリソースを取得しない | 設定 embedded_include を空欄（接続先と同じホストのみ）、または embedded_exclude に除外する URL の正規表現 |
| 画面の値を確かめながら作る | 画面一覧の「デバッグサンプラー」列に Y（または前 / 後 / 前後）を指定、または差し込み要素 debug_sampler を ON（既定の結果ツリーは全件表示） |

### 必須の要素を外すとき
区分が必須の要素の差し込みを OFF / DISABLE にすると、generate が次のように警告します（例: クッキー管理）。生成は行うため、意図して外す場合は警告を確かめたうえで使ってください。
```
[WARN] 差し込み要素 cookie_manager（クッキー管理（セッション維持））は区分が必須ですが、OFF のため生成しません。影響: セッション ID を送らないため、ログイン後の画面がすべてログイン画面に戻されます
```

## 7.JMX生成
<!-- summary: generate コマンド、生成されるファイル、JMX の要素の構成と名前のルール -->

### 生成のコマンド
```
# Excel から生成（出力先は output）
.\jmeter_scrn_tool.bat generate -i input\scrn_definition.xlsx

# CSV から生成し、JMX のファイル名を指定する
.\jmeter_scrn_tool.bat generate -i input\scrn_definition.csv -n order_scrn.jmx

# 出力先を指定し、テストデータのサンプル・ウォームアップも作り直す
.\jmeter_scrn_tool.bat generate -i input\scrn_definition.xlsx -o C:\work\scrn -f
```
- 同じ名前の JMX がある場合は、元の JMX を「JMX名.jmx.日時.bak」に残してから書き換えます。
- 生成の最後に、画面操作の数・リクエストの数・差し込んだ要素の数と、GUI での実行の手順を表示します。
- 記入の誤り（URL が無い・メソッドが不正・抽出の書き方の誤りなど）は、行の番号とともにエラー・警告として表示します。

### 生成されるファイル
<!-- cols: 34,84 -->
| ファイル | 内容 |
|---|---|
| JMX名.jmx | 画面テストのテスト計画。JMeter の GUI で開きます |
| JMX名_gui.bat | ダブルクリックで JMeter の GUI を起動し、この JMX を開くバッチ。JMeter のログは results\jmeter_gui.log に出力します |
| JMX名_gui_guide.txt | この JMX の内容（スレッド数・画面操作の一覧・差し込み要素）と、GUI での実行・監視・停止・結果の確認の手順 |
| data\users.csv | テストデータ（ログインユーザー）のサンプル。既にある場合は上書きしません（-f で作り直し） |
| warmup\ | ウォームアップのスクリプト（warmup.bat・warmup.ps1）と、この JMX の接続先の一覧（JMX名_targets.txt） |

### 生成される JMX の構成
```
テストプラン
├ [必須] 共通変数（ユーザー定義変数）          … PROTOCOL・HOST・PORT・THREADS・RAMP_UP・LOOPS・THINK_TIME_RATE など
├ [必須] HTTPリクエスト初期値                  … 文字コード・タイムアウト
├ [必須] ブラウザ共通ヘッダ                    … User-Agent・Accept・Accept-Language・Accept-Encoding
├ [必須] クッキー管理・セッション維持
├ [任意] キャッシュ管理
├ [任意] 事前処理（setUp スレッドグループ）
│   └ [任意] テスト開始処理                    … run_info.txt に実行条件を記録
├ [必須] 画面操作（スレッドグループ）
│   ├ [任意] テストデータ読込（CSV Data Set Config）
│   ├ [必須] トークン取得・トークン送信（CSRF / ViewState）
│   ├ [必須] セッション切れ検出
│   ├ [任意] 共通エラー画面検出
│   ├ S01_SC01_ログイン_初期表示（トランザクションコントローラ）
│   │   └ S01-1_ログイン画面（HTTP リクエスト）＋ 検証・抽出
│   ├ [任意] S01 思考時間（Flow Control Action ＋ 一様乱数タイマ）
│   ├ S02_SC01_ログイン_ログインボタン押下
│   │   ├ S02-1_ログイン認証
│   │   └ S02-2_お知らせ件数（Ajax）
│   └ …（画面操作ごとに繰り返し）
├ [任意] 事後処理（tearDown スレッドグループ）
│   └ [任意] テスト終了処理                    … 件数の記録・jmeter.log の写し
├ [必須] 集計レポート・監視用（Summary Report）
├ [任意] 統計レポート・監視用（Aggregate Report）
├ [任意] 応答時間グラフ・監視用（Response Time Graph）
├ [任意] 結果ツリー・すべて（View Results Tree）
├ [必須] 結果ファイル出力 result.jtl
├ [任意] エラー詳細出力 error_detail.xml
├ [任意] 結果ログ出力 scrn_result.log
└ [任意] 定期サマリー（jmeter.log）
```
ログイン方式が once（初回のみログイン）の場合は、処理区分「ログイン」の画面操作を If Controller（未ログインのときだけ実行）で囲み、ログアウトの画面操作は無効で生成します。

### 要素の名前のルール
- [必須] / [任意] は差し込み要素の区分です。[任意] の要素は、GUI で右クリック →「削除」（Remove）で取り除いても、他の要素に影響しません。
- 画面操作は「S + 番号_画面ID_画面名_操作」、リクエストは「S + 画面操作の番号-順番_リクエスト名」です。Excel レポートはこの名前で画面操作とリクエストを分けて集計するため、GUI で名前を変える場合は先頭の「S01_」「S01-1_」の形を残してください。
- 各要素のコメント欄（GUI の右側の「コメント」）に、その要素の役割と、削除・無効化したときの影響を書いています。

## 8.GUIでの実行
<!-- summary: JMeter の GUI で JMX を開き、開始ボタンで実行し、リスナーで監視して、停止ボタンで止める手順 -->

### JMeter の GUI で JMX を開く
次のどれかで開きます。
1. output フォルダの「JMX名_gui.bat」をダブルクリックします（推奨。ヒープ・JMeter のログの出力先を設定して起動します）。
2. ツールの gui コマンドで起動します。
```
.\jmeter_scrn_tool.bat gui -t output\scrn_test.jmx
.\jmeter_scrn_tool.bat gui -t output\scrn_test.jmx -Prop THREADS=1,LOOPS=1,THINK_TIME_RATE=0
```
3. JMeter の bin\jmeter.bat を起動し、メニュー［ファイル］→［開く］（Ctrl+O）で JMX を選びます。

JMeter の GUI は、Windows の表示言語が日本語の場合は日本語の表示になります（一部は英語のままです）。本書では「日本語の表示（英語の表示）」の形で書きます。

### 実行前の確認
1. 左のツリーの「[必須] 共通変数」を選び、接続先（PROTOCOL・HOST・PORT）・THREADS・RAMP_UP・LOOPS・THINK_TIME_RATE を確かめます。値は `${__P(THREADS,5)}` の形（-J の指定が無ければ 5）です。変える場合は、値の欄を数値・ホスト名に書き換えます（例: `${__P(THREADS,5)}` → `10`）。
2. 初めて動かすときは、THREADS=1・LOOPS=1・THINK_TIME_RATE=0 にして 1 回だけ通し、結果ツリーで全部の画面が成功することを確かめます（既定の view_tree_errors_only=false で正常・エラーをすべて表示します）。
3. GUI で値を書き換えた JMX を保存する場合は、メニュー［ファイル］→［テスト計画を保存］（Ctrl+S）です。保存しなければ、次に開いたときは生成したときの値に戻ります。

### 開始
1. メニュー［実行］→［全て消去］（Clear All。Ctrl+E）で、前回の表示を消します。
2. ツールバーの「開始」ボタン（Start。緑の右向き矢印。Ctrl+R）を押します。
3. 右上の数字（例: 5/5）が、動いているスレッド数 / 全スレッド数です。ランプアップの秒数をかけて増えていきます。

- 「開始(タイマを無視)」（Start no pauses）は思考時間を飛ばして実行します。動作確認のときだけ使います。
- 開始ボタンを押すたびに、結果フォルダ（results\JMX名_日時）が新しく作られます。

### 実行中の監視
<!-- cols: 34,84 -->
| リスナー（左のツリー） | 見るところ |
|---|---|
| [必須] 集計レポート・監視用（Summary Report） | 監視の中心です。S01_～ が画面操作、S01-1_～ がリクエストの行です。# Samples = 件数、Average = 平均応答時間（ms）、Min / Max = 最小 / 最大、Error % = エラー率、Throughput = 1 秒（/sec）または 1 分（/min）あたりの件数 |
| [任意] 統計レポート・監視用（Aggregate Report） | Median = 中央値、90% Line・95% Line・99% Line = 全体の 90% などがこの値以下になる応答時間 |
| [任意] 応答時間グラフ・監視用（Response Time Graph） | 「Graph settings」で間隔（Interval）を選び、「Display Graph」で画面操作ごとの応答時間の推移を表示します |
| [任意] 結果ツリー・すべて（View Results Tree） | 正常・エラーを含むすべてのリクエストを選ぶと、「サンプラー結果」（ステータス・応答時間）、「リクエスト」（送信した URL・送信データ・ヘッダ）、「応答データ」（返った画面の HTML）を確かめられます。表示形式を「HTML」にすると画面の見た目で表示します |
| ログビューア | 右上の黄色い三角（警告・エラーの件数）をクリックするか、メニュー［オプション］→［ログビューア］で表示します。[セッション切れ検出]・[ログイン失敗] の警告、30 秒ごとの定期サマリーが出ます |

- エラー率が増え続ける・応答時間が伸び続ける場合は、停止して、結果ツリーの応答の画面とサーバのログで原因を確かめます。
- 結果ツリーは、多くの結果を表示するとメモリを使います。長時間・多スレッドで負荷をかける場合は、設定 view_tree_errors_only=true にするか GUI で「エラーのみ」にチェックを入れます。
- 結果フォルダの scrn_result.log は、実行中もメモ帳で開いて 1 件ずつ確かめられます。

### 停止（ループ回数 -1 = 無限の場合）
<!-- cols: 34,84 -->
| ボタン | 動作 |
|---|---|
| 「停止」（Stop。赤い STOP 標識のアイコン。Ctrl+.） | 実行中のリクエストを中断して、すぐに止めます。中断したリクエストはエラーとして記録されることがあります |
| 「シャットダウン」（Shutdown。停止ボタンの右隣。Ctrl+,） | 各スレッドが実行中のリクエストを最後まで実行してから止めます（推奨） |

- 右上の数字が 0/5 になり、開始ボタンが押せる状態に戻ったら、停止の完了です。
- 停止した後に「テスト終了処理」が件数を run_info.txt に書き、jmeter.log のこのテストの分を結果フォルダに写します。JMeter の GUI は、停止が完了してから閉じてください。
- 実行時間（DURATION）を指定した場合、ループ回数が 1 以上の場合は、自動的に終了します。
- シャットダウンを押しても止まらない（応答の無いリクエストを待ち続けている）場合は、停止ボタンを押します。

### GUI の操作一覧
<!-- cols: 40,22,56 -->
| 操作（日本語の表示 / 英語の表示） | キー | 内容 |
|---|---|---|
| 開始 / Start | Ctrl+R | テストを開始します |
| 開始(タイマを無視) / Start no pauses | Ctrl+Shift+N | 思考時間・タイマーを飛ばして開始します（動作確認用） |
| 停止 / Stop | Ctrl+. | 実行中のリクエストを中断して止めます |
| シャットダウン / Shutdown | Ctrl+, | 実行中のリクエストが終わってから止めます |
| 全て消去 / Clear All | Ctrl+E | すべてのリスナーの表示を消します |
| 消去 / Clear | Ctrl+Shift+E | 選んでいるリスナーの表示を消します |
| 有効・無効の切り替え / Toggle | Ctrl+T | 選んでいる要素の有効・無効を切り替えます |
| テスト計画を保存 / Save | Ctrl+S | JMX を保存します |
| 開く / Open | Ctrl+O | JMX を開きます |
| 検索 / Search | Ctrl+F | ツリーの要素を名前で探します |
| 関数ヘルパー / Function Helper | Ctrl+Shift+F1 | ${__Random} などの関数の書き方を組み立てます |

## 9.セッションとログイン
<!-- summary: ログイン方式（毎回 / 初回のみ）、セッション切れの検出、ログインの判定、CSRF トークン・クッキー・Basic 認証 -->

### ログイン方式
<!-- cols: 22,48,48 -->
| 設定 login_mode | 1 回の反復（ループ）の内容 | 向いている試験 |
|---|---|---|
| each（既定） | ログイン → 業務の画面 → ログアウト。反復ごとにクッキーを消して、新しいセッションで始めます | 利用者が入れ替わる業務（ログイン・ログアウトの負荷も含めて測る） |
| once | 各スレッドで最初の 1 回だけログインし、以降は業務の画面だけを繰り返します。ログアウトの画面操作は無効で生成します | 利用者がログインしたまま長く使う業務。セッションを長く保てるかの確認 |

- once では、セッション切れを検出すると、次の反復でログインからやり直します。
- 処理区分「ログイン」の行が無い場合は、ログインの制御を行いません（ログインの無い画面のテスト）。

### セッション切れの検出
差し込み要素 session_check は、業務の画面の応答について、次のどちらかに当てはまるとセッション切れとして記録します。
1. リダイレクトの後の最終の URL が、ログイン画面（設定 session_login_url。空欄 = 処理区分「ログイン」の最初の GET の行のパス）である。
2. 応答に、セッション切れの文言（設定 session_expired_texts）のどれかが含まれている。

検出した後の動作は設定 session_expired_action で選びます（既定 next_iteration = 失敗として記録し、その反復の残りの画面を飛ばして次の反復へ）。検出した回数は jmeter.log（[セッション切れ検出]）・run_info.txt に記録され、Excel レポートの問題点に表示されます。

セッション切れが起きる主な原因:
- セッションのタイムアウトが、思考時間・ループの間隔より短い。
- 同じユーザーで同時にログインし、前のセッションが無効になった（テストデータのユーザー数がスレッド数より少ない）。
- クッキーが送られていない（cookie_manager が OFF、ドメインの不一致）。
- ロードバランサの振り分けで、別のサーバに送られた（スティッキーセッションが無効）。

### ログインの成否の判定
差し込み要素 login_control は、連続する「ログイン」区間の有効な HTTP リクエストがすべて検証に通ったときだけ成功とします。ログイン後の画面を返す行（記入例では POST）の画面検証文字列に、その画面にだけある文字列（例: `<title>メニュー</title>`）を書いてください。失敗したときの動作は設定 login_failure_action で選びます（既定 next_iteration = 業務の画面を飛ばして次の反復へ）。

### CSRF トークン・ViewState の引継ぎ
差し込み要素 token_carry は、画面の HTML の hidden 項目（`<input type="hidden">` または type の省略）と `<meta>` から、設定 token_names に書いた名前の値を取り出し、次のフォームの送信（POST など）に自動で付けます。
- 既定の token_names は、Spring（_csrf）・Rails（authenticity_token）・Django（csrfmiddlewaretoken）・Laravel（_token）・ASP.NET（__RequestVerificationToken・__VIEWSTATE・__EVENTVALIDATION）・Struts・JSF（javax.faces.ViewState）の標準の名前です。業務で使う hidden 項目の名前を足すこともできます。
- 送信データに同じ名前を書いた場合は、書いた値を優先します。
- 同じ名前が複数ある場合は最後の値を使います。フォームごとに値が違う場合は、対象のフォームから CSS 抽出し、送信データに明示してください。
- token_names の順で最初に見つかった CSRF トークンは変数 ${CSRF_TOKEN}、項目ごとの値は ${SCRN_TOKEN_項目名} でも使えます。
- Ajax の POST などでトークンをヘッダで送る画面は、設定 token_header_name（例: X-CSRF-TOKEN）を指定します。

### クッキー
差し込み要素 cookie_manager は、応答の Set-Cookie（JSESSIONID などのセッション ID）を保存し、以降のリクエストで送ります。スレッドごとに別のクッキーを持つため、スレッド = 別々の利用者になります。
- 反復ごとにクッキーを消すかは設定 cookie_clear_each_iteration（auto = each は消す・once は消さない）です。
- 言語の設定など、最初から送るクッキーは設定 cookies に書きます。

### Basic 認証
ブラウザの認証ダイアログが出る環境（Basic 認証）は、差し込み要素 auth_manager を ON にし、設定 auth_url・auth_user・auth_password を指定します。フォームのログイン画面には使いません（画面一覧にログインの行を書きます）。

## 10.思考時間と埋め込みリソース
<!-- summary: 思考時間・埋め込みリソースの取得・キャッシュ・スループット制御で、実際の利用者に近い負荷にする -->

### 思考時間
- 画面操作の後に、画面一覧の「思考時間(ms)」の時間だけ待ちます（空欄 = 設定 think_time_ms ＋ 0～think_time_random_ms のばらつき、0 = 待たない、2000-5000 = 2～5 秒の一様乱数）。
- 共通変数 THINK_TIME_RATE で、すべての思考時間に倍率を掛けられます（0 = 思考時間なし、50 = 半分、200 = 2 倍）。GUI の共通変数で変えると、生成し直さずに調整できます。
- 思考時間は応答時間に含みません。1 スレッドの 1 回の画面操作は「応答時間 ＋ 思考時間」なので、スレッド数と思考時間で業務量（1 時間あたりの操作件数）が決まります。

業務量の目安: 1 時間あたりの画面操作の件数 ≒ スレッド数 × 3,600 ÷（画面操作の平均応答時間〔秒〕＋ 平均思考時間〔秒〕）

### 埋め込みリソース
- 種別「画面」のリクエストは、応答の HTML から画像・CSS・JavaScript・フォントを取得し、画面の応答時間に含めます（差し込み要素 embedded_resources）。種別「Ajax」は取得しません。行ごとに変える場合は、画面一覧の「埋め込みリソース」列に Y / N を書きます。
- 同時に取得する数は設定 embedded_parallel（ブラウザと同じ 6 程度）です。
- 取得する範囲は設定 embedded_include（空欄 = 接続先と同じホストだけ）・embedded_exclude で絞れます。外部の CDN・解析タグ・広告を取得しないようにするには、embedded_include を空欄のままにします。
- JavaScript が実行時に読み込むリソース・Ajax は取得しません。必要なものは画面一覧に Ajax の行として書きます。

### キャッシュ
差し込み要素 cache_manager は、一度取得した画像・CSS・JavaScript を、Cache-Control・Expires・ETag に従って再利用します（ブラウザと同じ）。ログイン方式 each では反復ごとにキャッシュを消すため、初めて来た利用者と同じ取得になります。

### スループット制御
差し込み要素 throughput_timer を ON にすると、全スレッドの HTTP リクエストの合計を、1 分あたり設定 throughput_per_min の件数以下に抑えます（既定は DISABLE = 無効で生成）。スレッド数を多めにして、送る件数を一定にしたい場合に使います。
- 数えるのは HTTP リクエストだけです。思考時間・デバッグサンプラー・埋め込みリソースは件数に含めません。
- 目標は上限です。応答が遅い・スレッドが足りない・思考時間が長い場合は、目標の件数に届きません。

## 11.テストデータ
<!-- summary: ログインユーザーなどのテストデータ（data\users.csv）の書き方と読み込み方 -->

### data\users.csv
差し込み要素 csv_data は、設定 csv_file（既定 data/users.csv。JMX のフォルダからの相対パス）を 1 反復につき 1 行読み込み、列を変数にします。
```
USER_ID,PASSWORD
user001,Passw0rd
user002,Passw0rd
```
- 1 行目は変数名です。画面一覧の送信データで `${USER_ID}` `${PASSWORD}` と参照します。
- 列を足すと、その列名の変数が増えます（設定 csv_variables が空欄の場合、生成するときに 1 行目を読み取ります。生成した後で列を足した場合は、generate し直すか、GUI の「[任意] テストデータ読込」の変数名を書き換えます）。
- 文字コードは UTF-8（設定 csv_encoding）です。Excel で保存する場合は「CSV UTF-8（コンマ区切り）」を選びます。

### ユーザーの割り当て
<!-- cols: 26,92 -->
| 設定 | 動作 |
|---|---|
| csv_share_mode = all（既定） | 全スレッドで 1 行ずつ分け合います。同時に同じユーザーでログインしないよう、行数をスレッド数以上にします |
| csv_recycle = true（既定） | 最後の行の次は先頭の行に戻ります（無限ループで使う場合は true） |
| csv_stop_thread = true | 最後の行まで読んだらスレッドを止めます（各ユーザーで 1 回ずつ実行する場合。csv_recycle=false と一緒に使います） |

ログイン方式 once では、各スレッドが最初の反復で読んだユーザーでログインし続けます（2 回目以降に読んだ行は、ログインし直すときに使われます）。

### jmeter_csv_editor
jmeter_csv_editor.bat でテストデータの CSV を開くと、文字コード・区切り文字・列の数など、JMeter が読める形かを確かめながら編集できます。
```
.\jmeter_csv_editor.bat output\data\users.csv
```

### 連番・乱数
- 差し込み要素 counter を ON にすると、反復ごとに連番を変数（既定 ${SEQ}。書式 000000）に設定します。登録する番号の重複を避ける場合に使います。
- 差し込み要素 random_variable を ON にすると、反復ごとに乱数を変数（既定 ${RANDOM_NO}）に設定します。
- 画面から取り出した値に加算する場合は、画面一覧の変数加算の列を使います（「4.入力項目_画面一覧」）。

## 12.結果確認
<!-- summary: 結果フォルダのファイル、Excel レポート（jmeter_report）、HTML レポートの作り方 -->

### 結果フォルダ
開始ボタンを押すたびに、設定 result_dir（既定 ~/results。~ は JMX のフォルダ）の下に「JMX名_日時」のフォルダができ、次のファイルが出力されます。
<!-- cols: 24,22,72 -->
| ファイル | 出力する要素 | 内容 |
|---|---|---|
| result.jtl | [必須] 結果ファイル出力 | すべての画面操作・リクエスト・サブリクエストの結果（CSV）。Excel レポートの元データです |
| error_detail.xml | [任意] エラー詳細出力 | 失敗したリクエストの送信内容・応答の全文。GUI の結果ツリーで「参照」から開くと、画面の HTML を確かめられます |
| scrn_result.log | [任意] 結果ログ出力 | 1 件 1 行の結果（日時・種別・結果・ステータス・応答時間・ラベル・URL）。失敗したリクエストは本文の先頭も書きます（設定 log_response） |
| run_info.txt | [任意] 開始・終了処理 | 実行の条件（スレッド数・ループ回数・ログイン方式・接続先など）と、終了時の件数（画面操作・リクエストの件数と失敗、セッション切れ、ログインの成否） |
| jmeter.log | [任意] 開始・終了処理 | JMeter のログのうち、このテストの分の写し（UTF-8） |

GUI 起動用のバッチで起動した場合、JMeter のログ全体は results\jmeter_gui.log に出力されます（複数回の実行分を含みます）。

### Excel レポート（jmeter_report）
```
# 結果フォルダを指定する（レポートは結果フォルダに出力）
.\jmeter_report.bat -i output\results\scrn_test_20261218_100000

# 結果フォルダの親を指定すると、最も新しい結果を使う
.\jmeter_report.bat -i output\results

# 引数なし: 結果フォルダを選ぶダイアログ（レポートは reports フォルダ）
.\jmeter_report.bat

# 判定の基準を変える（画面操作の 95%tile が 2 秒以下・エラー率が 0.5% 以下）
.\jmeter_report.bat -i output\results\scrn_test_20261218_100000 -Percentile 95 -ResponseTimeLimit 2000 -ErrorRateLimit 0.5
```
レポート（JMeter_Scrn_Report_RUN ID.xlsx）には次のシートがあります。各数値の意味は docs\JMeter_Report_Metrics_Guide.xlsx（jmeter_report.bat -Guide で出力）を参照してください。
<!-- cols: 22,96 -->
| シート | 内容 |
|---|---|
| サマリー | 総合判定（合格 / 要確認 / 不合格）、試験の概要、主要指標、判定基準と結果、ポイント、問題点・リスクと推奨対応 |
| 画面別統計 | 画面操作ごとの件数・エラー率・応答時間（平均・90/95/99%tile・最大）と、画面操作の内訳（どのリクエストが時間を使っているか） |
| リクエスト別統計 | リクエストごとの統計と、応答時間の内訳（接続・応答待ち・受信） |
| 埋め込みリソース | 画像・CSS・JavaScript・リダイレクトの種類別・URL 別の集計 |
| 時系列 | 一定間隔ごとの件数・応答時間・エラー・スレッド数のグラフ |
| 周期・スパイク分析 | 遅いリクエストが 1 秒間に集中した時間（スパイク）と、その周期・原因の切り分け |
| 応答時間分布 | パーセンタイル・度数分布・Apdex |
| エラー分析 | エラーの分類（セッション切れ・エラー画面の検出・画面検証エラー・HTTP エラーなど）と、エラーの詳細（応答の画面） |
| ログ分析 | jmeter.log の WARN / ERROR と定期サマリー |
| 試験情報 | 実行情報（run_info.txt）・入力ファイル・データの照合・判定基準 |

### HTML レポート
JMeter の HTML レポート（ダッシュボード）は、結果フォルダで次のコマンドを実行して作ります。
```
cd output\results\scrn_test_20261218_100000
& "$env:JMETER_HOME\bin\jmeter.bat" -g result.jtl -o report
```
report\index.html をブラウザで開きます。HTML レポートは画面操作・リクエスト・サブリクエストを同じ一覧に表示します。

## 13.変数と関数
<!-- summary: 生成される変数、画面一覧で使える関数、抽出・Groovy の書き方 -->

### 生成される変数
<!-- cols: 26,92 -->
| 変数 | 内容 |
|---|---|
| ${PROTOCOL} ${HOST} ${PORT} | 接続先（設定 base_url から作る共通変数。-JHOST=… などで変更） |
| ${THREADS} ${RAMP_UP} ${LOOPS} ${DURATION} | スレッド数・ランプアップ秒・ループ回数・実行時間 |
| ${THINK_TIME_RATE} | 思考時間の倍率（%） |
| ${RESULT_DIR} ${RUN_ID} | 結果フォルダの親と、今回の実行の ID（JMX名_日時） |
| ${CSRF_TOKEN} | トークン自動引継ぎが取り出した CSRF トークン |
| ${SCRN_TOKEN_項目名} | トークン自動引継ぎが取り出した hidden 項目の値（例: ${SCRN_TOKEN___VIEWSTATE}） |
| ${USER_ID} ${PASSWORD} など | テストデータ（data\users.csv）の列 |
| 抽出の変数（例: ${ITEM_ID}） | 画面一覧の正規表現抽出・CSS抽出・JSON抽出で設定した変数 |
| 加算後の変数（例: ${NEXT_ID}） | 画面一覧の変数加算で設定した変数 |
| ${SEQ} ${RANDOM_NO} | 連番・乱数（差し込み要素 counter・random_variable が ON の場合） |
| 設定 user_variables の変数 | 「名前=値」で追加した変数 |

### よく使う関数
<!-- cols: 40,78 -->
| 関数 | 結果の例・用途 |
|---|---|
| ${__Random(1,100)} | 1～100 の乱数 |
| ${__RandomString(8,abcdef0123456789)} | 指定した文字からなる 8 文字の文字列 |
| ${__UUID()} | 一意な ID |
| ${__time(yyyyMMdd,)} | 今日の日付（例: 20261218） |
| ${__timeShift(yyyy-MM-dd,,P1D,,)} | 明日の日付（例: 2026-12-19） |
| ${__threadNum} | スレッドの番号（1 から） |
| ${__counter(FALSE,)} | 全スレッドで通しの連番 |
| ${__P(名前,既定値)} | JMeter のプロパティ（-J名前=値）の値 |
| ${__urlencode(${KEYWORD})} | URL のパスなどで明示的にエンコードしたい場合。通常の GET パラメータは自動でエンコードするため重ねて使いません |

### Groovy（前処理スクリプト・後処理スクリプト）
画面一覧の前処理スクリプト・後処理スクリプトには Groovy を書きます。よく使う書き方:
```
// 変数の読み書き
def id = vars.get('ITEM_ID')
vars.put('ITEM_ID2', id + '-01')

// 後処理: 応答の本文・ステータス
def body = prev.getResponseDataAsString()
def code = prev.getResponseCode()

// 後処理: 条件によって失敗にする
if (!body.contains('完了')) { prev.setSuccessful(false); prev.setResponseMessage('完了の文言がありません') }

// jmeter.log に書く（GUI のログビューアで確認）
log.info('ITEM_ID=' + id)
```
- スクリプトの中で `${変数}` と書くと、実行前に値に置き換わり、キャッシュが効かなくなります。変数は vars.get('名前') で読みます。

## 14.トラブル対応
<!-- summary: よくあるエラーと対処方法 -->

<!-- cols: 34,40,44 -->
| 症状 | 主な原因 | 対処 |
|---|---|---|
| JMX名_gui.bat で「JMeter not found」 | JMeter の場所が分からない | 環境変数 JMETER_HOME を設定するか、設定 jmeter_home に JMeter のフォルダを書いて generate し直します |
| GUI が起動しない・すぐ閉じる | Java が無い・古い、ヒープが大きすぎる | `java -version` で 17 以上か確かめます。設定 heap を小さく（例: 1g）します |
| ログイン後の画面がすべてログイン画面になる | クッキーが送られていない、CSRF トークンが送られていない | cookie_manager・token_carry が ON か確かめます。結果ツリーで Set-Cookie と送信データを確かめます |
| ログインの POST が 403 / 419 | CSRF トークンの名前が token_names に無い | ログイン画面の HTML の hidden 項目の名前を token_names に足します |
| セッション切れが多い | タイムアウト・同時ログイン・ユーザーの不足 | 「9.セッションとログイン」のセッション切れの原因を確かめます |
| GUI の集計レポートではログインの画面操作が 0.00% なのに、Excel レポートでは失敗になる | JMeter は、途中で次の反復へ移った画面操作の成否を、最後のリクエストの成否だけで記録する | Excel レポートと scrn_result.log は、途中のリクエストの失敗も画面操作の失敗に数えます。GUI では、リクエストの行（S02-1_～ など）の Error % も確かめます |
| 画面検証エラーが出る | 画面の文言の変更・テストデータの不足・抽出の失敗 | 結果ツリーの応答データで実際の画面を確かめ、画面検証文字列・抽出を直します |
| 変数が ${ITEM_ID} のまま送られる・NOT_FOUND | 抽出の式が一致しない、前の画面が失敗した | 画面一覧の「デバッグサンプラー」列（Y 等）または差し込み要素 debug_sampler を有効にして変数を確かめ、抽出の式を直します |
| 更新後のリンクが抽出できない | JavaScript が受信後に DOM を書き換えている | 「18.非同期DOMと後続GET」の手順で Ajax 応答や入力値から GET を組み立てます |
| 文字化けした値が送られる | 画面の文字コードと設定 content_encoding が違う | Shift_JIS の画面は content_encoding を Windows-31J にします |
| 埋め込みリソースで 404 | 存在しないリソース、外部のサイトのリソース | embedded_exclude で除外するか、embedded_include を空欄にします |
| 応答時間がブラウザより長い・短い | 埋め込みリソースの取得・キャッシュの違い、JavaScript の実行時間を含まない | embedded_parallel・cache_manager を実際の利用に合わせます。JMeter は画面の描画・JavaScript の実行を測りません |
| GUI が重い・OutOfMemoryError | 結果ツリーにすべて表示している、スレッドが多い | view_tree_errors_only=true、heap を増やします。不要な監視用のリスナーを無効（Ctrl+T）にします |
| 停止しても終わらない | 応答の無いリクエストを待っている | 「停止」ボタンを押します。設定 response_timeout を短くします |
| 結果フォルダに run_info.txt・jmeter.log が無い | 停止の完了前に JMeter を閉じた、setup_teardown が OFF | 右上の数字が 0 になってから閉じます |
| generate で「有効な画面の定義が 1 行もありません」 | 列名が違う、No が # で始まっている | 1 行目の列名がテンプレートと同じか確かめます |
| .ps1 を直接実行するとエラー | 実行ポリシーで禁止されている | .bat から実行します |

## 15.コマンド一覧
<!-- summary: jmeter_scrn_tool・jmeter_report・jmeter_base64_decode と JMeter のコマンドラインオプション -->

### jmeter_scrn_tool
<!-- cols: 54,64 -->
| コマンド | 内容 |
|---|---|
| jmeter_scrn_tool.bat init [-OutDir フォルダ] [-Force] | 入力テンプレート（xlsx・Base64・CSV 4 つ）を作成します（既定: input） |
| jmeter_scrn_tool.bat generate -i 入力ファイル [-s 設定] [-e 差し込み要素] [-c コントローラ] [-o フォルダ] [-n JMX名] [-f] | 画面定義から JMX・GUI 起動用のバッチ・手順書・テストデータのサンプル・ウォームアップを生成します（既定: output） |
| jmeter_scrn_tool.bat gui [-t JMX] [-s 設定] [-JMeterHome フォルダ] [-Heap サイズ] [-Prop 名前=値,...] [-DryRun] | JMeter の GUI を起動して JMX を開きます（-t 省略時は output の最も新しい JMX） |
| jmeter_scrn_tool.bat manual [-OutDir フォルダ] | 本書（JMeter_Scrn_Usage_Guide.xlsx）と手動コントローラ追加手順書（JMeter_Manual_Controller_Guide.xlsx）、および各 Base64 文字列を出力します（既定: docs） |
| jmeter_scrn_tool.bat controller-guide [-OutDir フォルダ] | 自動生成 JMX への独自コントローラ手動追加手順書（JMeter_Manual_Controller_Guide.xlsx）と Base64 文字列を出力します（既定: docs） |
| jmeter_scrn_tool.bat help / version | 使い方・バージョンを表示します |

### jmeter_report
<!-- cols: 54,64 -->
| コマンド | 内容 |
|---|---|
| jmeter_report.bat | 結果フォルダを選ぶダイアログを表示します |
| jmeter_report.bat -i 結果フォルダ [-o 出力先] | 結果フォルダから Excel レポートを作成します |
| -Percentile 50/90/95/99・-ResponseTimeLimit ms・-ErrorRateLimit % | 判定の基準（既定: 90%tile が 3,000 ms 以下・エラー率が 1% 以下） |
| -ApdexSatisfied ms・-ApdexTolerated ms・-Interval 秒・-Title 名前・-SlowThreshold ms | Apdex のしきい値・時系列の間隔・テストプラン名・「遅いリクエスト」とみなす応答時間 |
| -Base64 | レポートと同じ内容の Base64 文字列も出力します |
| jmeter_report.bat -Guide | レポートの指標の説明書と、その Base64 文字列を出力します |

### jmeter_base64_decode
<!-- cols: 54,64 -->
| コマンド | 内容 |
|---|---|
| jmeter_base64_decode.bat | docs・input フォルダの xlsx名_base64.txt のうち、xlsx がまだ無いものを復元します |
| jmeter_base64_decode.bat ファイル名_base64.txt [-OutFile 出力ファイル] | 指定した Base64 のファイルを復元します |
| jmeter_base64_decode.bat フォルダ [-Recurse] | フォルダの中のすべての xlsx名_base64.txt を復元します |
| jmeter_base64_decode.bat -Clipboard -OutFile 出力ファイル | クリップボードの Base64 文字列から復元します |
| -Force | 同じ名前のファイルがあっても上書きします（既定は上書きしません） |

### JMeter の主なオプション
<!-- cols: 40,78 -->
| オプション | 内容 |
|---|---|
| -t JMX | 開く（実行する）JMX |
| -J名前=値 | JMeter のプロパティ（共通変数の ${__P(名前,既定値)} に入ります。例: -JTHREADS=10） |
| -j ログファイル | JMeter のログの出力先 |
| -n -t JMX -l 結果.jtl | GUI を使わずに実行します（CLI。本ツールは GUI での実行を基本にしています） |
| -g 結果.jtl -o フォルダ | JTL から HTML レポートを作成します |
| -v | バージョンを表示します |

## 16.Base64からの復元
<!-- summary: xlsx名_base64.txt から xlsx を復元するスクリプト（Windows PowerShell 5.1）と、スクリプトを使わない方法 -->

### Base64 のファイルについて
本書・入力テンプレート・レポートの説明書は、同じフォルダに「xlsx名_base64.txt」を出力しています。xlsx とまったく同じ内容を Base64 の文字列（改行なしの 1 行）にしたもので、xlsx（バイナリ）を扱えない場所（GitHub の画面・テキストだけを送れる環境）でも、コピーした文字列から元の xlsx に戻せます。

### 復元スクリプト（jmeter_base64_decode）
jmeter_base64_decode.ps1 は Windows 11 の Windows PowerShell 5.1 で動作します。jmeter_base64_decode.bat から起動すると、実行ポリシーの設定に関係なく実行できます。
```
# docs・input の xlsx名_base64.txt から、まだ無い xlsx を復元する
.\jmeter_base64_decode.bat

# ファイルを指定して復元する（docs\JMeter_Scrn_Usage_Guide.xlsx ができる）
.\jmeter_base64_decode.bat docs\JMeter_Scrn_Usage_Guide_base64.txt

# クリップボード（GitHub の Copy raw file でコピーした文字列）から復元する
.\jmeter_base64_decode.bat -Clipboard -OutFile JMeter_Scrn_Usage_Guide.xlsx
```
- 出力するファイル名は、Base64 のファイル名から「_base64.txt」を除き、内容から判定した拡張子（xlsx など）を付けたものです。
- 復元した後に、xlsx として正しい形か（ZIP の構造と [Content_Types].xml）を確かめ、サイズと SHA-256 を表示します。
- 同じ名前のファイルがある場合は上書きしません（-Force で上書き）。
- スクリプトの文字はすべて ASCII で書いているため、メモ帳などで UTF-8（BOM なし）で保存し直しても、Windows PowerShell 5.1 で文字化けせずに動作します。

### スクリプトを使わない方法
```
# PowerShell（クリップボードから）
[IO.File]::WriteAllBytes("$PWD\JMeter_Scrn_Usage_Guide.xlsx", [Convert]::FromBase64String((Get-Clipboard -Raw).Trim()))

# PowerShell（貼り付けて保存したファイルから）
[IO.File]::WriteAllBytes("$PWD\JMeter_Scrn_Usage_Guide.xlsx", [Convert]::FromBase64String((Get-Content .\JMeter_Scrn_Usage_Guide_base64.txt -Raw).Trim()))

# コマンドプロンプト
certutil -decode JMeter_Scrn_Usage_Guide_base64.txt JMeter_Scrn_Usage_Guide.xlsx
```


## 17.ロジックコントローラ
<!-- summary: 画面定義（scrn_definition.xlsx / CSV）で Loop・If・While・ForEach 等のロジックコントローラを設定する方法 -->

### できること
「ロジックコントローラ」シート（CSV 版は `入力ファイル名_controllers.csv`）と「画面一覧」シートの「コントローラ」列を使うことで、JMeter 5.6.3 の主要なロジックコントローラをすべて定義ファイルから自動生成できます。

- **画面操作単位（既定）**: 複数の画面操作（例: 検索 → 検索実行 → 詳細表示）とその思考時間をまとめてループ・条件分岐・割合実行で囲めます。
- **リクエスト単位**: `適用単位 = リクエスト` とすると、1 つの画面操作（Transaction Controller）の内側で特定の HTTP リクエスト（Ajax ポーリング等）だけをループ・条件分岐で囲めます。
- **入れ子（ネスト）対応**: 「親コントローラID」または `LC01 > LC02` の連結指定により、Loop の中に If、If の中に ForEach といった多段の入れ子を自由に構成できます。
- **共通変数・コマンドライン連携（`prop=変数名`）**: `オプション` 列に `prop=SEARCH_LOOPS` と書くと、共通変数に `SEARCH_LOOPS = ${__P(SEARCH_LOOPS,3)}` を自動追加し、JMeter GUI や `-JSEARCH_LOOPS=10` で回数を動的に変更できます。
- **簡易（インライン）指定**: 「ロジックコントローラ」シートに書かなくても、画面一覧の「コントローラ」列に `loop:3` や `once` を直接書いて利用できます。
- **全件抽出（`変数名[-1]=式`）との連携**: 正規表現抽出・CSS抽出・JSON抽出で `ITEM_ID[-1]=...`（または `ITEM_ID[*]=...`）と全件抽出し、ForEach Controller で全件を順に処理できます。
- **一括無効化**: 差し込み要素 `logic_controller` を `OFF` にすると、定義を消さずに全コントローラを外した 1 回通し確認用 JMX を生成できます。

> 自動生成後の JMX に、JMeter GUI や XML 編集で**独自に手動でコントローラを追加する詳しい手順**は、別冊の **docs\JMeter_Manual_Controller_Guide.xlsx**（`jmeter_scrn_tool.bat controller-guide` で出力。Base64 版: `docs\JMeter_Manual_Controller_Guide_base64.txt`）を参照してください。

### 「ロジックコントローラ」シートの列
<!-- @CONTROLLER_COLUMNS_TABLE@ -->

### 対応するロジックコントローラ一覧（全 16 種）
<!-- cols: 16,22,26,30,44 -->
| 種別キー | 日本語別名 | JMeter 要素 | 設定値の書き方 | 主なオプション（`オプション` 列） |
|---|---|---|---|---|
| `loop` | ループ / 繰り返し | Loop Controller | 回数（正の整数 / `-1`=無限 / `${VAR}`） | `prop=変数名`（共通変数に `${__P(変数名,回数)}` を自動登録）<br>`interval_ms=待機ms`（各反復の前に待機） |
| `if` | 条件 / 条件分岐 | If Controller | 条件式（例: `${__jexl3("${ITEM_ID}" != "NOT_FOUND")}`） | `use_expression=true`（既定 `true`）<br>`evaluate_all=false`（既定 `false`） |
| `while` | 条件繰り返し | While Controller | 継続条件（空欄=失敗まで / `LAST` / `${__jexl3(...)}`） | `interval_ms=待機ms`（各反復の前に待機する定数タイマーを自動追加） |
| `poll` | ポーリング / 非同期ポーリング / 完了待ち | While Controller（初期化・待機・完了/エラー/上限判定を自動生成） | `状態変数=完了値`（例: `STATUS=DONE` / `STATUS=DONE,OK`）または `状態変数!=待機値`（例: `STATUS!=PENDING`） | `interval_ms=1000`（既定: 設定 `async_poll_interval_ms`）<br>`max=10`（既定: 設定 `async_poll_max_count`）<br>`fail_values=ERROR,FAILED` / `fail_on_timeout=true`<br>`fail_action=next_iteration\|continue\|stop_thread` / `skip_first_wait=true` |
| `foreach` | 全件繰り返し / 各要素 | ForEach Controller | `入力変数->出力変数`（例: `ITEM_ID->CUR_ITEM_ID`） | `start=0`（省略可）/ `end=5`（省略可）<br>`separator=true`（`_` 区切り。既定 `true`）<br>`interval_ms=待機ms`（各反復の前に待機） |
| `once` | 一度だけ / 初回のみ | Once Only Controller | （空欄） | （なし） |
| `simple` | シンプル / グループ | Simple Controller | （空欄） | （なし） |
| `throughput` | スループット / 割合 | Throughput Controller | 割合（例: `30%`）または回数（例: `5`） | `style=percent\|total` / `per_thread=false`<br>`prop=変数名` |
| `switch` | スイッチ / 切替 | Switch Controller | 選択値（`0`, `1`, 子要素名, `${VAR}`） | `prop=変数名` |
| `random` | ランダム | Random Controller | （空欄） | `ignore_sub_controllers=false`（既定 `false`） |
| `random_order` | ランダム順序 / 順不同 | Random Order Controller | （空欄） | （なし） |
| `interleave` | インターリーブ / 交互 | Interleave Controller | （空欄） | `ignore_sub_controllers=false`<br>`across_threads=false` |
| `runtime` | ランタイム / 時間指定 | Runtime Controller | 実行時間（秒。例: `60` / `${VAR}`） | `prop=変数名` |
| `critical` | クリティカルセクション / 排他 | Critical Section Controller | ロック名（既定 `global_lock`） | （なし） |
| `transaction` | トランザクション | Transaction Controller | （空欄） | `parent=false` / `include_timers=false` |
| `include` | インクルード / 外部読込 | Include Controller | 外部 JMX ファイルのパス（例: `fragments/common.jmx`） | （なし。画面一覧で URL 空欄の単独行に指定可） |

### 画面一覧の「コントローラ」列の書き方
<!-- cols: 38,80 -->
| 書き方 | 意味・生成結果 |
|---|---|
| `LC01` | 「ロジックコントローラ」シートの `LC01` で囲みます。`LC01` に親コントローラIDがあれば親ごと自動で入れ子にします |
| `LC01 > LC02`（またはセル内改行） | 外側から `LC01` → 内側に `LC02` の順に入れ子で囲みます |
| `loop:3` / `loop:3\|検索ループ` | シート定義なしで Loop Controller（3 回）を生成します。同じ指定の連続する行は 1 つのループにまとまります |
| `if:${__jexl3("${ITEM_ID}" != "NOT_FOUND")}` | シート定義なしで If Controller を生成します（`useExpression=true`） |
| `foreach:ITEM_ID->CUR_ITEM_ID` | シート定義なしで ForEach Controller を生成します |
| `throughput:30%` / `runtime:60` / `once` | シート定義なしで Throughput / Runtime / Once Only Controller を生成します |
| `req:loop:5` / `[req]while:${__jexl3(...)};interval_ms=1000` | リクエスト単位（Transaction Controller の内側）でインラインコントローラを適用します。末尾に `;キー=値` でオプション（`interval_ms=` 等）も付けられます |
| `req:poll:STATUS=DONE;interval_ms=1000;max=10;fail_values=ERROR` | 非同期完了待ちポーリングをリクエスト単位で自動生成します（カウンタ初期化・待機タイマー・最大回数超過 / エラー状態検出を自動配置） |

### Random / Switch / Interleave 配下の思考時間の自動保護
`random` / `random_order` / `interleave` / `switch` の直下に画面操作（Transaction Controller + 思考時間）を置くと、思考時間だけが独立した分岐として選ばれ、画面が実行されない回ができます。本ツールでは、これら 4 種のコントローラ直下に思考時間付きの画面操作が置かれた場合、自動的に画面操作ラベル名の **Simple Controller で「画面操作＋思考時間」を 1 つの分岐にまとめて生成**します。

### 記入時の注意点
- 処理区分（`ログイン` / `業務` / `ログアウト`）をまたいで同じコントローラIDを指定すると、処理区分ごとに分割して生成されます（警告を表示します）。シナリオ全体を繰り返す場合は「設定」シートの `loops` を使ってください。
- 差し込み要素 `transaction` が `ON` の状態で、画面操作単位の `transaction` コントローラを重ねると、親と子の両方が `result.jtl` に記録され `jmeter_report` の画面操作件数が二重に集計されます（グループ化が目的なら `simple` を使用してください）。
- `While Controller` を使う場合は、条件が永遠に真にならないよう必ず終了条件や回数上限を設けてください。

'@

$script:ControllerGuideMd = @'
# JMeter 自動生成 JMX への独自コントローラ手動追加手順書

本書は、`jmeter_scrn_tool`（v@@VERSION@@）で自動生成した画面テスト用 JMX ファイル（例: `output\scrn_test.jmx`）に対して、**JMeter 5.6.3 の GUI または XML 直接編集で独自にロジックコントローラを手動で追加・設定するための手順書**です（作成日: @@DATE@@）。

JMeter のツリーを初めて編集する方でも作業できるよう、バックアップ手順・GUI のクリック単位の操作・全 16 種のコントローラ設定カタログ・実践レシピ・自動生成要素（CSRF トークン／セッション切れ検出／思考時間／Excel レポート）との共存ルール・XML を直接編集するためのテンプレート・トラブル対処をまとめています。

> **はじめに確認**: ループ（Loop）・条件分岐（If / Switch）・条件反復（While）・全件反復（ForEach）・一度だけ実行（Once Only）・割合制御（Throughput）・ランダム／交互実行・ランタイム・排他制御（Critical Section）・シンプル／トランザクション／インクルードといった標準コントローラは、**`scrn_definition.xlsx` の「ロジックコントローラ」シートと「画面一覧」の「コントローラ」列（definition定義）でも自動生成可能**です。まず「1.全体像と使い分け」で、definition定義と手動追加のどちらが適しているかを確認してください。

## 1.全体像と使い分け
<!-- summary: definition定義と手動追加の使い分け、自動生成JMXのツリー構造、手動編集の決まり -->

### definition定義でできること vs 手動追加が必要なケース
`jmeter_scrn_tool` で再生成（`generate`）を行うと、JMX ファイルは最新の定義から作り直されます（元の JMX は `.bak` に退避されます）。そのため、**definition定義で表現できるものは定義ファイルに書き、定義ファイルでは表現しにくい高度なカスタマイズや一時的な検証だけを手動追加で行う**のが運用の基本です。

<!-- cols: 30,44,44 -->
| やりたいこと | 推奨方法 | 理由・補足 |
|---|---|---|
| 検索～詳細を N 回ループする、抽出成功時のみ次画面へ進む、30% のユーザーだけ別画面を開く、Ajax ポーリング、全件 ForEach、排他制御 | **definition定義**（「ロジックコントローラ」シート + 「画面一覧」の「コントローラ」列） | `generate` を何度やり直しても設定が消えず、Excel/CSV で構成レビュー・バージョン管理ができる |
| 共通操作を **Test Fragment + Module Controller** で複数箇所から呼び出す | **手動追加**（JMeter GUI） | Test Fragment の配置とツリーパスの参照指定が GUI 操作に向いている |
| JMeter Plugins の独自コントローラ（Weighted Switch Controller・Parallel Controller・bzm 等）を追加する | **手動追加**（JMeter GUI） | 標準 JMeter 以外のプラグイン要素は GUI で追加・設定する |
| 既存の JMX に対して試験直前に 1 回だけ試行錯誤（仮のループや分岐、一時的な無効化）を行う | **手動追加**（JMeter GUI） | GUI 上で即座に試行し、確定したら definition定義へ逆反映する（「10.definition反映とBase64復元」） |
| Loop Controller の中に専用の **CSV Data Set Config** や **Counter** を個別配置し、ループ単位で別 CSV を読み進める | **手動追加**（JMeter GUI） | ループ内専用のローカル CSV やタイマー調整は GUI でのツリー配置が分かりやすい |

### 自動生成 JMX（scrn_test.jmx）の全体ツリー構造と安全な配置場所
手動でコントローラを追加する前に、**自動生成された JMX のどこに何が入っているか**を正確に把握してください。コントローラを追加・配置する場所は、原則として **`[必須] 画面操作 (Thread Group)` の配下**です。

```
テストプラン（画面テスト）
├ [必須] 共通変数 (User Defined Variables)        ← ★変数追加OK（ループ回数等の -J 変数）
├ [必須] HTTPリクエスト初期値                      ← ×移動・削除しない
├ [必須] ブラウザ共通ヘッダ                        ← ×移動・削除しない
├ [必須] クッキー管理・セッション維持              ← ×移動・削除しない
├ [任意] キャッシュ管理
├ [任意] 事前処理 (setUp Thread Group)             ← ×業務コントローラを入れない
│   └ [任意] テスト開始処理 (JSR223 Sampler)
│
├ [必須] 画面操作 (Thread Group)                   ← ★★★ 手動コントローラを追加する場所 ★★★
│   ├ [任意] テストデータ読込 (CSV Data Set Config)  ← スレッドグループ直下（反復ごと1行）
│   ├ [必須] トークン取得・CSRF/ViewState             ← スレッドグループ直下（配下全リクエストに適用）
│   ├ [必須] トークン送信・CSRF/ViewState             ← スレッドグループ直下（配下全リクエストに適用）
│   ├ [必須] セッション切れ検出 (JSR223 Assertion)    ← スレッドグループ直下（業務リクエストに適用）
│   ├ [任意] 共通エラー画面検出 (Response Assertion)  ← スレッドグループ直下（全リクエストに適用）
│   │
│   ├ ───【ログイン区間】───────────────────────────
│   │  (login_mode=once の場合は「If Controller」で囲まれている)
│   │  ├ S01_SC01_ログイン_初期表示 (Transaction Controller)
│   │  │   └ S01-1_ログイン画面 (HTTP Request) + 検証 + ログイン結果の判定
│   │  ├ [任意] S01 思考時間 (Flow Control Action + Uniform Random Timer)
│   │  ├ S02_SC01_ログイン_ログインボタン押下 (Transaction Controller)
│   │  │   ├ S02-1_ログイン認証 (HTTP Request) + 検証 + ログイン結果の判定
│   │  │   └ S02-2_お知らせ件数 (HTTP Request) + JSON抽出 + ログイン結果の判定
│   │  └ [任意] S02 思考時間 (Flow Control Action + Uniform Random Timer)
│   │
│   ├ ───【業務区間】★★★ 最も安全にコントローラを追加できる領域 ★★★
│   │  ├ S03_SC02_検索_初期表示 (Transaction Controller)
│   │  ├ [任意] S03 思考時間
│   │  ├ S04_SC02_検索_検索ボタン押下 (Transaction Controller)
│   │  ├ [任意] S04 思考時間
│   │  ├ S05_SC03_詳細_初期表示 (Transaction Controller)
│   │  └ [任意] S05 思考時間
│   │
│   ├ ───【ログアウト区間】─────────────────────────
│   │  (login_mode=once の場合は無効状態の Simple Controller で囲まれている)
│   │  └ S06_SC04_ログアウト_ログアウト (Transaction Controller)
│   │
│   └ [任意] 変数確認 (Debug Sampler / 既定は無効)   ← 検証時だけ Ctrl+T で有効化
│
├ [任意] 事後処理 (tearDown Thread Group)          ← ×業務コントローラを入れない
├ [必須] 集計レポート・監視用 (Summary Report)     ← ×移動しない
├ [任意] 統計レポート / 応答時間グラフ / 結果ツリー
└ [必須] 結果ファイル出力 result.jtl / エラー詳細 / 結果ログ / 定期サマリー
```

### 手動で編集するときの 5 つの決まり
1. **必ず別名コピー（バックアップ）を作ってから編集する**: `scrn_test.jmx` を直接上書きせず、`scrn_test_custom.jmx` のようにコピーするか、元の JMX を退避してください。`generate` を再実行すると同名 JMX は上書きされます（自動退避 `.bak` は作られます）。
2. **`[必須]` 要素を削除・移動しない**: 共通変数・クッキー管理・トークン取得/送信・セッション切れ検出・集計レポート・結果ファイル出力はスレッドグループ直下／テストプラン直下にあることで全配下へ正しく作用します。
3. **画面操作（`S0X_...`）とその直後の思考時間（`[任意] S0X 思考時間`）はセットで扱う**: Transaction Controller だけをコントローラ内に移動して思考時間を取り残すと、実行されない画面の思考時間だけ待ったり、ループ内で待ち時間が消えたりします。
4. **ラベル命名規則（`S01_` / `S01-1_`）を壊さない**: `jmeter_report.bat` は Transaction Controller の応答メッセージとラベル先頭番号（`S01_`、`S01-1_`）を使って画面別統計とリクエスト内訳を紐付けます。手動でリクエストや Transaction Controller を増やす場合も `S07_SC05_画面名_操作` / `S07-1_リクエスト名` の命名規則に合わせてください。
5. **編集後は必ず「1 スレッド・1 ループ・思考時間 0%・結果ツリー全表示」で動作確認する**: いきなり多スレッド・無限ループで動かさず、意図した回数・順序・条件分岐どおりにリクエストが飛んでいるかを結果ツリーと集計レポートで検証してから本番条件に戻します。

## 2.事前準備とバックアップ
<!-- summary: バックアップ作成、JMeter GUI の起動、日本語/英語メニュー対照表、検証モード切替手順 -->

### 手順 1：JMX ファイルのバックアップと作業用コピー作成
編集を始める前に、自動生成された JMX を保護するためコピーを作成します。

```
# 例：PowerShell で日付付きバックアップを作成し、手動編集用ファイルを用意する
Copy-Item output\scrn_test.jmx output\scrn_test_orig_20261221.jmx
Copy-Item output\scrn_test.jmx output\scrn_test_manual.jmx
```
- `output\scrn_test.jmx` を直接編集した場合でも、後から `generate` を実行すると `scrn_test.jmx.yyyyMMdd_HHmmss.bak` に退避されますが、**最初から別名（例: `scrn_test_manual.jmx`）にしておくと `generate` による意図しない上書きを完全に防げます**。
- 別名にした JMX は、同じ `output` フォルダに置いてください（`data\users.csv` や `~/results` などの相対パスは JMX のあるフォルダ基準で解決されるためです）。

### 手順 2：JMeter 5.6.3 の GUI で JMX を開く
次のいずれかの方法で JMeter GUI を起動します。

1. **生成済みバッチから開く（推奨）**: `output\scrn_test_gui.bat` をダブルクリックします。別名ファイルを開く場合は、コマンドプロンプト／PowerShell から `.\jmeter_scrn_tool.bat gui -t output\scrn_test_manual.jmx` を実行します。
2. **JMeter 起動後に開く**: JMeter GUI の上部メニューから **［ファイル］→［開く］**（英語: **File → Open**、ショートカット `Ctrl+O`）で対象の `.jmx` を選択します。

### 手順 3：GUI の言語（日本語 / 英語）とメニュー対照表
JMeter の表示言語は **［オプション］→［言語を選択］**（**Options → Choose Language**）で切り替えられます。環境によって日本語／英語が異なるため、本書では両方併記します。

<!-- cols: 26,34,58 -->
| 日本語メニュー | 英語メニュー | 用途・ショートカット |
|---|---|---|
| 追加 → ロジックコントローラ | Add → Logic Controller | 選択した要素の**末尾の子要素として**コントローラを新規追加 |
| 親に挿入 → ロジックコントローラ | Insert Parent → Logic Controller | 選択した 1 つまたは複数の要素を**まとめて包み込む親として**コントローラを挿入（最もよく使う操作） |
| 有効 / 無効 | Enable / Disable | 要素の実行 ON / OFF を切替（`Ctrl+T` でトグル）。コントローラを無効にすると配下すべてが無効になる |
| 切り取り / コピー / 貼り付け | Cut / Copy / Paste | 要素の移動・複製（`Ctrl+X` / `Ctrl+C` / `Ctrl+V`）。**貼り付けは選択要素の子要素末尾に入る** |
| 複製 | Duplicate | 選択した要素（配下含む）をすぐ下に丸ごと複製（`Ctrl+Shift+C`） |
| 削除 | Remove | 選択した要素（配下含む）を削除（`Delete`） |
| 保存 / 名前を付けて保存 | Save / Save Test Plan as | JMX の保存（`Ctrl+S` / `Ctrl+Shift+S`） |
| 実行 → 全て消去 | Run → Clear All | すべてのリスナーの表示結果をクリア（`Ctrl+E`） |
| オプション → ログビューア | Options → Log Viewer | 画面下部に `jmeter.log` をリアルタイム表示（エラーや Groovy の例外をすぐに確かめられる） |

### 手順 4：安全な検証モードに切り替えておく
コントローラを追加・編集する間は、テスト実行で即座に挙動を確認できるよう次の 4 点を一時的に設定します（本番前に元へ戻します）。

1. 左ツリーの **`[必須] 共通変数 (User Defined Variables)`** をクリックし、次の 3 つの値を一時変更します。
   - `THREADS`: `1`（元は `${__P(THREADS,5)}` 等。値をメモしてから変更、または起動時 `-Prop THREADS=1,LOOPS=1,THINK_TIME_RATE=0` を使うと、JMX を変えずに済む）
   - `LOOPS`: `1`（無限ループ `-1` のままテストすると止まらないため必ず `1` にする）
   - `THINK_TIME_RATE`: `0`（待ち時間を 0 にして検証を高速化）
2. 左ツリーの **`[任意] 結果ツリー・すべて (View Results Tree)`** で、正常・エラーを問わず実行順序と回数を全件確認できる状態になっていることを確かめます（`view_tree_errors_only=true` で生成した場合は「エラーのみ (Errors)」のチェックを一時的に外します）。
3. 変数の値を確認したい場合は、画面一覧の「デバッグサンプラー」列（`Y` / `前` / `後` / `前後`）で生成するか、スレッドグループ末尾の **`[任意] 変数確認 (Debug Sampler)`** を右クリック → **［有効］（Enable / `Ctrl+T`）**にする。
4. 右上の黄色い三角アイコン（またはメニュー **［オプション］→［ログビューア］**）を開き、エラーログが見える状態にしておく。

## 3.GUI基本操作_追加と移動
<!-- summary: JMeter GUI でコントローラを追加・親に挿入・ドラッグ&ドロップ移動・ネストする詳細手順 -->

JMeter GUI で自動生成された要素にコントローラを追加するには、**3 つの基本操作パターン**があります。ミスが最も少なく安全な「手順 B（親に挿入）」を最初に覚えることをお勧めします。

### 【推奨】手順 B：既存の画面操作を「親に挿入（Insert Parent）」で囲む
すでにある画面操作（例: `S03 検索初期表示`・`S04 検索実行`・`S05 商品詳細` とそれぞれの思考時間）をそのまま Loop Controller や If Controller で囲みたいときの**最も安全で確実な手順**です。

1. 左ツリーで **`[必須] 画面操作 (Thread Group)`** を展開（左端の `>` をクリック）し、囲みたい画面操作が見える状態にします。
2. 囲みたい要素をすべて**複数選択**します。
   - 連続する要素を選ぶ場合: 先頭の要素（例: `S03_SC02_検索_初期表示`）をクリックし、**`Shift` キーを押しながら**末尾の要素（例: `[任意] S05 思考時間`）をクリックします。
   - 飛び飛びではなく連続範囲を選ぶのが原則です。**画面操作の直後にある `[任意] S0X 思考時間` も忘れずに選択範囲に含めてください**。
3. 選択範囲の上で**右クリック**します。
4. メニューから **［親に挿入］→［ロジックコントローラ］→ 追加したいコントローラ（例: ［ループコントローラ］）**（英語: **Insert Parent → Logic Controller → Loop Controller**）をクリックします。
5. 選択したすべての要素が、順番を保ったまま新しいコントローラの配下（1 段インデントされた状態）へまとめて移動します。
6. 新しく作られたコントローラをクリックし、右ペインで**「名前」**（例: `検索～詳細 3回ループ (Loop Controller)`）と**「コメント」**、および各設定項目（例: ループ回数 `3`）を入力します。
7. **`Ctrl+S`** で保存します。

```
【操作前（Shift+クリックで 6 要素を選択）】        【操作後（親に挿入 → ループコントローラ）】
[必須] 画面操作 (Thread Group)                     [必須] 画面操作 (Thread Group)
├ S01_SC01_ログイン_初期表示                       ├ S01_SC01_ログイン_初期表示
├ [任意] S01 思考時間                              ├ [任意] S01 思考時間
├ S02_SC01_ログイン_ログインボタン押下             ├ S02_SC01_ログイン_ログインボタン押下
├ [任意] S02 思考時間                              ├ [任意] S02 思考時間
├ ■ S03_SC02_検索_初期表示         ← 選択開始      ├ ▼ 検索～詳細 3回ループ (Loop Controller)  ★新設
├ ■ [任意] S03 思考時間            ← 選択          │   ├ S03_SC02_検索_初期表示
├ ■ S04_SC02_検索_検索ボタン押下   ← 選択          │   ├ [任意] S03 思考時間
├ ■ [任意] S04 思考時間            ← 選択          │   ├ S04_SC02_検索_検索ボタン押下
├ ■ S05_SC03_詳細_初期表示         ← 選択          │   ├ [任意] S04 思考時間
├ ■ [任意] S05 思考時間            ← 選択終了      │   ├ S05_SC03_詳細_初期表示
└ S06_SC04_ログアウト_ログアウト                   │   └ [任意] S05 思考時間
                                                   └ S06_SC04_ログアウト_ログアウト
```

> **注意**: 複数選択した状態で「親に挿入」ができるのは、**同じ親の直下にある兄弟要素同士**です。階層が異なる要素（例: Transaction Controller とその中の HTTP Request）を混ぜて選択すると「親に挿入」が意図どおりに動かないため、必ず同じ階層の要素だけを選択してください。

### 手順 A：空のコントローラを新規追加し、既存要素をドラッグ＆ドロップで中に入れる
まずコントローラを好きな位置に作って設定してから、要素を 1 つずつ（または複数選択して）中へ移動する手順です。

1. 左ツリーで **`[必須] 画面操作 (Thread Group)`** を右クリックします。
2. **［追加］→［ロジックコントローラ］→ 追加したいコントローラ**（英語: **Add → Logic Controller → ...**）をクリックします。
   - 新しいコントローラは、スレッドグループの**一番下（Debug Sampler のさらに下）**に追加されます。
3. 新しいコントローラを**ドラッグして希望の位置（例: `S02 思考時間` の下）へ移動**します。
   - **ドラッグ＆ドロップでは、落とす位置によって結果が 3 通りに変わります**（間違えると階層が崩れます）:

<!-- cols: 24,30,64 -->
| ドラッグ先の見た目 | マウスカーソルの当て方 | ドロップした結果 |
|---|---|---|
| **要素の上端に横線** | ターゲット要素の**少し上側**にカーソルを合わせる | ターゲット要素の**直前（同じ階層の兄）**に挿入される |
| **要素の下端に横線** | ターゲット要素の**少し下側**にカーソルを合わせる | ターゲット要素の**直後（同じ階層の弟）**に挿入される |
| **要素全体が枠／色でハイライト** | ターゲット要素の**中央（文字の上）**にカーソルを合わせる | ターゲット要素の**配下（子要素の末尾）**に入る |

4. 続いて、コントローラの中に入れたい要素（`S03_...` や `[任意] S03 思考時間`）をドラッグし、新しいコントローラの**文字の中央（ハイライト状態）**でドロップします。
5. 最後にツリーの**インデント（字下げ）と縦線**を目視確認し、新しいコントローラを折りたたんだ（左の `v` をクリックして `>` にした）ときに、中に入れたかった要素がすべて一緒に隠れ、関係ない要素（ログアウト等）が残っていることを必ず確認します。

> **ドラッグ＆ドロップを使わない方法**: 移動したい要素を **`Ctrl+X`（切り取り）** し、移動先コントローラをクリックしてから **`Ctrl+V`（貼り付け）** をすると、そのコントローラの子要素の末尾に確実に入ります。

### 手順 C：入れ子（ネスト）の作り方・階層を戻す方法・Undo の注意点
- **コントローラの中に別のコントローラを入れ子にする**:
  - 親コントローラ配下にある特定の画面操作（例: `S05_SC03_詳細_初期表示` と `[任意] S05 思考時間`）を選択し、右クリック → **［親に挿入］→［ロジックコントローラ］→［If コントローラ］** を選びます。
  - または、親コントローラを右クリック → **［追加］→［ロジックコントローラ］** で子コントローラを追加します。
- **コントローラから要素を外へ出す**:
  - 外に出したい要素をドラッグし、親コントローラ自身の**少し下側（下端に横線が出る位置）**または**少し上側（上端に横線が出る位置）**でドロップします。
- **間違えて `S03` の中に `S04` を入れてしまった / 戻したいとき**:
  - JMeter 5.6.3 には **`Ctrl+Z`（元に戻す / Undo）** がありますが、設定によって無効な場合や一部操作が戻らない場合があります。
  - **最も確実な復旧方法**: 慌てて上書き保存（`Ctrl+S`）をせず、メニュー **［ファイル］→［開く］** で保存前の JMX を開き直すか、手順 1 で作ったバックアップから復元してください。

### 思考時間（Flow Control Action）の配置ルール
自動生成 JMX では、各画面操作の後ろに `[任意] S0X 思考時間 (Flow Control Action)` が兄弟要素として並んでいます。コントローラ種別によって最適な配置が異なります。

<!-- cols: 26,34,58 -->
| コントローラ種別 | 思考時間の正しい配置 | 誤った配置で起きる問題 |
|---|---|---|
| **Loop / While / ForEach / Runtime / If / Once Only** | 各画面操作の直後にそのまま一緒に中へ入れる（`S03` → `S03思考` → `S04` → `S04思考`） | 思考時間を外に残すとループ内の操作が待ち時間なしで続けて実行され、負荷が大きくなりすぎる。逆に If で飛ばした画面の思考時間が外に残ると、画面を実行していないのに待ち時間だけ発生する |
| **Random / Random Order / Interleave / Switch** | **必ず 1 画面操作＋その思考時間を 1 個の `Simple Controller` で包んでから**配下に置く | 思考時間を直接兄弟として置くと、Random / Switch / Interleave が**思考時間だけを実行して HTTP リクエストを送らない**ことがある |
| **Throughput / Critical Section** | 画面操作と一緒に中へ入れる（ただし Critical Section ではロック保持時間を最小化するため、最後の思考時間はロックの外に出すのが望ましい） | Critical Section の中に長い思考時間を入れると、思考中も他スレッドをブロックしスループットが激減する |

## 4.コントローラ別設定カタログ
<!-- summary: JMeter 5.6.3 の全 16 種ロジックコントローラの画面項目・入力例・使いどころの一覧 -->

JMeter 5.6.3 標準のロジックコントローラ全 16 種のリファレンスです。GUI のメニュー名（日本語／英語）、設定項目、推奨値、注意点をすべてまとめています。

### 全 16 種ロジックコントローラ早見表
<!-- cols: 22,24,18,54 -->
| 日本語名 | 英語名（GUI） | XML タグ | 主な用途・動き |
|---|---|---|---|
| ループコントローラ | Loop Controller | `LoopController` | 配下の要素を指定回数（または `-1` で無限）繰り返す |
| If コントローラ | If Controller | `IfController` | 条件式が `true` のときだけ配下を実行する |
| While コントローラ | While Controller | `WhileController` | 条件が `false` になるまで配下を繰り返す（ポーリング・ページ送り等） |
| ForEach コントローラ | ForEach Controller | `ForeachController` | `VAR_1`, `VAR_2`… の連続変数を 1 つずつ取り出して配下を繰り返す |
| 一度だけ実行コントローラ | Once Only Controller | `OnceOnlyController` | 親ループ（スレッドグループ等）の **1 回目の反復だけ** 配下を実行する |
| シンプルコントローラ | Simple Controller | `GenericController` | 制御は行わず、要素をフォルダのようにグループ化・一括有効/無効化する |
| トランザクションコントローラ | Transaction Controller | `TransactionController` | 配下の全リクエストの合計応答時間を 1 つのトランザクションとして計測する |
| スループットコントローラ | Throughput Controller | `ThroughputController` | 配下の実行割合（%）または総実行回数を制御する |
| Switch コントローラ | Switch Controller | `SwitchController` | 番号（`0,1,…`）または子要素名に一致する **1 つだけ** を実行する |
| ランダムコントローラ | Random Controller | `RandomController` | 配下の子要素から毎回 **ランダムに 1 つだけ** 選んで実行する |
| ランダム順序コントローラ | Random Order Controller | `RandomOrderController` | 配下の **すべての** 子要素をランダムな順番で 1 回ずつ実行する |
| インターリーブコントローラ | Interleave Controller | `InterleaveControl` | 親ループの反復ごとに配下の子要素を **先頭から 1 つずつ交互に** 実行する |
| ランタイムコントローラ | Runtime Controller | `RunTime` | 指定した秒数のあいだ、配下を繰り返し実行する |
| クリティカルセクションコントローラ | Critical Section Controller | `CriticalSectionController` | 同じロック名を持つ区間を同時に 1 スレッドだけ実行する（排他制御） |
| モジュールコントローラ | Module Controller | `ModuleController` | テストプラン内の Test Fragment や他コントローラを呼び出して再利用する |
| インクルードコントローラ | Include Controller | `IncludeController` | 外部の `.jmx`（Test Fragment）を読み込んで実行する |

### 各コントローラの詳細設定項目と記入ルール
<!-- cols: 22,28,22,46 -->
| コントローラ | 設定項目（日本語 / 英語） | 推奨設定・入力例 | 詳細説明・間違えやすい点 |
|---|---|---|---|
| **Loop Controller** | ループ回数 (Loop Count)<br>無限 (Forever) | `3` または `${SEARCH_LOOPS}`<br>チェック OFF（無限時は ON） | 変数や `${__P(SEARCH_LOOPS,3)}` を書ける。`0` を入れると 1 回も実行されない。スレッドグループのループ回数と掛け算される点に注意（例: TG=2 × Loop=3 → 計 6 回） |
| **If Controller** | 条件 (Condition)<br>変数式として解釈 (Interpret Condition as Variable Expression?)<br>全子要素で評価 (Evaluate for all children?) | `${__jexl3("${ITEM_ID}" != "NOT_FOUND")}`<br>**チェック ON（強く推奨）**<br>通常チェック OFF | **最重要**: JMeter 5.6.3 では「変数式として解釈」を ON にして `${__jexl3(...)}` または `${__groovy(...)}` を使う。OFF（旧 JavaScript 評価）は非常に遅く非推奨。文字列比較では `"${VAR}"` のように二重引用符で囲む |
| **While Controller** | 条件 (Condition) | `${__jexl3("${STATUS}" != "DONE" && ${POLL_CNT} < 20)}` | 空欄 = 配下の直前サンプラーが失敗するまで継続 / `LAST` = 直前サンプラーが成功の間継続 / 式 = 結果が文字列 `false`（大文字小文字無視）になるまで継続。**必ず回数の上限を入れて、無限ループを防ぐ** |
| **ForEach Controller** | 入力変数プレフィックス (Input variable prefix)<br>開始インデックス (Start index / exclusive)<br>終了インデックス (End index / inclusive)<br>出力変数名 (Output variable name)<br>「_」を付ける (Add "_" before number?) | `ITEM_ID`<br>空欄（0 扱い → `_1` から開始）<br>空欄（見つかるまで全件）<br>`CUR_ITEM_ID`<br>**チェック ON** | 開始インデックスは **exclusive（その次の番号から）**、終了インデックスは **inclusive（その番号まで）**。空欄なら `ITEM_ID_1`, `ITEM_ID_2`… が存在しなくなるまで回す。前の抽出要素の Match No. を **`-1`** にする |
| **Once Only Controller** | 名前・コメントのみ | 設定項目なし | スレッドグループの 1 回目の反復のみ実行。**注意**: Loop Controller の中に置くと、その Loop Controller の各ループでは 1 回目だけ実行されるが、外側のスレッドグループが次の反復に入ると再度 1 回実行される |
| **Simple Controller** | 名前・コメントのみ | 設定項目なし | 処理のまとまりをフォルダ整理する目的のほか、**Random / Switch / Interleave 配下で「画面操作＋思考時間」を 1 枝にまとめる**ためにも使う |
| **Transaction Controller** | 親サンプルを生成 (Generate parent sample)<br>タイマー時間を含める (Include duration of timer...) | **チェック OFF**<br>**チェック OFF** | 既に自動生成された `S0X_...` を別の Transaction Controller で囲むと、`jmeter_report` で画面操作件数が二重計上されるため原則重ねない（詳細は「7.自動生成要素との共存と注意点」） |
| **Throughput Controller** | 実行方式 (Based on)<br>スループット (Throughput)<br>ユーザーごと (Per User) | `Percent Executions`（割合）または `Total Executions`（総回数）<br>`30.0`（%時）または `5`（回数時）<br>通常 OFF（スレッド別なら ON） | `Percent Executions` で `30.0` にすると全体の約 30% の反復で実行される。**注意**: 複数個を並べても排他（合計 100% でどれか 1 つ）にはならず、それぞれ独立に判定される。排他比率にしたい場合は Random 変数＋If/Switch を使う |
| **Switch Controller** | 切替値 (Switch Value) | `${MENU_NO}` または `0` / `画面A` | 数値なら 0 始まりのインデックス（`0`=1番目, `1`=2番目）、文字列なら**子要素の「名前」に完全一致**する要素を実行。どれにも一致しない場合は名前が `default` の子要素を実行（無ければ 0 番目ではなく何も実行しない。空欄は 0 番目） |
| **Random Controller** | サブコントローラを無視 (Ignore sub-controller blocks) | 通常 **チェック OFF** | OFF の場合、子に置いた Simple Controller 内の全要素をまとめて 1 塊として実行する。ON にすると子コントローラを無視して中から 1 サンプラーだけ抜くため通常は OFF のままにする |
| **Random Order Controller** | 名前・コメントのみ | 設定項目なし | 子要素すべてをランダム順に 1 回ずつ実行する。子に画面操作＋思考時間を置く場合は必ず Simple Controller で 1 塊に包む |
| **Interleave Controller** | サブコントローラを無視 (Ignore sub-controller blocks)<br>スレッドをまたいで交互 (Interleave across threads) | 通常 **チェック OFF**<br>通常 **チェック OFF** | 親の反復 1 回目は 1 番目の子、2 回目は 2 番目の子…と順番に 1 つずつ実行する。「スレッドをまたいで交互」ON だと全スレッド共有の順番で交互に選ばれる |
| **Runtime Controller** | 実行時間(秒) (Runtime (seconds)) | `60` または `${RUN_SEC}` | 指定秒数に達するまで配下を何度も繰り返す。途中で秒数に達しても実行中のリクエスト完了後に抜ける。`0` にすると 1 回も実行されない |
| **Critical Section Controller** | ロック名 (Lock Name) | `global_lock`（用途別に `order_lock` 等） | 同じロック名の区間を JVM 内で 1 スレッドずつ直列実行する。ロック名を変数 `${LOCK_KEY}` にしてユーザー種別ごと・データ単位の排他も可能 |
| **Module Controller** | 実行対象モジュール (Module To Run) | ツリーから Test Fragment や Simple Controller を選択 | テストプラン直下に「追加 → テストフラグメント → テストフラグメント (Test Fragment)」を作り、共通画面操作をそこへ入れておき、複数箇所から Module Controller で呼び出す |
| **Include Controller** | ファイル名 (Filename) | `fragments/common_search.jmx` | 外部に保存した Test Fragment 用 JMX を読み込む。相対パスは JMX ファイルのあるフォルダ基準（または `includecontroller.prefix`） |

## 5.実践レシピ_ループと反復
<!-- summary: Loop・While・ForEach・Runtime コントローラを自動生成JMXへ手動追加する具体的ステップ手順 -->

自動生成された `scrn_test.jmx`（ログイン → 検索画面 → 検索実行 → 商品詳細 → ログアウト）をベースにした、そのまま試せる 5 つのレシピです。

### レシピ 1：業務画面（検索→詳細）だけを指定回数繰り返す（Loop Controller）
**目的**: 1 回のログインで「検索画面 → 検索実行 → 商品詳細」を 3 回繰り返してからログアウトする。さらにループ回数を共通変数 `SEARCH_LOOPS` にして GUI／`-J` から変更できるようにする。

#### ステップ 1：共通変数にループ回数を登録する（推奨）
1. 左ツリーで **`[必須] 共通変数 (User Defined Variables)`** をクリックします。
2. 下部の **［追加］（Add）** ボタンを押し、新しい行に次を入力します。
   - 名前 (Name): `SEARCH_LOOPS`
   - 値 (Value): `${__P(SEARCH_LOOPS,3)}`
   - 説明 (Description): `検索～詳細のループ回数（-JSEARCH_LOOPS=値 で変更可）`
   - （固定でよければこのステップは省略し、ステップ 2 のループ回数欄に直接 `3` と書いても構いません。）

#### ステップ 2：対象の画面操作を Loop Controller で囲む
1. 左ツリーで **`[必須] 画面操作 (Thread Group)`** を展開します。
2. `S03_SC02_検索_初期表示` をクリックし、**`Shift` キーを押しながら** `[任意] S05 思考時間` をクリックして次の 6 要素をまとめて選択します。
   - `S03_SC02_検索_初期表示`
   - `[任意] S03 思考時間`
   - `S04_SC02_検索_検索ボタン押下`
   - `[任意] S04 思考時間`
   - `S05_SC03_詳細_初期表示`
   - `[任意] S05 思考時間`
3. 選択範囲を右クリック → **［親に挿入］→［ロジックコントローラ］→［ループコントローラ］**（**Insert Parent → Logic Controller → Loop Controller**）をクリックします。
4. 挿入された `ループコントローラ` をクリックし、右ペインを設定します。
   - **名前**: `[任意] 検索～詳細ループ (Loop Controller)`
   - **コメント**: `検索初期表示～商品詳細を SEARCH_LOOPS 回繰り返す`
   - **ループ回数**: `${SEARCH_LOOPS}`（変数を使わない場合は `3`。「無限」チェックは OFF）
5. `Ctrl+S` で保存します。

#### 完成ツリーと期待実行件数（THREADS=1, LOOPS=1, SEARCH_LOOPS=3）
```
[必須] 画面操作 (Thread Group)
├ S01_SC01_ログイン_初期表示                  … 1 回
├ [任意] S01 思考時間
├ S02_SC01_ログイン_ログインボタン押下        … 1 回
├ [任意] S02 思考時間
├ ▼ [任意] 検索～詳細ループ (Loop Controller: ${SEARCH_LOOPS})
│   ├ S03_SC02_検索_初期表示                  … 3 回 ★
│   ├ [任意] S03 思考時間
│   ├ S04_SC02_検索_検索ボタン押下            … 3 回 ★
│   ├ [任意] S04 思考時間
│   ├ S05_SC03_詳細_初期表示                  … 3 回 ★
│   └ [任意] S05 思考時間
└ S06_SC04_ログアウト_ログアウト              … 1 回
```

### レシピ 2：初回ログイン＋業務 5 回反復＋最後にログアウト（ログイン方式との使い分け）
「ログイン 1 回 → 業務を 5 回 → ログアウト 1 回」を全スレッドで 1 セット（または何回も）回すには、次の 2 通りの作り方があります。

<!-- cols: 26,46,46 -->
| パターン | 作り方 | 向いている試験 |
|---|---|---|
| **パターン A（推奨）**<br>`login_mode = each` + 業務に Loop Controller（5 回） | ログイン（each）→ `[Loop Controller: 5回]`（業務画面）→ ログアウト。反復ごとにクッキーがクリアされ新しいセッションになる | 「ログイン→5回検索→ログアウト」を何度も繰り返す長時間の定常負荷試験（セッション枯渇も起きにくい） |
| **パターン B**<br>`login_mode = once` + ログアウトは実行しない | `login_mode = once` なら、そもそも初回だけログインし業務画面だけを `LOOPS` 回繰り返す（Loop Controller 不要）。セッション切れ時も自動再ログインしてくれる | ログインしっぱなしで業務画面を繰り返す負荷試験 |

### レシピ 3：完了ステータスになるまで Ajax ポーリングを繰り返す（While Controller ＋ 安全上限）
**目的**: 集計ボタン押下（`S04`）の後、進捗確認 Ajax（`/api/job/status`）をレスポンス JSON の `$.status` が `"DONE"` になるまで 2 秒間隔で最大 20 回ポーリングする。

1. 進捗確認 Ajax の HTTP リクエスト（例: `S04-2_進捗確認`）に **JSON Extractor** があること（または右クリック → 追加 → 後処理 → JSON抽出 で追加）を確認します。
   - 作成する変数名 (Names of created variables): `JOB_STATUS`
   - JSON Path 式 (JSON Path expressions): `$.status`
   - デフォルト値 (Default Values): `PENDING`
2. While の無限ループを防ぐため、ポーリングした回数を数える変数 `POLL_CNT` を用意します。
   - **ループの前に 1 回だけ初期化する**: ループに入る前のリクエスト（例: 集計を開始する `S04-1`）の配下に「追加 → 後処理 → JSR223 PostProcessor」を追加し、次を書きます。
     ```groovy
     vars.put('JOB_STATUS', 'PENDING')
     vars.put('POLL_CNT', '0')
     ```
   - **ポーリングのたびに 1 を足す**: 進捗確認 Ajax（`S04-2`）の配下に「追加 → 後処理 → JSR223 PostProcessor」を追加し、次を書きます。
     ```groovy
     vars.put('POLL_CNT', String.valueOf(((vars.get('POLL_CNT') ?: '0') as int) + 1))
     ```
   - 初期化を進捗確認 Ajax の前処理（PreProcessor）に書かないでください。ポーリングのたびに回数が 0 に戻り、上限が効かなくなります。
3. 進捗確認 Ajax（とポーリング間隔用の `Flow Control Action` 一時停止 2000ms）を選択し、右クリック → **［親に挿入］→［ロジックコントローラ］→［While コントローラ］** を選びます。
4. `While コントローラ` の **条件 (Condition)** に次を入力します。
   ```
   ${__jexl3("${JOB_STATUS}" != "DONE" && ${POLL_CNT} < 20)}
   ```
5. **配置位置の選択**:
   - ポーリング完了までを 1 回の画面操作応答時間に含めたい場合: `S04_...`（Transaction Controller）の**内側**に `While コントローラ` を置きます。
   - ポーリング自体を独立した操作として別計測したい場合: `S04` の**後ろ（外側）**に `While コントローラ` を置きます。

> **重要（無限ループ対策）**: While Controller で `"${JOB_STATUS}" != "DONE"` だけを書くと、サーバがエラーを返したり画面構造が変わったりして `DONE` が返らないときに**スレッドが永久に抜けられなくなります**。必ず `&& ${POLL_CNT} < 20` のような回数の上限も条件に入れてください。

### レシピ 4：検索結果の全件に対して詳細画面を順番に開く（抽出 Match No. `-1` ＋ ForEach Controller）
**目的**: `S04-1_検索実行` の HTML に含まれるすべての商品リンク（`/detail?id=101`, `/detail?id=102`, ...）を抽出し、その全件に対して `S05_SC03_詳細_初期表示` を順番に実行する。

1. `S04-1_検索実行` の配下にある **`正規表現抽出 ITEM_ID (Regular Expression Extractor)`** をクリックします。
2. **一致番号 (Match No.)** を `1` から **`-1`** に変更します。
   - これにより JMeter は `${ITEM_ID_1}=101`, `${ITEM_ID_2}=102`, ..., `${ITEM_ID_matchNr}=2` を自動作成します。
3. 左ツリーで `S05_SC03_詳細_初期表示` と `[任意] S05 思考時間` の 2 つを選択し、右クリック → **［親に挿入］→［ロジックコントローラ］→［ForEach コントローラ］** を選びます。
4. `ForEach コントローラ` の右ペインを設定します。
   - **名前**: `[任意] 検索結果全件の詳細閲覧 (ForEach Controller)`
   - **入力変数プレフィックス (Input variable prefix)**: `ITEM_ID`
   - **開始インデックス (Start index for loop (exclusive))**: 空欄（`_1` から開始。2 件目からなら `1`）
   - **終了インデックス (End index for loop (inclusive))**: 空欄（全件。最大 5 件までにする場合は `5`）
   - **出力変数名 (Output variable name)**: `CUR_ITEM_ID`
   - **数字の前に "_" を付ける (Add "_" before number?)**: **チェック ON**
5. `S05-1_商品詳細` の HTTP リクエストをクリックし、パラメータ `id` の値を `${ITEM_ID}` から **`${CUR_ITEM_ID}`** に書き換えます。
6. 検証: 検索結果が 2 件なら `S05-1_商品詳細` が `?id=101` と `?id=102` で **2 回** 実行されます。

### レシピ 5：一定時間（例：60 秒間）だけ業務操作を反復する（Runtime Controller）
**目的**: ログイン後、60 秒間ずっと検索～詳細を繰り返し、60 秒経過したらログアウトする。

1. 業務の画面操作一式（`S03`～`[任意] S05 思考時間`）を選択し、右クリック → **［親に挿入］→［ロジックコントローラ］→［ランタイムコントローラ］**（**Runtime Controller**）を選びます。
2. **実行時間(秒) (Runtime (seconds))** に `60`（または共通変数 `${BIZ_RUNTIME_SEC}`）を入力します。
3. 確認ポイント: Runtime Controller は配下を実行し終わったタイミングで経過秒数を判定して抜けるため、ちょうど 60.0 秒ではなく「60 秒を超えた直後の画面操作完了時」に次（ログアウト）へ進みます。

## 6.実践レシピ_条件分岐と比率
<!-- summary: If・Throughput・Random・Interleave・Switch・OnceOnly・CriticalSection・Module Controller の実践レシピ -->

### レシピ 6：検索結果があるときだけ詳細画面へ進む（If Controller）
**目的**: `S04-1_検索実行` で `ITEM_ID` が抽出できたとき（`NOT_FOUND` でないとき）だけ `S05_SC03_詳細_初期表示` を実行する。

1. `S05_SC03_詳細_初期表示` と `[任意] S05 思考時間` の 2 つを選択し、右クリック → **［親に挿入］→［ロジックコントローラ］→［If コントローラ］** を選びます。
2. `If コントローラ` の右ペインを設定します。
   - **名前**: `[任意] 商品IDありのときのみ詳細表示 (If Controller)`
   - **条件 (Condition)**:
     ```
     ${__jexl3("${ITEM_ID}" != "NOT_FOUND" && "${ITEM_ID}" != "")}
     ```
     （Groovy で書く場合: `${__groovy(vars.get("ITEM_ID") != null && vars.get("ITEM_ID") != "NOT_FOUND")}`）
   - **変数式として条件を解釈 (Interpret Condition as Variable Expression?)**: **必ずチェック ON**
   - **全子要素に対して評価 (Evaluate for all children?)**: **チェック OFF**（分岐入口で 1 回だけ判定。途中で変数が変わり各子要素ごとに再判定したい場合のみ ON）

> **If Controller でよく使う条件式チートシート（`Interpret Condition as Variable Expression?` = ON）**:
> - 文字列一致: `${__jexl3("${ROLE}" == "ADMIN")}`
> - 数値比較: `${__jexl3(${NOTICE_COUNT} > 0)}`（変数が未設定の場合がある場合は Groovy: `${__groovy(((vars.get("NOTICE_COUNT") ?: "0") as int) > 0)}`）
> - 直前のリクエストが成功したか: `${JMeterThread.last_sample_ok}`（変数そのものが `true`/`false` なので、そのまま書ける）
> - ランダム確率 30%: `${__groovy(java.util.concurrent.ThreadLocalRandom.current().nextInt(100) < 30)}`

### レシピ 7：操作比率を再現する（Throughput Controller vs 排他確率分岐）
業務シナリオでは「全ユーザーのうち 30% だけが CSV ダウンロード画面を開く」「検索 70% / 登録 20% / 削除 10%」といった比率制御がよく使われます。**独立比率**か**排他比率（合計 100% で必ず 1 つだけ実行）**かで作り方が異なります。

#### パターン 7A：独立比率（例: 30% の反復だけオプション画面を追加実行する → Throughput Controller）
1. 対象画面操作（例: `S05_SC03_詳細_初期表示` と `[任意] S05 思考時間`）を選択し、右クリック → **［親に挿入］→［ロジックコントローラ］→［スループットコントローラ］** を選びます。
2. 右ペインを設定します。
   - **Based on**: `Percent Executions`（実行割合）
   - **スループット (Throughput)**: `30.0`
   - **ユーザーごと (Per User)**: 全スレッド合計で 30% なら **OFF**、各スレッドそれぞれ 30% なら **ON**。

#### パターン 7B：排他比率（例: 検索 70% / 登録 20% / 出力 10% で必ずどれか 1 つを実行する）
Throughput Controller を 3 つ（70%・20%・10%）並べても、**それぞれ独立に判定されるため「0 個実行」や「2 個同時実行」が起きます**。必ずどれか 1 つだけを実行する場合は、次の手順で作ります（比率は乱数で決まるため、件数が少ないうちは指定した比率からずれます）。
1. 分岐の直前に **Random Variable**（追加 → 設定エレメント → ランダム変数）を置く:
   - 変数名: `BRANCH_RND` / 最小値: `1` / 最大値: `100`
2. 3 つの **If コントローラ** を並べる:
   - 検索（70%）: `${__jexl3(${BRANCH_RND} <= 70)}`
   - 登録（20%）: `${__jexl3(${BRANCH_RND} > 70 && ${BRANCH_RND} <= 90)}`
   - 出力（10%）: `${__jexl3(${BRANCH_RND} > 90)}`

### レシピ 8：複数画面からランダムに 1 つ選ぶ / 順不同 / 交互に実行（Random / Random Order / Interleave）
**重要**: 画面操作（`S0X_...`）と思考時間（`[任意] S0X 思考時間`）は、**必ず 1 つの `Simple Controller` にまとめてから** `Random / Random Order / Interleave` の直下に置いてください。

1. 分岐先となる各画面操作について、それぞれ `[画面操作 + その思考時間]` の 2 要素を選び、右クリック → **［親に挿入］→［ロジックコントローラ］→［シンプルコントローラ］** で 1 枝にまとめます。
   - 例: `分岐A_検索`（中に `S03` と `S03思考`）、`分岐B_詳細`（中に `S05` と `S05思考`）
2. 作成した複数の `Simple Controller`（`分岐A_検索`, `分岐B_詳細`）をまとめて選択し、右クリック → **［親に挿入］→［ロジックコントローラ］→［ランダムコントローラ］**（またはランダム順序／インターリーブ）を選びます。
3. **`サブコントローラブロックを無視 (Ignore sub-controller blocks)` は必ずチェック OFF** のままにします。

```
▼ [任意] メニューランダム選択 (Random Controller / Ignore sub-controller = OFF)
├ ▼ 分岐A_検索 (Simple Controller)          ← 1 番目の候補（全体で 1 塊）
│   ├ S03_SC02_検索_初期表示 (Transaction Controller)
│   └ [任意] S03 思考時間 (Flow Control Action)
└ ▼ 分岐B_詳細 (Simple Controller)          ← 2 番目の候補（全体で 1 塊）
    ├ S05_SC03_詳細_初期表示 (Transaction Controller)
    └ [任意] S05 思考時間 (Flow Control Action)
```

### レシピ 9：CSV の値や変数に応じて実行ルートを切り替える（Switch Controller）
**目的**: `data\users.csv` に `ROLE` 列（`ADMIN` / `USER` / `GUEST`）を追加し、ログインユーザーの権限ごとに違う業務画面を実行する。

1. `data\users.csv` に `ROLE` 列を追加し、各ルート用の画面操作（＋思考時間）をそれぞれ **Simple Controller** で包みます。
2. 各 Simple Controller の**「名前」**を CSV の値と**完全一致**させます（例: `ADMIN`, `USER`, `default`）。
   - ※名前が `default` の子要素を用意しておくと、どの名前にも一致しない場合のフォールバックになります。
3. それらの Simple Controller をまとめて選択し、右クリック → **［親に挿入］→［ロジックコントローラ］→［Switch コントローラ］** を選びます。
4. `Switch コントローラ` の **切替値 (Switch Value)** に **`${ROLE}`** と入力します。

### レシピ 10：マスタ更新など同時実行を避けたい区間を排他制御する（Critical Section Controller）
1. 排他制御したい画面操作（例: `S05_SC03_マスタ更新_保存ボタン押下`）を選択し、右クリック → **［親に挿入］→［ロジックコントローラ］→［クリティカルセクションコントローラ］** を選びます。
   - **ポイント**: 画面操作の直後にある**思考時間は Critical Section の外側に残してください**（思考時間中まで他スレッドを待たせないため）。
2. **ロック名 (Lock Name)** に用途が分かる名前（例: `master_update_lock`）を入力します。異なるロック名同士は互いにブロックしません。

### レシピ 11：共通画面操作を再利用する（Test Fragment ＋ Module Controller）
「検索して詳細を見る」という一連の操作を、シナリオ内の複数箇所（例: 変更前確認と変更後確認）から重複なく呼び出したいときの定番構成です。

1. 左ツリー最上位の **テストプラン** を右クリック → **［追加］→［テストフラグメント］→［テストフラグメント (Test Fragment)］** を追加します（Test Fragment 自体は単体では実行されません）。
2. 共通化したい画面操作一式を Test Fragment の配下へ移動（またはコピー）します。見やすくするため中に Simple Controller（例: `共通_検索フロー`）を置いて整理します。
3. 呼び出したい場所（スレッドグループ内の任意の位置）を右クリック → **［追加］→［ロジックコントローラ］→［モジュールコントローラ (Module Controller)］** を追加し、目的の位置へ移動します。
4. `モジュールコントローラ` をクリックし、右ペインの「実行対象モジュール (Module To Run)」ツリーから **`共通_検索フロー`** を選択して保存します。

## 7.自動生成要素との共存と注意点
<!-- summary: CSRF自動引継ぎ・セッション切れ検出・ログイン制御・CSV読込・思考時間・jmeter_report との相互作用と注意点 -->

`jmeter_scrn_tool` が自動生成した JMX には、画面テストを正しく動かすための仕組み（トークン自動引継ぎ・セッション切れ検出・ログイン判定・レポート集計）が組み込まれています。手動でコントローラを追加する際は、**以下の 6 つの相互作用を必ず理解したうえで配置してください**。

### 1. スコープの法則（スレッドグループ直下の自動生成要素はどう作用するか）
JMeter では、**PreProcessor / PostProcessor / Assertion / Timer / Config Element は「同じ親の配下にあるすべての子孫サンプラー」に自動的に適用**されます。

<!-- cols: 30,22,66 -->
| 自動生成要素（配置場所） | 手動追加コントローラ配下への影響 | 注意点 |
|---|---|---|
| `トークン取得` / `トークン送信`<br>（スレッドグループ直下） | **そのまま自動で効く** | コントローラで何段ネストしても、HTML 応答から CSRF / ViewState を取り出し、次の POST に自動で付け続けてくれる |
| `セッション切れ検出`<br>（スレッドグループ直下） | **そのまま自動で効く** | 業務区間の全リクエストに適用される。**手動でログイン用サンプラーを追加した場合のみ**、パラメータ欄 4 項目目の「対象外ラベル先頭（例: `S01_,S02_`）」にその先頭文字を追加しないとログイン画面自体がセッション切れとして扱われる |
| `共通エラー画面検出`<br>（スレッドグループ直下） | **そのまま自動で効く** | 手動追加コントローラ配下の全リクエストにも共通エラー文字列チェックが適用される |
| `CSV Data Set Config`<br>（スレッドグループ直下） | **スレッドグループの 1 反復ごとに 1 行だけ進む** | スレッドグループ直下に置いた CSV は、内側に追加した Loop Controller が 5 回回っても**同じ行のまま（進まない）**。ループのたびに別データを読みたい場合は下の「4. CSV 読み込みタイミング」を参照 |

### 2. CSRF トークン / ViewState 自動引継ぎ（`token_carry`）との兼ね合い
`token_carry` は直前の HTML 応答から取り出した hidden 項目を `${SCRN_TOKEN_<名前>}` に上書き保持し、次の POST フォーム送信へ自動付与します。
- **ループで安全に動かすコツ**: Loop Controller の中で POST フォーム送信（例: `POST /search`）を行う場合、**必ずそのフォームを表示する GET 画面（例: `GET /search`）もループの中に含める**か、POST の応答 HTML に最新の CSRF トークンが含まれていることを確認してください（ワンタイムトークン方式のアプリで GET をループ外に置くと、2 回目の POST が 403（CSRF エラー）になります）。
- **If / Switch で画面を飛ばすときの注意**: 分岐によって前の画面とトークン体系が異なる画面へ飛ぶ場合は、対象フォームの GET を必ず経由させてから POST してください。

### 3. ログイン制御（`login_control`）とログイン方式（`each` / `once`）の注意点
- **`login_mode = once` の場合**: ログイン区間全体が `[必須] ログイン・未ログインのときだけ実行 (If Controller)` の中に入っています。業務用の Loop Controller 等は、**必ずこのログイン用 If Controller の外側（後ろ）**に置いてください（中に入れると、業務の画面が初回しか実行されません）。
- **`[必須] S0X-Y ログイン結果の判定 (JSR223 Assertion)` のパラメータ**: ログイン区間の各リクエストに `first` / `middle` / `last` / `only` が設定されています。ログイン区間内のリクエスト順序を手動で入れ替えたり削除したりした場合は、**区間の最初を `first`、最後を `last`（1 件だけなら `only`）**に保ってください。
- **セッション切れやログイン失敗が Loop Controller の中で起きた場合**: `session_expired_action = next_iteration`（既定）は `START_NEXT_ITERATION_OF_THREAD` を発行するため、内側の Loop Controller の残り回数も打ち切ってスレッドグループの次の反復へ進みます（`once` モードでは自動的に再ログインします）。

### 4. CSV Data Set Config（テストデータ）をループごとに進めたい場合
スレッドグループ直下の `[任意] テストデータ読込 (CSV Data Set Config)` は、ログインユーザー（`users.csv`）をスレッド反復ごとに 1 行読む設計です。
- **やりたいこと**: ログインは同じユーザー（`users.csv`）のまま、業務の `Loop Controller`（例: 検索 5 回）の中で、**検索キーワードだけを毎回別の値にしたい**。
- **正しい手順**:
  1. 検索キーワード用の別 CSV（例: `output\data\keywords.csv`、1 行目 `KEYWORD`）を用意します。
  2. `Loop Controller` の**直下（先頭）**を右クリック → **［追加］→［設定エレメント］→［CSV Data Set Config］** を追加します。
  3. ファイル名に `data/keywords.csv`、変数名に `KEYWORD`、EOF でリサイクル = `True`、共有モード = `All threads` を設定します。
  4. ループ内の `POST /search` の送信データに `keyword=${KEYWORD}` と書きます。
  - **重要**: 既存の `users.csv` を Loop Controller の中へ移動しないでください（ログイン前に `${USER_ID}` が読めなくなります）。ループ用 CSV は**別ファイルとして Loop Controller 直下に新規追加**してください。

### 5. Excel レポート（`jmeter_report.bat`）との整合性
`jmeter_report.ps1` は `result.jtl` を読み込み、応答メッセージが `Number of samples in transaction : ...` である行を「画面操作（Transaction Controller）」、それ以外の親サンプルを「リクエスト」、末尾 `-0, -1...` を「サブリクエスト」として集計します。

<!-- cols: 30,88 -->
| 手動編集の内容 | `jmeter_report.bat` への影響と正しい対処 |
|---|---|
| Loop / If / While / ForEach / Simple / Once Only / Random / Switch / Throughput / Runtime / Critical Section を追加した | **影響ありません（そのまま正しく集計されます）。** これらのロジックコントローラは JTL にサンプル行を出力しないため、内側の画面操作（`S01_...`）とリクエスト（`S01-1_...`）が実行回数どおり正確に集計されます |
| 既存の `S03_...` や `S04_...` を**別の Transaction Controller で囲んだ** | **件数が二重に集計されます。** 親の Transaction Controller も子の `S03_...`・`S04_...` も両方「画面操作」として集計され、サマリーの総件数・平均が水増しされます。グループ整理だけなら **Simple Controller** を使ってください。どうしても一連フローの合算応答時間を測りたい場合は、子の Transaction Controller を外すか、レポート読解時に親行を区別してください |
| Transaction Controller の「親サンプルを生成 (Generate parent sample)」を ON にした | **ON にしないでください。** ON にすると子リクエストがサブリクエスト扱いになり、画面別内訳やリクエスト別統計が正しく出なくなります。必ず **OFF** のままにしてください |
| Transaction Controller の「タイマー時間を含める (Include duration of timer...)」を ON にした | **ON にしないでください。** 思考時間やタイマー待ち時間が画面の応答時間に加算され、性能判定が誤ります。必ず **OFF** のままにしてください |
| 手動で新しい Transaction Controller / HTTP Request を追加した | 名前を `S07_SC05_画面名_操作`、配下リクエストを `S07-1_リクエスト名` の形式にすると、Excel レポートの「画面別統計」の内訳表に自動で正しく紐付きます |

### 6. `run_info.txt`・ウォームアップ（`warmup\`）への影響
- 手動で**新しい接続先ホスト**（例: 外部 API サーバ）のリクエストを追加した場合は、`output\warmup\JMX名_targets.txt` にもそのホストを追記しておくと接続確認が漏れません。
- 手動追加したコントローラの設定値（例: Loop 回数）自体は `run_info.txt` には自動記録されませんが、実行された画面操作・リクエストの実績件数（`tx_total`, `req_total`）は自動で正確に集計・記録されます。

## 8.XML直接編集リファレンス
<!-- summary: テキストエディタで .jmx（XML）を直接編集するための hashTree 規則と全コントローラ XML テンプレート -->

VS Code やテキストエディタ、あるいはスクリプトで `.jmx` ファイルを直接編集する場合のリファレンスです。以下の XML はすべて **Apache JMeter 5.6.3 の `SaveService` で検証済みの正確な形式**です。

### 【最重要ルール】JMX の `<要素>` と `<hashTree>` は必ず 1 対 1 のペア
JMeter の `.jmx` は一般的な XML と少し違い、**子要素は親要素タグの「内側」ではなく、直後に続く兄弟の `<hashTree> ... </hashTree>` の中に書きます**。このペアが 1 箇所でも崩れると、JMeter はファイルを開けなくなります。

```xml
<!-- 正しい構造: LoopController の直後の <hashTree> の中に子要素（TransactionController 等）を入れる -->
<LoopController guiclass="LoopControlPanel" testclass="LoopController" testname="検索ループ" enabled="true">
  <stringProp name="TestPlan.comments">検索～詳細を3回繰り返す</stringProp>
  <boolProp name="LoopController.continue_forever">true</boolProp>
  <stringProp name="LoopController.loops">3</stringProp>
</LoopController>
<hashTree>
  <!-- ここに、元の S03_... から [任意] S05 思考時間 までの「要素 + hashTree ペア」をそのまま移動する -->
  <TransactionController guiclass="TransactionControllerGui" testclass="TransactionController" testname="S03_SC02_検索_初期表示" enabled="true">
    ...
  </TransactionController>
  <hashTree>
    ...
  </hashTree>
</hashTree>
```

> **絶対にやってはいけないミス**:
> 1. `<LoopController> ... <TransactionController>...</TransactionController> </LoopController>` のようにタグの内側へ子要素を入れる（読み込みエラーになる）。
> 2. 元の `<TransactionController>...</TransactionController>` だけを移動し、直後の `<hashTree>...</hashTree>` を移動し忘れる（親子関係が崩れる）。
> 3. `<LoopController>` の直後に `<hashTree/>`（空閉じ）を書いてしまい、その外側に子要素を置く（コントローラが空になり、子要素がループ対象外になる）。

### コピペ用 XML テンプレート集（JMeter 5.6.3 準拠）

#### 1. ループコントローラ（Loop Controller）
```xml
<LoopController guiclass="LoopControlPanel" testclass="LoopController" testname="[任意] 検索ループ (Loop Controller)" enabled="true">
  <boolProp name="LoopController.continue_forever">true</boolProp>
  <stringProp name="LoopController.loops">3</stringProp> <!-- 無限は -1、変数は ${SEARCH_LOOPS} -->
</LoopController>
<hashTree>
  <!-- 子要素をここに配置 -->
</hashTree>
```

> **重要（LoopController.continue_forever の落とし穴）**: スレッドグループ配下に手動配置する子要素の `LoopController` は、**必ず `LoopController.continue_forever` を `true`** にしてください（ThreadGroup 本体の `main_controller` は `false` ですが、子コントローラに `false` をコピーすると JMeter 5.6.3 では 1 周目終了時に `setDone(true)` となり、スレッドグループの 2 周目以降まったく実行されなくなります）。無限ループの切替は `LoopController.loops` を `-1` にすることで制御します。

#### 2. If コントローラ（If Controller）
```xml
<IfController guiclass="IfControllerPanel" testclass="IfController" testname="[任意] 詳細あり判定 (If Controller)" enabled="true">
  <stringProp name="IfController.condition">${__jexl3(&quot;${ITEM_ID}&quot; != &quot;NOT_FOUND&quot;)}</stringProp>
  <boolProp name="IfController.evaluateAll">false</boolProp>
  <boolProp name="IfController.useExpression">true</boolProp>
</IfController>
<hashTree>
  <!-- 子要素をここに配置 -->
</hashTree>
```

#### 3. While コントローラ（While Controller）
```xml
<WhileController guiclass="WhileControllerGui" testclass="WhileController" testname="[任意] 完了待ち (While Controller)" enabled="true">
  <stringProp name="WhileController.condition">${__jexl3(&quot;${JOB_STATUS}&quot; != &quot;DONE&quot; &amp;&amp; ${POLL_CNT} &lt; 20)}</stringProp>
</WhileController>
<hashTree>
  <!-- 子要素をここに配置 -->
</hashTree>
```

#### 4. ForEach コントローラ（ForEach Controller）
```xml
<ForeachController guiclass="ForeachControlPanel" testclass="ForeachController" testname="[任意] 全件詳細ループ (ForEach Controller)" enabled="true">
  <stringProp name="ForeachController.inputVal">ITEM_ID</stringProp>
  <stringProp name="ForeachController.returnVal">CUR_ITEM_ID</stringProp>
  <boolProp name="ForeachController.useSeparator">true</boolProp>
  <!-- 範囲制限したい場合のみ startIndex / endIndex を追加 -->
  <!-- <stringProp name="ForeachController.startIndex">0</stringProp> -->
  <!-- <stringProp name="ForeachController.endIndex">5</stringProp> -->
</ForeachController>
<hashTree>
  <!-- 子要素をここに配置 -->
</hashTree>
```

#### 5. 一度だけ実行 / シンプル / ランダム順序（プロパティなし系）
```xml
<!-- 一度だけ実行コントローラ -->
<OnceOnlyController guiclass="OnceOnlyControllerGui" testclass="OnceOnlyController" testname="[任意] 初回のみ (Once Only Controller)" enabled="true"/>
<hashTree>
  <!-- 子要素をここに配置 -->
</hashTree>

<!-- シンプルコントローラ -->
<GenericController guiclass="LogicControllerGui" testclass="GenericController" testname="業務グループA" enabled="true"/>
<hashTree>
  <!-- 子要素をここに配置 -->
</hashTree>

<!-- ランダム順序コントローラ -->
<RandomOrderController guiclass="RandomOrderControllerGui" testclass="RandomOrderController" testname="[任意] 順不同実行 (Random Order Controller)" enabled="true"/>
<hashTree>
  <!-- 子要素（Simple Controller で包んだ各画面操作）をここに配置 -->
</hashTree>
```

#### 6. スループットコントローラ（Throughput Controller）
```xml
<!-- style: 1 = Percent Executions (割合%), 0 = Total Executions (総回数) -->
<ThroughputController guiclass="ThroughputControllerGui" testclass="ThroughputController" testname="[任意] 30%実行 (Throughput Controller)" enabled="true">
  <intProp name="ThroughputController.style">1</intProp>
  <boolProp name="ThroughputController.perThread">false</boolProp>
  <stringProp name="ThroughputController.maxThroughput">1</stringProp>
  <stringProp name="ThroughputController.percentThroughput">30.0</stringProp>
</ThroughputController>
<hashTree>
  <!-- 子要素をここに配置 -->
</hashTree>
```

#### 7. Switch / Random / Interleave / Runtime / Critical Section / Include
```xml
<!-- Switch コントローラ -->
<SwitchController guiclass="SwitchControllerGui" testclass="SwitchController" testname="[任意] 権限分岐 (Switch Controller)" enabled="true">
  <stringProp name="SwitchController.value">${ROLE}</stringProp>
</SwitchController>
<hashTree/>

<!-- Random コントローラ (InterleaveControl.style: 1=サブコントローラを維持[推奨], 0=無視) -->
<RandomController guiclass="RandomControlGui" testclass="RandomController" testname="[任意] ランダム1件 (Random Controller)" enabled="true">
  <intProp name="InterleaveControl.style">1</intProp>
</RandomController>
<hashTree/>

<!-- Interleave コントローラ (注意: JMeter のプロパティ名は accrossThreads で c が 2 つ) -->
<InterleaveControl guiclass="InterleaveControlGui" testclass="InterleaveControl" testname="[任意] 交互実行 (Interleave Controller)" enabled="true">
  <intProp name="InterleaveControl.style">1</intProp>
  <boolProp name="InterleaveControl.accrossThreads">false</boolProp>
</InterleaveControl>
<hashTree/>

<!-- Runtime コントローラ -->
<RunTime guiclass="RunTimeGui" testclass="RunTime" testname="[任意] 60秒反復 (Runtime Controller)" enabled="true">
  <stringProp name="RunTime.seconds">60</stringProp>
</RunTime>
<hashTree/>

<!-- Critical Section コントローラ -->
<CriticalSectionController guiclass="CriticalSectionControllerGui" testclass="CriticalSectionController" testname="[任意] 排他区間 (Critical Section Controller)" enabled="true">
  <stringProp name="CriticalSectionController.lockName">global_lock</stringProp>
</CriticalSectionController>
<hashTree/>

<!-- Include コントローラ（子要素は持たず <hashTree/> で閉じる） -->
<IncludeController guiclass="IncludeControllerGui" testclass="IncludeController" testname="[任意] 共通処理読込 (Include Controller)" enabled="true">
  <stringProp name="IncludeController.includepath">fragments/common.jmx</stringProp>
</IncludeController>
<hashTree/>
```

### XML エスケープと保存時のチェック手順
XML 内に条件式を書くときは、以下の 5 文字を必ずエスケープしてください（文字コードは **UTF-8・BOM なし**）。

<!-- cols: 16,20,82 -->
| 文字 | XML での書き方 | 使用例 |
|---|---|---|
| `&` | `&amp;` | `&&` は `&amp;&amp;` と書く |
| `<` | `&lt;` | `< 20` は `&lt; 20` と書く |
| `>` | `&gt;` | `> 0` は `&gt; 0` と書く |
| `"` | `&quot;` | `"${ITEM_ID}"` は `&quot;${ITEM_ID}&quot;` と書く |
| `'` | `&apos;` | Groovy の `'DONE'` は `&apos;DONE&apos;` と書く（テキストノード内はそのままでも可） |

編集後、JMeter で開く前に PowerShell で XML 構文エラーがないかを確認できます。
```powershell
[xml](Get-Content -Raw -Encoding UTF8 output\scrn_test_manual.jmx) | Out-Null; Write-Host 'XML OK'
```

## 9.動作確認とトラブル対処
<!-- summary: 手動追加後の段階的な検証チェックリストと、よくあるトラブル 15 選の原因・解決策 -->

### 手動追加後の 5 ステップ検証チェックリスト
<!-- cols: 10,26,82 -->
| Step | 確認項目 | 具体的な手順・合格基準 |
|---|---|---|
| 1 | **ツリーの折りたたみ確認** | 追加したコントローラ左の `v` をクリックして閉じ、囲んだつもりの全要素（思考時間含む）が一緒に隠れ、外に残すべき要素（ログアウト等）が残っているか目視確認する |
| 2 | **1 スレッド・1 ループ実行** | 共通変数 `THREADS=1`, `LOOPS=1`, `THINK_TIME_RATE=0`、結果ツリー全件表示確認（既定は全件表示）、Debug Sampler 有効化 → `Ctrl+E`（消去）→ `Ctrl+R`（開始） |
| 3 | **結果ツリーで順序・変数を検証** | 結果ツリーを上から順に追い、ループ回数・If 分岐の有無・ForEach の各要素値・Debug Sampler の変数値（`ITEM_ID_1`, `CUR_ITEM_ID`, `CSRF_TOKEN` 等）が期待どおりか確認する |
| 4 | **集計レポートで件数比を検証** | 集計レポートの `# Samples` を確認する（例: ログイン 1 件に対し 3 回ループ内の画面操作が 3 件になっているか、Error % が 0.00% か） |
| 5 | **本番設定へ戻して保存** | `THREADS`・`LOOPS`・`THINK_TIME_RATE` を元の `${__P(...)}` へ戻し、不要な Debug Sampler を無効化（長時間・多スレッド負荷でメモリを抑える場合は結果ツリー「エラーのみ」チェック ON） → `Ctrl+S` で保存。必要なら `jmeter_report.bat` で Excel レポートの集計も確認する |

### よくあるトラブル 15 選と対処法
<!-- cols: 30,36,52 -->
| 症状・トラブル | 主な原因 | 対処法 |
|---|---|---|
| **1. If Controller の中が 1 回も実行されない** | ①「変数式として解釈」が ON なのに条件に `a == b` のように生式を書いている（`${__jexl3(...)}` で包んでいない）<br>② 文字列比較で `"${VAR}"` の引用符が抜けている | 条件式を `${__jexl3("${VAR}" == "OK")}` または `${__groovy(vars.get("VAR") == "OK")}` に書き換え、Debug Sampler で変数値を確認する |
| **2. While Controller が止まらない（無限ループ）** | 終了条件の変数が更新されていない、またはエラー応答で期待値（`DONE` 等）が返らない | ① 条件に必ず `&& ${POLL_CNT} < 20` のような回数上限を追加する<br>② テスト停止ボタン（`Ctrl+.`）で停止し、結果ツリーで応答本文と抽出結果を確認する |
| **3. ForEach Controller が 1 回も回らない** | ① 前の抽出要素の Match No. が `1` のまま（`-1` になっていない）<br>② 入力変数プレフィックスに `${ITEM_ID}` と `${}` を書いてしまった<br>③ 開始インデックスに `1` と書いた（1 件目 `_1` が飛ばされる） | ① 抽出要素の Match No. を **`-1`** にする<br>② 入力変数プレフィックスは変数名だけ（`ITEM_ID`）書く<br>③ 開始インデックスは**空欄**（または `0`）にする |
| **4. Loop Controller の 2 周目から 403 / CSRF エラーになる** | フォーム表示の `GET` がループの外にあり、使い捨て CSRF トークンが 2 周目で古くなっている | フォームを表示する `GET` 画面も Loop Controller の中に含めるか、POST 後の応答に最新トークンが含まれているか確認する |
| **5. Loop Controller の中で CSV の値が毎回同じになる** | `CSV Data Set Config` がスレッドグループ直下にあるため、スレッドグループの反復単位でしか次の行へ進まない | ループ用の別 CSV を作り、**Loop Controller の直下**に新しい `CSV Data Set Config` を追加する（「7.自動生成要素との共存と注意点」参照） |
| **6. Random / Switch / Interleave でリクエストが飛ばない回がある** | 直下に `[任意] S0X 思考時間 (Flow Control Action)` が Simple Controller で包まれずに置かれ、思考時間だけが分岐先として選ばれた | 各「画面操作＋思考時間」を **Simple Controller** で 1 つに包んでから Random / Switch / Interleave の直下に置く |
| **7. Switch Controller が期待した子要素を実行しない** | ① インデックスを 1 始まりで指定した（JMeter は 0 始まり）<br>② 名前指定で子要素名と全角空白・記号が 1 文字違う | 0 始まり（`0, 1, 2...`）を確認する。名前指定なら子 Simple Controller の名前をコピー＆ペーストして完全一致させ、`default` 分岐も用意する |
| **8. Throughput Controller を 70% と 30% で並べたのに両方動いたり両方動かなかったりする** | Throughput Controller は、それぞれが自分の割合だけを見て実行するかを決める（ほかのコントローラの結果とは連動しない） | 排他比率にしたい場合は「レシピ 7B（Random Variable 1～100 + If Controller）」に変更する |
| **9. `login_mode = once` なのに業務が初回しか動かない** | 業務画面操作を誤って `[必須] ログイン・未ログインのときだけ実行 (If Controller)` の中に入れてしまった | 業務コントローラをログイン用 If Controller の**外側（下）**へ移動する |
| **10. `jmeter_report` の画面操作件数が実態の 2 倍になる** | 既存の `S0X_...`（Transaction Controller）の外側を、さらに別の Transaction Controller で囲んだ | グループ化用コントローラを **Simple Controller** に差し替える（Transaction Controller を入れ子にしない） |
| **11. `jmeter_report` で応答時間が思考時間込みで異常に長くなる** | 手動追加した Transaction Controller で「タイマー時間を含める (Include duration of timer...)」を ON にした | チェックを **OFF** にする（あわせて「親サンプルを生成」も OFF にする） |
| **12. 手動追加したログイン系リクエストがセッション切れ扱いになる** | `[必須] セッション切れ検出` の対象外ラベル先頭一覧に、手動追加リクエストのラベル先頭が含まれていない | `セッション切れ検出` のパラメータ欄 4 項目目（例: `S01_,S02_`）に、対象外にしたいリクエストのラベル先頭をカンマ区切りで追記する |
| **13. XML 直接編集後、JMeter で JMX を開くとエラーが出る** | `<要素>` と `<hashTree>` の 1 対 1 ペアが崩れた、または `&` / `<` / `"` の XML エスケープ漏れ | PowerShell の `[xml](Get-Content -Raw ...)` で構文エラー行を特定し、`<hashTree>` の閉じタグ対応とエスケープを修正する |
| **14. コントローラを無効にしたのに配下が動く／逆に全部止まった** | 親コントローラを無効（`Ctrl+T`）にすると配下すべてが無効になる。逆に親を有効にしても子個別の無効は残る | 親と子の文字色（灰色＝無効、黒＝有効）を確認し、必要な要素を `Ctrl+T` で有効化する |
| **15. `generate` を再実行したら手動編集が消えてしまった** | 同名の `output\scrn_test.jmx` に対して `generate` を実行して上書きされた | `output` フォルダ内に自動で作られた **`scrn_test.jmx.yyyyMMdd_HHmmss.bak`** の名前を `.jmx` で終わる名前に変えると、直前の手動編集版に戻せる。今後も使う設定は definition定義へ反映する |

## 10.definition反映とBase64復元
<!-- summary: 手動追加したコントローラを scrn_definition.xlsx へ逆反映する手順と、本手順書の Base64 復元方法 -->

### 手動追加したコントローラを `scrn_definition.xlsx` へ逆反映する
JMeter GUI で試行錯誤して構成が固まったら、可能な限り **`input\scrn_definition.xlsx`（definition定義）へ逆反映**しておきましょう。そうすることで、画面追加や URL 変更で `generate` を再実行しても、コントローラ構成が何度でも 1 コマンドで再現できます。

<!-- cols: 26,40,52 -->
| GUI で手動追加した構成 | `ロジックコントローラ` シートへの転記内容 | `画面一覧` の `コントローラ` 列 |
|---|---|---|
| Loop Controller（3 回、変数 `SEARCH_LOOPS`） | ID=`LC01`, 種別=`loop`, 設定値=`3`, オプション=`prop=SEARCH_LOOPS`, 適用単位=`画面操作` | 対象行すべてに `LC01` |
| Loop 内の If Controller（商品IDあり） | ID=`LC02`, 親ID=`LC01`, 種別=`if`, 設定値=`${__jexl3("${ITEM_ID}" != "NOT_FOUND")}`, オプション=`use_expression=true;evaluate_all=false` | 対象行に `LC02`（親 `LC01` は自動ネスト） |
| ForEach Controller（全件詳細） | ID=`LC03`, 種別=`foreach`, 設定値=`ITEM_ID->CUR_ITEM_ID`, オプション=`separator=true` | 前の抽出列に `ITEM_ID[-1]=...`、対象行に `LC03` |
| Throughput Controller（30%） | ID=`LC04`, 種別=`throughput`, 設定値=`30%`, オプション=`per_thread=false` | 対象行に `LC04` |
| Transaction 内の While ポーリング | ID=`LC05`, 種別=`while`, 設定値=`${__jexl3("${JOB_STATUS}" != "DONE" && ${POLL_CNT} < 20)}`, 適用単位=`リクエスト` | ポーリング Ajax 行に `LC05` |
| Random / Switch / Interleave | ID=`LC06`, 種別=`random`（または `switch` / `interleave`）※思考時間付き画面操作の Simple Controller 囲みも自動生成されます | 対象の各画面操作行に `LC06` |

### 本手順書（Excel）の再出力と Base64 からの復元方法
本手順書（`docs\JMeter_Manual_Controller_Guide.xlsx`）は、まったく同じ内容の 1 行 Base64 テキストファイル（`docs\JMeter_Manual_Controller_Guide_base64.txt`）とセットで出力されます。バイナリファイルを送れない環境や GitHub の画面上からでも、以下のコマンドでバイト単位で完全に同じ `.xlsx` を復元できます。

```
# 1. 本手順書（Excel + Base64）を再生成する
.\jmeter_scrn_tool.bat controller-guide
# （.\jmeter_scrn_tool.bat manual でも利用方法と本手順書の両方を出力します）

# 2. 同梱スクリプトで Base64 ファイルから Excel を復元する
.\jmeter_base64_decode.bat docs\JMeter_Manual_Controller_Guide_base64.txt

# 3. 既存ファイルを上書きして復元する場合
.\jmeter_base64_decode.bat docs\JMeter_Manual_Controller_Guide_base64.txt -Force

# 4. クリップボード（GitHub の Copy raw file 等）から復元する場合
.\jmeter_base64_decode.bat -Clipboard -OutFile JMeter_Manual_Controller_Guide.xlsx
```

スクリプトを使わずに PowerShell やコマンドプロンプトだけで復元する方法は次のとおりです。
```
# PowerShell（保存した Base64 ファイルから復元）
[IO.File]::WriteAllBytes("$PWD\JMeter_Manual_Controller_Guide.xlsx", [Convert]::FromBase64String((Get-Content .\docs\JMeter_Manual_Controller_Guide_base64.txt -Raw).Trim()))

# コマンドプロンプト（certutil）
certutil -decode docs\JMeter_Manual_Controller_Guide_base64.txt docs\JMeter_Manual_Controller_Guide.xlsx
```

'@

$script:FastSource = @'
using System;
using System.Collections;
using System.Collections.Generic;
using System.Globalization;
using System.IO;
using System.IO.Compression;
using System.Text;
using System.Xml;

public sealed class ScrnJmxEl {
    public string tag;
    public List<string[]> attrs;
    public List<ScrnJmxEl> kids;
    public string text;
    public ScrnJmxEl(string tag, List<string[]> attrs, List<ScrnJmxEl> kids, string text) {
        this.tag = tag;
        this.attrs = attrs;
        this.kids = kids;
        this.text = text;
    }
}

public sealed class ScrnJmxNode {
    public ScrnJmxEl elem;
    public List<ScrnJmxNode> kids;
    public ScrnJmxNode(ScrnJmxEl elem, List<ScrnJmxNode> kids) {
        this.elem = elem;
        this.kids = kids;
    }
}

public sealed class ScrnSst {
    private readonly Dictionary<string, int> _map = new Dictionary<string, int>(StringComparer.Ordinal);
    private readonly List<object[]> _items = new List<object[]>();
    public int Refs;

    public int Add(object value, int font) {
        Refs++;
        string key;
        string sv = value as string;
        if (sv != null) {
            key = "S\x01" + sv;
        } else {
            var sb = new StringBuilder();
            sb.Append("R\x01").Append(font.ToString(CultureInfo.InvariantCulture)).Append('\x01');
            var runs = (IList)value;
            for (int i = 0; i < runs.Count; i++) {
                if (i > 0) sb.Append('\x02');
                var run = (IList)runs[i];
                sb.Append(Convert.ToBoolean(run[1]) ? '1' : '0');
                sb.Append(Convert.ToString(run[0]) ?? "");
            }
            key = sb.ToString();
        }
        int idx;
        if (_map.TryGetValue(key, out idx)) return idx;
        idx = _items.Count;
        _map[key] = idx;
        _items.Add(new object[] { value, font });
        return idx;
    }

    public string BuildXml(string[] rprNormal, string[] rprBold) {
        var o = new StringBuilder(_items.Count * 48 + 256);
        o.Append("<?xml version=\"1.0\" encoding=\"UTF-8\" standalone=\"yes\"?>\n<sst xmlns=\"http://schemas.openxmlformats.org/spreadsheetml/2006/main\" count=\"");
        o.Append(Refs.ToString(CultureInfo.InvariantCulture)).Append("\" uniqueCount=\"").Append(_items.Count.ToString(CultureInfo.InvariantCulture)).Append("\">");
        for (int i = 0; i < _items.Count; i++) {
            object val = _items[i][0];
            string sv = val as string;
            if (sv != null) {
                o.Append("<si>");
                ScrnToolFast.AppendTXml(o, sv, false);
                o.Append("</si>");
            } else {
                int f = (int)_items[i][1];
                o.Append("<si>");
                var runs = (IList)val;
                for (int k = 0; k < runs.Count; k++) {
                    var run = (IList)runs[k];
                    bool bold = Convert.ToBoolean(run[1]);
                    o.Append("<r>").Append(bold ? rprBold[f] : rprNormal[f]);
                    ScrnToolFast.AppendTXml(o, Convert.ToString(run[0]) ?? "", true);
                    o.Append("</r>");
                }
                o.Append("</si>");
            }
        }
        o.Append("</sst>");
        return o.ToString();
    }
}

public static class ScrnToolFast {
    private static int[] _uDiff;
    private static int _uWide = 20;
    private static int _uDigit = 10;
    private static readonly string[] _colCache = BuildColCache();
    private static readonly string[] _indentCache = BuildIndentCache();

    private static string[] BuildColCache() {
        var a = new string[129];
        for (int i = 1; i < a.Length; i++) a[i] = ComputeColLetter(i);
        return a;
    }

    private static string[] BuildIndentCache() {
        var a = new string[32];
        for (int i = 0; i < a.Length; i++) a[i] = new string(' ', i * 2);
        return a;
    }

    private static string ComputeColLetter(int c) {
        var chars = new char[8];
        int p = 8;
        while (c > 0) {
            int rem = (c - 1) % 26;
            c = (c - 1) / 26;
            chars[--p] = (char)(65 + rem);
        }
        return new string(chars, p, 8 - p);
    }

    public static string ColLetter(int c) {
        if (c > 0 && c < _colCache.Length) return _colCache[c];
        return ComputeColLetter(c);
    }

    public static int ColIndex(string cellRef) {
        if (string.IsNullOrEmpty(cellRef)) return -1;
        int n = 0;
        for (int i = 0; i < cellRef.Length; i++) {
            char ch = cellRef[i];
            if (ch >= 'A' && ch <= 'Z') n = n * 26 + (ch - 64);
            else if (ch >= 'a' && ch <= 'z') n = n * 26 + (ch - 96);
            else break;
        }
        return n - 1;
    }

    public static void InitUnits(int upper, int digit, int lower, int punct, int latin, int hankaku, int kana, int wide) {
        _uWide = wide;
        _uDigit = digit;
        var d = new int[65536];
        int c;
        for (c = 0; c < 0x1100; c++) d[c] = latin - wide;
        for (c = 0; c < 0x80; c++) d[c] = punct - wide;
        for (c = 0x41; c <= 0x5A; c++) d[c] = upper - wide;
        for (c = 0x61; c <= 0x7A; c++) d[c] = lower - wide;
        for (c = 0x30; c <= 0x39; c++) d[c] = digit - wide;
        for (c = 0xFF61; c <= 0xFF9F; c++) d[c] = hankaku - wide;
        for (c = 0x3040; c <= 0x30FF; c++) d[c] = kana - wide;
        _uDiff = d;
    }

    public static int TextUnits(string s) {
        if (string.IsNullOrEmpty(s)) return 0;
        int[] diff = _uDiff;
        int wide = _uWide;
        int u = 0;
        int n = s.Length;
        for (int i = 0; i < n; i++) {
            char ch = s[i];
            if (ch >= 0xD800 && ch <= 0xDBFF && i + 1 < n) {
                u += wide;
                i++;
            } else {
                u += wide + diff[ch];
            }
        }
        return u;
    }

    public static int WrapLines(string text, int width) {
        if (string.IsNullOrEmpty(text)) return 1;
        long usable = (long)Math.Max(_uDigit, width * 20 - 30) * 100L;
        int[] diff = _uDiff;
        int wide = _uWide;
        long total = 0;
        int n = text.Length;
        int i = 0;
        while (true) {
            int lineU = 0;
            while (i < n) {
                char ch = text[i];
                if (ch == '\r') {
                    i++;
                    if (i < n && text[i] == '\n') i++;
                    break;
                }
                if (ch == '\n') {
                    i++;
                    break;
                }
                if (ch >= 0xD800 && ch <= 0xDBFF && i + 1 < n) {
                    lineU += wide;
                    i += 2;
                } else {
                    lineU += wide + diff[ch];
                    i++;
                }
            }
            long u = (long)lineU * 105L;
            long k = (u + usable - 1L) / usable;
            if (k < 1L) k = 1L;
            total += k;
            if (i >= n) {
                if (n > 0 && (text[n - 1] == '\n' || text[n - 1] == '\r')) total++;
                break;
            }
        }
        return (int)total;
    }

    public static string Clean(string s) {
        if (string.IsNullOrEmpty(s)) return "";
        int n = s.Length;
        int first = -1;
        for (int i = 0; i < n; i++) {
            char ch = s[i];
            if (ch == '\r' || (ch < 0x20 && ch != '\t' && ch != '\n') || ch >= 0xFFFE) {
                first = i;
                break;
            }
        }
        if (first < 0) return s;
        var sb = new StringBuilder(n);
        if (first > 0) sb.Append(s, 0, first);
        for (int i = first; i < n; i++) {
            char ch = s[i];
            if (ch == '\r') {
                sb.Append('\n');
                if (i + 1 < n && s[i + 1] == '\n') i++;
            } else if ((ch < 0x20 && ch != '\t' && ch != '\n') || ch >= 0xFFFE) {
                continue;
            } else {
                sb.Append(ch);
            }
        }
        return sb.ToString();
    }

    public static void AppendXEsc(StringBuilder sb, string s) {
        if (string.IsNullOrEmpty(s)) return;
        int n = s.Length;
        int start = 0;
        for (int i = 0; i < n; i++) {
            char ch = s[i];
            string rep = null;
            if (ch == '&') rep = "&amp;";
            else if (ch == '<') rep = "&lt;";
            else if (ch == '>') rep = "&gt;";
            else if (ch == '"') rep = "&quot;";
            else if (ch == '\'') rep = "&apos;";
            else if (ch == '\r') {
                if (i > start) sb.Append(s, start, i - start);
                sb.Append('\n');
                if (i + 1 < n && s[i + 1] == '\n') i++;
                start = i + 1;
                continue;
            } else if ((ch < 0x20 && ch != '\t' && ch != '\n') || ch >= 0xFFFE) {
                if (i > start) sb.Append(s, start, i - start);
                start = i + 1;
                continue;
            }
            if (rep != null) {
                if (i > start) sb.Append(s, start, i - start);
                sb.Append(rep);
                start = i + 1;
            }
        }
        if (start < n) sb.Append(s, start, n - start);
    }

    public static string XEsc(string s) {
        if (string.IsNullOrEmpty(s)) return "";
        var sb = new StringBuilder(s.Length + 16);
        AppendXEsc(sb, s);
        return sb.ToString();
    }

    private static bool IsHex(char c) {
        return (c >= '0' && c <= '9') || (c >= 'A' && c <= 'F') || (c >= 'a' && c <= 'f');
    }

    private static int HexVal(char c) {
        if (c <= '9') return c - '0';
        if (c <= 'F') return c - 'A' + 10;
        return c - 'a' + 10;
    }

    public static string XlEsc(string s) {
        if (string.IsNullOrEmpty(s) || s.IndexOf("_x", StringComparison.Ordinal) < 0) return s ?? "";
        int n = s.Length;
        var sb = new StringBuilder(n + 16);
        int i = 0;
        while (i < n) {
            if (i + 6 < n && s[i] == '_' && s[i + 1] == 'x' && s[i + 6] == '_' &&
                IsHex(s[i + 2]) && IsHex(s[i + 3]) && IsHex(s[i + 4]) && IsHex(s[i + 5])) {
                sb.Append("_x005F_x");
                i += 2;
            } else {
                sb.Append(s[i++]);
            }
        }
        return sb.ToString();
    }

    public static string XlUnesc(string s) {
        if (string.IsNullOrEmpty(s) || s.IndexOf("_x", StringComparison.Ordinal) < 0) return s ?? "";
        int n = s.Length;
        var raw = new StringBuilder(n);
        int i = 0;
        while (i < n) {
            if (i + 6 < n && s[i] == '_' && s[i + 1] == 'x' && s[i + 6] == '_' &&
                IsHex(s[i + 2]) && IsHex(s[i + 3]) && IsHex(s[i + 4]) && IsHex(s[i + 5])) {
                int code = (HexVal(s[i + 2]) << 12) | (HexVal(s[i + 3]) << 8) | (HexVal(s[i + 4]) << 4) | HexVal(s[i + 5]);
                raw.Append((char)code);
                i += 7;
            } else {
                raw.Append(s[i++]);
            }
        }
        string t = raw.ToString();
        bool hasSur = false;
        for (int k = 0; k < t.Length; k++) {
            if (char.IsSurrogate(t[k])) { hasSur = true; break; }
        }
        if (!hasSur) return t;
        var sb = new StringBuilder(t.Length);
        for (int k = 0; k < t.Length; k++) {
            char ch = t[k];
            if (char.IsHighSurrogate(ch) && k + 1 < t.Length && char.IsLowSurrogate(t[k + 1])) {
                sb.Append(ch).Append(t[++k]);
            } else if (char.IsSurrogate(ch)) {
                sb.Append('\uFFFD');
            } else {
                sb.Append(ch);
            }
        }
        return sb.ToString();
    }

    public static string NormalizeKey(string s) {
        if (string.IsNullOrEmpty(s)) return "";
        string n = s.Normalize(NormalizationForm.FormKC);
        var sb = new StringBuilder(n.Length);
        for (int i = 0; i < n.Length; i++) {
            char ch = n[i];
            if (!char.IsWhiteSpace(ch)) sb.Append(char.ToLowerInvariant(ch));
        }
        return sb.ToString();
    }

    public static long JavaHash(string s) {
        if (string.IsNullOrEmpty(s)) return 0L;
        int h = 0;
        unchecked {
            for (int i = 0; i < s.Length; i++) h = 31 * h + s[i];
        }
        return (long)h;
    }

    internal static void AppendTXml(StringBuilder o, string s, bool force) {
        string c = Clean(s);
        bool sp = force;
        if (!sp && c.Length > 0) {
            char c0 = c[0], c1 = c[c.Length - 1];
            if (c0 == ' ' || c0 == '\t' || c0 == '\n' || c1 == ' ' || c1 == '\t' || c1 == '\n') sp = true;
        }
        o.Append(sp ? "<t xml:space=\"preserve\">" : "<t>");
        AppendXEsc(o, XlEsc(c));
        o.Append("</t>");
    }

    private static string FmtH10(int h) {
        int a = h / 10;
        int b = h % 10;
        if (b == 0) return a.ToString(CultureInfo.InvariantCulture);
        return a.ToString(CultureInfo.InvariantCulture) + "." + b.ToString(CultureInfo.InvariantCulture);
    }

    private static bool IsValueEmpty(object val) {
        if (val == null) return true;
        string s = val as string;
        if (s != null) return s.Length == 0;
        var runs = (IList)val;
        for (int i = 0; i < runs.Count; i++) {
            var run = (IList)runs[i];
            string t = Convert.ToString(run[0]);
            if (!string.IsNullOrEmpty(t)) return false;
        }
        return true;
    }

    public static string BuildSheetXml(
        SortedDictionary<long, object> cells,
        SortedDictionary<int, int> h10,
        SortedDictionary<int, int> widths,
        IList merges,
        IList validations,
        IList links,
        int freezeRows,
        int freezeCols,
        bool selected,
        int paper,
        int fitWidth,
        IDictionary xfIndex,
        IDictionary xfFont,
        ScrnSst sst)
    {
        var byRow = new SortedDictionary<int, List<long>>();
        int maxr = 1, maxc = 1;
        foreach (long key in cells.Keys) {
            int r = (int)(key / 20000L);
            int c = (int)(key % 20000L);
            if (r > maxr) maxr = r;
            if (c > maxc) maxc = c;
            List<long> list;
            if (!byRow.TryGetValue(r, out list)) {
                list = new List<long>();
                byRow[r] = list;
            }
            list.Add(key);
        }
        var rowsSet = new SortedSet<int>(byRow.Keys);
        foreach (int r in h10.Keys) rowsSet.Add(r);

        var o = new StringBuilder(cells.Count * 40 + 1024);
        o.Append("<?xml version=\"1.0\" encoding=\"UTF-8\" standalone=\"yes\"?>\n");
        o.Append("<worksheet xmlns=\"http://schemas.openxmlformats.org/spreadsheetml/2006/main\" xmlns:r=\"http://schemas.openxmlformats.org/officeDocument/2006/relationships\">");
        o.Append("<sheetPr><pageSetUpPr fitToPage=\"1\"/></sheetPr>");
        o.Append("<dimension ref=\"A1:").Append(ColLetter(maxc)).Append(maxr.ToString(CultureInfo.InvariantCulture)).Append("\"/>");
        o.Append("<sheetViews><sheetView showGridLines=\"0\"");
        if (selected) o.Append(" tabSelected=\"1\"");
        o.Append(" workbookViewId=\"0\">");
        if (freezeRows > 0 || freezeCols > 0) {
            string tl = ColLetter(freezeCols + 1) + (freezeRows + 1).ToString(CultureInfo.InvariantCulture);
            if (freezeRows > 0 && freezeCols > 0) {
                o.Append("<pane xSplit=\"").Append(freezeCols).Append("\" ySplit=\"").Append(freezeRows).Append("\" topLeftCell=\"").Append(tl)
                 .Append("\" activePane=\"bottomRight\" state=\"frozen\"/><selection pane=\"topRight\"/><selection pane=\"bottomLeft\"/><selection pane=\"bottomRight\" activeCell=\"")
                 .Append(tl).Append("\" sqref=\"").Append(tl).Append("\"/>");
            } else if (freezeRows > 0) {
                o.Append("<pane ySplit=\"").Append(freezeRows).Append("\" topLeftCell=\"").Append(tl)
                 .Append("\" activePane=\"bottomLeft\" state=\"frozen\"/><selection pane=\"bottomLeft\" activeCell=\"")
                 .Append(tl).Append("\" sqref=\"").Append(tl).Append("\"/>");
            } else {
                o.Append("<pane xSplit=\"").Append(freezeCols).Append("\" topLeftCell=\"").Append(tl)
                 .Append("\" activePane=\"topRight\" state=\"frozen\"/><selection pane=\"topRight\" activeCell=\"")
                 .Append(tl).Append("\" sqref=\"").Append(tl).Append("\"/>");
            }
        }
        o.Append("</sheetView></sheetViews><sheetFormatPr defaultRowHeight=\"14.4\"/>");
        if (widths.Count > 0) {
            o.Append("<cols>");
            foreach (KeyValuePair<int, int> kv in widths) {
                o.Append("<col min=\"").Append(kv.Key).Append("\" max=\"").Append(kv.Key).Append("\" width=\"").Append(kv.Value).Append("\" customWidth=\"1\"/>");
            }
            o.Append("</cols>");
        }
        o.Append("<sheetData>");
        foreach (int r in rowsSet) {
            string rStr = r.ToString(CultureInfo.InvariantCulture);
            o.Append("<row r=\"").Append(rStr).Append('"');
            int ht;
            if (h10.TryGetValue(r, out ht)) o.Append(" ht=\"").Append(FmtH10(ht)).Append("\" customHeight=\"1\"");
            List<long> keys;
            if (!byRow.TryGetValue(r, out keys)) {
                o.Append("/>");
                continue;
            }
            o.Append('>');
            for (int ki = 0; ki < keys.Count; ki++) {
                long key = keys[ki];
                int c = (int)(key % 20000L);
                var entry = (IList)cells[key];
                object val = entry[0];
                string style = Convert.ToString(entry[1]);
                int sIdx = Convert.ToInt32(xfIndex[style]);
                o.Append("<c r=\"").Append(ColLetter(c)).Append(rStr).Append("\" s=\"").Append(sIdx);
                if (IsValueEmpty(val)) {
                    o.Append("\"/>");
                } else {
                    int idx = sst.Add(val, Convert.ToInt32(xfFont[style]));
                    o.Append("\" t=\"s\"><v>").Append(idx).Append("</v></c>");
                }
            }
            o.Append("</row>");
        }
        o.Append("</sheetData>");
        if (merges.Count > 0) {
            o.Append("<mergeCells count=\"").Append(merges.Count).Append("\">");
            for (int i = 0; i < merges.Count; i++) {
                var m = (IList)merges[i];
                o.Append("<mergeCell ref=\"").Append(ColLetter(Convert.ToInt32(m[1]))).Append(Convert.ToInt32(m[0]))
                 .Append(':').Append(ColLetter(Convert.ToInt32(m[3]))).Append(Convert.ToInt32(m[2])).Append("\"/>");
            }
            o.Append("</mergeCells>");
        }
        if (validations.Count > 0) {
            o.Append("<dataValidations count=\"").Append(validations.Count).Append("\">");
            for (int i = 0; i < validations.Count; i++) {
                var v = (IList)validations[i];
                o.Append("<dataValidation type=\"list\" errorStyle=\"warning\" allowBlank=\"1\" showErrorMessage=\"1\" sqref=\"")
                 .Append(Convert.ToString(v[0])).Append("\"><formula1>");
                AppendXEsc(o, "\"" + Convert.ToString(v[1]) + "\"");
                o.Append("</formula1></dataValidation>");
            }
            o.Append("</dataValidations>");
        }
        if (links.Count > 0) {
            o.Append("<hyperlinks>");
            for (int i = 0; i < links.Count; i++) {
                var l = (IList)links[i];
                string disp = Convert.ToString(l[1]);
                o.Append("<hyperlink ref=\"").Append(Convert.ToString(l[0])).Append("\" location=\"");
                AppendXEsc(o, "'" + disp.Replace("'", "''") + "'!A1");
                o.Append("\" display=\"");
                AppendXEsc(o, disp);
                o.Append("\"/>");
            }
            o.Append("</hyperlinks>");
        }
        o.Append("<pageMargins left=\"0.4\" right=\"0.4\" top=\"0.5\" bottom=\"0.5\" header=\"0.3\" footer=\"0.3\"/>");
        o.Append("<pageSetup paperSize=\"").Append(paper).Append("\" orientation=\"landscape\" fitToWidth=\"").Append(fitWidth).Append("\" fitToHeight=\"0\"/>");
        o.Append("<headerFooter><oddFooter>&amp;C&amp;P / &amp;N</oddFooter></headerFooter></worksheet>");
        return o.ToString();
    }

    private static string GetIndent(int ind) {
        if (ind >= 0 && ind < _indentCache.Length) return _indentCache[ind];
        return new string(' ', ind * 2);
    }

    private static void SerElem(ScrnJmxEl e, int ind, StringBuilder sb) {
        string pad = GetIndent(ind);
        sb.Append(pad).Append('<').Append(e.tag);
        if (e.attrs != null) {
            for (int i = 0; i < e.attrs.Count; i++) {
                string[] kv = e.attrs[i];
                sb.Append(' ').Append(kv[0]).Append("=\"");
                AppendXEsc(sb, kv[1]);
                sb.Append('"');
            }
        }
        if (e.kids != null && e.kids.Count > 0) {
            sb.Append(">\n");
            for (int i = 0; i < e.kids.Count; i++) SerElem(e.kids[i], ind + 1, sb);
            sb.Append(pad).Append("</").Append(e.tag).Append(">\n");
        } else if (e.text == null) {
            sb.Append("/>\n");
        } else {
            sb.Append('>');
            AppendXEsc(sb, e.text);
            sb.Append("</").Append(e.tag).Append(">\n");
        }
    }

    private static void SerNodes(List<ScrnJmxNode> nodes, int ind, StringBuilder sb) {
        string pad = GetIndent(ind);
        for (int i = 0; i < nodes.Count; i++) {
            ScrnJmxNode nd = nodes[i];
            SerElem(nd.elem, ind, sb);
            if (nd.kids != null && nd.kids.Count > 0) {
                sb.Append(pad).Append("<hashTree>\n");
                SerNodes(nd.kids, ind + 1, sb);
                sb.Append(pad).Append("</hashTree>\n");
            } else {
                sb.Append(pad).Append("<hashTree/>\n");
            }
        }
    }

    public static string SerializeJmx(ScrnJmxNode plan, string jmeterVersion) {
        var sb = new StringBuilder(32768);
        sb.Append("<?xml version=\"1.0\" encoding=\"UTF-8\"?>\n");
        sb.Append("<jmeterTestPlan version=\"1.2\" properties=\"5.0\" jmeter=\"").Append(jmeterVersion).Append("\">\n");
        sb.Append("  <hashTree>\n");
        var root = new List<ScrnJmxNode>(1);
        root.Add(plan);
        SerNodes(root, 2, sb);
        sb.Append("  </hashTree>\n</jmeterTestPlan>\n");
        return sb.ToString();
    }

    private static XmlReaderSettings CreateXmlSettings() {
        var s = new XmlReaderSettings();
        s.DtdProcessing = DtdProcessing.Prohibit;
        s.XmlResolver = null;
        return s;
    }

    private static void ReadXlTextInto(XmlReader r, StringBuilder sb) {
        if (r.IsEmptyElement) {
            r.Read();
            return;
        }
        int depth = r.Depth;
        if (!r.Read()) return;
        while (!(r.NodeType == XmlNodeType.EndElement && r.Depth == depth)) {
            if (r.NodeType == XmlNodeType.Element) {
                string ln = r.LocalName;
                if (ln == "rPh") {
                    r.Skip();
                    continue;
                }
                if (ln == "t") {
                    sb.Append(r.ReadElementContentAsString());
                    continue;
                }
            }
            if (!r.Read()) break;
        }
        r.Read();
    }

    private static string GetXlPart(string target) {
        string p = target.StartsWith("/", StringComparison.Ordinal) ? target.TrimStart('/') : ("xl/" + target);
        var parts = p.Split('/');
        var outList = new List<string>(parts.Length);
        for (int i = 0; i < parts.Length; i++) {
            string seg = parts[i];
            if (seg.Length == 0 || seg == ".") continue;
            if (seg == "..") {
                if (outList.Count > 0 && outList[outList.Count - 1] != "..") outList.RemoveAt(outList.Count - 1);
                else outList.Add("..");
                continue;
            }
            outList.Add(seg);
        }
        return outList.Count == 0 ? "." : string.Join("/", outList.ToArray());
    }

    private static List<string> ReadSharedStrings(ZipArchive zip, string displayPath) {
        var list = new List<string>();
        var entry = zip.GetEntry("xl/sharedStrings.xml");
        if (entry == null) return list;
        var sb = new StringBuilder();
        using (var st = entry.Open())
        using (var r = XmlReader.Create(st, CreateXmlSettings())) {
            try {
                while (r.Read()) {
                    if (r.NodeType == XmlNodeType.Element && r.LocalName == "si") {
                        sb.Length = 0;
                        ReadXlTextInto(r, sb);
                        list.Add(XlUnesc(sb.ToString()));
                        // ReadXlTextInto advanced past </si>; check if current node is already next <si>
                        while (r.NodeType == XmlNodeType.Element && r.LocalName == "si") {
                            sb.Length = 0;
                            ReadXlTextInto(r, sb);
                            list.Add(XlUnesc(sb.ToString()));
                        }
                    }
                }
            } catch (XmlException ex) {
                throw new InvalidOperationException("Excel ファイルの XML が正しくありません: " + displayPath + "（xl/sharedStrings.xml / " + ex.Message + "）");
            }
        }
        return list;
    }

    private static List<object> ReadSheetRows(ZipArchiveEntry entry, string partName, string displayPath, List<string> shared, List<string> problems) {
        var rows = new List<object>();
        var colAt = new Dictionary<string, int>(StringComparer.Ordinal);
        var cells = new Dictionary<int, string>();
        var isb = new StringBuilder();
        using (var st = entry.Open())
        using (var r = XmlReader.Create(st, CreateXmlSettings())) {
            try {
                int lastRow = 0;
                bool inSheetData = false;
                int sheetDataDepth = -1;
                while (r.Read()) {
                    if (r.NodeType == XmlNodeType.EndElement && inSheetData && r.Depth == sheetDataDepth && r.LocalName == "sheetData") {
                        inSheetData = false;
                        continue;
                    }
                    if (r.NodeType != XmlNodeType.Element) continue;
                    if (!inSheetData) {
                        if (r.LocalName == "sheetData" && !r.IsEmptyElement) {
                            inSheetData = true;
                            sheetDataDepth = r.Depth;
                        }
                        continue;
                    }
                    if (r.LocalName != "row") continue;
                    string rAttr = r.GetAttribute("r");
                    int rnum;
                    if (!string.IsNullOrEmpty(rAttr) && int.TryParse(rAttr, NumberStyles.None, CultureInfo.InvariantCulture, out rnum)) {
                        // ok
                    } else {
                        rnum = lastRow + 1;
                    }
                    lastRow = rnum;
                    if (r.IsEmptyElement) {
                        rows.Add(new object[] { rnum, new string[0] });
                        continue;
                    }
                    int rowDepth = r.Depth;
                    cells.Clear();
                    int nextc = 0;
                    int maxc = -1;
                    if (!r.Read()) break;
                    while (!(r.NodeType == XmlNodeType.EndElement && r.Depth == rowDepth)) {
                        if (r.NodeType == XmlNodeType.Element && r.LocalName == "c") {
                            string cellRef = r.GetAttribute("r") ?? "";
                            string t = r.GetAttribute("t") ?? "";
                            int ci;
                            if (cellRef.Length > 0) {
                                int cut = cellRef.Length;
                                while (cut > 0 && cellRef[cut - 1] >= '0' && cellRef[cut - 1] <= '9') cut--;
                                string letters = cut == cellRef.Length ? cellRef : cellRef.Substring(0, cut);
                                if (!colAt.TryGetValue(letters, out ci)) {
                                    ci = ColIndex(letters);
                                    colAt[letters] = ci;
                                }
                            } else {
                                ci = nextc;
                            }
                            if (ci < 0) ci = nextc;
                            nextc = ci + 1;
                            if (cellRef.Length == 0) cellRef = ColLetter(ci + 1) + rnum.ToString(CultureInfo.InvariantCulture);

                            string val = "";
                            if (!r.IsEmptyElement) {
                                int cDepth = r.Depth;
                                bool hasv = false, hasf = false;
                                string v = "";
                                bool gotInline = false;
                                if (r.Read()) {
                                    while (!(r.NodeType == XmlNodeType.EndElement && r.Depth == cDepth)) {
                                        if (r.NodeType == XmlNodeType.Element) {
                                            string ln = r.LocalName;
                                            if (t == "inlineStr" && ln == "is") {
                                                isb.Length = 0;
                                                ReadXlTextInto(r, isb);
                                                gotInline = true;
                                                continue;
                                            } else if (ln == "v") {
                                                hasv = true;
                                                v = r.ReadElementContentAsString();
                                                continue;
                                            } else if (ln == "f") {
                                                hasf = true;
                                                r.Skip();
                                                continue;
                                            } else {
                                                r.Skip();
                                                continue;
                                            }
                                        }
                                        if (!r.Read()) break;
                                    }
                                }
                                if (t == "inlineStr") {
                                    val = gotInline ? XlUnesc(isb.ToString()) : "";
                                } else {
                                    if (hasf && !hasv && problems != null) {
                                        problems.Add("セル " + cellRef + " の数式に計算結果がありません（Excel で開いて保存し直してください）");
                                    }
                                    if (t == "s") {
                                        int idx;
                                        if (int.TryParse(v.Trim(), NumberStyles.Integer, CultureInfo.InvariantCulture, out idx) && idx >= 0 && idx < shared.Count) {
                                            val = shared[idx];
                                        } else {
                                            if (problems != null) problems.Add("セル " + cellRef + " の共有文字列の参照（" + v.Trim() + "）が正しくありません");
                                            val = "";
                                        }
                                    } else if (t == "b") {
                                        val = v.Trim() == "1" ? "TRUE" : "FALSE";
                                    } else if (t == "e") {
                                        if (problems != null) problems.Add("セル " + cellRef + " がエラー値（" + v.Trim() + "）です");
                                        val = v;
                                    } else if (t == "str") {
                                        val = XlUnesc(v);
                                    } else {
                                        val = v;
                                    }
                                }
                            }
                            cells[ci] = val;
                            if (ci > maxc) maxc = ci;
                        }
                        if (!r.Read()) break;
                    }
                    var arr = new string[maxc + 1];
                    for (int k = 0; k <= maxc; k++) {
                        string cv;
                        arr[k] = cells.TryGetValue(k, out cv) ? cv : "";
                    }
                    rows.Add(new object[] { rnum, arr });
                }
            } catch (XmlException ex) {
                throw new InvalidOperationException("Excel ファイルの XML が正しくありません: " + displayPath + "（" + partName + " / " + ex.Message + "）");
            }
        }
        return rows;
    }

    public static List<object> ReadXlsx(string fullPath, string displayPath, string[] skipNormNames, string[] onlyNormNames) {
        FileStream fs = null;
        ZipArchive zip = null;
        try {
            fs = new FileStream(fullPath, FileMode.Open, FileAccess.Read, FileShare.ReadWrite);
            zip = new ZipArchive(fs, ZipArchiveMode.Read);
        } catch (Exception) {
            if (fs != null) fs.Dispose();
            throw new InvalidOperationException("Excel ファイルを開けません（.xlsx 形式で保存してください）: " + displayPath);
        }
        try {
            var wbEntry = zip.GetEntry("xl/workbook.xml");
            var relsEntry = zip.GetEntry("xl/_rels/workbook.xml.rels");
            if (wbEntry == null || relsEntry == null) {
                throw new InvalidOperationException("Excel ファイルの形式が正しくありません: " + displayPath);
            }
            var relmap = new Dictionary<string, string>(StringComparer.Ordinal);
            using (var st = relsEntry.Open())
            using (var r = XmlReader.Create(st, CreateXmlSettings())) {
                try {
                    while (r.Read()) {
                        if (r.NodeType == XmlNodeType.Element && r.LocalName == "Relationship") {
                            string id = r.GetAttribute("Id");
                            string target = r.GetAttribute("Target");
                            if (!string.IsNullOrEmpty(id)) relmap[id] = target ?? "";
                        }
                    }
                } catch (XmlException ex) {
                    throw new InvalidOperationException("Excel ファイルの XML が正しくありません: " + displayPath + "（xl/_rels/workbook.xml.rels / " + ex.Message + "）");
                }
            }
            var sheetDefs = new List<string[]>();
            using (var st = wbEntry.Open())
            using (var r = XmlReader.Create(st, CreateXmlSettings())) {
                try {
                    while (r.Read()) {
                        if (r.NodeType == XmlNodeType.Element && r.LocalName == "sheet") {
                            string name = r.GetAttribute("name") ?? "";
                            string rid = "";
                            if (r.MoveToFirstAttribute()) {
                                do {
                                    if (r.LocalName == "id" && !string.IsNullOrEmpty(r.NamespaceURI)) {
                                        rid = r.Value;
                                        break;
                                    }
                                } while (r.MoveToNextAttribute());
                                r.MoveToElement();
                            }
                            string target;
                            if (!string.IsNullOrEmpty(rid) && relmap.TryGetValue(rid, out target) && !string.IsNullOrEmpty(target)) {
                                sheetDefs.Add(new string[] { name, GetXlPart(target) });
                            }
                        }
                    }
                } catch (XmlException ex) {
                    throw new InvalidOperationException("Excel ファイルの XML が正しくありません: " + displayPath + "（xl/workbook.xml / " + ex.Message + "）");
                }
            }
            HashSet<string> skipSet = null;
            if (skipNormNames != null && skipNormNames.Length > 0) {
                skipSet = new HashSet<string>(skipNormNames, StringComparer.Ordinal);
            }
            HashSet<string> onlySet = null;
            if (onlyNormNames != null && onlyNormNames.Length > 0) {
                onlySet = new HashSet<string>(onlyNormNames, StringComparer.Ordinal);
            }
            List<string> shared = null;
            var result = new List<object>();
            for (int i = 0; i < sheetDefs.Count; i++) {
                string name = sheetDefs[i][0];
                string part = sheetDefs[i][1];
                string norm = NormalizeKey(name);
                if (onlySet != null && !onlySet.Contains(norm)) continue;
                if (skipSet != null && skipSet.Contains(norm)) continue;
                if (shared == null) shared = ReadSharedStrings(zip, displayPath);
                var entry = zip.GetEntry(part);
                var problems = new List<string>();
                List<object> rows;
                if (entry != null) {
                    rows = ReadSheetRows(entry, part, displayPath, shared, problems);
                } else {
                    rows = new List<object>();
                    problems.Add("シートの XML（" + part + "）がありません");
                }
                result.Add(new object[] { name, rows, problems });
            }
            return result;
        } finally {
            zip.Dispose();
            fs.Dispose();
        }
    }
}
'@

function Initialize-Fast {
    Add-Type -AssemblyName System.IO.Compression
    if ('ScrnToolFast' -as [type]) { return }
    $options = @{ TypeDefinition = $script:FastSource }
    if ($PSVersionTable.PSVersion.Major -lt 6) { $options.ReferencedAssemblies = @('System.Core', 'System.Xml', 'System.IO.Compression') }
    $tmp = $null
    try {
        if ($env:LOCALAPPDATA) {
            $dir = [System.IO.Path]::Combine($env:LOCALAPPDATA, 'JMeterScrnTool', 'cache')
            $sha = [System.Security.Cryptography.SHA256]::Create()
            try { $hash = $sha.ComputeHash($script:Utf8NoBom.GetBytes($script:FastSource)) } finally { $sha.Dispose() }
            $runtime = 'ScrnToolFast_' + [Environment]::Version + '_'
            $dll = [System.IO.Path]::Combine($dir, $runtime + [BitConverter]::ToString($hash, 0, 8).Replace('-', '') + '.dll')
            if (-not [System.IO.File]::Exists($dll)) {
                [void][System.IO.Directory]::CreateDirectory($dir)
                $tmp = [System.IO.Path]::Combine($dir, 'tmp_' + [Guid]::NewGuid().ToString('N') + '.dll')
                Add-Type @options -OutputAssembly $tmp -OutputType Library
                try { [System.IO.File]::Move($tmp, $dll) } catch { if (-not [System.IO.File]::Exists($dll)) { throw } }
                foreach ($old in [System.IO.Directory]::GetFiles($dir, $runtime + '*.dll')) {
                    if ($old -ne $dll) { try { [System.IO.File]::Delete($old) } catch { } }
                }
            }
            [void][System.Reflection.Assembly]::LoadFrom($dll)
        }
    } catch {
        # 下でメモリ内にコンパイルする
    } finally {
        if ($tmp -and [System.IO.File]::Exists($tmp)) { try { [System.IO.File]::Delete($tmp) } catch { } }
    }
    if (-not ('ScrnToolFast' -as [type])) { Add-Type @options }
}

function Initialize-Spec {
    if ($script:SpecReady) { return }
    Initialize-Fast
    $script:Spec = $script:SpecJson | ConvertFrom-Json
    $script:Tool = $script:Spec.tool
    $script:Xl = $script:Spec.xlsx
    $script:Tpl = $script:Spec.template
    $script:U = $script:Xl.units
    $script:UUpper = [int]$script:U.upper; $script:UDigit = [int]$script:U.digit; $script:ULower = [int]$script:U.lower
    $script:UPunct = [int]$script:U.punct; $script:ULatin = [int]$script:U.latin; $script:UHankaku = [int]$script:U.hankaku
    $script:UKana = [int]$script:U.kana; $script:UWide = [int]$script:U.wide
    [ScrnToolFast]::InitUnits($script:UUpper, $script:UDigit, $script:ULower, $script:UPunct, $script:ULatin, $script:UHankaku, $script:UKana, $script:UWide)
    $script:XfIndex = @{}
    $script:XfFont = @{}
    $xfi = 0
    foreach ($x in $script:Spec.styles.xfs) { $script:XfIndex[[string]$x[0]] = $xfi; $script:XfFont[[string]$x[0]] = [int]$x[1]; $xfi++ }
    $fn = [string]$script:Xl.font_name
    $fList = @($script:Spec.styles.fonts)
    $script:RPrNormal = New-Object string[] $fList.Count
    $script:RPrBold = New-Object string[] $fList.Count
    for ($fi = 0; $fi -lt $fList.Count; $fi++) {
        $f = $fList[$fi]
        $baseB = [bool](Get-Prop $f 'b' $false)
        $tail = '<sz val="' + [string]$f.sz + '"/><color rgb="' + $f.color + '"/><rFont val="' + $fn + '"/><family val="3"/><charset val="128"/></rPr>'
        $script:RPrNormal[$fi] = '<rPr>' + $(if ($baseB) { '<b/>' } else { '' }) + $tail
        $script:RPrBold[$fi] = '<rPr><b/>' + $tail
    }
    $script:N = $script:Spec.names
    $script:CM = $script:Spec.comments
    $script:SC = $script:Spec.scripts
    $script:Wup = $script:Spec.warmup
    $script:SpecReady = $true
}

$script:NsMain = 'http://schemas.openxmlformats.org/spreadsheetml/2006/main'
$script:NsRel = 'http://schemas.openxmlformats.org/officeDocument/2006/relationships'
$script:Ord = [System.StringComparison]::Ordinal
$script:Inv = [System.Globalization.CultureInfo]::InvariantCulture

# ----------------------------------------------------------------------------- console / errors / text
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
# 改行コードを LF にそろえる（CRLF・CR → LF）
function NormNl([string]$s) { return $s.Replace("`r`n", "`n").Replace("`r", "`n") }
# 改行をそろえ、XML 1.0 に書けない制御文字を取り除く
function Clean([string]$s) { return [ScrnToolFast]::Clean($s) }
# XML の属性値・テキストに書けるようにエスケープする（& < > " '）
function XEsc([string]$s) { return [ScrnToolFast]::XEsc($s) }
# ひな形の @@キー@@ を値に置き換える（キーの昇順。sh 版と同じ順）
function Fill([string]$t, $values) {
    $s = $t
    $keys = [System.Collections.Generic.List[string]]::new([string[]]@($values.Keys))
    $keys.Sort([System.StringComparer]::Ordinal)
    foreach ($k in $keys) { $s = $s.Replace('@@' + $k + '@@', [string]$values[$k]) }
    return $s
}
# 見出し・設定値の比較用に正規化する（NFKC で全角 / 半角をそろえ、空白を除いて小文字にする）
function NormalizeKey([string]$s) { return [ScrnToolFast]::NormalizeKey($s) }
# Java の String.hashCode() と同じ値（JMeter が検証文字列のプロパティ名に使う）
function JavaHash([string]$s) { return [ScrnToolFast]::JavaHash($s) }
# 文字列の幅（Excel の列幅の 1/20 単位。サロゲートペアは全角 1 文字として数える）
function TextUnits([string]$s) { return [ScrnToolFast]::TextUnits($s) }
# 列幅 $width のセルで折り返したときの行数（行の高さの計算に使う。5% の余裕を見込む）
function WrapLines([string]$text, [int]$width) { return [ScrnToolFast]::WrapLines($text, $width) }
# 行数 → 行の高さ（0.1 ポイント単位。上限 max_h10）
function RowH10([int]$lines, $pad = $null) {
    if ($null -eq $pad) { $pad = [int]$script:Xl.pad_h10 }
    return [int][Math]::Min($lines * [int]$script:Xl.line_h10 + [int]$pad, [int]$script:Xl.max_h10)
}
# 今日の日付（yyyy-MM-dd）
function Get-Today { return (Get-Date).ToString('yyyy-MM-dd', $script:Inv) }
# 現在の日時（yyyyMMdd_HHmmss。退避ファイル・結果フォルダの名前に使う）
function Get-Stamp { return (Get-Date).ToString('yyyyMMdd_HHmmss', $script:Inv) }

# ----------------------------------------------------------------------------- files / csv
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
    $body = $script:Utf8NoBom.GetBytes($text)
    if ($bom) {
        $out = New-Object byte[] ($body.Length + 3)
        $out[0] = 0xEF; $out[1] = 0xBB; $out[2] = 0xBF
        [System.Buffer]::BlockCopy($body, 0, $out, 3, $body.Length)
        return , $out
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
    $rows = [System.Collections.Generic.List[object]]::new()
    $row = [System.Collections.Generic.List[string]]::new()
    $field = [System.Text.StringBuilder]::new()
    $d = [int][char]$delim
    $marks = [char[]]@([char]$delim, [char]34, [char]10)
    $inq = $false
    $started = $false
    $line = 1
    $qline = 1
    $i = 0
    $n = $text.Length
    while ($i -lt $n) {
        # 次の区切り（引用符の中では "、外では 区切り文字・"・改行）までを、1 文字ずつではなくまとめて取り込む
        if ($inq) {
            $j = $text.IndexOf([char]34, $i)
            if ($j -lt 0) { break }
            if ($j -gt $i) {
                $part = $text.Substring($i, $j - $i)
                [void]$field.Append($part)
                $line += $part.Split([char]10).Length - 1
            }
            $i = $j + 1
            if ($i -lt $n -and [int]$text[$i] -eq 34) { [void]$field.Append('"'); $i++ } else { $inq = $false }
            continue
        }
        $j = $text.IndexOfAny($marks, $i)
        if ($j -lt 0) { $j = $n }
        if ($j -gt $i) { [void]$field.Append($text, $i, $j - $i); $started = $true; $i = $j; continue }
        $c = [int]$text[$i]
        if ($c -eq 10) { $line++ }
        if ($c -eq 34 -and $field.Length -eq 0) {
            $inq = $true; $started = $true; $qline = $line
        } elseif ($c -eq $d) {
            $row.Add($field.ToString()); [void]$field.Clear(); $started = $true
        } elseif ($c -eq 10) {
            $row.Add($field.ToString()); $rows.Add($row.ToArray())
            if ($limit -gt 0 -and $rows.Count -ge $limit) { return ,$rows }
            $row = [System.Collections.Generic.List[string]]::new()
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

# ----------------------------------------------------------------------------- xlsx reader
function Xl-Unescape([string]$s) { return [ScrnToolFast]::XlUnesc($s) }
function Xl-Escape([string]$s) { return [ScrnToolFast]::XlEsc($s) }
# セル番地（例: AB12）→ 列番号（0 始まり。列の文字が無ければ -1）
function ColIndex([string]$ref) { return [ScrnToolFast]::ColIndex($ref) }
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
# xlsx（ZIP + XML）をストリーミングで読み、@(シート名, 行の一覧) の一覧を返す。読めないセルは $script:XlsxProblems に記録する
function Read-Xlsx([string]$path, [string[]]$skipSheets = $null, [string[]]$onlySheets = $null) {
    $full = FullPath $path
    $skipNorm = $null
    if ($null -ne $skipSheets -and $skipSheets.Length -gt 0) {
        $skipNorm = New-Object string[] $skipSheets.Length
        for ($i = 0; $i -lt $skipSheets.Length; $i++) { $skipNorm[$i] = NormalizeKey $skipSheets[$i] }
    }
    $onlyNorm = $null
    if ($null -ne $onlySheets -and $onlySheets.Length -gt 0) {
        $onlyNorm = New-Object string[] $onlySheets.Length
        for ($i = 0; $i -lt $onlySheets.Length; $i++) { $onlyNorm[$i] = NormalizeKey $onlySheets[$i] }
    }
    try {
        $rawSheets = [ScrnToolFast]::ReadXlsx($full, $path, $skipNorm, $onlyNorm)
    } catch {
        if ($null -ne $_.Exception.InnerException -and $_.Exception.InnerException -is [System.InvalidOperationException]) {
            throw (New-ToolError $_.Exception.InnerException.Message)
        }
        throw
    }
    $sheets = New-Object System.Collections.Generic.List[object]
    foreach ($entry in $rawSheets) {
        $sname = [string]$entry[0]
        $sheets.Add(@($sname, $entry[1]))
        $script:XlsxProblems[$full + "`n" + $sname] = $entry[2]
    }
    return ,$sheets
}

# ----------------------------------------------------------------------------- xlsx writer（Meiryo UI・モノトーン）
# 列番号（1 始まり）→ 列の文字（1 → A、27 → AA）
function ColLetter([int]$c) { return [ScrnToolFast]::ColLetter($c) }
# 行・列（1 始まり）→ セル番地（例: B3）
function CRef([int]$r, [int]$c) { return ([ScrnToolFast]::ColLetter($c) + [string]$r) }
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
# シートの XML（列幅・行・結合・入力規則・シート内リンク・印刷設定）を作る
function Sheet-Xml($sh, $sst) {
    return [ScrnToolFast]::BuildSheetXml(
        $sh.Cells, $sh.H10, $sh.Widths, $sh.Merges, $sh.Validations, $sh.Links,
        [int]$sh.FreezeRows, [int]$sh.FreezeCols, [bool]$sh.Selected, [int]$sh.Paper, [int]$sh.FitWidth,
        $script:XfIndex, $script:XfFont, $sst)
}
# 共有文字列（sst）の入れ物を作る
function New-Sst { return (New-Object ScrnSst) }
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
    $sstXml = $sst.BuildXml($script:RPrNormal, $script:RPrBold)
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
            $enc = $script:Utf8NoBom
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
            } catch [System.UnauthorizedAccessException] {
                # Windows では通常の書き込みが可能でも、置換時の権限のコピーだけが拒否されることがある。
                # 所有者・グループ・アクセス規則が既に同じ通常ファイルに限り、メタデータの再適用を省いて再試行する。
                if ($env:OS -ne 'Windows_NT' -or ([IO.File]::GetAttributes($fullX) -band
                    ([IO.FileAttributes]::ReadOnly -bor [IO.FileAttributes]::ReparsePoint -bor [IO.FileAttributes]::Encrypted))) { throw }
                $getAcl = {
                    param([string]$file)
                    $acl = if ($PSVersionTable.PSEdition -eq 'Desktop') { [IO.File]::GetAccessControl($file) }
                           else { [IO.FileSystemAclExtensions]::GetAccessControl([IO.FileInfo]$file) }
                    return $acl.GetSecurityDescriptorSddlForm([System.Security.AccessControl.AccessControlSections]::All)
                }
                $destAcl = & $getAcl $fullX
                if (-not $destAcl -or $destAcl -cne (& $getAcl $tmpX)) { throw }
                [System.IO.File]::Replace($tmpX, $fullX, [NullString]::Value, $true)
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

# ----------------------------------------------------------------------------- markdown -> sheets
$script:ListRe = '^(\s*)([-*]|[0-9]+\.)\s+(.*)$'
# Markdown の表の 1 行をセルに分ける（\| はセルの中の | として残す）
function Md-SplitRow([string]$line) {
    $s = $line.Trim()
    if ($s.StartsWith('|', $script:Ord)) { $s = $s.Substring(1) }
    if ($s.EndsWith('|', $script:Ord) -and -not $s.EndsWith('\|', $script:Ord)) { $s = $s.Substring(0, $s.Length - 1) }
    # \| は、いったん本文に現れない文字（U+0001）に置き換えてから | で分ける
    $mark = [string][char]1
    $cells = $s.Replace('\|', $mark).Split([char]'|')
    for ($k = 0; $k -lt $cells.Length; $k++) { $cells[$k] = $cells[$k].Replace($mark, '\|').Trim() }
    return ,$cells
}
# 行内の文字列の <br>（$br のとき）と \| を、改行と | に戻す
function Md-Fix([string]$t, [bool]$br) {
    if ($br) { $t = $t.Replace('<br>', "`n") }
    return $t.Replace('\|', '|')
}
# Markdown の行内の書式（`コード`・**太字**・リンク・<br>）を、文字列または @(文字列, 太字か) の並びにする
function Md-Inline([string]$text) {
    $text = [regex]::Replace($text, '\[([^\]]+)\]\(([^)]+)\)', '$1 ($2)')
    $runs = [System.Collections.Generic.List[object]]::new()
    $pos = 0
    foreach ($m in [regex]::Matches($text, '`([^`]*)`|\*\*(.+?)\*\*')) {
        if ($m.Index -gt $pos) { $runs.Add(@((Md-Fix $text.Substring($pos, $m.Index - $pos) $true), $false)) }
        if ($m.Groups[1].Success) { $runs.Add(@((Md-Fix $m.Groups[1].Value $false), $false)) }
        else { $runs.Add(@((Md-Fix $m.Groups[2].Value $true), $true)) }
        $pos = $m.Index + $m.Length
    }
    if ($pos -lt $text.Length) { $runs.Add(@((Md-Fix $text.Substring($pos) $true), $false)) }
    $merged = [System.Collections.Generic.List[object]]::new()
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
                $s2.StartsWith('>', $script:Ord) -or ($para.Count -gt 0 -and $s2.StartsWith('#', $script:Ord)) -or [regex]::IsMatch($lines[$i], $script:ListRe)) { break }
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

# ----------------------------------------------------------------------------- settings / url helpers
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
# クエリを「Parameters」タブに置くメソッド（GET 以外はクエリを URL に付ける）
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
# 引用符（" と '。\" と \' は文字）の中の括弧は、式の終わりではない
function Close-Brace([string]$s, [int]$i) {
    $depth = 0
    $j = $i + 1
    $n = $s.Length
    while ($j -lt $n) {
        $ch = $s[$j]
        if ($ch -ceq '"' -or $ch -ceq "'") {
            $q = $ch
            $j++
            while ($j -lt $n) {
                if ($s[$j] -ceq '\') { $j += 2; continue }
                if ($s[$j] -ceq $q) { break }
                $j++
            }
        } elseif ($ch -ceq '{') { $depth++ }
        elseif ($ch -ceq '}') { $depth--; if ($depth -eq 0) { return $j } }
        $j++
    }
    # 値の中に閉じていない引用符（例: Don't）がある場合は、引用符を特別扱いせず波括弧の深さだけで探す
    $depth = 0
    $j = $i + 1
    while ($j -lt $n) {
        $ch = $s[$j]
        if ($ch -ceq '{') { $depth++ }
        elseif ($ch -ceq '}') { $depth--; if ($depth -eq 0) { return $j } }
        $j++
    }
    return -1
}
# 設定 content_encoding の文字コード名 → .NET の Encoding。Java だけの名前（Windows-31J・MS932）は CP932 として扱う。使えない名前は UTF-8
function Get-ContentEncoding([string]$name) {
    $k = [regex]::Replace($name.Trim().ToLowerInvariant(), '[-_ ]', '')
    if ($k -ceq '' -or $k -ceq 'utf8') { return (New-Object System.Text.UTF8Encoding($false)) }
    if (@('windows31j', 'ms932', 'cp932', 'cswindows31j', 'shiftjis', 'sjis', 'xsjis') -ccontains $k) { return [System.Text.Encoding]::GetEncoding(932) }
    try { return [System.Text.Encoding]::GetEncoding($name.Trim()) } catch {
        Write-Warn ('設定 content_encoding: 「' + $name + '」の文字コードをこのツールでは変換できないため、URL に付けるクエリは UTF-8 でエンコードします（JMeter にはこの名前をそのまま設定します）')
        return (New-Object System.Text.UTF8Encoding($false))
    }
}
$script:ContentEnc = New-Object System.Text.UTF8Encoding($false)
# URL エンコード（$safe の文字・${...}・既にある %XX はそのまま残す）。文字コードの指定がなければ UTF-8（パス）
function Pct-Encode([string]$s, [string]$safe, $enc = $null) {
    $out = New-Object System.Text.StringBuilder
    $i = 0
    $n = $s.Length
    if ($null -eq $enc) { $enc = New-Object System.Text.UTF8Encoding($false) }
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
        foreach ($b in $enc.GetBytes($s.Substring($i, $len))) { [void]$out.Append('%' + ([int]$b).ToString('X2', $script:Inv)) }
        $i += $len
    }
    return $out.ToString()
}
function Pct-Decode([string]$s) {
    # %XX（設定 content_encoding の文字コード）を戻す。その文字コードとして読めない場合は元の文字列のまま
    if (-not [regex]::IsMatch($s, $script:PctRe)) { return $s }
    $bytes = New-Object System.Collections.Generic.List[byte]
    $enc = $script:ContentEnc
    $i = 0
    while ($i -lt $s.Length) {
        if ($s[$i] -ceq '%' -and $i + 2 -lt $s.Length + 0 -and [regex]::IsMatch($s.Substring($i, [Math]::Min(3, $s.Length - $i)), '^%[0-9A-Fa-f]{2}')) {
            $bytes.Add([Convert]::ToByte($s.Substring($i + 1, 2), 16)); $i += 3; continue
        }
        $len = 1
        if ([char]::IsHighSurrogate($s[$i]) -and $i + 1 -lt $s.Length -and [char]::IsLowSurrogate($s[$i + 1])) { $len = 2 }
        $bytes.AddRange([byte[]]$enc.GetBytes($s.Substring($i, $len)))
        $i += $len
    }
    try { return [System.Text.Encoding]::GetEncoding($enc.CodePage, [System.Text.EncoderFallback]::ExceptionFallback, [System.Text.DecoderFallback]::ExceptionFallback).GetString($bytes.ToArray()) } catch { return $s }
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
    # ただし名前だけに %XX があり値に ${変数} がある場合は、名前を復号できるなら復号して always_encode=true を保つ。
    # multipart は @ファイルパス を除き %XX を戻した文字列をそのまま送る
    $out = New-Object System.Collections.Generic.List[object]
    foreach ($x in $pairs) {
        $k = [string]$x[0]
        $v = [string]$x[1]
        if ($multipart) {
            $dv = if ($v.StartsWith('@', $script:Ord) -and $v.Length -gt 1) { $v } else { Pct-Decode $v }
            $out.Add(@((Pct-Decode $k), $dv, $false))
        } elseif ([regex]::IsMatch($v, $script:PctRe)) {
            $out.Add(@((Pct-Encode $k $script:QuerySafe $script:ContentEnc), (Pct-Encode $v $script:QuerySafe $script:ContentEnc), $false))
        } elseif ([regex]::IsMatch($k, $script:PctRe)) {
            if ($v.Contains('${')) {
                $dk = Pct-Decode $k
                if ($dk -cne $k -and -not [regex]::IsMatch($dk, $script:PctRe)) {
                    $out.Add(@($dk, $v, $true))
                    continue
                }
            }
            $out.Add(@((Pct-Encode $k $script:QuerySafe $script:ContentEnc), (Pct-Encode $v $script:QuerySafe $script:ContentEnc), $false))
        } else {
            $out.Add(@($k, $v, $true))
        }
    }
    return ,$out
}
function Get-QueryString($pairs) {
    # URL に付けるクエリ文字列（エンコード済みの組は構造の区切り文字をそのまま残す）
    $bits = New-Object System.Collections.Generic.List[string]
    foreach ($x in (Get-RequestArguments $pairs)) {
        if ($x[2]) { $bits.Add((Pct-Encode $x[0] $script:Unreserved $script:ContentEnc) + '=' + (Pct-Encode $x[1] $script:Unreserved $script:ContentEnc)) }
        else { $bits.Add($x[0] + '=' + $x[1]) }
    }
    return ($bits.ToArray() -join '&')
}
# 「名前=値」（改行または & 区切り。${...} の中の改行と & では区切らない）→ （名前, 値）の一覧。= がないものは値を空にする
function Split-Pairs([string]$text) {
    $out = New-Object System.Collections.Generic.List[object]
    foreach ($part in (Split-OutsideBraces (NormNl $text) '&' $false $true)) {
        $p = $part.Trim()
        if (-not $p) { continue }
        $eq = $p.IndexOf('=')
        if ($eq -ge 0) { $out.Add(@($p.Substring(0, $eq).Trim(), $p.Substring($eq + 1).Trim())) } else { $out.Add(@($p, '')) }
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
# 「変数名=式」（改行区切り。正規表現抽出・CSS抽出・JSON抽出。全件抽出は 変数名[-1]=式 / 変数名[*]=式）→ （変数名, 式, マッチ番号）の一覧。形式が違う行は警告して無視する
function Parse-Assign([string]$text, [string]$where, [string]$what, $required) {
    $out = New-Object System.Collections.Generic.List[object]
    foreach ($line in (NormNl $text).Split([char]10)) {
        $s = $line.Trim()
        if (-not $s) { continue }
        $must = $s.StartsWith('!', $script:Ord)
        if ($must) { $s = $s.Substring(1).TrimStart() }
        $eq = $s.IndexOf('=')
        $k = ''
        $v = ''
        $matchNo = '1'
        if ($eq -ge 0) { $k = $s.Substring(0, $eq).Trim(); $v = $s.Substring($eq + 1).Trim() }
        if ($k) {
            $mm = [regex]::Match($k, '^([A-Za-z_][A-Za-z0-9_]*)\[\s*(\*|-1|[0-9]+)\s*\]$')
            if ($mm.Success) {
                $k = $mm.Groups[1].Value
                $mn = $mm.Groups[2].Value
                if ($mn -ceq '*') { $matchNo = '-1' } else { $matchNo = $mn }
            }
        }
        if ($eq -lt 0 -or -not [regex]::IsMatch($k, $script:VarRe) -or -not $v) {
            if ($must) { throw (New-ToolError ($where + ': ' + $what + 'の必須抽出は「!変数名=式」の形式で記入してください')) }
            Write-Warn ($where + ': ' + $what + 'は「変数名=式」（全件抽出は「変数名[-1]=式」）の形式で記入してください（無視します）: ' + $s)
            continue
        }
        if ($must) {
            if ($matchNo -ceq '-1') { throw (New-ToolError ($where + ': ' + $what + 'の必須抽出で全件指定はできません。!' + $k + '[1]=式 のように 1 件を指定してください')) }
            $required.Add($k)
        }
        $out.Add(@($k, $v, $matchNo))
    }
    return ,$out
}
# 「加算後の変数=加算する変数+数値」（改行区切り。変数加算）→ （加算後の変数, 加算する変数, 符号付きの数値）の一覧。形式が違う行は警告して無視する
function Parse-AddVars([string]$text, [string]$where) {
    $out = New-Object System.Collections.Generic.List[object]
    foreach ($line in (NormNl $text).Split([char]10)) {
        $s = $line.Trim()
        if (-not $s) { continue }
        # 全角の英数字・記号（＝ ＋ －）で書かれていても読めるようにする。変数は ${ } を付けて書いてもよい
        $n = $s.Normalize([System.Text.NormalizationForm]::FormKC).Replace([string][char]0x2212, '-')
        $n = [regex]::Replace($n, '\$\{\s*([A-Za-z0-9_]+)\s*\}', '$1')
        $m = [regex]::Match($n, '^([A-Za-z_][A-Za-z0-9_]*)\s*=\s*([A-Za-z_][A-Za-z0-9_]*)\s*(\+\s*-|\+|-)\s*([0-9]+)$')
        if (-not $m.Success) {
            Write-Warn ($where + ': 変数加算は「加算後の変数=加算する変数+数値」（例: NEXT_ID=ITEM_ID+1。数値は整数）の形式で記入してください（無視します）: ' + $s)
            continue
        }
        $sign = '+'
        if ($m.Groups[3].Value.EndsWith('-', $script:Ord)) { $sign = '-' }
        $out.Add(@($m.Groups[1].Value, $m.Groups[2].Value, ($sign + $m.Groups[4].Value)))
    }
    return ,$out
}
# ボディが「名前=値」の並び（フォーム）に見えるか（ボディ形式 auto の判定に使う。${...} の中の & では区切らない）
function Is-Form([string]$body) {
    $segs = New-Object System.Collections.Generic.List[string]
    foreach ($x in (Split-OutsideBraces (NormNl $body) '&' $false $true)) { if ($x.Trim()) { $segs.Add($x.Trim()) } }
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

# ----------------------------------------------------------------------------- JMX writer
function XEl([string]$tag, $attrs, $children, $text) {
    $a = $null
    if ($null -ne $attrs) {
        $a = [System.Collections.Generic.List[string[]]]::new()
        foreach ($x in $attrs) { $a.Add([string[]]@([string]$x[0], [string]$x[1])) }
    }
    $k = $null
    if ($null -ne $children) {
        $k = [System.Collections.Generic.List[ScrnJmxEl]]::new()
        foreach ($x in $children) { $k.Add($x) }
    }
    $t = if ($null -eq $text) { $null } else { [string]$text }
    return (New-Object ScrnJmxEl($tag, $a, $k, $t))
}
# JMX の stringProp
function PStr([string]$name, [string]$value) {
    $a = [System.Collections.Generic.List[string[]]]::new(1)
    $a.Add([string[]]@('name', $name))
    return (New-Object ScrnJmxEl('stringProp', $a, $null, $value))
}
# JMX の boolProp
function PBool([string]$name, [bool]$value) {
    $a = [System.Collections.Generic.List[string[]]]::new(1)
    $a.Add([string[]]@('name', $name))
    return (New-Object ScrnJmxEl('boolProp', $a, $null, $(if ($value) { 'true' } else { 'false' })))
}
# JMX の intProp
function PInt([string]$name, $value) {
    $a = [System.Collections.Generic.List[string[]]]::new(1)
    $a.Add([string[]]@('name', $name))
    return (New-Object ScrnJmxEl('intProp', $a, $null, [string]$value))
}
# JMX の longProp
function PLong([string]$name, $value) {
    $a = [System.Collections.Generic.List[string[]]]::new(1)
    $a.Add([string[]]@('name', $name))
    return (New-Object ScrnJmxEl('longProp', $a, $null, [string]$value))
}
# JMX の collectionProp
function PColl([string]$name, $items) {
    $a = [System.Collections.Generic.List[string[]]]::new(1)
    $a.Add([string[]]@('name', $name))
    $k = [System.Collections.Generic.List[ScrnJmxEl]]::new()
    if ($null -ne $items) { foreach ($x in $items) { $k.Add($x) } }
    return (New-Object ScrnJmxEl('collectionProp', $a, $k, $null))
}
# JMX の elementProp
function PElem([string]$name, [string]$etype, $children, $extra) {
    $a = [System.Collections.Generic.List[string[]]]::new()
    $a.Add([string[]]@('name', $name))
    $a.Add([string[]]@('elementType', $etype))
    if ($null -ne $extra) { foreach ($x in $extra) { $a.Add([string[]]@([string]$x[0], [string]$x[1])) } }
    $k = [System.Collections.Generic.List[ScrnJmxEl]]::new()
    if ($null -ne $children) { foreach ($x in $children) { $k.Add($x) } }
    return (New-Object ScrnJmxEl('elementProp', $a, $k, $null))
}
# JMX のテスト要素（guiclass / testclass / testname / enabled の属性と、コメント・プロパティ）
function JObj([string]$tag, [string]$gui, [string]$cls, [string]$name, [bool]$enabled, $props, [string]$comment) {
    $kids = [System.Collections.Generic.List[ScrnJmxEl]]::new()
    if ($comment) { $kids.Add((PStr 'TestPlan.comments' $comment)) }
    foreach ($p in $props) { $kids.Add($p) }
    $a = [System.Collections.Generic.List[string[]]]::new(4)
    $a.Add([string[]]@('guiclass', $gui))
    $a.Add([string[]]@('testclass', $cls))
    $a.Add([string[]]@('testname', $name))
    $a.Add([string[]]@('enabled', $(if ($enabled) { 'true' } else { 'false' })))
    return (New-Object ScrnJmxEl($tag, $a, $kids, $null))
}
# 木のノード（要素 + 子ノードの一覧。JMX の「要素 + hashTree」の組）
function JNode($elem, $children) {
    $k = [System.Collections.Generic.List[ScrnJmxNode]]::new()
    if ($null -ne $children) { foreach ($x in $children) { $k.Add($x) } }
    return (New-Object ScrnJmxNode($elem, $k))
}
# __P() の既定値に書けるようにエスケープする（\ → \\、, → \,）。
# 対になっていない ( ) や、閉じていない ${ があると、JMeter が式を読み取れずテスト全体が始まらない（パスワードの記号など）。
# その場合だけ、該当する文字を __char() の式で書く（${変数} の中はそのまま）
function PEsc([string]$v) {
    $sb = New-Object System.Text.StringBuilder
    $paren = New-Object System.Text.StringBuilder
    $depth = 0
    $broken = $false
    $i = 0
    while ($i -lt $v.Length) {
        $ch = $v[$i]
        $s = [string]$ch
        $t = $s
        if ($ch -ceq '$' -and $i + 1 -lt $v.Length -and $v[$i + 1] -ceq '{') {
            $j = Close-Brace $v $i
            if ($j -gt 0) { $s = $v.Substring($i, $j + 1 - $i).Replace('\', '\\').Replace(',', '\,'); $t = $s; $i = $j }
            else { $s = '${__char(36)}'; $t = $s }
        } elseif ($ch -ceq '\' -or $ch -ceq ',') { $s = '\' + $ch; $t = $s }
        elseif ($ch -ceq '(') { $depth++; $t = '${__char(40)}' }
        elseif ($ch -ceq ')') { $depth--; $t = '${__char(41)}'; if ($depth -lt 0) { $broken = $true } }
        [void]$sb.Append($s)
        [void]$paren.Append($t)
        $i++
    }
    if ($broken -or $depth -ne 0) { return $paren.ToString() }
    return $sb.ToString()
}
# プロパティ参照の式 ${__P(名前,既定値)}（実行時に -J名前=値 で変更できる）
function PFun([string]$name, [string]$default) { return '${__P(' + $name + ',' + (PEsc $default) + ')}' }
# テストプランの木から JMX（XML）全体の文字列を作る
function Jmx-Text($plan) {
    return [ScrnToolFast]::SerializeJmx($plan, [string]$script:Tool.jmeter)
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
function Thread-Group([string]$tag, [string]$gui, [string]$name, [bool]$enabled, [string]$threads, [string]$rampup, [string]$loops, [bool]$scheduler, [string]$duration, [string]$onError, [string]$comment, [string]$delay = '', [bool]$sameUser = $true, [bool]$delayedStart = $false) {
    $loop = PElem 'ThreadGroup.main_controller' 'LoopController' @((PBool 'LoopController.continue_forever' $false), (PStr 'LoopController.loops' $loops)) @(@('guiclass', 'LoopControlPanel'), @('testclass', 'LoopController'), @('testname', 'Loop Controller'), @('enabled', 'true'))
    $props = New-Object System.Collections.Generic.List[object]
    foreach ($p in @((PStr 'ThreadGroup.on_sample_error' $onError), $loop, (PStr 'ThreadGroup.num_threads' $threads),
            (PStr 'ThreadGroup.ramp_time' $rampup), (PBool 'ThreadGroup.scheduler' $scheduler), (PStr 'ThreadGroup.duration' $duration),
            (PStr 'ThreadGroup.delay' $delay), (PBool 'ThreadGroup.same_user_on_next_iteration' $sameUser))) { $props.Add($p) }
    if ($delayedStart) { $props.Add((PBool 'ThreadGroup.delayedStart' $true)) }
    return (JObj $tag $gui $tag $name $enabled $props $comment)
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
        if (($a.ContainsKey('is_include') -and $a.is_include) -or ($a.ContainsKey('is_debug') -and $a.is_debug)) { continue }
        if (($a.scheme + $a.host + $a.port).Contains('${')) { $a.hostref = $null }
        else { $a.hostref = (& $add $a.scheme $a.host $a.port) }
    }
    return ,$hosts
}

# ----------------------------------------------------------------------------- files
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
    [void](Replace-File $path ($script:Utf8NoBom.GetBytes($text)) '既存の JMX ')
}
# ファイルが無いとき（または -Force のとき）だけ作成する
function Write-IfAbsent([string]$path, [bool]$force, [scriptblock]$builder) {
    if ((Test-Path -LiteralPath $path) -and -not $force) { Write-Warn ('既に存在するため作成しません（上書きは -Force）: ' + $path); return }
    & $builder $path
    Write-Info ('作成しました: ' + $path)
}

# ----------------------------------------------------------------------------- JMeter / Java の場所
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
    try {
        $text = $p.StandardError.ReadToEnd() + $p.StandardOutput.ReadToEnd()
        $p.WaitForExit()
    } finally {
        $p.Dispose()
    }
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
    $noCol = -1
    if ($colmap.ContainsKey('no')) { $noCol = $colmap['no'] }
    $records = New-Object System.Collections.Generic.List[object]
    for ($idx = $headerAt + 1; $idx -lt $rows.Count; $idx++) {
        $rn = $rows[$idx][0]
        $cells = $rows[$idx][1]
        if ($noCol -ge 0 -and $noCol -lt $cells.Length) {
            $noVal = $cells[$noCol].Trim()
            if ($noVal.StartsWith('#', $script:Ord)) { continue }
            if ($noVal -ceq '') {
                $first = ''
                foreach ($v in $cells) { if ($v.Trim()) { $first = $v.Trim(); break } }
                if ($first -ceq '' -or $first.StartsWith('#', $script:Ord)) { continue }
            }
        } else {
            $first = ''
            foreach ($v in $cells) { if ($v.Trim()) { $first = $v.Trim(); break } }
            if ($first -ceq '' -or $first.StartsWith('#', $script:Ord)) { continue }
        }
        $rec = @{ _row = $rn }
        foreach ($c in $script:Spec.columns) {
            $ci = -1
            if ($colmap.ContainsKey($c.key)) { $ci = $colmap[$c.key] }
            if ($ci -ge 0 -and $ci -lt $cells.Length -and $cells[$ci].Length -gt 0) { $rec[$c.key] = Row-Cell $c.key $cells[$ci] } else { $rec[$c.key] = '' }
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
        $sheets = Read-Xlsx $settingsPath $null @($script:Tpl.settings_sheet, 'settings')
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
        $sheets = Read-Xlsx $path $null @($script:Tpl.elements_sheet, 'elements', '差込要素')
        $sf = Find-Sheet $sheets @($script:Tpl.elements_sheet, 'elements', '差込要素')
        if ($null -eq $sf) { throw (New-ToolError ('「' + $script:Tpl.elements_sheet + '」シートが見つかりません: ' + $path)) }
        Assert-XlsxSheet $path $sf[0]
        return ,(Load-ElementsTable $sf[1] $name)
    }
    $tx = Read-TextAuto $path
    return ,(Load-ElementsTable (Rows-FromCsv (Parse-Csv $tx[0] ',' $name)) $name)
}
# ロジックコントローラの見出し別名マップ
function Get-ControllerAliases {
    $m = New-Object 'System.Collections.Generic.Dictionary[string,string]'
    foreach ($c in $script:Spec.controller_columns) {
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
# ロジックコントローラの表（「コントローラID」「コントローラ種別」の列）を読み、行ごとのオブジェクトにする（空行・# で始まる行は読み飛ばす）
function Load-ControllersTable($rows, [string]$source) {
    $alias = Get-ControllerAliases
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
        if ($found.ContainsKey('id') -and $found.ContainsKey('type')) { $headerAt = $idx; $colmap = $found; break }
    }
    if ($headerAt -lt 0) { throw (New-ToolError ($source + ': 見出し行（「コントローラID」「コントローラ種別」）が見つかりません')) }
    $noCol = -1
    if ($colmap.ContainsKey('no')) { $noCol = $colmap['no'] }
    $idCol = $colmap['id']
    $records = New-Object System.Collections.Generic.List[object]
    for ($idx = $headerAt + 1; $idx -lt $rows.Count; $idx++) {
        $rn = $rows[$idx][0]
        $cells = $rows[$idx][1]
        if ($noCol -ge 0 -and $noCol -lt $cells.Length -and $cells[$noCol].Trim().StartsWith('#', $script:Ord)) { continue }
        $idVal = if ($idCol -lt $cells.Length) { $cells[$idCol].Trim() } else { '' }
        if ($idVal.StartsWith('#', $script:Ord)) { continue }
        if ($idVal -ceq '') {
            $first = ''
            foreach ($v in $cells) { if ($v.Trim()) { $first = $v.Trim(); break } }
            if ($first -ceq '' -or $first.StartsWith('#', $script:Ord)) { continue }
        }
        $rec = @{ _row = $rn; _source = $source }
        foreach ($c in $script:Spec.controller_columns) {
            $ci = -1
            if ($colmap.ContainsKey($c.key)) { $ci = $colmap[$c.key] }
            if ($ci -ge 0 -and $ci -lt $cells.Length) { $rec[$c.key] = (Clean $cells[$ci]).Trim() } else { $rec[$c.key] = '' }
        }
        $records.Add($rec)
    }
    return ,$records
}
# ロジックコントローラのファイル（-ControllersFile。.xlsx は「ロジックコントローラ」シート、それ以外は CSV）を読む
function Read-ControllersFile([string]$path) {
    if (-not (Test-Path -LiteralPath $path -PathType Leaf)) { throw (New-ToolError ('ロジックコントローラのファイルが見つかりません: ' + $path)) }
    $ext = [System.IO.Path]::GetExtension($path).ToLowerInvariant()
    $name = [System.IO.Path]::GetFileName($path)
    if ($ext -ceq '.xlsx' -or $ext -ceq '.xlsm') {
        $sheets = Read-Xlsx $path $null @($script:Tpl.controllers_sheet, 'コントローラ', 'controllers', 'logic_controllers', 'controller')
        $sf = Find-Sheet $sheets @($script:Tpl.controllers_sheet, 'コントローラ', 'controllers', 'logic_controllers', 'controller')
        if ($null -eq $sf) { throw (New-ToolError ('「' + $script:Tpl.controllers_sheet + '」シートが見つかりません: ' + $path)) }
        Assert-XlsxSheet $path $sf[0]
        return ,(Load-ControllersTable $sf[1] $name)
    }
    $tx = Read-TextAuto $path
    return ,(Load-ControllersTable (Rows-FromCsv (Parse-Csv $tx[0] ',' $name)) $name)
}
# 入力ファイル（.xlsx / .csv）と設定・差し込み要素・ロジックコントローラを読み込む。戻り値: @(設定の値, 画面一覧の行, 差し込み要素の値, ロジックコントローラの行)
function Load-Input([string]$inputPath, [string]$settingsPath, [string]$elementsPath, [string]$controllersPath = '') {
    $ext = [System.IO.Path]::GetExtension($inputPath).ToLowerInvariant()
    $raw = $null
    $rawEl = $null
    $rawCtrl = $null
    $base = [System.IO.Path]::GetFileName($inputPath)
    if ($ext -ceq '.xlsx' -or $ext -ceq '.xlsm') {
        $sheets = Read-Xlsx $inputPath @($script:Tpl.guide_sheet, 'guide')
        $found = Find-Sheet $sheets @($script:Tpl.rows_sheet, '画面', 'screens', 'scrn', '画面定義')
        if ($null -eq $found) {
            foreach ($s in $sheets) {
                try { [void](Load-RowTable $s[1] $s[0]); $found = $s; break } catch [System.InvalidOperationException] { continue }
            }
        }
        if ($null -eq $found) {
            $sheets = Read-Xlsx $inputPath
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
        if (-not $controllersPath) {
            $cf = Find-Sheet $sheets @($script:Tpl.controllers_sheet, 'コントローラ', 'controllers', 'logic_controllers', 'controller')
            if ($null -ne $cf) {
                Assert-XlsxSheet $inputPath $cf[0]
                $rawCtrl = Load-ControllersTable $cf[1] ($base + '（' + $cf[0] + 'シート）')
                if ($rawCtrl.Count -gt 0) { Write-Info ('ロジックコントローラ: 「' + $cf[0] + '」シート（' + $rawCtrl.Count + ' 件）') }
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
        if (-not $controllersPath) {
            $cand = [System.IO.Path]::Combine($dir, $stem + '_controllers.csv')
            if (Test-Path -LiteralPath $cand -PathType Leaf) { $controllersPath = $cand }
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
    if ($controllersPath) {
        $rawCtrl = Read-ControllersFile $controllersPath
        if ($rawCtrl.Count -gt 0) { Write-Info ('ロジックコントローラ: ' + $controllersPath + '（' + $rawCtrl.Count + ' 件）') }
    }
    if ($null -eq $raw) { $raw = New-Object 'System.Collections.Generic.Dictionary[string,string]' }
    if ($null -eq $rawEl) { $rawEl = New-Object 'System.Collections.Generic.Dictionary[string,object]' }
    if ($null -eq $rawCtrl) { $rawCtrl = New-Object System.Collections.Generic.List[object] }
    return @($raw, $records, $rawEl, $rawCtrl)
}

# ----------------------------------------------------------------------------- 設定・差し込み要素の解決
$script:IntRanges = @{
    threads = @(1L, 2147483647L); throughput_per_min = @(1L, 2147483647L); loops = @(-1L, 2147483647L)
    counter_start = @([long]::MinValue, [long]::MaxValue); counter_increment = @([long]::MinValue, [long]::MaxValue)
    random_min = @([long]::MinValue, [long]::MaxValue); random_max = @([long]::MinValue, [long]::MaxValue)
    embedded_parallel = @(1L, 64L); think_time_rate = @(0L, 10000L)
    async_poll_interval_ms = @(0L, 3600000L); async_poll_max_count = @(1L, 10000L)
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
        $hasKey = $raw.ContainsKey($k)
        if ($hasKey) { $v = [string]$raw[$k] }
        if ($v -ceq '' -and -not ($hasKey -and [bool](Get-Prop $s 'allow_empty' $false))) { $v = $def }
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
        elseif ($rk2 -ceq 'embedded_include') { $isPattern = ($rv -cne '*') }
        else { $isPattern = $true }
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

# ----------------------------------------------------------------------------- ロジックコントローラの解決
$script:ControllerTypeMap = @{
    'loop' = 'loop'; 'loopcontroller' = 'loop'; 'ループ' = 'loop'; 'ループコントローラ' = 'loop'; '繰り返し' = 'loop'
    'if' = 'if'; 'ifcontroller' = 'if'; '条件' = 'if'; '条件分岐' = 'if'; 'ifコントローラ' = 'if'
    'while' = 'while'; 'whilecontroller' = 'while'; '条件繰り返し' = 'while'; 'whileコントローラ' = 'while'
    'poll' = 'poll'; 'polling' = 'poll'; 'async_poll' = 'poll'; 'asyncpoll' = 'poll'; 'ポーリング' = 'poll'; '非同期ポーリング' = 'poll'; '完了待ち' = 'poll'
    'foreach' = 'foreach'; 'foreachcontroller' = 'foreach'; 'foreachコントローラ' = 'foreach'; '繰り返し各要素' = 'foreach'; '全件繰り返し' = 'foreach'; '各要素' = 'foreach'
    'once' = 'once'; 'onceonly' = 'once'; 'once_only' = 'once'; 'onceonlycontroller' = 'once'; '一度だけ' = 'once'; '一度だけ実行' = 'once'; '一度だけ実行コントローラ' = 'once'; '初回のみ' = 'once'
    'simple' = 'simple'; 'simplecontroller' = 'simple'; 'generic' = 'simple'; 'genericcontroller' = 'simple'; 'シンプル' = 'simple'; 'シンプルコントローラ' = 'simple'; 'グループ' = 'simple'
    'throughput' = 'throughput'; 'throughputcontroller' = 'throughput'; 'スループット' = 'throughput'; 'スループットコントローラ' = 'throughput'; '実行割合' = 'throughput'; '割合' = 'throughput'; '比率' = 'throughput'
    'switch' = 'switch'; 'switchcontroller' = 'switch'; 'スイッチ' = 'switch'; 'スイッチコントローラ' = 'switch'; 'switchコントローラ' = 'switch'; '切替' = 'switch'; '分岐' = 'switch'
    'random' = 'random'; 'randomcontroller' = 'random'; 'ランダム' = 'random'; 'ランダムコントローラ' = 'random'
    'random_order' = 'random_order'; 'randomorder' = 'random_order'; 'randomordercontroller' = 'random_order'; 'ランダム順序' = 'random_order'; 'ランダム順序コントローラ' = 'random_order'; '順不同' = 'random_order'
    'interleave' = 'interleave'; 'interleavecontrol' = 'interleave'; 'interleavecontroller' = 'interleave'; 'インターリーブ' = 'interleave'; 'インターリーブコントローラ' = 'interleave'; '交互' = 'interleave'; '交互実行' = 'interleave'
    'runtime' = 'runtime'; 'runtimecontroller' = 'runtime'; 'ランタイム' = 'runtime'; 'ランタイムコントローラ' = 'runtime'; '時間指定' = 'runtime'
    'critical' = 'critical'; 'criticalsection' = 'critical'; 'critical_section' = 'critical'; 'criticalsectioncontroller' = 'critical'; 'クリティカルセクション' = 'critical'; 'クリティカルセクションコントローラ' = 'critical'; '排他' = 'critical'; '排他制御' = 'critical'
    'transaction' = 'transaction'; 'transactioncontroller' = 'transaction'; 'トランザクション' = 'transaction'; 'トランザクションコントローラ' = 'transaction'
    'include' = 'include'; 'includecontroller' = 'include'; 'インクルード' = 'include'; 'インクルードコントローラ' = 'include'; '外部読込' = 'include'
}
$script:ControllerTypeNames = @{
    loop = 'Loop Controller'; if = 'If Controller'; while = 'While Controller'; poll = 'While Controller (Poll)'; foreach = 'ForEach Controller'
    once = 'Once Only Controller'; simple = 'Simple Controller'; throughput = 'Throughput Controller'
    switch = 'Switch Controller'; random = 'Random Controller'; random_order = 'Random Order Controller'
    interleave = 'Interleave Controller'; runtime = 'Runtime Controller'; critical = 'Critical Section Controller'
    transaction = 'Transaction Controller'; include = 'Include Controller'
}
$script:ControllerTypeJa = @{
    loop = 'ループ'; if = 'If 条件'; while = 'While 条件反復'; poll = '非同期ポーリング'; foreach = 'ForEach 反復'
    once = '一度だけ実行'; simple = 'シンプル'; throughput = 'スループット制御'
    switch = 'Switch 分岐'; random = 'ランダム'; random_order = 'ランダム順序'
    interleave = 'インターリーブ'; runtime = 'ランタイム'; critical = 'クリティカルセクション'
    transaction = 'トランザクション'; include = 'インクルード'
}
$script:KnownCtrlOptKeys = [System.Collections.Generic.HashSet[string]]::new([string[]]@(
    'prop', 'var', 'variable', 'property', 'use_expression', 'expression', 'useexpression', 'expr',
    'evaluate_all', 'evaluateall', 'all_children', 'all', 'interval_ms', 'interval', 'wait_ms',
    'max', 'max_count', 'max_attempts', 'limit', 'fail_values', 'error_values', 'fail',
    'fail_on_timeout', 'timeout_fail', 'fail_action', 'on_fail', 'count_var', 'counter', 'skip_first_wait', 'skip_first',
    'input', 'input_val', 'inputval', 'prefix', 'output', 'return_val', 'returnval', 'out',
    'start', 'start_index', 'startindex', 'end', 'end_index', 'endindex', 'separator', 'use_separator', 'useseparator', 'underscore',
    'style', 'mode', 'per_thread', 'per_user', 'perthread', 'peruser',
    'ignore_sub_controllers', 'ignore_sub', 'ignoresub', 'across_threads', 'accross_threads', 'across',
    'parent', 'generate_parent', 'generate_parent_sample', 'include_timers', 'includetimers', 'timers'
), [System.StringComparer]::Ordinal)
function Parse-ControllerType([string]$v) {
    $k = NormalizeKey $v
    if ($script:ControllerTypeMap.ContainsKey($k)) { return [string]$script:ControllerTypeMap[$k] }
    return $null
}
function Parse-ControllerScope([string]$v) {
    $k = NormalizeKey $v
    if (@('', '画面操作', 'screen', 'tx', 'transaction', '操作') -ccontains $k) { return 'screen' }
    if (@('リクエスト', 'request', 'req', 'sampler', 'サンプラー') -ccontains $k) { return 'request' }
    return $null
}
# ${...} の内側を無視して区切り文字で分割する（$skipArrow = $true のとき '->' は '>' として区切らない）
# $alsoNewline = $true のとき、改行も区切りにする（${...} の中の改行では区切らない）
function Split-OutsideBraces([string]$s, [char]$sep, [bool]$skipArrow = $false, [bool]$alsoNewline = $false) {
    $out = New-Object System.Collections.Generic.List[string]
    $cur = New-Object System.Text.StringBuilder
    $i = 0
    $n = $s.Length
    while ($i -lt $n) {
        $ch = $s[$i]
        if ($ch -ceq '$' -and ($i + 1) -lt $n -and $s[$i + 1] -ceq '{') {
            $j = Close-Brace $s $i
            if ($j -gt 0) { [void]$cur.Append($s.Substring($i, $j + 1 - $i)); $i = $j + 1; continue }
        }
        if ($skipArrow -and $sep -ceq '>' -and $ch -ceq '-' -and ($i + 1) -lt $n -and $s[$i + 1] -ceq '>') {
            [void]$cur.Append('->'); $i += 2; continue
        }
        if ($ch -ceq $sep -or ($alsoNewline -and $ch -ceq "`n")) {
            $out.Add($cur.ToString()); [void]$cur.Clear()
        } else {
            [void]$cur.Append($ch)
        }
        $i++
    }
    $out.Add($cur.ToString())
    return ,$out
}
# コントローラ列の指定（改行 / '>' 区切り）をトークン一覧にする
function Split-ControllerTokens([string]$text) {
    $out = New-Object System.Collections.Generic.List[string]
    foreach ($line in (NormNl $text).Split([char]10)) {
        $l = $line.Trim()
        if (-not $l) { continue }
        foreach ($part in (Split-OutsideBraces $l ([char]'>') $true)) {
            $t = $part.Trim()
            if ($t) { $out.Add($t) }
        }
    }
    return ,$out
}
# ロジックコントローラのオプション（「キー=値」を改行または ';' 区切り）を辞書にする
function Parse-ControllerOptions([string]$text, [string]$where) {
    $opts = @{}
    if (-not $text.Trim()) { return $opts }
    foreach ($line in (NormNl $text).Split([char]10)) {
        foreach ($seg in (Split-OutsideBraces $line ([char]';') $false)) {
            $s = $seg.Trim()
            if (-not $s) { continue }
            $eq = $s.IndexOf('=')
            if ($eq -le 0) {
                Write-Warn ($where + ': オプションは「キー=値」の形式で記入してください（無視します）: ' + $s)
                continue
            }
            $k = $s.Substring(0, $eq).Trim().ToLowerInvariant().Replace('-', '_')
            $v = $s.Substring($eq + 1).Trim()
            $opts[$k] = $v
        }
    }
    return $opts
}
function Get-OptVal($opts, [string[]]$keys, [string]$default = '') {
    foreach ($k in $keys) {
        if ($opts.ContainsKey($k) -and ([string]$opts[$k]) -cne '') { return [string]$opts[$k] }
    }
    return $default
}
function Get-OptBool($opts, [string[]]$keys, [bool]$default, [string]$where) {
    foreach ($k in $keys) {
        if ($opts.ContainsKey($k) -and ([string]$opts[$k]) -cne '') {
            $b = Parse-Bool ([string]$opts[$k])
            if ($null -eq $b) {
                Write-Warn ($where + ': オプション ' + $k + '「' + $opts[$k] + '」は true / false で記入してください（既定値を使用します）')
                return $default
            }
            return [bool]$b
        }
    }
    return $default
}
# コントローラ 1 件を検証して正規化オブジェクトにする
function New-ValidatedController([string]$uid, [string]$id, [string]$parentId, [string]$type, [string]$name, [bool]$enabled, [string]$scope, [string]$val, $opts, [string]$comment, [string]$where, [bool]$isInline, $propList, $cfg = $null) {
    $params = @{}
    $summary = ''
    $propVar = ''
    $regProp = {
        param([string]$defaultVal, [string]$paramLabel)
        $pv = Get-OptVal $opts @('prop', 'var', 'variable', 'property') ''
        if (-not $pv) { return $defaultVal }
        if (-not [regex]::IsMatch($pv, $script:VarRe)) {
            Write-Warn ($where + ': オプション prop「' + $pv + '」は英数字と _ の変数名で記入してください（無視します）')
            return $defaultVal
        }
        $propList.Add(@($pv, $defaultVal, $id, $script:ControllerTypeNames[$type], $paramLabel))
        return '${' + $pv + '}'
    }
    $parseInterval = {
        param([long]$defaultMs)
        $ivRaw = Get-OptVal $opts @('interval_ms', 'interval', 'wait_ms') ''
        if (-not $ivRaw) { return $defaultMs }
        $iv = 0L
        if (-not [regex]::IsMatch($ivRaw, '^[0-9]+$') -or -not [long]::TryParse($ivRaw, [System.Globalization.NumberStyles]::None, $script:Inv, [ref]$iv) -or $iv -lt 0L -or $iv -gt 3600000L) {
            Write-Warn ($where + ': オプション interval_ms「' + $ivRaw + '」は 0～3600000 の整数で記入してください（' + $defaultMs + ' として扱います）')
            return $defaultMs
        }
        return $iv
    }
    switch -CaseSensitive ($type) {
        'loop' {
            $lv = $val.Trim()
            if (-not $lv) { $lv = '1' }
            $nlv = NormalizeKey $lv
            if (@('forever', 'infinite', '無限', 'inf') -ccontains $nlv) { $lv = '-1' }
            elseif (-not $lv.Contains('${')) {
                $n = 0L
                if (-not [regex]::IsMatch($lv, '^-?[0-9]+$') -or -not [long]::TryParse($lv, [System.Globalization.NumberStyles]::AllowLeadingSign, $script:Inv, [ref]$n) -or $n -lt -1 -or $n -gt 2147483647L) {
                    Write-Warn ($where + ': ループ回数「' + $val + '」は -1（無限）または 0 以上の整数（または ${変数}）で記入してください（1 として扱います）')
                    $lv = '1'
                }
            }
            $eff = & $regProp $lv 'ループ回数'
            if ($eff -cne $lv) { $propVar = Get-OptVal $opts @('prop', 'var', 'variable', 'property') '' }
            $params['loops'] = $eff
            $params['continue_forever'] = $true  # 子 LoopController は true 必須（false だと ThreadGroup 2 周目以降に setDone(true) で実行されない）
            $iv = & $parseInterval 0L
            $params['interval_ms'] = $iv
            if ($lv -ceq '-1') { $summary = '無限' } else { $summary = $lv + '回' }
            if ($propVar) { $summary += ' (' + $propVar + ')' }
            if ($iv -gt 0L) { $summary += ' / 待機' + $iv + 'ms' }
        }
        'if' {
            if (-not $val) { Write-Warn ($where + ': If コントローラの条件式（設定値）が空です（JMeter では偽となり配下が実行されません）') }
            $params['condition'] = $val
            $params['use_expression'] = Get-OptBool $opts @('use_expression', 'expression', 'useexpression', 'expr') $true $where
            $params['evaluate_all'] = Get-OptBool $opts @('evaluate_all', 'evaluateall', 'all_children', 'all') $false $where
            $summary = $val
        }
        'while' {
            $params['condition'] = $val
            $iv = & $parseInterval 0L
            $params['interval_ms'] = $iv
            if ($val) { $summary = $val } else { $summary = '失敗まで反復' }
            if ($iv -gt 0L -and -not $summary.Contains('${')) { $summary += ' / 待機' + $iv + 'ms' }
        }
        'poll' {
            $sv = ''
            $invert = $false
            $doneVals = New-Object System.Collections.Generic.List[string]
            $pv = $val.Trim()
            $pmNe = [regex]::Match($pv, '^([A-Za-z_][A-Za-z0-9_]*)\s*!=\s*(.+)$')
            $pmEq = [regex]::Match($pv, '^([A-Za-z_][A-Za-z0-9_]*)\s*=\s*(.+)$')
            if ($pmNe.Success) {
                $sv = $pmNe.Groups[1].Value
                $invert = $true
                foreach ($x in $pmNe.Groups[2].Value.Split(',')) { $t = $x.Trim(); if ($t -and -not $doneVals.Contains($t)) { $doneVals.Add($t) } }
            } elseif ($pmEq.Success) {
                $sv = $pmEq.Groups[1].Value
                $invert = $false
                foreach ($x in $pmEq.Groups[2].Value.Split(',')) { $t = $x.Trim(); if ($t -and -not $doneVals.Contains($t)) { $doneVals.Add($t) } }
            }
            if (-not $sv -or $doneVals.Count -eq 0) {
                Write-Warn ($where + ': poll コントローラの設定値は「変数名=完了値」（例: STATUS=DONE）または「変数名!=待機値」（例: STATUS!=PENDING）で記入してください')
            }
            $defIv = if ($null -ne $cfg -and $cfg.ContainsKey('async_poll_interval_ms')) { [long]$cfg['async_poll_interval_ms'] } else { 1000L }
            $defMax = if ($null -ne $cfg -and $cfg.ContainsKey('async_poll_max_count')) { [int]$cfg['async_poll_max_count'] } else { 10 }
            $defAct = if ($null -ne $cfg -and $cfg.ContainsKey('required_extract_failure_action')) { [string]$cfg['required_extract_failure_action'] } else { 'next_iteration' }
            $iv = & $parseInterval $defIv
            $maxRaw = Get-OptVal $opts @('max', 'max_count', 'max_attempts', 'limit') ''
            $maxCnt = $defMax
            if ($maxRaw) {
                $mn = 0
                if (-not [regex]::IsMatch($maxRaw, '^[0-9]+$') -or -not [int]::TryParse($maxRaw, [System.Globalization.NumberStyles]::None, $script:Inv, [ref]$mn) -or $mn -lt 1 -or $mn -gt 10000) {
                    Write-Warn ($where + ': poll のオプション max「' + $maxRaw + '」は 1～10000 の整数で記入してください（' + $defMax + ' として扱います）')
                } else { $maxCnt = $mn }
            }
            $failVals = New-Object System.Collections.Generic.List[string]
            $fvRaw = Get-OptVal $opts @('fail_values', 'error_values', 'fail') ''
            if ($fvRaw) {
                foreach ($x in $fvRaw.Split(',')) { $t = $x.Trim(); if ($t -and -not $failVals.Contains($t)) { $failVals.Add($t) } }
            }
            $failOnTimeout = Get-OptBool $opts @('fail_on_timeout', 'timeout_fail') $true $where
            $skipFirstWait = Get-OptBool $opts @('skip_first_wait', 'skip_first') $true $where
            $failAct = (Get-OptVal $opts @('fail_action', 'on_fail') $defAct).ToLowerInvariant()
            if (-not (@('next_iteration', 'continue', 'stop_thread') -ccontains $failAct)) {
                Write-Warn ($where + ': poll のオプション fail_action「' + $failAct + '」は next_iteration / continue / stop_thread のいずれかで記入してください（' + $defAct + ' として扱います）')
                $failAct = $defAct
            }
            $cvRaw = Get-OptVal $opts @('count_var', 'counter') ''
            if ($cvRaw -and -not [regex]::IsMatch($cvRaw, $script:VarRe)) {
                Write-Warn ($where + ': poll のオプション count_var「' + $cvRaw + '」は英数字と _ の変数名で記入してください（自動生成名を使用します）')
                $cvRaw = ''
            }
            $cv = if ($cvRaw) { $cvRaw } else {
                $seed = if ($id) { $id } else { $sv + '_' + [string][Math]::Abs((JavaHash $uid)) }
                'SCRN_POLL_CNT_' + ([regex]::Replace($seed, '[^A-Za-z0-9_]', '_'))
            }
            $gEsc = { param([string]$s) $s.Replace('\', '\\').Replace("'", "\'").Replace(',', '\u002C') }
            if ($sv -and $doneVals.Count -gt 0) {
                if (-not $invert) {
                    $stopSet = New-Object System.Collections.Generic.List[string]
                    foreach ($x in $doneVals) { $stopSet.Add($x) }
                    foreach ($x in $failVals) { if (-not $stopSet.Contains($x)) { $stopSet.Add($x) } }
                    $clauses = ($stopSet | ForEach-Object { "s!='" + (& $gEsc $_) + "'" }) -join '&&'
                    $cond = '${__groovy(def cs=vars.get(''' + $cv + ''');int c=(cs&&cs.isInteger())?cs.toInteger():0;def s=vars.get(''' + $sv + ''');c<' + $maxCnt + '&&(s==null||(' + $clauses + ')))}'
                } else {
                    $waitClauses = ($doneVals | ForEach-Object { "s=='" + (& $gEsc $_) + "'" }) -join '||'
                    $failGuard = ''
                    if ($failVals.Count -gt 0) { $failGuard = '&&' + (($failVals | ForEach-Object { "s!='" + (& $gEsc $_) + "'" }) -join '&&') }
                    $cond = '${__groovy(def cs=vars.get(''' + $cv + ''');int c=(cs&&cs.isInteger())?cs.toInteger():0;def s=vars.get(''' + $sv + ''');c<' + $maxCnt + '&&(s==null||s.isBlank()||s==''NOT_FOUND''||' + $waitClauses + ')' + $failGuard + ')}'
                }
            } else {
                $cond = '${__groovy(false)}'
            }
            $params['state_var'] = $sv
            $params['count_var'] = $cv
            $params['done_values'] = ($doneVals.ToArray() -join ',')
            $params['fail_values'] = ($failVals.ToArray() -join ',')
            $params['interval_ms'] = $iv
            $params['max_count'] = $maxCnt
            $params['fail_on_timeout'] = $failOnTimeout
            $params['fail_action'] = $failAct
            $params['skip_first_wait'] = $skipFirstWait
            $params['invert'] = $invert
            $params['condition'] = $cond
            $op = if ($invert) { '!=' } else { '=' }
            $summary = $sv + $op + ($doneVals.ToArray() -join ',') + ' (最大' + $maxCnt + '回/' + $iv + 'ms)'
        }
        'foreach' {
            $inVal = ''
            $outVal = ''
            $arrowIdx = $val.IndexOf('->', $script:Ord)
            $jaArrowIdx = $val.IndexOf('→', $script:Ord)
            if ($arrowIdx -ge 0) {
                $inVal = $val.Substring(0, $arrowIdx).Trim()
                $outVal = $val.Substring($arrowIdx + 2).Trim()
            } elseif ($jaArrowIdx -ge 0) {
                $inVal = $val.Substring(0, $jaArrowIdx).Trim()
                $outVal = $val.Substring($jaArrowIdx + 1).Trim()
            } elseif ($val.Contains(',')) {
                $sp = $val.Split([char]',', 2)
                $inVal = $sp[0].Trim()
                $outVal = $sp[1].Trim()
            } elseif ($val) {
                $inVal = $val.Trim()
            }
            $optIn = Get-OptVal $opts @('input', 'input_val', 'inputval', 'prefix') ''
            $optOut = Get-OptVal $opts @('output', 'return_val', 'returnval', 'out', 'var') ''
            if ($optIn) { $inVal = $optIn }
            if ($optOut) { $outVal = $optOut }
            if (-not $inVal -or -not $outVal) {
                Write-Warn ($where + ': ForEach コントローラの設定値は「入力変数->出力変数」（例: ITEM_ID->CUR_ITEM_ID）で記入してください')
            }
            $startIdx = Get-OptVal $opts @('start', 'start_index', 'startindex') ''
            $endIdx = Get-OptVal $opts @('end', 'end_index', 'endindex') ''
            foreach ($pair in @(@('start', $startIdx), @('end', $endIdx))) {
                if ($pair[1] -and -not $pair[1].Contains('${') -and -not [regex]::IsMatch($pair[1], '^[0-9]+$')) {
                    Write-Warn ($where + ': ForEach の ' + $pair[0] + '「' + $pair[1] + '」は 0 以上の整数（または ${変数}）で記入してください')
                }
            }
            $sep = Get-OptBool $opts @('separator', 'use_separator', 'useseparator', 'underscore') $true $where
            $iv = & $parseInterval 0L
            $params['input_val'] = $inVal
            $params['return_val'] = $outVal
            $params['start_index'] = $startIdx
            $params['end_index'] = $endIdx
            $params['use_separator'] = $sep
            $params['interval_ms'] = $iv
            $summary = $inVal + ' -> ' + $outVal
            if ($iv -gt 0L) { $summary += ' / 待機' + $iv + 'ms' }
        }
        'once' {
            $summary = '初回反復のみ'
        }
        'simple' {
            $summary = 'グループ'
        }
        'throughput' {
            $tv = $val.Trim()
            $styleOpt = (Get-OptVal $opts @('style', 'mode') '').ToLowerInvariant()
            $isPct = $false
            if ($tv.EndsWith('%', $script:Ord)) {
                $isPct = $true
                $tv = $tv.Substring(0, $tv.Length - 1).Trim()
            } elseif (@('percent', 'pct', '%', '1', '割合', '比率') -ccontains $styleOpt) {
                $isPct = $true
            } elseif (@('total', 'count', 'number', '0', '回数', '件数') -ccontains $styleOpt) {
                $isPct = $false
            } elseif (-not $tv) {
                $isPct = $true
                $tv = '100.0'
            }
            if (-not $tv) { if ($isPct) { $tv = '100.0' } else { $tv = '1' } }
            if ($isPct) {
                if (-not $tv.Contains('${')) {
                    $dv = 0.0
                    if (-not [double]::TryParse($tv, [System.Globalization.NumberStyles]::Float, $script:Inv, [ref]$dv) -or $dv -lt 0.0 -or $dv -gt 100.0) {
                        Write-Warn ($where + ': スループット割合「' + $val + '」は 0～100 の数値で記入してください（100.0 として扱います）')
                        $tv = '100.0'
                    }
                }
                $eff = & $regProp $tv '実行割合(%)'
                if ($eff -cne $tv) { $propVar = Get-OptVal $opts @('prop', 'var', 'variable', 'property') '' }
                $params['style'] = 1
                $params['max_throughput'] = '1'
                $params['percent_throughput'] = $eff
                $summary = $tv + '%'
            } else {
                if (-not $tv.Contains('${')) {
                    $iv = 0L
                    if (-not [regex]::IsMatch($tv, '^[0-9]+$') -or -not [long]::TryParse($tv, [System.Globalization.NumberStyles]::None, $script:Inv, [ref]$iv)) {
                        Write-Warn ($where + ': スループット回数「' + $val + '」は 0 以上の整数で記入してください（1 として扱います）')
                        $tv = '1'
                    }
                }
                $eff = & $regProp $tv '総実行回数'
                if ($eff -cne $tv) { $propVar = Get-OptVal $opts @('prop', 'var', 'variable', 'property') '' }
                $params['style'] = 0
                $params['max_throughput'] = $eff
                $params['percent_throughput'] = '100.0'
                $summary = $tv + '回'
            }
            $params['per_thread'] = Get-OptBool $opts @('per_thread', 'per_user', 'perthread', 'peruser') $false $where
            if ($params['per_thread']) { $summary += '・スレッド別' }
        }
        'switch' {
            $eff = & $regProp $val '切替値'
            if ($eff -cne $val) { $propVar = Get-OptVal $opts @('prop', 'var', 'variable', 'property') '' }
            $params['value'] = $eff
            if ($val) { $summary = $val } else { $summary = '0（先頭）' }
        }
        'random' {
            $ign = Get-OptBool $opts @('ignore_sub_controllers', 'ignore_sub', 'ignoresub') $false $where
            if ($ign) { $params['style'] = 0 } else { $params['style'] = 1 }
            $summary = 'ランダム 1 件'
        }
        'random_order' {
            $summary = '全件順不同'
        }
        'interleave' {
            $ign = Get-OptBool $opts @('ignore_sub_controllers', 'ignore_sub', 'ignoresub') $false $where
            if ($ign) { $params['style'] = 0 } else { $params['style'] = 1 }
            $params['across_threads'] = Get-OptBool $opts @('across_threads', 'accross_threads', 'across') $false $where
            $summary = '交互に 1 件'
        }
        'runtime' {
            $rv = $val.Trim()
            if (-not $rv) { $rv = '1' }
            if (-not $rv.Contains('${')) {
                $n = 0L
                if (-not [regex]::IsMatch($rv, '^[0-9]+$') -or -not [long]::TryParse($rv, [System.Globalization.NumberStyles]::None, $script:Inv, [ref]$n)) {
                    Write-Warn ($where + ': ランタイム秒数「' + $val + '」は 0 以上の整数（または ${変数}）で記入してください（1 として扱います）')
                    $rv = '1'
                }
            }
            $eff = & $regProp $rv '実行時間(秒)'
            if ($eff -cne $rv) { $propVar = Get-OptVal $opts @('prop', 'var', 'variable', 'property') '' }
            $params['seconds'] = $eff
            $summary = $rv + '秒'
            if ($propVar) { $summary += ' (' + $propVar + ')' }
        }
        'critical' {
            $lk = $val.Trim()
            if (-not $lk) { $lk = 'global_lock' }
            $params['lock_name'] = $lk
            $summary = 'ロック: ' + $lk
        }
        'transaction' {
            $params['parent'] = Get-OptBool $opts @('parent', 'generate_parent', 'generate_parent_sample') $false $where
            $params['include_timers'] = Get-OptBool $opts @('include_timers', 'includetimers', 'timers') $false $where
            $summary = 'トランザクション'
        }
        'include' {
            if (-not $val) { Write-Warn ($where + ': Include コントローラの JMX パス（設定値）が空です') }
            $params['include_path'] = $val
            $summary = $val
        }
    }
    $dispName = $name.Trim()
    if (-not $dispName) {
        $prefix = '[任意] '
        if ($id) { $prefix += $id + ' ' }
        $shortSum = $summary
        # JMeter は表示名の関数も評価するため、${ を含む要約は長さに関わらず条件欄とコメントだけに残す。
        if ($shortSum.Contains('${')) { $shortSum = '' }
        elseif ($shortSum.Length -gt 32) { $shortSum = $shortSum.Substring(0, 32) + '…' }
        $dispName = $prefix + $script:ControllerTypeJa[$type]
        if ($shortSum -and $type -notin @('once', 'simple', 'random', 'random_order', 'interleave', 'transaction')) { $dispName += ' ' + $shortSum }
        $dispName += ' (' + $script:ControllerTypeNames[$type] + ')'
    }
    return @{
        uid = $uid; id = $id; parent_id = $parentId; type = $type; name = $dispName; enabled = $enabled; scope = $scope
        value = $val; opts = $opts; params = $params; comment = $comment; where = $where; inline = $isInline
        summary = $summary; prop_var = $propVar; used = $false
    }
}
# ロジックコントローラ定義の一覧を検証・解決する。戻り値: @{ map = Dictionary[id -> spec]; order = List[spec]; props = List[propDef]; cfg = $cfg }
function Resolve-Controllers($rawCtrl, $cfg = $null) {
    $map = New-Object 'System.Collections.Generic.Dictionary[string,object]'
    $order = New-Object System.Collections.Generic.List[object]
    $props = New-Object System.Collections.Generic.List[object]
    foreach ($rec in $rawCtrl) {
        $where = 'ロジックコントローラ ' + [string]$rec._row + '行目'
        $id = [string]$rec['id']
        if (-not $id) { Write-Warn ($where + ': コントローラIDが空のためスキップします'); continue }
        $where += '（' + $id + '）'
        $type = Parse-ControllerType ([string]$rec['type'])
        if ($null -eq $type) {
            Write-Warn ($where + ': コントローラ種別「' + $rec['type'] + '」は未対応のためスキップします（loop / if / while / poll / foreach / once / simple / throughput / switch / random / random_order / interleave / runtime / critical / transaction / include）')
            continue
        }
        $enabled = $true
        if ($rec['enabled']) {
            $eb = Parse-Bool ([string]$rec['enabled'])
            if ($null -eq $eb) { Write-Warn ($where + ': 有効「' + $rec['enabled'] + '」は Y / N で記入してください（Y として扱います）') }
            else { $enabled = [bool]$eb }
        }
        $scope = Parse-ControllerScope ([string]$rec['scope'])
        if ($null -eq $scope) {
            Write-Warn ($where + ': 適用単位「' + $rec['scope'] + '」は 画面操作 / リクエスト のどちらかで記入してください（画面操作として扱います）')
            $scope = 'screen'
        }
        $opts = Parse-ControllerOptions ([string]$rec['options']) $where
        if ($map.ContainsKey($id)) {
            Write-Warn ($where + ': コントローラID「' + $id + '」が重複しています（後の定義を使用します）')
            [void]$order.Remove($map[$id])
            for ($k = $props.Count - 1; $k -ge 0; $k--) { if ($props[$k][2] -ceq $id) { $props.RemoveAt($k) } }
        }
        $spec = New-ValidatedController ('id:' + $id) $id ([string]$rec['parent_id']) $type ([string]$rec['name']) $enabled $scope ([string]$rec['value']) $opts ([string]$rec['comment']) $where $false $props $cfg
        $order.Add($spec)
        $map[$id] = $spec
    }
    # 親コントローラIDの存在確認・循環検出・適用単位の整合確認
    foreach ($id in @($map.Keys)) {
        $c = $map[$id]
        if (-not $c.parent_id) { continue }
        if (-not $map.ContainsKey($c.parent_id)) {
            Write-Warn ($c.where + ': 親コントローラID「' + $c.parent_id + '」が定義されていません（最上位として扱います）')
            $c.parent_id = ''
            continue
        }
        $visited = New-Object 'System.Collections.Generic.HashSet[string]'
        $cur = $c.parent_id
        $cycle = $false
        $hasReqAnc = $false
        while ($cur) {
            # 自分に戻る場合だけが、このコントローラの循環（親どうしの循環は、親の側で解除する）
            if ($cur -ceq $c.id) { $cycle = $true; break }
            if (-not $visited.Add($cur)) { break }
            if (-not $map.ContainsKey($cur)) { break }
            if ($map[$cur].scope -ceq 'request') { $hasReqAnc = $true }
            $cur = $map[$cur].parent_id
        }
        if ($cycle) {
            Write-Warn ($c.where + ': 親コントローラID「' + $c.parent_id + '」が循環参照になっているため、親の指定を解除します')
            $c.parent_id = ''
            continue
        }
        if ($c.scope -ceq 'screen' -and $hasReqAnc) {
            Write-Warn ($c.where + ': 上位の親コントローラの適用単位が「リクエスト」のため、このコントローラも適用単位「リクエスト」として扱います')
            $c.scope = 'request'
        }
    }
    return @{ map = $map; order = $order; props = $props; cfg = $cfg; inline_cache = (New-Object 'System.Collections.Generic.Dictionary[string,object]') }
}
# インライン指定（例: loop:3 / loop:3|検索ループ / if:${__jexl3(...)} / req:poll:STATUS=DONE;interval_ms=1000;max=10 / req:while:${COND};interval_ms=500 / once）を解析する
function Parse-InlineController([string]$token, [string]$where, $ctrlCtx) {
    $raw = $token.Trim()
    if ($ctrlCtx.inline_cache.ContainsKey($raw)) { return $ctrlCtx.inline_cache[$raw] }
    $s = $raw
    $scope = 'screen'
    if ($s -match '^(?i)(?:\[req\]|req:|リクエスト:)(.+)$') {
        $scope = 'request'
        $s = $Matches[1].Trim()
    }
    # 末尾の |表示名（${...} の外側）を切り出す
    $dispName = ''
    $pipeParts = Split-OutsideBraces $s ([char]'|') $false
    if ($pipeParts.Count -ge 2) {
        $s = $pipeParts[0].Trim()
        $rest = New-Object System.Collections.Generic.List[string]
        for ($pi = 1; $pi -lt $pipeParts.Count; $pi++) { $rest.Add($pipeParts[$pi]) }
        $dispName = ($rest.ToArray() -join '|').Trim()
    }
    # 最初の ':'（${...} の外側）で種別と設定値を分ける
    $colonIdx = -1
    $i = 0
    while ($i -lt $s.Length) {
        if ($s[$i] -ceq '$' -and ($i + 1) -lt $s.Length -and $s[$i + 1] -ceq '{') {
            $j = Close-Brace $s $i
            if ($j -gt 0) { $i = $j + 1; continue }
        }
        if ($s[$i] -ceq ':') { $colonIdx = $i; break }
        $i++
    }
    $type = $null
    $val = ''
    $inlineOpts = @{}
    if ($colonIdx -lt 0) {
        $type = Parse-ControllerType $s
        if ($null -eq $type -or -not (@('once', 'simple', 'random', 'random_order', 'interleave', 'transaction') -ccontains $type)) { return $null }
    } else {
        $head = $s.Substring(0, $colonIdx).Trim()
        $type = Parse-ControllerType $head
        if ($null -eq $type) { return $null }
        $val = $s.Substring($colonIdx + 1).Trim()
        # 末尾に連なる既知の ;キー=値 オプション（${...} の外側）を切り出す
        $semiParts = Split-OutsideBraces $val ([char]';') $false
        if ($semiParts.Count -ge 2) {
            $cut = $semiParts.Count
            while ($cut -gt 1) {
                $seg = $semiParts[$cut - 1].Trim()
                $eq = $seg.IndexOf('=')
                if ($eq -le 0) { break }
                $ok = $seg.Substring(0, $eq).Trim().ToLowerInvariant().Replace('-', '_')
                if (-not $script:KnownCtrlOptKeys.Contains($ok)) { break }
                $cut--
            }
            if ($cut -lt $semiParts.Count) {
                for ($oi = $cut; $oi -lt $semiParts.Count; $oi++) {
                    $seg = $semiParts[$oi].Trim()
                    $eq = $seg.IndexOf('=')
                    $ok = $seg.Substring(0, $eq).Trim().ToLowerInvariant().Replace('-', '_')
                    $inlineOpts[$ok] = $seg.Substring($eq + 1).Trim()
                }
                $kept = New-Object System.Collections.Generic.List[string]
                for ($oi = 0; $oi -lt $cut; $oi++) { $kept.Add($semiParts[$oi]) }
                $val = ($kept.ToArray() -join ';').Trim()
            }
        }
        if (-not $dispName -and (@('loop', 'runtime', 'throughput') -ccontains $type) -and ($val -match '^([^:${}]+):(.+)$')) {
            $val = $Matches[1].Trim()
            $dispName = $Matches[2].Trim()
        }
    }
    $uid = 'inline:' + $raw
    $spec = New-ValidatedController $uid '' '' $type $dispName $true $scope $val $inlineOpts '' $where $true $ctrlCtx.props $ctrlCtx.cfg
    $spec.used = $true
    $ctrlCtx.inline_cache[$raw] = $spec
    return $spec
}
# 画面一覧の 1 行の「コントローラ」列を解決し、@(画面操作単位の鎖, リクエスト単位の鎖, include単独行か) を返す
function Resolve-RowControllers([string]$cellText, [string]$where, $ctrlCtx, $el) {
    $screenChain = New-Object System.Collections.Generic.List[object]
    $reqChain = New-Object System.Collections.Generic.List[object]
    if (-not $cellText.Trim() -or -not $el['logic_controller'].on) { return @($screenChain, $reqChain, $false) }
    $seenUids = New-Object 'System.Collections.Generic.HashSet[string]'
    $hasInclude = $false
    $appendCtrl = {
        param($c)
        if ($seenUids.Contains($c.uid)) { return }
        [void]$seenUids.Add($c.uid)
        $c.used = $true
        if ($c.type -ceq 'include') { $hasInclude = $true }
        if ($c.scope -ceq 'request') {
            $reqChain.Add($c)
        } else {
            if ($reqChain.Count -gt 0) {
                Write-Warn ($where + ': リクエスト単位のコントローラの後ろに画面操作単位のコントローラ「' + $c.name + '」が指定されているため、リクエスト単位として扱います')
                $reqChain.Add($c)
            } else {
                $screenChain.Add($c)
            }
        }
    }
    foreach ($tok in (Split-ControllerTokens $cellText)) {
        if ($ctrlCtx.map.ContainsKey($tok)) {
            $anc = New-Object System.Collections.Generic.List[object]
            $curId = $tok
            while ($curId -and $ctrlCtx.map.ContainsKey($curId)) {
                $anc.Add($ctrlCtx.map[$curId])
                $curId = $ctrlCtx.map[$curId].parent_id
            }
            for ($k = $anc.Count - 1; $k -ge 0; $k--) { . $appendCtrl $anc[$k] }
        } else {
            $inl = Parse-InlineController $tok $where $ctrlCtx
            if ($null -ne $inl) {
                . $appendCtrl $inl
            } else {
                Write-Warn ($where + ': コントローラ「' + $tok + '」は「ロジックコントローラ」シートに定義されておらず、簡易書式（例: loop:3 / if:... / once）にも一致しないため無視します')
            }
        }
    }
    return @($screenChain, $reqChain, $hasInclude)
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
    if (@('デバッグ', 'debug', 'debugsampler', 'デバッグサンプラー', 'デバッグサンプラ') -ccontains $k) { return 'debug' }
    return $null
}
# 画面一覧の「デバッグサンプラー」列を解析する（空欄・N → $null / Y・前・後・前後・DISABLE [;props=true;sys=true;vars=false;enabled=false;pos=...] [|表示名]）
function Parse-RowDebugSampler([string]$raw, [string]$where) {
    $s = $raw.Trim()
    if (-not $s) { return $null }
    $customLabel = ''
    $pipeParts = Split-OutsideBraces $s ([char]'|') $false
    if ($pipeParts.Count -ge 2) {
        $s = $pipeParts[0].Trim()
        $rest = New-Object System.Collections.Generic.List[string]
        for ($pi = 1; $pi -lt $pipeParts.Count; $pi++) { $rest.Add($pipeParts[$pi]) }
        $customLabel = ($rest.ToArray() -join '|').Trim()
    }
    $segs = Split-OutsideBraces $s ([char]';') $false
    $modeRaw = ''
    if ($segs.Count -gt 0) { $modeRaw = $segs[0].Trim() }
    $mk = NormalizeKey $modeRaw
    if (@('', 'n', 'no', 'false', '0', 'off', 'いいえ', 'なし', '不要', 'しない') -ccontains $mk) { return $null }
    $pos = 'after'
    $enabled = $true
    if (@('y', 'yes', 'true', '1', 'on', 'はい', '有効', 'する', '後', 'after') -ccontains $mk) {
        $pos = 'after'; $enabled = $true
    } elseif (@('前', 'before') -ccontains $mk) {
        $pos = 'before'; $enabled = $true
    } elseif (@('前後', 'both') -ccontains $mk) {
        $pos = 'both'; $enabled = $true
    } elseif (@('disable', 'disabled', '無効', '無効化') -ccontains $mk) {
        $pos = 'after'; $enabled = $false
    } else {
        Write-Warn ($where + ': デバッグサンプラー「' + $raw + '」は Y / N / 前 / 後 / 前後 / DISABLE のいずれかで記入してください（無視します）')
        return $null
    }
    $dispVars = $true
    $dispProps = $false
    $dispSys = $false
    for ($si = 1; $si -lt $segs.Count; $si++) {
        $opt = $segs[$si].Trim()
        if (-not $opt) { continue }
        $eq = $opt.IndexOf('=')
        if ($eq -le 0) {
            Write-Warn ($where + ': デバッグサンプラーのオプション「' + $opt + '」は「キー=値」の形式で記入してください（無視します）')
            continue
        }
        $ok = $opt.Substring(0, $eq).Trim().ToLowerInvariant().Replace('-', '_')
        $ov = $opt.Substring($eq + 1).Trim()
        if (@('pos', 'position', '位置') -ccontains $ok) {
            $pk = NormalizeKey $ov
            if (@('前', 'before') -ccontains $pk) { $pos = 'before' }
            elseif (@('後', 'after') -ccontains $pk) { $pos = 'after' }
            elseif (@('前後', 'both') -ccontains $pk) { $pos = 'both' }
            else { Write-Warn ($where + ': デバッグサンプラーの pos「' + $ov + '」は 前 / 後 / 前後（before / after / both）で記入してください（無視します）') }
        } elseif (@('enabled', '有効') -ccontains $ok) {
            $bv = Parse-Bool $ov
            if ($null -eq $bv) { Write-Warn ($where + ': デバッグサンプラーの enabled「' + $ov + '」は true / false で記入してください（無視します）') }
            else { $enabled = [bool]$bv }
        } elseif (@('vars', 'variables', 'jmeter_variables', 'displayjmetervariables') -ccontains $ok) {
            $bv = Parse-Bool $ov
            if ($null -eq $bv) { Write-Warn ($where + ': デバッグサンプラーの ' + $ok + '「' + $ov + '」は true / false で記入してください（無視します）') }
            else { $dispVars = [bool]$bv }
        } elseif (@('props', 'properties', 'jmeter_properties', 'displayjmeterproperties') -ccontains $ok) {
            $bv = Parse-Bool $ov
            if ($null -eq $bv) { Write-Warn ($where + ': デバッグサンプラーの ' + $ok + '「' + $ov + '」は true / false で記入してください（無視します）') }
            else { $dispProps = [bool]$bv }
        } elseif (@('sys', 'system', 'system_properties', 'displaysystemproperties') -ccontains $ok) {
            $bv = Parse-Bool $ov
            if ($null -eq $bv) { Write-Warn ($where + ': デバッグサンプラーの ' + $ok + '「' + $ov + '」は true / false で記入してください（無視します）') }
            else { $dispSys = [bool]$bv }
        } else {
            Write-Warn ($where + ': デバッグサンプラーの不明なオプション「' + $ok + '」は無視します（vars / props / sys / pos / enabled）')
        }
    }
    return @{ pos = $pos; enabled = $enabled; label = $customLabel; vars = $dispVars; props = $dispProps; sys = $dispSys }
}
# 思考時間の列（空欄 / 数値 / 最小-最大）→ @(基本ms, ばらつきms) または $null（既定）
function Get-ThinkSpec([string]$v, [string]$where, $cfg) {
    $t = $v.Trim()
    if ($t -ceq '') { return $null }
    $m = [regex]::Match($t, '^([0-9]{1,9})\s*[-～〜~－–—]\s*([0-9]{1,9})$')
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
# リクエスト前待機(ms)の列（空欄・0 → $null / 数値 → @(ms, 0) / 最小-最大 → @(最小, 幅)）
function Get-PreWaitSpec([string]$v, [string]$where) {
    $t = $v.Trim()
    if ($t -ceq '') { return $null }
    $m = [regex]::Match($t, '^([0-9]{1,9})\s*[-～〜~－–—]\s*([0-9]{1,9})$')
    if ($m.Success) {
        $a = [long]$m.Groups[1].Value; $b = [long]$m.Groups[2].Value
        if ($b -lt $a) { Write-Warn ($where + ': リクエスト前待機「' + $v + '」は 最小-最大 の順に記入してください（入れ替えて使います）'); $x = $a; $a = $b; $b = $x }
        if ($a -eq 0L -and $b -eq 0L) { return $null }
        return @($a, ($b - $a))
    }
    if ([regex]::IsMatch($t, '^[0-9]{1,9}$')) {
        $a = [long]$t
        if ($a -eq 0L) { return $null }
        return @($a, 0L)
    }
    Write-Warn ($where + ': リクエスト前待機「' + $v + '」は 1000 / 500-1500 / 0 の形で記入してください（無視します）')
    return $null
}
# 画面一覧の 1 行を確かめて、JMX の生成に使う形にする。使えない行は $null
function Normalize-Row($rec, [int]$index, $cfg, $el, $ctrlCtx = $null) {
    $where = [string]$rec._row + '行目'
    $no = [string]$rec['no']
    if ($no) { $where += '（No ' + $no + '）' }
    $ctrlText = ''
    if ($rec.ContainsKey('controller')) { $ctrlText = [string]$rec['controller'] }
    $screenCtrls = New-Object System.Collections.Generic.List[object]
    $reqCtrls = New-Object System.Collections.Generic.List[object]
    $hasInclude = $false
    if ($null -ne $ctrlCtx -and $ctrlText) {
        $cr = Resolve-RowControllers $ctrlText $where $ctrlCtx $el
        $screenCtrls = $cr[0]
        $reqCtrls = $cr[1]
        $hasInclude = [bool]$cr[2]
    }
    $debugText = ''
    if ($rec.ContainsKey('debug_sampler')) { $debugText = [string]$rec['debug_sampler'] }
    $debugSpec = Parse-RowDebugSampler $debugText $where
    $rtypeRaw = Get-RequestType ([string]$rec['request_type'])
    $url = [string]$rec['url']
    if (-not $url) {
        if ($rec['add_vars']) { Write-Warn ($where + ': 変数加算は URL のある行に記入してください（この行の指定は無視します）') }
        if ($hasInclude) {
            if ($null -ne $debugSpec) { Write-Warn ($where + ': Include コントローラ単独行のデバッグサンプラー指定は無視します（別の単独行として記入してください）') }
            $stepInc = Get-StepType ([string]$rec['step_type'])
            if ($null -eq $stepInc) { Write-Warn ($where + ': 処理区分「' + $rec['step_type'] + '」は ログイン / 業務 / ログアウト のいずれかで記入してください（業務として扱います）'); $stepInc = 'business' }
            $enInc = $true
            if ($rec['enabled']) {
                $eb = Parse-Bool $rec['enabled']
                if ($null -eq $eb) { Write-Warn ($where + ': 有効「' + $rec['enabled'] + '」は Y / N で記入してください（Y として扱います）') }
                else { $enInc = [bool]$eb }
            }
            return @{
                row = $rec._row; no = $no; where = $where; enabled = $enInc; step = $stepInc; type = 'page'
                screen_id = ''; screen_name = ''; action = ''; name = 'Include'; method = ''; url = ''; scheme = ''; host = ''; port = ''; path = ''; rawpath = ''
                args = (New-Object System.Collections.Generic.List[object]); files = (New-Object System.Collections.Generic.List[object])
                body = ''; kind = ''; headers = (New-Object System.Collections.Generic.List[object]); embedded = $false; think = @(0L, 0L); pre_wait = $null
                max_ms = -1; statuses = (New-Object System.Collections.Generic.List[string]); texts = (New-Object System.Collections.Generic.List[string])
                error_texts = (New-Object System.Collections.Generic.List[string]); regex = (New-Object System.Collections.Generic.List[object])
                css = (New-Object System.Collections.Generic.List[object]); json = (New-Object System.Collections.Generic.List[object])
                adds = (New-Object System.Collections.Generic.List[object]); required = ''
                pre = ''; post = ''; comment = [string]$rec['comment']; hostref = $null; id = ''; label = ''
                screen_ctrls = $screenCtrls; req_ctrls = $reqCtrls; is_include = $true; is_debug = $false; debug_sampler = $null
                step_blank = (-not ([string]$rec['step_type']).Trim())
            }
        }
        if ($null -ne $debugSpec -or $rtypeRaw -ceq 'debug') {
            if ($null -eq $debugSpec) {
                if ($debugText.Trim()) { return $null }
                $debugSpec = @{ pos = 'after'; enabled = $true; label = ''; vars = $true; props = $false; sys = $false }
            }
            $stepDbg = Get-StepType ([string]$rec['step_type'])
            if ($null -eq $stepDbg) { Write-Warn ($where + ': 処理区分「' + $rec['step_type'] + '」は ログイン / 業務 / ログアウト のいずれかで記入してください（業務として扱います）'); $stepDbg = 'business' }
            $enDbg = $true
            if ($rec['enabled']) {
                $eb = Parse-Bool $rec['enabled']
                if ($null -eq $eb) { Write-Warn ($where + ': 有効「' + $rec['enabled'] + '」は Y / N で記入してください（Y として扱います）') }
                else { $enDbg = [bool]$eb }
            }
            $scId = ([regex]::Replace([string]$rec['screen_id'], '\s+', ' ')).Trim()
            $scNm = ([regex]::Replace([string]$rec['screen_name'], '\s+', ' ')).Trim()
            $scAc = ([regex]::Replace([string]$rec['action'], '\s+', ' ')).Trim()
            $dbgLabel = $debugSpec.label
            if (-not $dbgLabel) { $dbgLabel = ([regex]::Replace([string]$rec['name'], '\s+', ' ')).Trim() }
            if (-not $dbgLabel) {
                $dp = New-Object System.Collections.Generic.List[string]
                foreach ($x in @($scId, $scNm, $scAc)) { if ($x) { $dp.Add($x) } }
                if ($dp.Count -gt 0) { $dbgLabel = ($dp.ToArray() -join '_') + ' 変数確認' } else { $dbgLabel = '変数確認' }
            }
            return @{
                row = $rec._row; no = $no; where = $where; enabled = ($enDbg -and [bool]$debugSpec.enabled); step = $stepDbg; type = 'debug'
                screen_id = $scId; screen_name = $scNm; action = $scAc; name = $dbgLabel; method = ''; url = ''; scheme = ''; host = ''; port = ''; path = ''; rawpath = ''
                args = (New-Object System.Collections.Generic.List[object]); files = (New-Object System.Collections.Generic.List[object])
                body = ''; kind = ''; headers = (New-Object System.Collections.Generic.List[object]); embedded = $false; think = @(0L, 0L); pre_wait = $null
                max_ms = -1; statuses = (New-Object System.Collections.Generic.List[string]); texts = (New-Object System.Collections.Generic.List[string])
                error_texts = (New-Object System.Collections.Generic.List[string]); regex = (New-Object System.Collections.Generic.List[object])
                css = (New-Object System.Collections.Generic.List[object]); json = (New-Object System.Collections.Generic.List[object])
                adds = (New-Object System.Collections.Generic.List[object]); required = ''
                pre = ''; post = ''; comment = [string]$rec['comment']; hostref = $null; id = ''; label = ''
                screen_ctrls = $screenCtrls; req_ctrls = $reqCtrls; is_include = $false; is_debug = $true; debug_sampler = $debugSpec
                step_blank = (-not ([string]$rec['step_type']).Trim())
            }
        }
        Write-Warn ($where + ': URL が空のためスキップします')
        return $null
    }
    if ($hasInclude) {
        Write-Warn ($where + ': Include コントローラは URL 空欄の単独行に指定してください（URL のある行では外部 JMX 読み込みに子要素を置かないでください）')
    }
    $enabled = $true
    if ($rec['enabled']) {
        $e = Parse-Bool $rec['enabled']
        if ($null -eq $e) { Write-Warn ($where + ': 有効「' + $rec['enabled'] + '」は Y / N で記入してください（Y として扱います）') }
        else { $enabled = [bool]$e }
    }
    $step = Get-StepType ([string]$rec['step_type'])
    if ($null -eq $step) { Write-Warn ($where + ': 処理区分「' + $rec['step_type'] + '」は ログイン / 業務 / ログアウト のいずれかで記入してください（業務として扱います）'); $step = 'business' }
    $rtype = $rtypeRaw
    if ($rtype -ceq 'debug') {
        Write-Warn ($where + ': 種別「デバッグ」は URL 空欄の単独行用です（URL があるため種別「画面」として扱い、デバッグサンプラーを直後に追加します）')
        $rtype = 'page'
        if ($null -eq $debugSpec -and -not $debugText.Trim()) {
            $debugSpec = @{ pos = 'after'; enabled = $true; label = ''; vars = $true; props = $false; sys = $false }
        }
    }
    if ($null -eq $rtype) { Write-Warn ($where + ': 種別「' + $rec['request_type'] + '」は 画面 / Ajax / デバッグ のいずれかで記入してください（画面として扱います）'); $rtype = 'page' }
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
    if ($kind -ceq 'form') {
        $args2 = Get-RequestArguments (Split-Pairs $body) $false
    } elseif ($kind -ceq 'multipart') {
        # multipart は改行区切りのみ（値に & を含むファイル名・入力値を誤分割しない）
        $mpPairs = New-Object System.Collections.Generic.List[object]
        foreach ($line in (NormNl $body).Split([char]10)) {
            $p2 = $line.Trim()
            if (-not $p2) { continue }
            $eq = $p2.IndexOf('=')
            if ($eq -ge 0) { $mpPairs.Add(@($p2.Substring(0, $eq).Trim(), $p2.Substring($eq + 1).Trim())) } else { $mpPairs.Add(@($p2, '')) }
        }
        $args2 = Get-RequestArguments $mpPairs $true
    }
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
    $hasHeaderOrCommon = {
        param($name)
        if (& $hasHeader $name) { return $true }
        $ln = $name.ToLowerInvariant()
        foreach ($h in $cfg['_common_headers']) { if (([string]$h[0]).ToLowerInvariant() -ceq $ln) { return $true } }
        return $false
    }
    $ctype = ''
    if ($kind -ceq 'json') { $ctype = 'application/json' } elseif ($kind -ceq 'xml') { $ctype = 'application/xml' }
    if ($ctype -and -not (& $hasHeaderOrCommon 'Content-Type')) { $headers.Add(@('Content-Type', $ctype)) }
    if ($rtype -ceq 'ajax') {
        if ([bool]$cfg['ajax_requested_with'] -and -not (& $hasHeaderOrCommon 'X-Requested-With')) { $headers.Add(@('X-Requested-With', 'XMLHttpRequest')) }
        $ajaxAcc = [string]$cfg['ajax_accept']
        if ($ajaxAcc -and -not (& $hasHeaderOrCommon 'Accept')) { $headers.Add(@('Accept', $ajaxAcc)) }
        $th = [string]$cfg['token_header_name']
        if ($th -and $el['token_carry'].on -and (@('POST', 'PUT', 'PATCH', 'DELETE') -ccontains $method) -and -not (& $hasHeaderOrCommon $th)) { $headers.Add(@($th, '${CSRF_TOKEN}')) }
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
    $required = New-Object System.Collections.Generic.List[string]
    $regex = Parse-Assign $rec['regex_extract'] $where '正規表現抽出' $required
    $css = New-Object System.Collections.Generic.List[object]
    foreach ($x in (Parse-Assign $rec['css_extract'] $where 'CSS抽出' $required)) {
        $expr = [string]$x[1]
        $attr = ''
        $am = [regex]::Match($expr, '^(.*\S)\s*@([A-Za-z_:][-A-Za-z0-9_:.]*)$')
        if ($am.Success) { $expr = $am.Groups[1].Value; $attr = $am.Groups[2].Value }
        $css.Add(@($x[0], $expr, $attr, [string]$x[2]))
    }
    $json = Parse-Assign $rec['json_extract'] $where 'JSON抽出' $required
    $adds = Parse-AddVars $rec['add_vars'] $where
    if ($required.Count -gt 0) {
        # 同名の再代入で抽出失敗が隠れるのを防ぐ。
        $seen = New-Object 'System.Collections.Generic.HashSet[string]'
        foreach ($x in ($regex.ToArray() + $css.ToArray() + $json.ToArray() + $adds.ToArray())) {
            if ($required.Contains($x[0]) -and -not $seen.Add($x[0])) {
                throw (New-ToolError ($where + ': 必須抽出の変数 ' + $x[0] + ' は同じ行の他の抽出・変数加算の出力と別の名前にしてください'))
            }
        }
    }
    foreach ($x in $adds) {
        # 全件抽出（[-1]）の結果は 変数名_1, 変数名_2 ... に入り、変数名そのものは NOT_FOUND になる
        $all = $false
        foreach ($y in $regex) { if ($y[0] -ceq $x[1] -and $y[2] -ceq '-1') { $all = $true } }
        foreach ($y in $css) { if ($y[0] -ceq $x[1] -and $y[3] -ceq '-1') { $all = $true } }
        foreach ($y in $json) { if ($y[0] -ceq $x[1] -and $y[2] -ceq '-1') { $all = $true } }
        if ($all) { Write-Warn ($where + ': 変数加算の ' + $x[1] + ' は全件抽出（[-1]）の変数です。' + $x[1] + '_1 のように番号を付けて指定してください（このままでは ' + $x[0] + ' が NOT_FOUND になります）') }
    }
    return @{
        row = $rec._row; no = $no; where = $where; enabled = $enabled; step = $step; type = $rtype
        screen_id = ([regex]::Replace([string]$rec['screen_id'], '\s+', ' ')).Trim()
        screen_name = ([regex]::Replace([string]$rec['screen_name'], '\s+', ' ')).Trim()
        action = ([regex]::Replace([string]$rec['action'], '\s+', ' ')).Trim()
        name = $name; method = $method; url = $full; scheme = $p.scheme; host = $p.host; port = $p.port; path = $path; rawpath = $p.path
        args = $args2; files = $files; body = $rawBody; kind = $kind; headers = $headers; embedded = $embedded
        think = (Get-ThinkSpec ([string]$rec['think_ms']) $where $cfg)
        pre_wait = (Get-PreWaitSpec ([string](Get-Prop $rec 'pre_wait_ms' $(if ($rec.ContainsKey('pre_wait_ms')) { $rec['pre_wait_ms'] } else { '' }))) $where)
        max_ms = $maxMs; statuses = $statuses; texts = $texts; error_texts = $errTexts
        regex = $regex; css = $css; json = $json; adds = $adds; required = ($required -join ' ')
        pre = [string]$rec['pre_script']; post = [string]$rec['post_script']; comment = [string]$rec['comment']
        hostref = $null; id = ''; label = ''
        screen_ctrls = $screenCtrls; req_ctrls = $reqCtrls; is_include = $false; is_debug = $false; debug_sampler = $debugSpec
    }
}
# 処理区分が空欄のデバッグ・Include の単独行が、同じ処理区分の行の間にある場合は、その処理区分として扱う
# （業務として扱うとログインの区間が 2 つに分かれ、初回のみログインでログインの送信が飛ばされるため）
function Resolve-BlankSteps($rows) {
    for ($i = 0; $i -lt $rows.Count; $i++) {
        $r = $rows[$i]
        if (-not ($r.is_include -or $r.is_debug) -or -not $r.step_blank) { continue }
        $prev = $null
        for ($k = $i - 1; $k -ge 0; $k--) { if (-not $rows[$k].is_include -and -not $rows[$k].is_debug) { $prev = $rows[$k].step; break } }
        $next = $null
        for ($k = $i + 1; $k -lt $rows.Count; $k++) { if (-not $rows[$k].is_include -and -not $rows[$k].is_debug) { $next = $rows[$k].step; break } }
        if ($null -ne $prev -and $prev -ceq $next) { $r.step = $prev }
    }
}
# ラベルに使う文字列（改行・タブ・連続した空白を 1 つの空白にする）
function Get-LabelPart([string]$s) { return ([regex]::Replace($s, '\s+', ' ')).Trim() }
# コントローラ鎖の比較キー
function Get-ChainKey($chain) {
    $ids = New-Object System.Collections.Generic.List[string]
    foreach ($c in $chain) { $ids.Add([string]$c.uid) }
    return ($ids.ToArray() -join [char]2)
}
# 画面一覧の行を画面操作（トランザクション）にまとめる。画面ID・画面名・操作と画面操作単位のコントローラが同じ連続した行が 1 つの画面操作
function Group-Rows($rows, $cfg, $el) {
    $groups = New-Object System.Collections.Generic.List[object]
    $cur = $null
    $seq = 0
    foreach ($r in $rows) {
        $ckey = Get-ChainKey $r.screen_ctrls
        if ($r.is_include) {
            $cur = $null
            $incLabel = 'Include'
            if ($r.screen_ctrls.Count -gt 0) { $incLabel = [string]$r.screen_ctrls[$r.screen_ctrls.Count - 1].name }
            $ig = @{ gid = ''; key = ''; ctrl_key = $ckey; label = $incLabel; rows = (New-Object System.Collections.Generic.List[object]); step = $r.step
                screen_ctrls = $r.screen_ctrls; is_include = $true; is_debug = $false; think = @(0L, 0L); enabled = [bool]$r.enabled; desc = $incLabel; rows_text = ([string]$r.row + ' 行目') }
            $ig.rows.Add($r)
            $groups.Add($ig)
            continue
        }
        if ($r.is_debug) {
            $cur = $null
            $dg = @{ gid = ''; key = ''; ctrl_key = $ckey; label = [string]$r.name; rows = (New-Object System.Collections.Generic.List[object]); step = $r.step
                screen_ctrls = $r.screen_ctrls; is_include = $false; is_debug = $true; think = @(0L, 0L); enabled = [bool]$r.enabled; desc = [string]$r.name; rows_text = ([string]$r.row + ' 行目') }
            $dg.rows.Add($r)
            $groups.Add($dg)
            continue
        }
        $key = $r.screen_id + [char]1 + $r.screen_name + [char]1 + $r.action
        $hasKey = [bool]($r.screen_id -or $r.screen_name -or $r.action)
        if ($null -ne $cur -and -not $cur.is_include -and -not $cur.is_debug -and $hasKey -and $cur.key -ceq $key) {
            if ($cur.ctrl_key -ceq $ckey) {
                $cur.rows.Add($r)
                if ($r.step -cne $cur.step) {
                    Write-Warn ($r.where + ': 同じ画面操作（' + $cur.label + '）の中で処理区分が違います（最初の行の「' + $script:StepLabels[$cur.step] + '」として扱います）')
                    $r.step = $cur.step
                }
                continue
            } else {
                Write-Warn ($r.where + ': 同じ画面操作（' + $cur.label + '）の中で画面操作単位のコントローラ指定が異なるため、別の画面操作として分けます（同じコントローラにまとめる場合は同じコントローラIDを記入してください）')
            }
        }
        $seq++
        $gid = 'S' + $seq.ToString('00', $script:Inv)
        $parts = New-Object System.Collections.Generic.List[string]
        $parts.Add($gid)
        foreach ($x in @($r.screen_id, $r.screen_name, $r.action)) { if ($x) { $parts.Add((Get-LabelPart $x)) } }
        if ($parts.Count -eq 1) { $parts.Add($r.name) }
        $cur = @{ gid = $gid; key = $key; ctrl_key = $ckey; label = ($parts.ToArray() -join '_'); rows = (New-Object System.Collections.Generic.List[object]); step = $r.step
            screen_ctrls = $r.screen_ctrls; is_include = $false; is_debug = $false }
        $cur.rows.Add($r)
        $groups.Add($cur)
    }
    foreach ($g in $groups) {
        if ($g.is_include -or $g.is_debug) { continue }
        $k = 1
        $enabledThink = $null
        $anyThink = $null
        $anyOn = $false
        foreach ($r in $g.rows) {
            $r.id = $g.gid + '-' + $k
            $r.label = $r.id + '_' + $r.name
            if ($null -ne $r.think) {
                $anyThink = $r.think
                if ($r.enabled) { $enabledThink = $r.think }
            }
            if ($r.enabled) { $anyOn = $true }
            $k++
        }
        $think = if ($null -ne $enabledThink) { $enabledThink } else { $anyThink }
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
# 1 リクエストの HTTP Request と配下の要素（ヘッダ・前処理・抽出・後処理・検証）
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
    if ($r.ContainsKey('pre_wait') -and $null -ne $r.pre_wait) {
        $pwText = Get-ThinkText $r.pre_wait
        if ([long]$r.pre_wait[1] -le 0L) {
            $msStr = [string]$r.pre_wait[0]
            $kids.Add((JNode (JObj 'ConstantTimer' 'ConstantTimerGui' 'ConstantTimer' (Nm 'req_pre_wait' '' $el @{ ID = $r.id; TEXT = $pwText }) $true @(, (PStr 'ConstantTimer.delay' $msStr)) (Fill $script:CM.req_pre_wait @{ TEXT = $pwText })) $null))
        } else {
            $kids.Add((JNode (JObj 'UniformRandomTimer' 'UniformRandomTimerGui' 'UniformRandomTimer' (Nm 'req_pre_wait_rand' '' $el @{ ID = $r.id; TEXT = $pwText }) $true @(
                            (PStr 'ConstantTimer.delay' ([string]$r.pre_wait[0])),
                            (PStr 'RandomTimer.range' ([string]$r.pre_wait[1]))) (Fill $script:CM.req_pre_wait @{ TEXT = $pwText })) $null))
        }
    }
    if ($r.pre) { $kids.Add((JNode (Jsr223 'JSR223PreProcessor' (Nm 'req_pre' '' $el $ids) $true '' $r.pre $script:CM.req_pre) $null)) }
    if ($r.required) {
        $kids.Add((JNode (Jsr223 'JSR223PostProcessor' (Nm 'req_reset' '' $el $ids) $true $r.required $script:SC.reset_required $script:CM.req_reset) $null))
    }
    foreach ($x in $r.regex) {
        $template = '$0$'
        # 取り出す範囲の ( があれば、その部分を使う（\( と [(] は文字の「(」なので除いて調べる。名前付きキャプチャ (?<name>...) も有効）
        $bare = [regex]::Replace([string]$x[1], '(?s)\\.|\[\^?\]?(?:\\.|[^\]\\])*\]', '')
        if ([regex]::IsMatch($bare, '\((?!\?(?!<[A-Za-z]))')) { $template = '$1$' }
        $mn = '1'
        if ($x.Length -ge 3 -and [string]$x[2]) { $mn = [string]$x[2] }
        $rcmt = Fill $script:CM.req_regex @{ VAR = $x[0] }
        if ($mn -ceq '-1') { $rcmt += '（全件抽出: ${' + $x[0] + '_1}, ${' + $x[0] + '_2} ... / 件数 ${' + $x[0] + '_matchNr}。ForEach Controller で利用可能）' }
        $kids.Add((JNode (JObj 'RegexExtractor' 'RegexExtractorGui' 'RegexExtractor' (Nm 'req_regex' '' $el @{ ID = $r.id; VAR = $x[0] }) $true @(
                        (PStr 'RegexExtractor.useHeaders' 'false'), (PStr 'RegexExtractor.refname' $x[0]), (PStr 'RegexExtractor.regex' $x[1]),
                        (PStr 'RegexExtractor.template' $template), (PStr 'RegexExtractor.default' 'NOT_FOUND'),
                        (PBool 'RegexExtractor.default_empty_value' $false), (PStr 'RegexExtractor.match_number' $mn)) $rcmt) $null))
    }
    foreach ($x in $r.css) {
        $shown = [string]$x[1]
        if ($x[2]) { $shown += ' の属性 ' + $x[2] } else { $shown += ' の文字列' }
        $mn = '1'
        if ($x.Length -ge 4 -and [string]$x[3]) { $mn = [string]$x[3] }
        $ccmt = Fill $script:CM.req_css @{ VAR = $x[0]; EXPR = $shown }
        if ($mn -ceq '-1') { $ccmt += '（全件抽出: ${' + $x[0] + '_1}, ${' + $x[0] + '_2} ... / 件数 ${' + $x[0] + '_matchNr}。ForEach Controller で利用可能）' }
        $kids.Add((JNode (JObj 'HtmlExtractor' 'HtmlExtractorGui' 'HtmlExtractor' (Nm 'req_css' '' $el @{ ID = $r.id; VAR = $x[0] }) $true @(
                        (PStr 'HtmlExtractor.refname' $x[0]), (PStr 'HtmlExtractor.expr' $x[1]), (PStr 'HtmlExtractor.attribute' $x[2]),
                        (PStr 'HtmlExtractor.default' 'NOT_FOUND'), (PBool 'HtmlExtractor.default_empty_value' $false), (PStr 'HtmlExtractor.match_number' $mn),
                        (PStr 'HtmlExtractor.extractor_impl' 'JSOUP')) $ccmt) $null))
    }
    foreach ($x in $r.json) {
        $mn = '1'
        if ($x.Length -ge 3 -and [string]$x[2]) { $mn = [string]$x[2] }
        $jcmt = Fill $script:CM.req_json @{ VAR = $x[0]; PATH = $x[1] }
        if ($mn -ceq '-1') { $jcmt += '（全件抽出: ${' + $x[0] + '_1}, ${' + $x[0] + '_2} ... / 件数 ${' + $x[0] + '_matchNr}。ForEach Controller で利用可能）' }
        $kids.Add((JNode (JObj 'JSONPostProcessor' 'JSONPostProcessorGui' 'JSONPostProcessor' (Nm 'req_json' '' $el @{ ID = $r.id; VAR = $x[0] }) $true @(
                        (PStr 'JSONPostProcessor.referenceNames' $x[0]), (PStr 'JSONPostProcessor.jsonPathExprs' $x[1]),
                        (PStr 'JSONPostProcessor.match_numbers' $mn), (PStr 'JSONPostProcessor.defaultValues' 'NOT_FOUND')) $jcmt) $null))
    }
    foreach ($x in $r.adds) {
        $acmt = Fill $script:CM.req_add @{ VAR = $x[0]; SRC = $x[1]; NUM = $x[2] }
        $kids.Add((JNode (Jsr223 'JSR223PostProcessor' (Nm 'req_add' '' $el @{ ID = $r.id; VAR = $x[0] }) $true ($x[0] + '=' + $x[1] + $x[2]) $script:SC.var_add $acmt) $null))
    }
    if ($r.post) { $kids.Add((JNode (Jsr223 'JSR223PostProcessor' (Nm 'req_post' '' $el $ids) $true '' $r.post $script:CM.req_post) $null)) }
    Add-Assertions $kids $r $el
    $reqAct = [string]$cfg['required_extract_failure_action']
    if ($r.required) {
        $reqParam = if ($reqAct -ceq 'next_iteration') { $r.required } else { $reqAct + '|' + $r.required }
        $kids.Add((JNode (Jsr223 'JSR223Assertion' (Nm 'req_required' '' $el $ids) $true $reqParam $script:SC.check_required $script:CM.req_required) $null))
    }
    if ($r.ContainsKey('judge') -and $r.judge) {
        $act = [string]$cfg['login_failure_action']
        # 必須抽出で反復が終わるとログイン区間の最終行まで進まないため、この行で失敗を数える。
        $onError = $cfg['on_sample_error']
        if ($r.required -and $reqAct -ceq 'next_iteration' -and $onError -ceq 'continue') { $onError = 'startnextloop' }
        $kids.Add((JNode (Jsr223 'JSR223Assertion' (Nm 'login_judge' 'login_control' $el @{ ID = $r.id }) $el['login_control'].enabled ($act + '|' + $r.judge + '|' + $onError) $script:SC.login_judge (Cm 'login_judge' 'login_control' $el @{ ACTION = $act })) $null))
    }
    return (JNode (JObj 'HTTPSamplerProxy' 'HttpTestSampleGui' 'HTTPSamplerProxy' $r.label ([bool]$r.enabled) $props $comment) $kids)
}
# Debug Sampler 1 個の JMX ノードを作る
function New-DebugSamplerNode([string]$name, [bool]$enabled, $spec, [string]$comment) {
    return (JNode (JObj 'DebugSampler' 'TestBeanGUI' 'DebugSampler' $name $enabled @(
                (PBool 'displayJMeterProperties' ([bool]$spec.props)),
                (PBool 'displayJMeterVariables' ([bool]$spec.vars)),
                (PBool 'displaySystemProperties' ([bool]$spec.sys))) $comment) $null)
}
# 1 リクエスト分のノード一覧（前デバッグ + HTTP Request + 後デバッグ）
function Request-Nodes($r, $cfg, $el, $ctx) {
    $out = New-Object System.Collections.Generic.List[object]
    $ds = $null
    if ($r.ContainsKey('debug_sampler')) { $ds = $r.debug_sampler }
    $mkDbg = {
        param([string]$side)
        $suffix = ''
        $posText = $r.label + ' の直後'
        if ($side -ceq 'before') {
            $suffix = '・前'
            $posText = $r.label + ' の直前'
        } elseif ($ds.pos -ceq 'both') {
            $suffix = '・後'
        }
        if ($ds.label) {
            $dname = Nm 'req_debug_custom' '' $el @{ ID = $r.id; LABEL = $ds.label; SUFFIX = $suffix }
        } else {
            $dname = Nm 'req_debug' '' $el @{ ID = $r.id; SUFFIX = $suffix }
        }
        $dcmt = Fill $script:CM.req_debug @{ POS = $posText }
        return (New-DebugSamplerNode $dname ([bool]$r.enabled -and [bool]$ds.enabled) $ds $dcmt)
    }
    if ($null -ne $ds -and ($ds.pos -ceq 'before' -or $ds.pos -ceq 'both')) { $out.Add((& $mkDbg 'before')) }
    $out.Add((Request-Node $r $cfg $el $ctx))
    if ($null -ne $ds -and ($ds.pos -ceq 'after' -or $ds.pos -ceq 'both')) { $out.Add((& $mkDbg 'after')) }
    return ,$out
}
# ロジックコントローラ 1 個の JMX ノードを作る（JMeter 5.6.3 準拠）。戻り値: @{ node = 外側ノード; body = 子要素を追加する List }
function Build-ControllerNode($c, $el, $cfg) {
    $p = $c.params
    $en = [bool]$c.enabled
    $scopeLabel = $(if ($c.scope -ceq 'request') { 'リクエスト単位' } else { '画面操作単位' })
    $idPart = ''
    if ($c.id) { $idPart = '（ID: ' + $c.id + '）' }
    $cmt = $el['logic_controller'].prefix + ' ロジックコントローラ' + $idPart + ': ' + $script:ControllerTypeNames[$c.type] + ' / ' + $scopeLabel + ' / ' + $c.summary
    if ($c.comment) { $cmt += "`n" + $c.comment }
    if ($c.type -ceq 'poll') {
        $tagId = if ($c.id) { $c.id } else { [string]$p['state_var'] }
        $initParams = [string]$p['count_var'] + '|' + [string]$p['state_var']
        $initNode = JNode (Jsr223 'JSR223Sampler' (Nm 'poll_init' '' $el @{ NAME = $tagId }) $true $initParams $script:SC.poll_init (Fill $script:CM.poll_init @{ VAR = [string]$p['state_var']; CVAR = [string]$p['count_var'] })) $null
        $whileKids = New-Object System.Collections.Generic.List[object]
        $iv = [long]$p['interval_ms']
        if ($iv -gt 0L) {
            if ([bool]$p['skip_first_wait']) {
                $whileKids.Add((JNode (Jsr223 'JSR223Timer' (Nm 'poll_timer' '' $el @{ NAME = $tagId; MS = [string]$iv }) $true ([string]$p['count_var'] + '|' + [string]$iv) $script:SC.poll_timer (Fill $script:CM.poll_timer @{ MS = [string]$iv })) $null))
            } else {
                $whileKids.Add((JNode (JObj 'ConstantTimer' 'ConstantTimerGui' 'ConstantTimer' (Nm 'poll_ctimer' '' $el @{ NAME = $tagId; MS = [string]$iv }) $true @(, (PStr 'ConstantTimer.delay' ([string]$iv))) (Fill $script:CM.poll_ctimer @{ MS = [string]$iv })) $null))
            }
        }
        $chkParams = [string]$p['count_var'] + '|' + [string]$p['max_count'] + '|' + [string]$p['state_var'] + '|' +
            [string]$p['done_values'] + '|' + [string]$p['fail_values'] + '|' +
            $(if ([bool]$p['fail_on_timeout']) { 'true' } else { 'false' }) + '|' + [string]$p['fail_action'] + '|' +
            $(if ([bool]$p['invert']) { 'true' } else { 'false' })
        $whileKids.Add((JNode (Jsr223 'JSR223Assertion' (Nm 'poll_check' '' $el @{ NAME = $tagId }) $true $chkParams $script:SC.poll_check (Fill $script:CM.poll_check @{ MAX = [string]$p['max_count']; VAR = [string]$p['state_var'] })) $null))
        $whileNode = JNode (JObj 'WhileController' 'WhileControllerGui' 'WhileController' (Nm 'poll_while' '' $el @{ NAME = $tagId }) $true @(, (PStr 'WhileController.condition' ([string]$p['condition']))) $cmt) $whileKids
        $wrapNode = JNode (JObj 'GenericController' 'LogicControllerGui' 'GenericController' $c.name $en @() $cmt) @($initNode, $whileNode)
        return @{ node = $wrapNode; body = $whileNode.kids }
    }
    $obj = $null
    switch -CaseSensitive ($c.type) {
        'loop' {
            $obj = JObj 'LoopController' 'LoopControlPanel' 'LoopController' $c.name $en @(
                (PBool 'LoopController.continue_forever' ([bool]$p['continue_forever'])),
                (PStr 'LoopController.loops' ([string]$p['loops']))) $cmt
        }
        'if' {
            $obj = JObj 'IfController' 'IfControllerPanel' 'IfController' $c.name $en @(
                (PStr 'IfController.condition' ([string]$p['condition'])),
                (PBool 'IfController.evaluateAll' ([bool]$p['evaluate_all'])),
                (PBool 'IfController.useExpression' ([bool]$p['use_expression']))) $cmt
        }
        'while' {
            $obj = JObj 'WhileController' 'WhileControllerGui' 'WhileController' $c.name $en @(
                , (PStr 'WhileController.condition' ([string]$p['condition']))) $cmt
        }
        'foreach' {
            $fprops = New-Object System.Collections.Generic.List[object]
            $fprops.Add((PStr 'ForeachController.inputVal' ([string]$p['input_val'])))
            $fprops.Add((PStr 'ForeachController.returnVal' ([string]$p['return_val'])))
            $fprops.Add((PBool 'ForeachController.useSeparator' ([bool]$p['use_separator'])))
            if ([string]$p['start_index'] -cne '') { $fprops.Add((PStr 'ForeachController.startIndex' ([string]$p['start_index']))) }
            if ([string]$p['end_index'] -cne '') { $fprops.Add((PStr 'ForeachController.endIndex' ([string]$p['end_index']))) }
            $obj = JObj 'ForeachController' 'ForeachControlPanel' 'ForeachController' $c.name $en $fprops $cmt
        }
        'once' {
            $obj = JObj 'OnceOnlyController' 'OnceOnlyControllerGui' 'OnceOnlyController' $c.name $en @() $cmt
        }
        'simple' {
            $obj = JObj 'GenericController' 'LogicControllerGui' 'GenericController' $c.name $en @() $cmt
        }
        'throughput' {
            $obj = JObj 'ThroughputController' 'ThroughputControllerGui' 'ThroughputController' $c.name $en @(
                (PInt 'ThroughputController.style' ([int]$p['style'])),
                (PBool 'ThroughputController.perThread' ([bool]$p['per_thread'])),
                (PStr 'ThroughputController.maxThroughput' ([string]$p['max_throughput'])),
                (PStr 'ThroughputController.percentThroughput' ([string]$p['percent_throughput']))) $cmt
        }
        'switch' {
            $obj = JObj 'SwitchController' 'SwitchControllerGui' 'SwitchController' $c.name $en @(
                , (PStr 'SwitchController.value' ([string]$p['value']))) $cmt
        }
        'random' {
            $obj = JObj 'RandomController' 'RandomControlGui' 'RandomController' $c.name $en @(
                , (PInt 'InterleaveControl.style' ([int]$p['style']))) $cmt
        }
        'random_order' {
            $obj = JObj 'RandomOrderController' 'RandomOrderControllerGui' 'RandomOrderController' $c.name $en @() $cmt
        }
        'interleave' {
            $obj = JObj 'InterleaveControl' 'InterleaveControlGui' 'InterleaveControl' $c.name $en @(
                (PInt 'InterleaveControl.style' ([int]$p['style'])),
                (PBool 'InterleaveControl.accrossThreads' ([bool]$p['across_threads']))) $cmt
        }
        'runtime' {
            $obj = JObj 'RunTime' 'RunTimeGui' 'RunTime' $c.name $en @(
                , (PStr 'RunTime.seconds' ([string]$p['seconds']))) $cmt
        }
        'critical' {
            $obj = JObj 'CriticalSectionController' 'CriticalSectionControllerGui' 'CriticalSectionController' $c.name $en @(
                , (PStr 'CriticalSectionController.lockName' ([string]$p['lock_name']))) $cmt
        }
        'transaction' {
            $obj = JObj 'TransactionController' 'TransactionControllerGui' 'TransactionController' $c.name $en @(
                (PBool 'TransactionController.parent' ([bool]$p['parent'])),
                (PBool 'TransactionController.includeTimers' ([bool]$p['include_timers']))) $cmt
        }
        'include' {
            $obj = JObj 'IncludeController' 'IncludeControllerGui' 'IncludeController' $c.name $en @(
                , (PStr 'IncludeController.includepath' ([string]$p['include_path']))) $cmt
        }
    }
    $nd = JNode $obj $null
    if ($p.ContainsKey('interval_ms') -and [long]$p['interval_ms'] -gt 0L) {
        $msStr = [string]$p['interval_ms']
        $tagId = if ($c.id) { $c.id } else { $c.type }
        $nd.kids.Add((JNode (JObj 'ConstantTimer' 'ConstantTimerGui' 'ConstantTimer' (Nm 'ctrl_timer' '' $el @{ NAME = $tagId; MS = $msStr }) $true @(, (PStr 'ConstantTimer.delay' $msStr)) (Fill $script:CM.ctrl_timer @{ MS = $msStr })) $null))
    }
    return @{ node = $nd; body = $nd.kids }
}
# 要素の並びをコントローラ鎖で入れ子に組み立てる（画面操作単位・リクエスト単位で共通）
# $wrapMultiChild = $true のとき、random / random_order / interleave / switch 直下の複数ノード（画面操作＋思考時間）を Simple Controller で 1 枝にまとめる
function Build-ControllerTree($items, [scriptblock]$getChain, [scriptblock]$getNodes, $el, $cfg, [bool]$wrapMultiChild = $false) {
    $root = New-Object System.Collections.Generic.List[object]
    $stack = New-Object System.Collections.Generic.List[object]
    foreach ($item in $items) {
        $chain = @(& $getChain $item)
        $chainLen = $chain.Count
        $common = 0
        while ($common -lt $stack.Count -and $common -lt $chainLen -and $stack[$common].uid -ceq $chain[$common].uid -and $chain[$common].type -cne 'include') { $common++ }
        while ($stack.Count -gt $common) { $stack.RemoveAt($stack.Count - 1) }
        for ($k = $common; $k -lt $chainLen; $k++) {
            $c = $chain[$k]
            $built = Build-ControllerNode $c $el $cfg
            if ($stack.Count -gt 0) { $target = $stack[$stack.Count - 1].body } else { $target = $root }
            $target.Add($built.node)
            $stack.Add(@{ uid = $c.uid; type = $c.type; node = $built.node; body = $built.body })
        }
        # Include の単独行は、行の「有効」= N を Include Controller に反映する（要素の有効・無効は attrs の 4 番目）
        if ($item.is_include -and -not $item.enabled -and $common -lt $chainLen -and $chain[$chainLen - 1].type -ceq 'include') { $stack[$stack.Count - 1].node.elem.attrs[3][1] = 'false' }
        $itemNodes = @(& $getNodes $item)
        if ($itemNodes.Count -gt 0) {
            if ($stack.Count -gt 0) { $target = $stack[$stack.Count - 1].body } else { $target = $root }
            if ($wrapMultiChild -and $stack.Count -gt 0 -and (@('random', 'random_order', 'interleave', 'switch') -ccontains $stack[$stack.Count - 1].type) -and $itemNodes.Count -gt 1) {
                $bname = [string]$item.label
                if ($item.ContainsKey('gid') -and $item.gid) {
                    $bcmt = '画面操作 ' + $item.gid + ' と思考時間を 1 つの分岐としてまとめる Simple Controller（' + $script:ControllerTypeNames[$stack[$stack.Count - 1].type] + ' 配下用）。'
                } else {
                    $bcmt = 'リクエスト ' + $item.id + ' とデバッグサンプラーを 1 つの分岐としてまとめる Simple Controller（' + $script:ControllerTypeNames[$stack[$stack.Count - 1].type] + ' 配下用）。'
                }
                $target.Add((JNode (JObj 'GenericController' 'LogicControllerGui' 'GenericController' $bname ([bool]$item.enabled) @() $bcmt) $itemNodes))
            } else {
                foreach ($nd in $itemNodes) { $target.Add($nd) }
            }
        }
    }
    return ,$root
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
    if ($g.is_include) { return ,$out }
    if ($g.is_debug) {
        $dr = $g.rows[0]
        $noText = ''
        if ($dr.no) { $noText = '・No ' + $dr.no }
        $dcmt = Fill $script:CM.standalone_debug @{ ROW = [string]$dr.row; NO = $noText }
        if ($dr.comment) { $dcmt += "`n" + $dr.comment }
        $dname = Nm 'standalone_debug' '' $el @{ LABEL = [string]$dr.name }
        $dnodes = Build-ControllerTree $g.rows { param($r) $r.req_ctrls } { param($r) New-DebugSamplerNode $dname ([bool]$r.enabled) $r.debug_sampler $dcmt } $el $cfg $false
        foreach ($x in $dnodes) { $out.Add($x) }
        return ,$out
    }
    $reqs = Build-ControllerTree $g.rows { param($r) $r.req_ctrls } { param($r) foreach ($x in (Request-Nodes $r $cfg $el $ctx)) { $x } } $el $cfg $true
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
    if ($v -and (Test-LoginLiteralPath $v)) {
        $lp = $v.Split([char]'?')[0]
        # base_url にパス（コンテキストパス）があるとき、画面一覧の URL と同じ書き方（例: /login）なら、実際のパス（例: /app/login）と比べる
        $bp = Parse-Url ([string]$cfg['base_url'])
        if ($null -ne $bp) {
            $ctxPath = ([string]$bp.path).TrimEnd('/')
            $full = $ctxPath + $lp
            $paths = @($rows | Where-Object { -not $_.is_include -and -not $_.is_debug } | ForEach-Object { [string]$_.rawpath })
            if ($ctxPath -and -not ($paths -ccontains $lp) -and ($paths -ccontains $full)) { return @((Pct-Encode $full $script:PathSafe), '', ($v + '（' + $full + '）')) }
        }
        return @((Pct-Encode $lp $script:PathSafe), '', $v)
    }
    if ($v) { return @('', $v, $v) }
    foreach ($r in $rows) {
        if (-not $r.is_include -and -not $r.is_debug -and $r.step -ceq 'login' -and $r.method -ceq 'GET' -and $r.type -ceq 'page') { return @((Pct-Encode ([string]$r.rawpath) $script:PathSafe), '', ([string]$r.rawpath + '（処理区分「ログイン」の最初の GET の行）')) }
    }
    return @('', '', '')
}
# JMX を作る。戻り値: @(JMX の文字列, 接続先の一覧)
function Build-ScrnJmx($cfg, $rows, $groups, $el, $ctx, $ctrlCtx = $null) {
    $hosts = Assign-Hosts $cfg $rows
    $ctx.embedded_include = Get-EmbeddedInclude $cfg $hosts
    $hasDur = ([string]$cfg['duration'] -cne '') -and ([long]$cfg['duration'] -gt 0)
    $hasDelay = ([string]$cfg['startup_delay'] -cne '') -and ([long]$cfg['startup_delay'] -gt 0)
    $scheduler = $hasDur -or $hasDelay
    $hasLogin = $ctx.has_login
    $once = $hasLogin -and ([string]$cfg['login_mode'] -ceq 'once') -and $el['login_control'].enabled
    $clear = [string]$cfg['cookie_clear_each_iteration']
    if ($clear -ceq 'auto') { $clearB = -not $once } else { $clearB = ($clear -ceq 'true') }
    $top = New-Object System.Collections.Generic.List[object]
    # ---- 共通変数
    $args2 = New-Object System.Collections.Generic.List[object]
    $udvSeen = New-Object 'System.Collections.Generic.HashSet[string]'
    $addUdv = {
        param([string]$uName, [string]$uVal, [string]$uDesc, [string]$uSrc = '')
        if ($udvSeen.Add($uName)) { $args2.Add((Udv-Arg $uName $uVal $uDesc)) }
        elseif ($uSrc) { Write-Warn ($uSrc + ': 共通変数「' + $uName + '」は既存の共通変数と重複しているため無視します') }
    }
    foreach ($h in $hosts) {
        & $addUdv $h.pv (PFun $h.pv $h.scheme) (Fill $script:CM.udv_protocol @{ VAR = $h.pv })
        & $addUdv $h.hv (PFun $h.hv $h.host) (Fill $script:CM.udv_host @{ VAR = $h.hv })
        & $addUdv $h.portv (PFun $h.portv $h.port) (Fill $script:CM.udv_port @{ VAR = $h.portv })
    }
    & $addUdv 'THREADS' (PFun 'THREADS' $cfg['threads']) $script:CM.udv_threads
    & $addUdv 'RAMP_UP' (PFun 'RAMP_UP' $cfg['ramp_up']) $script:CM.udv_rampup
    & $addUdv 'LOOPS' (PFun 'LOOPS' $cfg['loops']) $script:CM.udv_loops
    if ($hasDur) { & $addUdv 'DURATION' (PFun 'DURATION' $cfg['duration']) $script:CM.udv_duration }
    if ($hasDelay) { & $addUdv 'STARTUP_DELAY' (PFun 'STARTUP_DELAY' $cfg['startup_delay']) $script:CM.udv_startup_delay }
    if ($el['think_time'].on) { & $addUdv 'THINK_TIME_RATE' (PFun 'THINK_TIME_RATE' $cfg['think_time_rate']) $script:CM.udv_think }
    & $addUdv 'RESULT_DIR' (PFun 'RESULT_DIR' $cfg['result_dir']) $script:CM.udv_result
    & $addUdv 'RUN_ID' ($ctx.jmx_stem + '_${__time(yyyyMMdd_HHmmss,)}') $script:CM.udv_runid
    if ($el['token_carry'].on) { & $addUdv 'CSRF_TOKEN' '' $script:CM.udv_csrf }
    if ($el['auth_manager'].on) {
        & $addUdv 'AUTH_USER' (PFun 'AUTH_USER' $cfg['auth_user']) (Fill $script:CM.udv_user @{ VAR = 'AUTH_USER' })
        & $addUdv 'AUTH_PASSWORD' (PFun 'AUTH_PASSWORD' $cfg['auth_password']) (Fill $script:CM.udv_user @{ VAR = 'AUTH_PASSWORD' })
    }
    if ($null -ne $ctrlCtx -and $el['logic_controller'].on) {
        foreach ($cp in $ctrlCtx.props) {
            $cid = [string]$cp[2]
            if ($cid -and $ctrlCtx.map.ContainsKey($cid) -and -not $ctrlCtx.map[$cid].used) { continue }
            $idLabel = if ($cid) { $cid } else { 'インライン' }
            $desc = Fill $script:CM.udv_ctrl_prop @{ ID = $idLabel; TYPE = [string]$cp[3]; PARAM = [string]$cp[4]; VAR = [string]$cp[0] }
            & $addUdv ([string]$cp[0]) (PFun ([string]$cp[0]) ([string]$cp[1])) $desc ('ロジックコントローラ（' + $idLabel + '）')
        }
    }
    foreach ($uv in $cfg['_user_vars']) {
        $v = $uv[1]
        if (-not $v.Contains('${')) { $v = PFun $uv[0] $uv[1] }    # 変数・関数を含む値は、式のまま書く
        & $addUdv $uv[0] $v (Fill $script:CM.udv_user @{ VAR = $uv[0] }) '設定 user_variables'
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
    # 実行情報とセッション切れの処理には、生成した制御に合わせたログイン方式を渡す。
    $loginMode = if (-not $hasLogin) { 'none' } elseif ($once) { 'once' } else { 'each' }
    if ($el['setup_teardown'].on) {
        $dur = ''
        if ($hasDur) { $dur = '${DURATION}' }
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
        foreach ($g in $groups) { if (-not $g.is_include -and -not $g.is_debug -and $g.step -cne 'business') { foreach ($r in $g.rows) { $skip.Add($r.id + '_') } } }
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
        # Constant Throughput Timer は思考時間（Flow Control Action）やデバッグサンプラーも 1 件と数えるため、リクエストが目標より少なくなる。
        # HTTP リクエストだけを数える JSR223 Timer を使う
        $main.Add((JNode (Jsr223 'JSR223Timer' (Nm 'throughput' 'throughput_timer' $el) $el['throughput_timer'].enabled (PFun 'THROUGHPUT' $cfg['throughput_per_min']) $script:SC.throughput_timer (Cm 'throughput' 'throughput_timer' $el @{ VALUE = $cfg['throughput_per_min'] })) $null))
    }
    # ロジックコントローラに関する注意チェック（未使用・入れ子トランザクション）
    if ($null -ne $ctrlCtx -and $el['logic_controller'].on) {
        foreach ($cs in $ctrlCtx.order) {
            if (-not $cs.used) {
                Write-Warn ($cs.where + ': 画面一覧の「コントローラ」列から参照されていないため、JMX には生成されません')
            } elseif ($cs.type -ceq 'transaction' -and $cs.scope -ceq 'screen' -and $el['transaction'].on) {
                Write-Warn ($cs.where + ': 差し込み要素 transaction が ON の状態で画面操作単位の Transaction Controller を重ねると、jmeter_report で画面操作が二重に集計されます（親と子の重複を避ける場合は差し込み要素 transaction を OFF にするか、Simple Controller を使用してください）')
            }
        }
        foreach ($cs in $ctrlCtx.inline_cache.Values) {
            if ($cs.type -ceq 'transaction' -and $cs.scope -ceq 'screen' -and $el['transaction'].on) {
                Write-Warn ($cs.where + ': 差し込み要素 transaction が ON の状態で画面操作単位の Transaction Controller を重ねると、jmeter_report で画面操作が二重に集計されます（親と子の重複を避ける場合は差し込み要素 transaction を OFF にするか、Simple Controller を使用してください）')
            }
        }
    }
    # 画面操作: ログイン（初回のみログインは If Controller の中）→ 業務 → ログアウト（初回のみログインは無効の Simple Controller の中）
    $prevRunCtrls = New-Object 'System.Collections.Generic.HashSet[string]'
    $crossWarned = New-Object 'System.Collections.Generic.HashSet[string]'
    $i = 0
    while ($i -lt $groups.Count) {
        $g = $groups[$i]
        $run = New-Object System.Collections.Generic.List[object]
        $run.Add($g)
        $j = $i + 1
        while ($j -lt $groups.Count -and $groups[$j].step -ceq $g.step) { $run.Add($groups[$j]); $j++ }
        $runCtrls = New-Object 'System.Collections.Generic.HashSet[string]'
        foreach ($gg in $run) {
            foreach ($cc in $gg.screen_ctrls) {
                if ($prevRunCtrls.Contains($cc.uid) -and $crossWarned.Add($cc.uid)) {
                    Write-Warn ('ロジックコントローラ「' + $cc.name + '」が処理区分（ログイン / 業務 / ログアウト）をまたいで指定されているため、処理区分ごとに分割して生成します（反復全体を繰り返す場合は設定 loops を使用してください）')
                }
                [void]$runCtrls.Add($cc.uid)
            }
        }
        foreach ($uid in $runCtrls) { [void]$prevRunCtrls.Add($uid) }
        if ($g.step -ceq 'login' -and $el['login_control'].on) {
            $loginRows = New-Object System.Collections.Generic.List[object]
            foreach ($gg in $run) {
                if ($gg.is_include -or $gg.is_debug) { continue }
                foreach ($rr in $gg.rows) { if ($rr.enabled) { $loginRows.Add($rr) } }
            }
            foreach ($r in $loginRows) { $r.judge = 'middle' }
            if ($loginRows.Count -eq 1) { $loginRows[0].judge = 'only' }
            elseif ($loginRows.Count -gt 1) {
                $loginRows[0].judge = 'first'
                $loginRows[$loginRows.Count - 1].judge = 'last'
            }
            $hasVerify = $false
            foreach ($r in $loginRows) { if ($r.texts.Count -gt 0 -or $r.statuses.Count -gt 0 -or $r.error_texts.Count -gt 0) { $hasVerify = $true; break } }
            if ($loginRows.Count -gt 0 -and -not $hasVerify) {
                Write-Warn ($loginRows[0].where + ': このログイン区間には画面検証文字列・期待ステータス・エラー検出文字列がなく、ログイン失敗を見逃す可能性があります')
            }
        }
        $nodes = Build-ControllerTree $run { param($gg) $gg.screen_ctrls } { param($gg) foreach ($x in (Group-Nodes $gg $cfg $el $ctx)) { $x } } $el $cfg $true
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
    if ($hasDur) { $dur = '${DURATION}'; $durNote = $script:CM.main_tg_duration }
    $delayVal = ''
    if ($hasDelay) { $delayVal = '${STARTUP_DELAY}' }
    $loginNote = $script:CM.login_none
    if ($hasLogin) { if ($once) { $loginNote = $script:CM.login_once } else { $loginNote = $script:CM.login_each } }
    $sameUser = [bool]$cfg['same_user_on_next_iteration']
    $delayedStart = [bool]$cfg['delay_thread_creation']
    $top.Add((JNode (Thread-Group 'ThreadGroup' 'ThreadGroupGui' $script:N.main_tg $true '${THREADS}' '${RAMP_UP}' '${LOOPS}' $scheduler $dur $cfg['on_sample_error'] (Fill $script:CM.main_tg @{ DURATION = $durNote; LOGIN = $loginNote }) $delayVal $sameUser $delayedStart) $main))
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
        # 設定 csv_encoding を優先して先頭行を読む（BOM があれば BOM の文字コードを優先）。
        # 変換できない文字や引用符内の改行がある場合は自動判別にフォールバックする。
        $csvEnc = Get-ContentEncoding ([string]$cfg['csv_encoding'])
        $reader = [System.IO.StreamReader]::new((FullPath $full), $csvEnc, $true)
        try { $head = $reader.ReadLine() } finally { $reader.Dispose() }
        if ($null -ne $head -and ($head.Contains([char]0xFFFD) -or ($head.Split([char]'"').Length % 2 -eq 0))) {
            $head = (Read-TextAuto $full)[0]
        }
        try { $rows = Parse-Csv $head $delim $full 1 } catch [System.InvalidOperationException] {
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
$script:WuBlock = New-Object System.Text.RegularExpressions.Regex('<(HTTPSamplerProxy|ConfigTestElement)\b([^>]*?)(?<!/)>(.*?)</\1>',
    [System.Text.RegularExpressions.RegexOptions]::Singleline)
$script:WuArg = New-Object System.Text.RegularExpressions.Regex('<elementProp\b[^>]*?\belementType="Argument"[^>]*?(?<!/)>(.*?)</elementProp>',
    [System.Text.RegularExpressions.RegexOptions]::Singleline)
$script:WuPropRx = New-Object System.Text.RegularExpressions.Regex('\$\{__P\(\s*([A-Za-z0-9_.\-]+)\s*(?:,((?:\\.|[^()\\])*))?\)\}')
$script:WuVarRx = New-Object System.Text.RegularExpressions.Regex('\$\{([A-Za-z0-9_.\-]+)\}')
$script:JxEnt = New-Object System.Text.RegularExpressions.Regex('&(lt|gt|amp|quot|apos|#[0-9]+|#[xX][0-9A-Fa-f]+);')
# XML の文字参照（&lt; &amp; &#10; など）を文字に戻す
function ConvertFrom-JxText([string]$s) {
    if ($s.IndexOf([char]'&') -lt 0) { return $s }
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
    if (-not $v.Contains('${')) { return $v.Trim() }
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
# JMX の HTTP リクエスト（空欄は HTTP リクエストの既定値）の接続先 → ウォームアップの対象（無効な要素および無効な親コントローラ配下は除く）。
# 戻り値: @(対象の一覧 @(ホスト:ポート, JMX の書き方), 接続先を決められなかったものの JMX の書き方の一覧)。どちらも重複なし・出現順
function Get-WuTargets([string]$text) {
    $uv = New-Object 'System.Collections.Generic.Dictionary[string,string]'
    $keys = @('domain', 'port', 'protocol')
    $dflt = @{ domain = ''; port = ''; protocol = '' }
    $reqs = New-Object System.Collections.Generic.List[object]
    $parsedXml = $false
    try {
        $rs = New-Object System.Xml.XmlReaderSettings
        $rs.DtdProcessing = [System.Xml.DtdProcessing]::Prohibit
        $rs.XmlResolver = $null
        $sr = New-Object System.IO.StringReader($text)
        $xr = [System.Xml.XmlReader]::Create($sr, $rs)
        $doc = New-Object System.Xml.XmlDocument
        try { $doc.Load($xr) } finally { $xr.Dispose(); $sr.Dispose() }
        $walkTree = {
            param($treeNode)
            if ($null -eq $treeNode) { return }
            $kids = @($treeNode.ChildNodes | Where-Object { $_.NodeType -eq [System.Xml.XmlNodeType]::Element })
            $ki = 0
            while ($ki -lt $kids.Count) {
                $elNode = $kids[$ki]
                $subTree = $null
                if ($ki + 1 -lt $kids.Count -and $kids[$ki + 1].LocalName -ceq 'hashTree') {
                    $subTree = $kids[$ki + 1]
                    $ki += 2
                } else { $ki++ }
                if ($elNode.GetAttribute('enabled') -ceq 'false') { continue }
                $ln = $elNode.LocalName
                if ($ln -ceq 'Arguments') {
                    foreach ($ep in $elNode.SelectNodes(".//elementProp[@elementType='Argument']")) {
                        $an = ''; $av = ''
                        foreach ($sp in $ep.ChildNodes) {
                            if ($sp.NodeType -ne [System.Xml.XmlNodeType]::Element -or $sp.LocalName -cne 'stringProp') { continue }
                            $pn = $sp.GetAttribute('name')
                            if ($pn -ceq 'Argument.name') { $an = $sp.InnerText }
                            elseif ($pn -ceq 'Argument.value') { $av = $sp.InnerText }
                        }
                        if ($an -and -not $uv.ContainsKey($an)) { $uv[$an] = $av }
                    }
                } elseif ($ln -ceq 'ConfigTestElement' -or $ln -ceq 'HTTPSamplerProxy') {
                    $vals = @{ domain = ''; port = ''; protocol = '' }
                    $hasDomProp = $false
                    foreach ($sp in $elNode.ChildNodes) {
                        if ($sp.NodeType -ne [System.Xml.XmlNodeType]::Element -or $sp.LocalName -cne 'stringProp') { continue }
                        $pn = $sp.GetAttribute('name')
                        if ($pn -ceq 'HTTPSampler.domain') { $vals.domain = $sp.InnerText.Trim(); $hasDomProp = $true }
                        elseif ($pn -ceq 'HTTPSampler.port') { $vals.port = $sp.InnerText.Trim() }
                        elseif ($pn -ceq 'HTTPSampler.protocol') { $vals.protocol = $sp.InnerText.Trim() }
                    }
                    if ($hasDomProp) {
                        if ($ln -ceq 'ConfigTestElement') {
                            foreach ($k in $keys) { if (-not $dflt[$k]) { $dflt[$k] = $vals[$k] } }
                        } else {
                            $reqs.Add($vals)
                        }
                    }
                }
                if ($null -ne $subTree) { & $walkTree $subTree }
            }
        }
        $rootHt = $doc.DocumentElement.SelectSingleNode('hashTree')
        if ($null -ne $rootHt) { & $walkTree $rootHt; $parsedXml = $true }
    } catch { }
    if (-not $parsedXml) {
        $enabledText = [regex]::Replace($text, '<Arguments\b[^>]*\benabled="false"[^>]*>.*?</Arguments>', '', [System.Text.RegularExpressions.RegexOptions]::Singleline)
        foreach ($m in $script:WuArg.Matches($enabledText)) {
            $name = Get-WuProp $m.Groups[1].Value 'Argument.name'
            if ($name -and -not $uv.ContainsKey($name)) { $uv[$name] = Get-WuProp $m.Groups[1].Value 'Argument.value' }
        }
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
    }
    $targets = New-Object System.Collections.Generic.List[object]
    $unresolved = New-Object System.Collections.Generic.List[string]
    $seen = New-Object 'System.Collections.Generic.HashSet[string]'
    $done = New-Object 'System.Collections.Generic.HashSet[string]'    # 調べ終えた接続先（JMX の書き方）
    foreach ($r in $reqs) {
        $v = @{}
        foreach ($k in $keys) { $v[$k] = $r[$k]; if (-not $v[$k]) { $v[$k] = $dflt[$k] } }
        if (-not $v.domain) { continue }
        $src = [string]$v.protocol
        if (-not $src) { $src = 'http' }
        $src += '://' + $v.domain
        if ($v.port) { $src += ':' + $v.port }
        if (-not $done.Add($src)) { continue }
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
    $stem = [System.IO.Path]::GetFileNameWithoutExtension($jmxPath)
    $text = $script:Utf8NoBom.GetString([System.IO.File]::ReadAllBytes((FullPath $jmxPath)))
    $wd = [string]$script:Wup.dir
    $sfx = [string]$script:Wup.targets_suffix
    $msg = $script:Wup.msg
    $files = New-Object System.Collections.Generic.List[object]
    $files.Add(@('warmup.bat', (NormNl $script:WarmupBatText).Replace("`n", "`r`n")))
    $files.Add(@('warmup.ps1', (NormNl $script:WarmupPs1Text).Replace("`n", "`r`n")))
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
# バッチの中に書く値（" % & | < > ^ や改行を使えないため、使っている場合は空欄にして警告する）
function Get-BatValue([string]$v, [string]$key) {
    if ($v -match '["%&|<>^\r\n]') {
        Write-Warn ('設定 ' + $key + ' の値に "、%、&、|、<、>、^ または改行が含まれるため、GUI 起動用のバッチには書きません')
        return ''
    }
    return $v
}
# 「JMX名_gui.bat」（JMeter の GUI で JMX を開くバッチ）を出力する。日本語を含むパスは ANSI（CP932）で書く
function Write-GuiBat([string]$jmxPath, $cfg) {
    $jmx = [System.IO.Path]::GetFileName($jmxPath)
    $stem = [System.IO.Path]::GetFileNameWithoutExtension($jmxPath)
    $text = Fill (NormNl $script:GuiBatText) @{ JMX = $jmx; STEM = $stem; VERSION = $script:ToolVersion
        JMETER_HOME = (Get-BatValue ([string]$cfg['jmeter_home']) 'jmeter_home'); JAVA_HOME = (Get-BatValue ([string]$cfg['java_home']) 'java_home')
        HEAP = (Get-BatValue ([string]$cfg['heap']) 'heap') }
    $text = $text.Replace("`r`n", "`n").Replace("`n", "`r`n")
    $path = [System.IO.Path]::Combine([System.IO.Path]::GetDirectoryName((FullPath $jmxPath)), $stem + '_gui.bat')
    $ascii = -not [regex]::IsMatch($text, '[^\x00-\x7F]')
    if ($ascii) { $bytes = [System.Text.Encoding]::ASCII.GetBytes($text) }
    else {
        $enc = [System.Text.Encoding]::GetEncoding(932)
        $bytes = $enc.GetBytes($text)
        if ($enc.GetString($bytes) -cne $text) {
            Write-Warn 'GUI 起動用のバッチに、Shift_JIS（CP932）で表せない文字があります。このままではバッチから起動できません。JMX のファイル名と、設定 jmeter_home・java_home のパスの文字を確認してください'
        }
    }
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
        $ctrlNote = ''
        if ($g.ContainsKey('screen_ctrls') -and $g.screen_ctrls.Count -gt 0) {
            $cn = New-Object System.Collections.Generic.List[string]
            foreach ($cc in $g.screen_ctrls) { $cn.Add($cc.name) }
            $ctrlNote = '  [コントローラ: ' + ($cn.ToArray() -join ' > ') + ']'
        }
        if ($g.ContainsKey('is_include') -and $g.is_include) {
            $lines.Add('  (Include) ' + $g.label + '  [' + $script:StepLabels[$g.step] + ']' + $ctrlNote)
            continue
        }
        if ($g.ContainsKey('is_debug') -and $g.is_debug) {
            $dState = ''
            if (-not $g.enabled) { $dState = '（無効）' }
            $lines.Add('  (Debug) ' + $g.label + '  [' + $script:StepLabels[$g.step] + ']' + $dState + $ctrlNote)
            continue
        }
        $state = ''
        if (-not $g.enabled) { $state = '（無効）' }
        elseif ($g.step -ceq 'logout' -and $ctx.once) { $state = '（初回のみログインのため無効）' }
        $think = '思考時間なし'
        if ($el['think_time'].on -and ([long]$g.think[0] -gt 0 -or [long]$g.think[1] -gt 0)) { $think = '思考時間 ' + (Get-ThinkText $g.think) }
        $dbgNote = ''
        $hasRowDbg = $false
        foreach ($rr in $g.rows) { if ($rr.ContainsKey('debug_sampler') -and $null -ne $rr.debug_sampler) { $hasRowDbg = $true; break } }
        if ($hasRowDbg) { $dbgNote = '・デバッグサンプラーあり' }
        $lines.Add('  ' + $g.label + '  [' + $script:StepLabels[$g.step] + '] ' + $g.rows.Count + ' リクエスト・' + $think + $dbgNote + $state + $ctrlNote)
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
    if ($el['view_results_tree'].on) {
        if (-not $el['view_results_tree'].enabled) {
            $viewTree = '  ・結果ツリー（View Results Tree）: 無効（DISABLE）で生成しています。確認時は GUI で有効にしてください'
        } elseif ($cfg['view_tree_errors_only']) {
            $viewTree = '  ・結果ツリー（View Results Tree）: 失敗したリクエストの送信内容・応答の画面（HTML）を確認（設定 view_tree_errors_only = true）'
        } else {
            $viewTree = '  ・結果ツリー（View Results Tree）: 正常・エラーを含むすべてのリクエストの送信内容・応答の画面（HTML）を確認'
        }
    } else {
        $viewTree = '  ・結果ツリー（View Results Tree）: 差し込み要素 view_results_tree = OFF のため未生成'
    }
    $text = Fill (NormNl $script:GuiGuideText) @{ GRAPHS = $graphs; VIEW_TREE = $viewTree; JMX = $jmx; STEM = $stem; VERSION = $script:ToolVersion; DATE = $ctx.date; INPUT = $ctx.input
        THREADS = [string]$cfg['threads']; RAMP = [string]$cfg['ramp_up']; LOOPS = [string]$cfg['loops']; DURATION = $dur
        THINK = [string]$cfg['think_time_rate']; RESULT = ([string]$cfg['result_dir']).Replace('/', '\'); LOGIN = $loginText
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
# ロジックコントローラ CSV のテンプレートの行（見出し・記入のヒント・コメント付き記入例）
function Template-ControllersRows {
    $rows = New-Object System.Collections.Generic.List[object]
    $h = New-Object System.Collections.Generic.List[string]
    $hint = New-Object System.Collections.Generic.List[string]
    foreach ($c in $script:Spec.controller_columns) { $h.Add($c.header); $hint.Add($c.hint) }
    $rows.Add($h.ToArray())
    $rows.Add($hint.ToArray())
    foreach ($s in $script:Spec.sample_controllers) {
        $r = New-Object System.Collections.Generic.List[string]
        foreach ($c in $script:Spec.controller_columns) { $r.Add((Get-RowValue $s $c.key)) }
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
# 入力テンプレート（scrn_definition.xlsx）: 「画面一覧」「ロジックコントローラ」「設定」「差し込み要素」「記入方法」の 5 シートを作る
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
        $rowStyle = if ((Get-RowValue $s 'no').StartsWith('#', $script:Ord)) { 'hint' } else { 'cell' }
        for ($j = 0; $j -lt $n; $j++) {
            $v = Get-RowValue $s $cols[$j].key
            Put-Cell $sh $r ($j + 1) $v $rowStyle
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
    foreach ($pair in @(@('enabled', 'Y,N'), @('step_type', 'ログイン,業務,ログアウト'), @('request_type', '画面,Ajax,デバッグ'),
            @('method', 'GET,POST,PUT,PATCH,DELETE,HEAD,OPTIONS'), @('body_type', 'auto,form,multipart,json,xml,raw'), @('embedded', 'Y,N'),
            @('debug_sampler', 'Y,N,前,後,前後,DISABLE'))) {
        $cl = ColLetter ($keys.IndexOf($pair[0]) + 1)
        $sh.Validations.Add(@(($cl + '5:' + $cl + $last), $pair[1]))
    }
    # ロジックコントローラ
    $ccols = @($script:Spec.controller_columns)
    $cn = $ccols.Count
    $sc = New-Sheet $script:Tpl.controllers_sheet
    $ctotal = 0
    for ($j = 0; $j -lt $cn; $j++) { $sc.Widths[$j + 1] = [int]$ccols[$j].width; $ctotal += [int]$ccols[$j].width }
    Put-Block $sc 1 1 $cn $script:Tpl.controllers_title 'title'
    $sc.H10[1] = 300
    Put-Block $sc 2 1 $cn $script:Tpl.controllers_note 'note'
    $sc.H10[2] = RowH10 (WrapLines $script:Tpl.controllers_note $ctotal)
    $lines = 1
    for ($j = 0; $j -lt $cn; $j++) {
        $style = 'api_hdr'
        if ([bool]$ccols[$j].required) { $style = 'api_hdr_req' }
        Put-Cell $sc 3 ($j + 1) $ccols[$j].header $style
        $l = WrapLines $ccols[$j].header ([int]$ccols[$j].width)
        if ($l -gt $lines) { $lines = $l }
    }
    $sc.H10[3] = RowH10 $lines
    $lines = 1
    for ($j = 0; $j -lt $cn; $j++) {
        Put-Cell $sc 4 ($j + 1) $ccols[$j].hint 'hint'
        $l = WrapLines $ccols[$j].hint ([int]$ccols[$j].width)
        if ($l -gt $lines) { $lines = $l }
    }
    $sc.H10[4] = RowH10 $lines
    $r = 5
    foreach ($s in $script:Spec.sample_controllers) {
        $lines = 1
        for ($j = 0; $j -lt $cn; $j++) {
            $v = Get-RowValue $s $ccols[$j].key
            Put-Cell $sc $r ($j + 1) $v 'hint'
            $l = WrapLines $v ([int]$ccols[$j].width)
            if ($l -gt $lines) { $lines = $l }
        }
        $sc.H10[$r] = RowH10 $lines
        $r++
    }
    $cblank = [int](Get-Prop $script:Tpl 'controllers_blank_rows' 15)
    for ($k = 0; $k -lt $cblank; $k++) {
        for ($j = 0; $j -lt $cn; $j++) { Put-Cell $sc $r ($j + 1) $null 'cell' }
        $sc.H10[$r] = RowH10 1
        $r++
    }
    $sc.FreezeRows = 4
    $sc.FreezeCols = 3
    $sc.Paper = 9
    $sc.FitWidth = 1
    $ckeys = New-Object System.Collections.Generic.List[string]
    foreach ($c in $ccols) { $ckeys.Add($c.key) }
    $ctrlTypes = 'loop,if,while,poll,foreach,once,simple,throughput,switch,random,random_order,interleave,runtime,critical,transaction,include'
    foreach ($pair in @(@('enabled', 'Y,N'), @('type', $ctrlTypes), @('scope', '画面操作,リクエスト'))) {
        $cl = ColLetter ($ckeys.IndexOf($pair[0]) + 1)
        $sc.Validations.Add(@(($cl + '5:' + $cl + $last), $pair[1]))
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
    $gdoc = Md-Parse (Expand-Md (NormNl $script:TemplateGuideMd))
    $sec = $gdoc.sections[0]
    $guide = Render-Section $script:Tpl.guide_sheet $sec.title $sec.blocks
    Save-Book @($sh, $sc, $st, $se, $guide) $path $script:Tpl.rows_title
}
# xlsx と同じ内容の Base64 文字列（ファイル名_base64.txt。改行なしの 1 行）を出力する
function Write-Base64Of([string]$xlsxPath) {
    $full = FullPath $xlsxPath
    $b64Path = [System.IO.Path]::Combine([System.IO.Path]::GetDirectoryName($full), [System.IO.Path]::GetFileNameWithoutExtension($full) + '_base64.txt')
    $b64 = [System.Convert]::ToBase64String([System.IO.File]::ReadAllBytes($full))
    Write-BytesFile $b64Path ([System.Text.Encoding]::ASCII.GetBytes($b64))
    return $b64Path
}

# ----------------------------------------------------------------------------- 利用方法・手順書（Markdown → Excel）
# 両方のガイドから同じ記入例を参照できるよう、章番号だけを切り替える。
$script:AsyncDomMd = @'
## @@CHAPTER@@.非同期DOMと後続GET
<!-- summary: ボタン押下後の通信から値を取り出し、JavaScript が作る GET や非同期ポーリングを Excel 定義で再現する手順 -->

### まず、GET に渡す値がどこで決まるかを調べる
JMeter の HTTP リクエストはページ内の JavaScript を実行しません。結果ツリーで見えるのはサーバが返した本文です。実行後に追加される iframe の src やリンクの href は、待ち時間を延ばしても元の応答には現れません。正規表現も CSS 抽出も、対象は受信した内容です。

1. ブラウザの開発者ツールで「ネットワーク」を開き、ログを保持して記録を消去します。ボタンを 1 回押し、書き換え後に発生する GET を「すべて」から探します。iframe は「ドキュメント」に出ることもあります。
2. GET の「ヘッダー」「ペイロード」でパスとクエリ名・値を控えます。「開始元（Initiator）」をたどり、手前の POST や Fetch/XHR の「レスポンス」で値を探します。「要素（Elements）」には書き換え後の DOM が表示されます。
3. 入力やセッションを変えてもう一度記録し、固定値、入力値、毎回発行される値を区別します。ID や一時トークンを記録時の値に固定しないでください。

<!-- cols: 25,37,56 -->
| 値の出所 | 選ぶ方法 | 画面一覧での指定 |
|---|---|---|
| POST や Ajax の JSON | JSON抽出 | 値を返す通信を 1 行にし、必要な項目を JSONPath で取り出します。下の例が基本です。 |
| 応答に含まれる HTML 断片 | CSS抽出 | その断片を返す行で属性値を抽出します。URL 全体が届く場合は後述の後処理で分解します。 |
| 入力値や JavaScript の計算 | 変数の組み合わせ | 固定部分と変数は GET のクエリ欄で連結します。加工が必要なら Groovy で計算します。 |
| サーバの処理完了後 | 回数を制限したポーリング（`poll` / `while`） | 「ロジックコントローラ」シートで種別 `poll`（例: `STATUS=DONE`）を指定し、完了時だけ後続 GET に進みます。 |
| ブラウザ内の状態だけで決まる | 実ブラウザでの確認 | 再現できる入力や通信がなければ、Selenium などで更新後の属性や実際の送信内容を確認します。 |

### Excel（scrn_definition.xlsx）での非同期設定一覧
非同期通信（Fetch / XHR）、必須抽出の失敗時動作、リクエスト前待機、非同期完了ポーリングは、すべて `scrn_definition.xlsx` 上で設定できます（生成後の JMX を手動編集する必要はありません）。

<!-- cols: 24,30,64 -->
| シートと場所 | 設定・書き方 | 用途 |
|---|---|---|
| 画面一覧（`種別` 列） | `Ajax` | 画面から呼ぶ非同期通信として扱い、Ajax 向けヘッダ（設定で制御可）を付与し、埋め込みリソースは既定で取得しません |
| 画面一覧（`正規表現抽出` / `CSS抽出` / `JSON抽出`） | `!変数名=式`（例: `!ITEM_ID=$.item.id`） | 必須抽出を指定します。取得できない場合、後続の誤った GET を防ぐためリクエストを失敗させ、既定で次の反復へ進みます |
| 画面一覧（`リクエスト前待機(ms)` 列） | `1000` / `500-1500` | そのリクエスト送信直前の待機時間（ms）を定数タイマーまたは一様乱数タイマーとして自動配置します |
| ロジックコントローラ（`種別` = `poll`） | 設定値 `STATUS=DONE`<br>オプション `interval_ms=1000`<br>`max=10`<br>`fail_values=ERROR` | 非同期処理の完了待ちポーリングを自動生成します（回数初期化・2回目以降の待機タイマー・最大回数超過やエラー状態の失敗判定を自動配置）。簡易書式 `req:poll:STATUS=DONE;interval_ms=1000;max=10` も使用可 |
| ロジックコントローラ（`while` / `loop` / `foreach`） | オプション `interval_ms=1000` | 手動条件の `while` 等にも、各反復の前に待つ定数タイマーを Excel 定義から自動配置できます |
| 設定（`■ 非同期・Ajax`） | `ajax_requested_with` / `ajax_accept` / `required_extract_failure_action` / `async_poll_interval_ms` / `async_poll_max_count` | Fetch API 向けに `X-Requested-With` 自動付与を無効化、Ajax の `Accept` ヘッダ変更、必須抽出失敗時の動作（`next_iteration` / `continue` / `stop_thread`）、`poll` の既定待機間隔・最大回数を変更します |

### 基本例: ボタン押下、Ajax、プレビューの 3 行
ボタンの応答は <div id="slot" data-ticket="T1"></div> です。Ajax が {"item":{"id":"007","label":"A+B"}} を返すと、JavaScript は商品番号に ITEM- を付けて iframe を追加します。ブラウザが送る GET は /preview?key=ITEM-007&label=A%2BB です。

<!-- cols: 25,37,56 -->
| 順番と種別 | メソッドと URL | 記入する列と内容 |
|---|---|---|
| 1（画面） | POST /prepare | CSS抽出<br>!TICKET=#slot@data-ticket |
| 2（Ajax） | GET /api/selection | クエリパラメータ<br>ticket=${TICKET}<br>JSON抽出（セル内で改行）<br>!ITEM_ID=$.item.id<br>!LABEL=$.item.label |
| 3（画面） | GET /preview | クエリパラメータ<br>key=ITEM-${ITEM_ID}&label=${LABEL}<br>画面検証文字列<br>プレビュー完了 |

- この例は `scrn_definition.xlsx` の「画面一覧」シート末尾にコメント行（`#非同期1`～`#非同期3`）として収録しており、先頭の `#` を外すだけで利用できます（CSV 版 `input\async_dom.csv` にも同じ例があります）。同じスレッドで上から順に実行し、`cookie_manager` を ON にします。自動表示までをまとめて測るため、3 行の画面ID・画面名・操作をそろえます。利用者が後でリンクを押す場合は、GET を別の操作にします。
- POST が直接 JSON を返す場合は、その POST 行に JSON抽出を書き、中間の Ajax 行を省きます。通信のない DOM 操作に HTTP リクエストを追加する必要はありません。Ajax のヘッダ（Fetch API で `X-Requested-With` を送らない場合は設定 `ajax_requested_with=false`）、送信データ、CSRF の渡し方は記録と照合します。
- GET の URL はパスだけにし、クエリパラメータ欄には変換前の値を変数で渡します。JMeter が送信時にエンコードします。${__urlencode(...)} を重ねたり、同じキーを URL にも書いたりしないでください。値に & が入る場合も変数で渡せます。

### 必須の値が取れないときに誤った GET を防ぐ
- 正規表現抽出・CSS抽出・JSON抽出の変数名の先頭に ! を付けます。! は参照時には付けません。例として !ITEM_ID=$.item.id を ${ITEM_ID} で参照します。! のない従来の指定は、見つからなければ NOT_FOUND になります。
- 必須変数は応答受信後、抽出直前に初期化します。抽出・変数加算・後処理後に未設定、空、空白だけ、NOT_FOUND のいずれかなら、そのリクエストを失敗にします。結果ツリーの「アサーション結果」で変数名を確認できます。0 は有効です。
- 必須抽出を指定した行が失敗した場合の動作は、設定 `required_extract_failure_action` で選べます（既定 `next_iteration` = `on_sample_error` が `continue` でもこの反復の残りを飛ばす / `continue` = 失敗記録のみで続行 / `stop_thread` = スレッドを停止）。`next_iteration` ではログアウトも飛ぶため注意してください。画面検証の差し込みを OFF にしても必須抽出は有効です。
- !ID[2]=式 のような 1 件指定に使えます。全件指定の [-1] や [*] とは併用できません。別の抽出や後処理で同じ変数を上書きしないでください。If 等で抽出元の行を飛ばす場合は後続 GET も同じ条件の内側に置きます。

### HTML 断片や URL 全体が返る場合
応答が <span id="result" data-id="007"> の場合は CSS抽出に !ITEM_ID=#result@data-id を指定します。JSON の URL は !NEXT_URL=$.url、HTML のリンクは !NEXT_URL=a#next@href で取り出します。いずれも値が実際に届く行に記入します。

例えば NEXT_URL が /preview?key=A%2BB&mode=1 の場合は、同じ行の「後処理スクリプト」に下記を記入し、次の GET のクエリパラメータ欄で key=${KEY} を使います。接続先とパスは定義側に固定します。例では UTF-8 で最初の key を 1 回だけデコードします。失敗時に先へ進まないよう設定 on_sample_error を startnextloop にします。
```
vars.remove('KEY')
try {
    def query = new URI(vars.get('NEXT_URL') ?: '').rawQuery
    def pair = query?.split('&')?.find { it.startsWith('key=') }
    if (!pair) throw new IllegalArgumentException()
    def key = URLDecoder.decode(pair.substring(4), 'UTF-8')
    if (!key.trim()) throw new IllegalArgumentException()
    vars.put('KEY', key)
} catch (IllegalArgumentException | URISyntaxException ex) {
    prev.setSuccessful(false)
    prev.setResponseMessage('URL から key を取り出せません')
}
```

### JavaScript がパラメータを計算する場合
- 入力値をそのまま送る場合は、ボタンの送信データと GET のクエリで同じテストデータ変数を使います。例は keyword=${KEYWORD} です。時刻や UUID は、実際にブラウザがその形式で発行する場合だけ使います。
- 連結には key=${SHOP}-${ITEM_ID}、次の番号には抽出行の「変数加算」で NEXT_ID=ITEM_ID+1 を指定して GET に id=${NEXT_ID} を使います。サーバ発行値は毎回その応答から取り出します。
- 例として小文字の商品コードを大文字に直す場合は、!ITEM_ID=$.item.id を抽出する行の「後処理スクリプト」に下記を記入し、GET に key=${KEY} を指定します。値はスレッドごとに vars に保存します。Groovy のコード内に応答値を直接展開しないでください。
```
def id = vars.get('ITEM_ID')
vars.put('KEY', 'ITEM-' + (id ?: '').toUpperCase(Locale.ROOT))
```

### サーバの完了を待つ場合（方法 1: Excel の `poll` コントローラを使う・推奨）
ブラウザが状態確認 API を繰り返す場合は、Excel の「ロジックコントローラ」シートの種別 `poll`（または画面一覧の簡易書式 `req:poll:...`）を使うと、Groovy スクリプトを書かずにポーリング・待機間隔・最大回数上限・エラー状態検出を自動生成できます。

1. 「ロジックコントローラ」シートに以下を 1 行記入します（`logic_controller` を ON にします。テンプレートの `#例5` がひな形です）。
   - コントローラID: `LC05` ／ コントローラ種別: `poll` ／ 適用単位: `リクエスト` ／ 設定値: `STATUS=DONE`
   - オプション: `interval_ms=1000;max=10;fail_values=ERROR,FAILED`（省略時は設定 `async_poll_interval_ms` / `async_poll_max_count` を使用）
2. 「画面一覧」シートに 3 行を記入します（同じ画面ID・画面名・操作にそろえると、完了後のプレビュー表示までを 1 つの画面操作として計測できます）。
   - 1 行目（Ajax / POST `/api/job/start`）: JSON抽出に `!JOB_ID=$.jobId`
   - 2 行目（Ajax / GET `/api/job/status`）: コントローラに `LC05`（または簡易書式 `req:poll:STATUS=DONE;interval_ms=1000;max=10;fail_values=ERROR`）、クエリパラメータに `job=${JOB_ID}`、JSON抽出に `STATUS=$.status` と `RESULT_ID=$.id`（完了まで返らない `RESULT_ID` には `!` を付けない）
   - 3 行目（画面 / GET `/preview`）: コントローラ空欄、クエリパラメータに `id=${RESULT_ID}`
3. 生成される JMX では、`poll` の直前に状態変数・回数の初期化（JTL 非記録）、ループ内に 2 回目以降の待機タイマー、各回の完了 / エラー / 最大回数超過の自動判定が配置されます。再生成してもタイマーや判定は維持されます。

### サーバの完了を待つ場合（方法 2: `while` で独自条件を書く）
複数変数の組み合わせなど複雑な継続条件が必要な場合は、`while` コントローラと後処理スクリプトを組み合わせます。以下は PENDING の間、最大 10 回確認する例です。logic_controller を ON、on_sample_error を startnextloop にします。
1. 開始 POST の JSON抽出を !JOB_ID=$.jobId にし、後処理スクリプトで回数と状態を毎回初期化します。
```
vars.put('COUNT', '0')
vars.put('STATE', 'PENDING')
```
2. 状態確認の Ajax 行を GET /status、クエリを job=${JOB_ID}、JSON抽出を !STATE=$.status と RESULT_ID=$.id の 2 行、変数加算を COUNT=COUNT+1 とします。完了まで返らない RESULT_ID に ! は付けません。
3. その行の「コントローラ」に下記を記入します（`;interval_ms=1000` を付けると定数タイマーも自動生成されるため、JMX 再生成後に手動で追加する必要はありません）。間隔は実際の通信に合わせます。
```
req:while:${__groovy(vars.get('STATE') == 'PENDING' && ((vars.get('COUNT') ?: '0') as int) < 10)};interval_ms=1000
```
4. 状態確認の「後処理スクリプト」に下記を記入します。エラーや回数超過、完了時の ID 欠落は失敗です。While の外側に GET /preview を置き、クエリを id=${RESULT_ID} とします。
```
def state = vars.get('STATE')
def id = vars.get('RESULT_ID')
def waiting = state == 'PENDING' && ((vars.get('COUNT') ?: '0') as int) < 10
def ready = state == 'DONE' && id?.trim() && id != 'NOT_FOUND'
if (!waiting && !ready) {
    prev.setSuccessful(false)
    prev.setResponseMessage('処理未完了または結果 ID なし')
}
```

### ブラウザでしか決まらない場合
ブラウザのストレージや複雑な描画処理に依存し、通信や計算から値を再現できない場合は、Selenium WebDriver などで少数のブラウザを操作します。ログイン、ボタン押下の順に進め、対象要素の src や href が前回と異なる有効な値になるまで上限時間を設けて待ちます。
iframe が自動で GET を送る場合はブラウザでその通信を確認し、同じ GET を二重に送らないでください。ブラウザと JMeter のクッキーは自動共有されません。画面描画の確認と HTTP の負荷測定は分けて行います。

### JMeter の画面で手動設定する場合
1. HTTP クッキーマネージャをスレッドグループに置き、同じスレッドに POST、Ajax、GET の HTTP リクエストを実行順に置きます。抽出器は値を返した HTTP リクエストの子に置きます。
2. POST の子に CSS セレクタ抽出を追加し、参照名 TICKET、セレクタ #slot、属性 data-ticket とします。Ajax の子に JSON Extractor を追加し、変数名 ITEM_ID、式 $.item.id、マッチ番号 1、既定値 NOT_FOUND とします。LABEL も同様にします。
3. ! は本ツールの画面一覧専用です。手動設定では GET のパラメータ表に key と label を 1 行ずつ追加し、値を ITEM-${ITEM_ID} と ${LABEL} にしてエンコードを有効にします。GET を If Controller で囲み、条件を下記にすると値が欠けた回は GET を省きます。スキップ自体は失敗に数えません。
```
${__groovy('ITEM_ID LABEL'.split(' ').every { vars.get(it)?.trim() && vars.get(it) != 'NOT_FOUND' })}
```

### 1 スレッドで照合する
- THREADS=1、LOOPS=1 で開始します。抽出する行の「デバッグサンプラー」を「後」にし、結果ツリーで変数、GET の送信 URL、戻った画面の内容を順に確認します。抽出に失敗して次の反復へ進んだ場合は、抽出元のアサーション結果を見ます。
- 値が変わる入力で繰り返し、前回の値や %252B などの二重エンコードがないか調べます。動作確認後はデバッグサンプラーを外します。結果ツリーやログには認証情報が含まれる場合があるため、共有前に確認してください。
- 参照資料: https://jmeter.apache.org/index.html ／ https://jmeter.apache.org/usermanual/component_reference.html
- ブラウザの待機条件: https://www.selenium.dev/documentation/webdriver/waits/
'@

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
# ロジックコントローラシートの列の説明を Markdown の表にする
function ControllerColumns-TableMd {
    $out = New-Object System.Collections.Generic.List[string]
    $out.Add('<!-- cols: 18,6,64,34 -->')
    $out.Add('| 列名 | 必須 | 説明 | 記入例 |')
    $out.Add('|---|---|---|---|')
    foreach ($c in $script:Spec.controller_columns) {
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
    $md = $md.Replace('<!-- @CONTROLLER_COLUMNS_TABLE@ -->', (ControllerColumns-TableMd))
    return $md.Replace('<!-- @COLUMNS_TABLE@ -->', (Columns-TableMd))
}
# Markdown からモノトーン Excel (.xlsx) と同じ内容の Base64 (_base64.txt) を出力する共通処理
function Build-MdWorkbook([string]$mdText, [string]$basePath) {
    $md = Expand-Md $mdText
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
    Save-Book $sheets ($basePath + '.xlsx') $doc.title
    $b64 = Write-Base64Of ($basePath + '.xlsx')
    return @(($basePath + '.xlsx'), $b64)
}
# 利用方法（JMeter_Scrn_Usage_Guide.xlsx）と、同じ内容の Base64 文字列（_base64.txt）を出力する
function Build-Manual([string]$outDir) {
    $base = Join-Path $outDir $script:Xl.manual_file
    $md = (NormNl $script:ManualMd).TrimEnd() + "`n`n" + (NormNl $script:AsyncDomMd).Replace('@@CHAPTER@@', '18')
    return ,(Build-MdWorkbook $md $base)
}
# 自動生成 JMX への独自コントローラ手動追加手順書（JMeter_Manual_Controller_Guide.xlsx + _base64.txt）を出力する
function Build-ControllerGuide([string]$outDir) {
    $base = Join-Path $outDir $script:Xl.controller_guide_file
    $md = (NormNl $script:ControllerGuideMd).TrimEnd() + "`n`n" + (NormNl $script:AsyncDomMd).Replace('@@CHAPTER@@', '11')
    return ,(Build-MdWorkbook $md $base)
}

# ----------------------------------------------------------------------------- commands
# generate: 画面定義から JMX（と GUI 起動用バッチ・手順書・ウォームアップ・テストデータのサンプル）を生成する
function Invoke-Generate {
    if (-not $InputFile) { throw (New-ToolError '入力ファイルを -InputFile（-i）で指定してください（例: -i input\scrn_definition.xlsx）') }
    if (-not (Test-Path -LiteralPath $InputFile -PathType Leaf)) { throw (New-ToolError ('入力ファイルが見つかりません: ' + $InputFile)) }
    $out = $OutDir
    if (-not $out) { $out = 'output' }
    Write-Info ('入力ファイル: ' + $InputFile)
    $loaded = Load-Input $InputFile $SettingsFile $ElementsFile $ControllersFile
    $cfg = Resolve-Settings $loaded[0]
    $script:ContentEnc = Get-ContentEncoding ([string]$cfg['content_encoding'])
    $el = Resolve-Elements $loaded[2] $cfg['gui_live_graphs']
    $ctrlCtx = Resolve-Controllers $loaded[3] $cfg
    if ($JmxName) { $cfg['output_file'] = $JmxName }
    $rows = New-Object System.Collections.Generic.List[object]
    $i = 0
    foreach ($rec in $loaded[1]) {
        $r = Normalize-Row $rec $i $cfg $el $ctrlCtx
        if ($null -ne $r) { $rows.Add($r) }
        $i++
    }
    if ($rows.Count -eq 0) { throw (New-ToolError '有効な画面の定義が 1 行もありません') }
    Resolve-BlankSteps $rows
    $groups = Group-Rows $rows $cfg $el
    $loginGroups = @($groups | Where-Object { $_.enabled -and $_.step -ceq 'login' -and -not $_.is_include -and -not $_.is_debug })
    if ($loginGroups.Count -eq 0 -and [string]$cfg['login_mode'] -ceq 'once') {
        Write-Info '設定 login_mode = once ですが、処理区分「ログイン」に有効な HTTP リクエストがないため、ログアウトを含む有効な行を毎回実行します'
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
        jmx_name = $outName; jmx_stem = $outName.Substring(0, $outName.Length - 4); embedded_include = ''; once = $false; has_login = ($loginGroups.Count -gt 0); clear = $true; login_mode = '' }
    $res = Build-ScrnJmx $cfg $rows $groups $el $ctx $ctrlCtx
    $path = Join-Path $out $outName
    Write-Jmx $path $res[0]
    Write-Warmup $path ([bool]$Force)
    $bat = Write-GuiBat $path $cfg
    $guide = Write-GuiGuide $path $cfg $el $groups $res[1] $ctx
    $nReq = 0
    $nOn = 0
    $nDbg = 0
    $nDbgOn = 0
    foreach ($r in $rows) {
        if ($r.is_debug) {
            $nDbg++
            if ($r.enabled) { $nDbgOn++ }
        } elseif (-not $r.is_include) {
            $nReq++
            if ($r.enabled) { $nOn++ }
            if ($r.ContainsKey('debug_sampler') -and $null -ne $r.debug_sampler) {
                $cnt = $(if ($r.debug_sampler.pos -ceq 'both') { 2 } else { 1 })
                $nDbg += $cnt
                if ($r.enabled -and $r.debug_sampler.enabled) { $nDbgOn += $cnt }
            }
        }
    }
    $nTx = 0
    foreach ($g in $groups) { if (-not $g.is_include -and -not $g.is_debug) { $nTx++ } }
    Write-Info ('画面操作: ' + $nTx + ' 件 / リクエスト: ' + $nReq + ' 件（有効 ' + $nOn + ' / 無効 ' + ($nReq - $nOn) + '）')
    if ($nDbg -gt 0) {
        Write-Info ('画面一覧のデバッグサンプラー: ' + $nDbg + ' 件（有効 ' + $nDbgOn + ' / 無効 ' + ($nDbg - $nDbgOn) + '）')
        if ($nDbgOn -gt 0 -and [bool]$cfg['view_tree_errors_only'] -and $el['view_results_tree'].on) {
            Write-Warn '画面一覧でデバッグサンプラーが有効ですが、設定 view_tree_errors_only = true のため結果ツリーに正常なデバッグサンプラーが表示されません（確認する場合は view_tree_errors_only = false にしてください）'
        }
    }
    $usedCtrls = 0
    foreach ($cs in $ctrlCtx.order) { if ($cs.used) { $usedCtrls++ } }
    $usedCtrls += $ctrlCtx.inline_cache.Count
    if ($usedCtrls -gt 0) { Write-Info ('ロジックコントローラ: ' + $usedCtrls + ' 件を適用') }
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
# init: 入力テンプレート（Excel・CSV・コントローラ CSV・設定 CSV・差し込み要素 CSV）を作成する
function Invoke-Init {
    $out = $OutDir
    if (-not $out) { $out = 'input' }
    if (-not (Test-Path -LiteralPath $out)) { [void](New-Item -ItemType Directory -Path $out) }
    $xlsx = Join-Path $out 'scrn_definition.xlsx'
    Write-IfAbsent $xlsx ([bool]$Force) { param($p) Build-TemplateXlsx $p; $b = Write-Base64Of $p; Write-Info ('同じ内容の Base64 文字列を作成しました: ' + $b) }
    Write-IfAbsent (Join-Path $out 'scrn_definition.csv') ([bool]$Force) { param($p) Write-TextFile $p (To-Csv (Template-Rows)) $true }
    Write-IfAbsent (Join-Path $out 'scrn_definition_controllers.csv') ([bool]$Force) { param($p) Write-TextFile $p (To-Csv (Template-ControllersRows)) $true }
    Write-IfAbsent (Join-Path $out 'scrn_definition_settings.csv') ([bool]$Force) { param($p) Write-TextFile $p (To-Csv (Template-SettingsRows)) $true }
    Write-IfAbsent (Join-Path $out 'scrn_definition_elements.csv') ([bool]$Force) { param($p) Write-TextFile $p (To-Csv (Template-ElementsRows)) $true }
    Write-Host ''
    Write-Host '次の手順: テンプレートに画面の操作を記入し、generate コマンドで JMX を生成します。'
    Write-Host ('  .\jmeter_scrn_tool.bat generate -i ' + $xlsx)
    return 0
}
# manual: 利用方法と手動コントローラ追加手順書（Excel）および Base64 文字列を出力する
function Invoke-Manual {
    $out = $OutDir
    if (-not $out) { $out = 'docs' }
    if (-not (Test-Path -LiteralPath $out)) { [void](New-Item -ItemType Directory -Path $out) }
    foreach ($p in (Build-Manual $out)) { Write-Info ('作成しました: ' + $p) }
    foreach ($p in (Build-ControllerGuide $out)) { Write-Info ('作成しました: ' + $p) }
    return 0
}
# controller-guide: 自動生成 JMX への独自コントローラ手動追加手順書（Excel + Base64）だけを出力する
function Invoke-ControllerGuide {
    $out = $OutDir
    if (-not $out) { $out = 'docs' }
    if (-not (Test-Path -LiteralPath $out)) { [void](New-Item -ItemType Directory -Path $out) }
    foreach ($p in (Build-ControllerGuide $out)) { Write-Info ('作成しました: ' + $p) }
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
      _controllers.csv・_settings.csv・_elements.csv）を作成します（既定: input）

  jmeter_scrn_tool.bat generate -InputFile 入力ファイル [-SettingsFile 設定] [-ElementsFile 差し込み要素] [-ControllersFile コントローラ] [-OutDir フォルダ] [-JmxName ファイル名] [-Force]
      画面定義（Excel / CSV）から、JMeter の GUI で実行する画面テストの JMX を生成します（既定: output）
        -InputFile（-i）       入力ファイル（.xlsx = 「画面一覧」「ロジックコントローラ」「設定」「差し込み要素」シート / .csv = 画面一覧）
        -SettingsFile（-s）    設定（.xlsx の「設定」シート / CSV。省略時: Excel は「設定」シート、CSV は「入力ファイル名_settings.csv」）
        -ElementsFile（-e）    差し込み要素（.xlsx の「差し込み要素」シート / CSV。省略時: Excel は「差し込み要素」シート、
                               CSV は「入力ファイル名_elements.csv」。無ければ既定の区分・差し込み）
        -ControllersFile（-c） ロジックコントローラ（.xlsx の「ロジックコントローラ」シート / CSV。省略時: Excel は「ロジックコントローラ」シート、
                               CSV は「入力ファイル名_controllers.csv」。無ければ未定義として扱う）
        -OutDir（-o）          出力先フォルダ
        -JmxName（-n）         出力する JMX のファイル名（設定 output_file より優先。例: -n order_scrn.jmx）
        -Force（-f）           テストデータのサンプル（data\users.csv）・ウォームアップ（warmup\）を作り直す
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
      利用方法（JMeter_Scrn_Usage_Guide.xlsx）と手動コントローラ追加手順書（JMeter_Manual_Controller_Guide.xlsx）、
      およびそれぞれの Base64 文字列（_base64.txt）を出力します（既定: docs）

  jmeter_scrn_tool.bat controller-guide [-OutDir フォルダ]
      自動生成 JMX への独自コントローラ手動追加手順書（JMeter_Manual_Controller_Guide.xlsx）と
      同じ内容の Base64 文字列（JMeter_Manual_Controller_Guide_base64.txt）を出力します（既定: docs）

  jmeter_scrn_tool.bat help | version

例:
  jmeter_scrn_tool.bat init
  jmeter_scrn_tool.bat generate -i input\scrn_definition.xlsx
  jmeter_scrn_tool.bat generate -i input\scrn_definition.csv -n order_scrn.jmx
  jmeter_scrn_tool.bat gui -t output\scrn_test.jmx
  jmeter_scrn_tool.bat gui -t output\scrn_test.jmx -Prop THREADS=1,LOOPS=1,THINK_TIME_RATE=0
  jmeter_scrn_tool.bat controller-guide
  jmeter_report.bat -i output\results\scrn_test_20261218_100000
  jmeter_base64_decode.bat docs\JMeter_Scrn_Usage_Guide_base64.txt
'@
}

# ----------------------------------------------------------------------------- main
$exitCode = 0
try {
    if ($DryRun -and $Command -notin @('gui')) { throw (New-ToolError ($Command + ' では -DryRun を指定できません')) }
    switch ($Command.ToLowerInvariant()) {
        'init' { Initialize-Spec; $exitCode = Invoke-Init }
        'generate' { Initialize-Spec; $exitCode = Invoke-Generate }
        'gui' { Initialize-Spec; $exitCode = Invoke-Gui }
        'manual' { Initialize-Spec; $exitCode = Invoke-Manual }
        'controller-guide' { Initialize-Spec; $exitCode = Invoke-ControllerGuide }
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
