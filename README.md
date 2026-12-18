# JMeter 画面テスト JMX 生成ツール（jmeter_scrn_tool）

Web アプリケーションの画面での操作（画面の表示・ボタンの押下・入力項目の送信）を Excel（`scrn_definition.xlsx`）または CSV に記入し、Apache JMeter 5.6.3 の **GUI で実行する画面テスト**の JMX を生成するツールです。生成した JMX は JMeter の GUI で開き、「開始」ボタンで実行、実行中は GUI のリスナーで監視し、ループ回数が無限（-1）の場合は GUI の「停止」「シャットダウン」ボタンで止めます。結果からは画面テストの Excel レポートを作成できます。

REST API 用のツール（jmeter_api_tool）を、画面テスト用に作り直したものです。API ツールの機能のうち画面テストでも有用なもの（URL・送信データの解析、検証・抽出、テストデータ、ウォームアップ、Excel 入出力、Excel レポートの統計・分析）を引き継いでいます。

- 動作環境: Windows 11（Windows PowerShell 5.1。PowerShell 7 でも動作）・Java 17 以上・Apache JMeter 5.6.3
- Excel・追加モジュールは不要です（xlsx は ZIP + XML として直接読み書きします）。
- 詳しい使い方: [docs/JMeter_Scrn_Usage_Guide.xlsx](docs/JMeter_Scrn_Usage_Guide.xlsx)（モノトーンの Excel。まったく同じ内容の Base64: `docs/JMeter_Scrn_Usage_Guide_base64.txt`）

## すぐに試す

```
# 1. 入力テンプレートを作る（input\scrn_definition.xlsx ほか）
.\jmeter_scrn_tool.bat init

# 2. 「画面一覧」「設定」「差し込み要素」シートを記入して、JMX を生成する
.\jmeter_scrn_tool.bat generate -i input\scrn_definition.xlsx

# 3. JMeter の GUI で開く（output\scrn_test_gui.bat のダブルクリックでも可）
.\jmeter_scrn_tool.bat gui -t output\scrn_test.jmx

#    GUI: ［実行］→［全て消去］（Ctrl+E）→「開始」（Ctrl+R）→ 監視 →「停止」（Ctrl+.）/「シャットダウン」（Ctrl+,）

# 4. 結果フォルダから Excel レポートを作る
.\jmeter_report.bat -i output\results\scrn_test_20261218_100000
```

## ファイル構成

| パス | 内容 |
|---|---|
| `jmeter_scrn_tool.ps1` / `.bat` | 画面テスト用 JMX の生成ツール（init / generate / gui / manual） |
| `jmeter_report.ps1` / `.bat` | 実行結果から画面テストの Excel レポートを作成するスクリプト |
| `jmeter_base64_decode.ps1` / `.bat` | `xlsx名_base64.txt` から xlsx を復元するスクリプト（ASCII のみで記述。PowerShell 5.1） |
| `jmeter_csv_editor.ps1` / `.bat` | テストデータの CSV を、JMeter が読める形かを確かめながら編集するツール |
| `input/scrn_definition.xlsx` | 入力テンプレート（「画面一覧」「設定」「差し込み要素」「記入方法」シート）と同じ内容の `_base64.txt` |
| `input/scrn_definition.csv` / `_settings.csv` / `_elements.csv` | 入力テンプレート（CSV 版：画面一覧・設定・差し込み要素） |
| `output/scrn_test.jmx` | テンプレートの記入例から生成した JMX（サンプル） |
| `output/scrn_test_gui.bat` / `scrn_test_gui_guide.txt` | GUI で開くバッチ / GUI での実行手順（サンプル） |
| `output/data/users.csv` | テストデータ（ログインユーザー）のサンプル |
| `output/warmup/` | JMeter の前に接続先の名前解決・接続を確かめるウォームアップ |
| `warmup/` | ウォームアップのスクリプトの元のファイルと説明 |
| `docs/JMeter_Scrn_Usage_Guide.xlsx` | 利用方法（`jmeter_scrn_tool.bat manual` で出力）と同じ内容の `_base64.txt` |
| `docs/JMeter_Report_Metrics_Guide.xlsx` | Excel レポートの指標の説明書（`jmeter_report.bat -Guide` で出力）と同じ内容の `_base64.txt` |
| `tests/` | テスト（Python。検証用の Web アプリで生成から JMeter の実行・レポートまでを確認） |

## 画面定義（scrn_definition.xlsx）

- **画面一覧**: 1 行 = 1 リクエストで、操作する順に記入します。画面ID・画面名・操作が同じ連続した行は 1 つの「画面操作」（Transaction Controller。ラベル `S01_画面ID_画面名_操作`）にまとめ、画面の応答時間（リダイレクト・画像 / CSS / JavaScript・Ajax を含む）を計測します。処理区分（ログイン / 業務 / ログアウト）・種別（画面 / Ajax）・送信データ（form / multipart（ファイル添付）/ json）・画面検証文字列・エラー検出文字列・正規表現 / CSS / JSON 抽出・思考時間などを指定できます。
- **設定**: 接続先（base_url）・スレッド数・ランプアップ・ループ回数（既定 -1 = 停止ボタンまで無限）・ログイン方式（each = 毎回ログイン / once = 初回のみ）・セッション切れの判定・CSRF トークンの名前・思考時間・埋め込みリソース・テストデータ・結果の出力先・JMeter のフォルダなど。
- **差し込み要素**: 画面テストの要素を 1 行ずつ、区分（**必須** / **任意**）と差し込み（**ON** / **OFF** / **DISABLE**）で付け外しします。必須の要素を OFF / DISABLE にすると、generate が影響を警告します。

| 主な差し込み要素 | 既定 | 内容 |
|---|---|---|
| cookie_manager（クッキー管理） | 必須・ON | セッション ID（JSESSIONID など）を保存して送る |
| token_carry（トークン自動引継ぎ） | 必須・ON | CSRF トークン・ViewState などの hidden 項目を画面から取り出し、次のフォームの送信に自動で付ける |
| session_check（セッション切れ検出） | 必須・ON | ログイン画面に戻された応答・タイムアウトの文言を検出して記録（once はログインし直す） |
| login_control（ログイン制御） | 必須・ON | ログイン方式に合わせてログインの行を実行し、失敗したら業務の画面を飛ばす |
| transaction（画面操作の計測） | 必須・ON | 画面操作ごとの応答時間を計測 |
| screen_assertion（画面検証） | 必須・ON | 期待ステータス・画面検証文字列・エラー検出文字列・応答時間上限で正しい画面かを確かめる |
| think_time（思考時間） | 任意・ON | 画面操作の後に、利用者が画面を見て次の操作をするまでの時間を待つ |
| embedded_resources（埋め込みリソース） | 任意・ON | 画面の画像・CSS・JavaScript を並列で取得 |
| cache_manager（キャッシュ管理） | 任意・ON | ブラウザと同じくキャッシュに従ってリソースを再利用 |
| summary_report / aggregate_report / response_time_graph / view_results_tree | 必須・ON / 任意・ON | GUI での監視（集計レポート・統計レポート・応答時間グラフ・結果ツリー） |
| jtl_writer / error_writer / result_log / setup_teardown | 必須・ON / 任意・ON | 結果ファイル（result.jtl・error_detail.xml・scrn_result.log・run_info.txt・jmeter.log の写し） |

全項目は利用方法の「4.入力項目_画面一覧」「5.入力項目_設定」「6.差し込み要素」を参照してください。

## GUI での実行・監視・停止

1. `output\JMX名_gui.bat` をダブルクリック（または `jmeter_scrn_tool.bat gui`）して JMeter の GUI を開きます。
2. 「[必須] 共通変数」で THREADS・RAMP_UP・LOOPS・HOST などを確かめます（初回は THREADS=1・LOOPS=1・THINK_TIME_RATE=0 で動作確認）。
3. ［実行］→［全て消去］（Ctrl+E）の後、「開始」（緑の右向き矢印。Ctrl+R）で実行します。
4. 集計レポート（画面操作 `S01_～` とリクエスト `S01-1_～` の件数・平均・エラー率）、統計レポート（90% Line など）、応答時間グラフ、結果ツリー（失敗した画面の HTML）、ログビューア（セッション切れ・ログイン失敗の警告）で監視します。
5. ループ回数 -1（無限）の場合は、「停止」（実行中のリクエストを中断。Ctrl+.）または「シャットダウン」（実行中のリクエストが終わってから停止。Ctrl+,）で止めます。停止の後に、テスト終了処理が件数と jmeter.log の写しを結果フォルダに書きます。

開始ボタンを押すたびに `results\JMX名_日時\` に結果がまとめて出力されます（`result.jtl`・`error_detail.xml`・`scrn_result.log`・`run_info.txt`・`jmeter.log`）。

## Excel レポート（jmeter_report）

```
.\jmeter_report.bat -i output\results\scrn_test_20261218_100000   # 結果フォルダを指定
.\jmeter_report.bat -i output\results                             # 最も新しい結果
.\jmeter_report.bat                                               # ダイアログで選択
.\jmeter_report.bat -Guide                                        # 指標の説明書
```

サマリー（総合判定・問題点と推奨対応）／画面別統計（画面操作ごとの応答時間と、どのリクエストが時間を使っているか）／リクエスト別統計／埋め込みリソース／時系列／周期・スパイク分析／応答時間分布／エラー分析（セッション切れ・エラー画面の検出・画面検証エラーの分類）／ログ分析／試験情報（実行情報 run_info.txt）のシートを出力します。GUI の停止ボタンで終了した無限ループの試験は「予定どおりの終了」として扱います。

## Base64 からの復元

xlsx と同じフォルダの `xlsx名_base64.txt` は、その xlsx とまったく同じ内容を Base64（改行なしの 1 行）にしたものです。

```
.\jmeter_base64_decode.bat                                            # docs・input の xlsx を復元（まだ無いものだけ）
.\jmeter_base64_decode.bat docs\JMeter_Scrn_Usage_Guide_base64.txt     # ファイルを指定
.\jmeter_base64_decode.bat -Clipboard -OutFile JMeter_Scrn_Usage_Guide.xlsx   # クリップボードから
```

`jmeter_base64_decode.ps1` は ASCII の文字だけで書いているため、Web の画面からコピーしてメモ帳で保存し直しても（UTF-8・BOM なし）、Windows PowerShell 5.1 で文字化けせずに動作します。

## テスト

```
python -m unittest discover -s tests -v
```

`tests/` のテストは、PowerShell の構文、テンプレートの作成と生成（Excel / CSV・差し込み要素の付け外しと警告）、Base64 の同一性と復元スクリプト、検証用の Web アプリ（`tests/mock_webapp.py`）に対する JMeter の CLI 実行（CSRF・Ajax・ファイル添付・セッション切れ・ログイン方式 each / once・停止の後のテスト終了処理）と、その結果からの Excel レポートの作成を確認します。JMeter を使うテストは、環境変数 JMETER_HOME（または `C:\tools\apache-jmeter-5.6.3` など）に JMeter 5.6.3 がある場合に実行します。
