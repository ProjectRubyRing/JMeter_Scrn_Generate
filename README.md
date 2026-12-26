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
| `jmeter_scrn_tool.ps1` / `.bat` | 画面テスト用 JMX の生成ツール（init / generate / gui / manual / controller-guide） |
| `jmeter_report.ps1` / `.bat` | 実行結果から画面テストの Excel レポートを作成するスクリプト |
| `jmeter_base64_decode.ps1` / `.bat` | `xlsx名_base64.txt` から xlsx を復元するスクリプト（ASCII のみで記述。PowerShell 5.1） |
| `jmeter_csv_editor.ps1` / `.bat` | テストデータの CSV を、JMeter が読める形かを確かめながら編集するツール |
| `input/scrn_definition.xlsx` | 入力テンプレート（「画面一覧」「ロジックコントローラ」「設定」「差し込み要素」「記入方法」シート）と同じ内容の `_base64.txt` |
| `input/scrn_definition.csv` / `_controllers.csv` / `_settings.csv` / `_elements.csv` | 入力テンプレート（CSV 版：画面一覧・ロジックコントローラ・設定・差し込み要素） |
| `output/scrn_test.jmx` | テンプレートの記入例から生成した JMX（サンプル） |
| `output/scrn_test_gui.bat` / `scrn_test_gui_guide.txt` | GUI で開くバッチ / GUI での実行手順（サンプル） |
| `output/data/users.csv` | テストデータ（ログインユーザー）のサンプル |
| `output/warmup/` | JMeter の前に接続先の名前解決・接続を確かめるウォームアップ |
| `warmup/` | ウォームアップのスクリプトの元のファイルと説明 |
| `docs/JMeter_Scrn_Usage_Guide.xlsx` | 利用方法（`jmeter_scrn_tool.bat manual` で出力）と同じ内容の `_base64.txt` |
| `docs/JMeter_Manual_Controller_Guide.xlsx` | 自動生成 JMX に手動で独自コントローラを追加する詳細手順書（`jmeter_scrn_tool.bat controller-guide` / `manual` で出力）と同じ内容の `_base64.txt` |
| `docs/JMeter_Report_Metrics_Guide.xlsx` | Excel レポートの指標の説明書（`jmeter_report.bat -Guide` で出力）と同じ内容の `_base64.txt` |
| `tests/` | テスト（Python。検証用の Web アプリで生成から JMeter の実行・レポートまでを確認） |

## 画面定義（scrn_definition.xlsx）

- **画面一覧**: 1 行 = 1 リクエストで、操作する順に記入します。画面ID・画面名・操作が同じ連続した行は 1 つの「画面操作」（Transaction Controller。ラベル `S01_画面ID_画面名_操作`）にまとめ、画面の応答時間（リダイレクト・画像 / CSS / JavaScript・Ajax を含む）を計測します。処理区分（ログイン / 業務 / ログアウト）・コントローラ（ロジックコントローラ ID または `loop:3`・`poll:STATUS=DONE;interval_ms=1000;max=15` 等の簡易指定）・種別（画面 / Ajax / デバッグ）・送信データ（form / multipart（ファイル添付）/ json）・画面検証文字列・エラー検出文字列・正規表現 / CSS / JSON 抽出（全件抽出は `変数名[-1]=式`、必須抽出は `!変数名=式`）・変数加算（`NEXT_ID=ITEM_ID+1`。0 埋めの桁数を保持）・リクエスト前待機(ms)（ポーリング間隔や画面反映待ちなど、リクエスト送信前の固定/ランダム待機）・思考時間・デバッグサンプラー（`Y` / `前` / `後` / `前後` / `DISABLE`、または URL 空欄の単独行）などを指定できます。テンプレート末尾には非同期 DOM・後続 GET のひな形行（`#非同期1`～`#非同期3`。先頭の `#` を外すと有効化）も含まれます。
- **ロジックコントローラ**: Loop / If / While / **Poll（非同期完了ポーリング）** / ForEach / Once Only / Simple / Throughput / Switch / Random / Random Order / Interleave / Runtime / Critical Section / Transaction / Include の各ロジックコントローラを定義します。「親コントローラID」による入れ子（ネスト）、`prop=変数名` による共通変数 / `-J` 連携、`interval_ms=` による反復ごとの待機、画面操作単位 / リクエスト単位の切替に対応しています。自動生成 JMX に手動で独自コントローラを追加する手順は [docs/JMeter_Manual_Controller_Guide.xlsx](docs/JMeter_Manual_Controller_Guide.xlsx)（Base64: `docs/JMeter_Manual_Controller_Guide_base64.txt`）を参照してください。
- **設定**: 接続先（base_url）・スレッド数・ランプアップ・ループ回数（既定 -1 = 停止ボタンまで無限）・開始遅延・同一ユーザー扱い・ログイン方式（each = 毎回ログイン / once = 初回のみ）・セッション切れの判定・CSRF トークンの名前・**非同期・Ajax 設定**（`ajax_requested_with`・`ajax_accept`・`required_extract_failure_action`・`async_poll_interval_ms`・`async_poll_max_count`）・思考時間・埋め込みリソース・テストデータ・結果の出力先・JMeter のフォルダなど。
- **差し込み要素**: 画面テストの要素を 1 行ずつ、区分（**必須** / **任意**）と差し込み（**ON** / **OFF** / **DISABLE**）で付け外しします。必須の要素を OFF / DISABLE にすると、generate が影響を警告します。

| 主な差し込み要素 | 既定 | 内容 |
|---|---|---|
| cookie_manager（クッキー管理） | 必須・ON | セッション ID（JSESSIONID など）を保存して送る |
| token_carry（トークン自動引継ぎ） | 必須・ON | CSRF トークン・ViewState などの hidden 項目を画面から取り出し、次のフォームの送信に自動で付ける |
| session_check（セッション切れ検出） | 必須・ON | ログイン画面に戻された応答・タイムアウトの文言を検出して記録（once はログインし直す） |
| login_control（ログイン制御） | 必須・ON | ログイン方式に合わせてログインの行を実行し、失敗したら業務の画面を飛ばす |
| logic_controller（ロジックコントローラ） | 任意・ON | 「ロジックコントローラ」シートと画面一覧の「コントローラ」列で定義した Loop / If / While / ForEach 等のロジックコントローラを生成する |
| transaction（画面操作の計測） | 必須・ON | 画面操作ごとの応答時間を計測 |
| screen_assertion（画面検証） | 必須・ON | 期待ステータス・画面検証文字列・エラー検出文字列・応答時間上限で正しい画面かを確かめる |
| think_time（思考時間） | 任意・ON | 画面操作の後に、利用者が画面を見て次の操作をするまでの時間を待つ |
| embedded_resources（埋め込みリソース） | 任意・ON | 画面の画像・CSS・JavaScript を並列で取得 |
| cache_manager（キャッシュ管理） | 任意・ON | ブラウザと同じくキャッシュに従ってリソースを再利用 |
| summary_report / aggregate_report / response_time_graph / view_results_tree | 必須・ON / 任意・ON | GUI での監視（集計レポート・統計レポート・応答時間グラフ・結果ツリー） |
| jtl_writer / error_writer / result_log / setup_teardown | 必須・ON / 任意・ON | 結果ファイル（result.jtl・error_detail.xml・scrn_result.log・run_info.txt・jmeter.log の写し） |

全項目は利用方法の「4.入力項目_画面一覧」「5.入力項目_設定」「6.差し込み要素」「17.ロジックコントローラ」を参照してください。

ログインの成否は、連続する「ログイン」区間の有効な HTTP リクエストすべてで判定します。ログイン直後の画面を返す行に「画面検証文字列」を指定してください。後続の Ajax が成功しても、認証の失敗は残ります。

`login_mode=once` は、有効なログイン用 HTTP リクエストがあり、`login_control` が ON の場合に適用されます。有効なログイン用 HTTP リクエストがない場合は実行情報に `none` と記録し、ログアウトを含む有効な行を毎回実行します。ログイン用リクエストがあっても、`login_control` が OFF なら毎回実行し、`each` と記録します。

- `token_names` に指定した名前について、hidden または type を省略した input と meta から同名の最後の値を採用します。フォームごとに値が異なる場合は、対象フォームから CSS 抽出した値を送信データに指定してください。
- 共通エラー文字列 `error_texts` の既定は「システムエラー」と「Internal Server Error」です。既存の設定に `Exception` があれば引き続き検出します。ログイン失敗など特定の画面に固有の文言は、その行の「エラー検出文字列」に指定してください。

## 非同期で DOM が書き換わる画面・完了ポーリングの Excel 設定

JMeter の HTTP リクエストではページ内の JavaScript が動かないため、待ち時間を延ばしても後から作られたリンクや iframe は抽出できません。ブラウザの開発者ツールの「ネットワーク」で後続 GET のクエリや完了確認 API を調べ、`scrn_definition.xlsx`（または CSV）の各シートだけで設定できます。

- **「設定」シート（■ 非同期・Ajax）**:
  - `ajax_requested_with`: 種別=`Ajax` の行に `X-Requested-With: XMLHttpRequest` を自動付与するか（既定 `true`、`fetch` 等で不要なら `false`）
  - `ajax_accept`: 種別=`Ajax` の行に自動付与する `Accept` ヘッダ（既定 `application/json, text/javascript, */*; q=0.01`。空欄で付与しない）
  - `required_extract_failure_action`: 必須抽出（`!変数名=式`）失敗時の動作（`next_iteration`（既定・今回の反復を飛ばす）/ `continue`（エラー記録して続行）/ `stop_thread`（スレッド停止））
  - `async_poll_interval_ms` / `async_poll_max_count`: `poll` コントローラで `interval_ms` / `max` を省略したときの既定のポーリング間隔(ms)と最大回数（既定 `1000` / `20`）
- **「画面一覧」シート**:
  - **リクエスト前待機(ms)**: 対象リクエストを送信する前に待機する時間（`500` で固定 500ms、`300-800` で一様ランダム待機）
  - **ひな形行（`#非同期1`～`#非同期3`）**: テンプレート末尾に非同期 DOM + 後続 GET の 3 行例をコメント行で用意しています（先頭の `#` を消すと有効化されます）
- **「ロジックコントローラ」シート / 「コントローラ」列**:
  - **`poll` コントローラ（非同期完了ポーリング）**: 完了条件（`JOB_STATUS=DONE` または `JOB_STATUS!=PENDING`）とオプション（`interval_ms=1000;max=20;fail_values=ERROR,FAILED;fail_on_timeout=true;fail_action=next_iteration;skip_first_wait=true`）を指定するだけで、変数初期化・回数上限付き WhileController・待機タイマー・タイムアウト/エラー値検証を自動生成します。簡易指定（例: `req:poll:JOB_STATUS=DONE;interval_ms=500;max=10`）にも対応しています。
  - **`interval_ms=` オプション**: `while` / `loop` / `foreach` にも `interval_ms=1000` を指定して各反復の待機タイマーを差し込めます。

[記入例の CSV](input/async_dom.csv) では、ボタン押下後の Ajax が返した商品番号と表示名を使い、iframe の GET を組み立てます。

| 順番 | 種別・メソッド・URL | クエリパラメータ | 抽出欄 |
|---|---|---|---|
| 1 | 画面 POST `/prepare` | | CSS抽出に `!TICKET=#slot@data-ticket` |
| 2 | Ajax GET `/api/selection` | `ticket=${TICKET}` | JSON抽出に `!ITEM_ID=$.item.id` と `!LABEL=$.item.label` を改行して記入 |
| 3 | 画面 GET `/preview` | `key=ITEM-${ITEM_ID}&label=${LABEL}` | |

POST が直接 JSON を返す場合は、その行に JSON抽出を書いて中間の Ajax 行を省きます。GET のパラメータには未エンコードの値を渡します。

**必須抽出**を使うには、正規表現抽出・CSS抽出・JSON抽出の変数名の先頭に `!` を付けます。抽出前に前回の値を消し、未設定・空・空白だけ・`NOT_FOUND` のときは抽出元を失敗にします。必須抽出を指定したリクエストが失敗すると、既定（`required_extract_failure_action=next_iteration`）では `on_sample_error=continue` でもそのスレッドの今回の反復の残り（ログアウトを含む）を飛ばします（設定で `continue` / `stop_thread` にも変更可能）。全件抽出とは併用できません。`!` を付けない既存の定義は従来どおりです。

付属の検証用アプリで試すには、別のターミナルで `python -X utf8 tests\mock_webapp.py 18080` を起動し、次のコマンドを実行します。

```powershell
.\jmeter_scrn_tool.bat generate -i input\async_dom.csv -s input\scrn_definition_settings.csv -e input\scrn_definition_elements.csv -o output\async_dom -n async_dom.jmx
.\output\async_dom\async_dom_gui.bat
```

GUI の共通変数を `PROTOCOL=http`、`HOST=127.0.0.1`、`PORT=18080`、`THREADS=1`、`LOOPS=1` にして開始します。結果ツリーで最後の GET の応答が「プレビュー完了」になれば、同じセッションの商品番号と記号を含む表示名が正しく渡っています。検証用アプリは Ctrl+C で終了できます。

URL 全体からの取り出し、JavaScript の計算の再現、完了待ち、実ブラウザとの使い分け、JMeter での手動設定は、[利用方法の第18章](docs/JMeter_Scrn_Usage_Guide.xlsx)と[手動設定ガイドの第11章](docs/JMeter_Manual_Controller_Guide.xlsx)にあります。

## GUI での実行・監視・停止

1. `output\JMX名_gui.bat` をダブルクリック（または `jmeter_scrn_tool.bat gui`）して JMeter の GUI を開きます。
2. 「[必須] 共通変数」で THREADS・RAMP_UP・LOOPS・HOST などを確かめます（初回は THREADS=1・LOOPS=1・THINK_TIME_RATE=0 で動作確認）。
3. ［実行］→［全て消去］（Ctrl+E）の後、「開始」（緑の右向き矢印。Ctrl+R）で実行します。
4. 集計レポート（画面操作 `S01_～` とリクエスト `S01-1_～` の件数・平均・エラー率）、統計レポート（90% Line など）、応答時間グラフ、結果ツリー（正常・エラーを含むすべてのリクエストの送信内容・応答 HTML。長時間負荷で抑えたい場合は設定 `view_tree_errors_only=true`）、ログビューア（セッション切れ・ログイン失敗の警告）で監視します。
5. ループ回数 -1（無限）の場合は、「停止」（実行中のリクエストを中断。Ctrl+.）または「シャットダウン」（実行中のリクエストが終わってから停止。Ctrl+,）で止めます。停止の後に、テスト終了処理が件数と jmeter.log の写しを結果フォルダに書きます。

開始ボタンを押すたびに `results\JMX名_日時\` に結果がまとめて出力されます（`result.jtl`・`error_detail.xml`・`scrn_result.log`・`run_info.txt`・`jmeter.log`）。

`output\JMX名_gui.bat` は、JMeter に保存されたルック＆フィールが「Windows」の場合、文字やボタンを含む GUI 全体を既定で 100% 表示にします。別の倍率にするには、起動前に環境変数 `JVM_ARGS` に `-Dsun.java2d.uiScale=1.25`（125% の例）を追加します。ルック＆フィールが未保存の場合や、環境変数 `DDRAW` が設定済みの場合は、バッチによる倍率の指定を行いません。

長時間実行では、設定の `gui_live_graphs` を `false` にして再生成すると、統計レポートと応答時間グラフのメモリ使用量を抑えられます。既定は `true` です。`false` の場合、この2要素の ON を DISABLE に変更し、OFF は維持します。実行中は集計レポートで監視し、90% Line に相当する値は終了後の Excel レポートで確認してください。

## Excel レポート（jmeter_report）

```
.\jmeter_report.bat -i output\results\scrn_test_20261218_100000   # 結果フォルダを指定
.\jmeter_report.bat -i output\results                             # 最も新しい結果
.\jmeter_report.bat -i output\results -Percentile 95 -ResponseTimeLimit 2000 -ErrorRateLimit 1
.\jmeter_report.bat                                               # ダイアログで選択
.\jmeter_report.bat -Guide                                        # 指標の説明書
```

サマリー（総合判定・問題点と推奨対応）／画面別統計（画面操作ごとの応答時間と、どのリクエストが時間を使っているか）／リクエスト別統計／埋め込みリソース／時系列／周期・スパイク分析／応答時間分布／エラー分析（セッション切れ・エラー画面の検出・画面検証エラーの分類）／ログ分析／試験情報（実行情報 run_info.txt）のシートを出力します。GUI の停止ボタンで終了した無限ループの試験は「予定どおりの終了」として扱います。

結果ファイルが直下にない場合は、直下の各結果フォルダを名前末尾の実行日時（`_yyyyMMdd_HHmmss`）で比較します。日時を読み取れないフォルダには結果ファイルの更新日時を使います。過去の結果でレポートを再作成しても、フォルダの更新日時には左右されません。

レポートと同じ場所に、実際に出力した項目の説明書（`_Items.xlsx`）も作成します。`-Base64` を付けると両方の復元用テキストも出力されます。

### 判定の読み方

1. **サマリー**で総合判定と理由を確認します。画面操作の記録があるときは画面操作、ないときはリクエストを単位にします。既定の基準はエラー率が全体・種類別ともに 1% 以下、種類ごとの第 90 パーセンタイルが 3,000 ms 以下です。上の指定例では第 95 パーセンタイルを 2,000 ms 以下としています。
2. **応答時間分布**では、全件を「基準内で成功」「基準超過で成功」「失敗」に分けます。基準と同じ時間で成功したものは「基準内で成功」です。失敗は速くても遅くても「失敗」だけに数えます。「基準内で成功した割合」は失敗を含む全件が分母です。この割合は参考値で、総合判定には使いません。
3. **試験情報**では、結果ログ・実行情報と画面操作、リクエストそれぞれの総件数と失敗件数を照合します。JMeter の HTML レポートの Total とはリクエストとサブリクエストの合計を比較します。抽出条件が異なる場合は、対象範囲も確認してください。

サマリーと時系列のスループットは画面操作が件/分、リクエストが件/秒です。Apdex の満足・許容のしきい値は、画面操作では応答時間基準の 1/3（切り捨て）と基準値（既定 1,000 / 3,000 ms）、リクエストでは 500 / 1,500 ms または JMeter のプロパティ値です。`-ApdexSatisfied` と `-ApdexTolerated` で変更できます。全体の Apdex が 0.70 未満なら警告（要確認の要因）、0.70 以上 0.85 未満なら注意です。

照合の不一致、読み込めない行、途中で切れた XML、成否の記録がなく応答コードから推定した場合などは警告を出します。重大な問題があれば「不合格」、重大な問題がなく警告があれば「要確認」です。バッチの終了コード 0 はレポートの作成成功を表します。試験の合否は画面または Excel の総合判定で確認してください。

- ログインの失敗などで途中から次の反復へ移った画面操作は、途中のリクエストが 1 件でも失敗していれば「失敗」に数えます。JMeter は最後のリクエストの成否だけを JTL の success 列に書くため、GUI の集計レポートの Error % とは一致しないことがあります。
- `scrn_result.log` に読み込めない行がある場合や、`error_detail.xml` が途中で切れている場合は、照合した件数が一致しても警告を出します。サマリーに表示されたファイル名を確認してください。
- 「埋め込みリソース」はサブリクエストのラベルごとに集計します。同じラベルに複数の URL がある場合は、最初に記録された空でない URL を表示し、種類の判定にも使います。
- 「問題点・リスクと推奨対応」では、同じ種類の問題が多い場合、上位の 15 種類だけを示し、残りを「ほか N 種類」にまとめます。全件は画面別統計・リクエスト別統計の「判定」と「コメント」で確認できます。
- 初回の実行時に、集計や Excel 読み書きに使う部品をコンパイルしてキャッシュに保存し、次回からの起動を速くします（レポート: `%LOCALAPPDATA%\JMeterScrnReport\cache`、生成ツール: `%LOCALAPPDATA%\JMeterScrnTool\cache`、CSV エディタ: `%LOCALAPPDATA%\JMeterCsvEditor\cache`）。いずれのフォルダも削除してかまいません。次の実行で作り直します。
- 受信サイズの「-」は記録がないことを示します。測定時間が 0 の場合、スループットは「算出不可」と表示します。

実際に使った試験条件と数値、異常なデータでの挙動は[検証結果](docs/verification.md)にまとめています。

## テストデータの確認

```powershell
.\jmeter_csv_editor.bat -Check output\data\users.csv -Jmx output\scrn_test.jmx
.\jmeter_csv_editor.bat -Analyze output\data -OutPath output\csv_distribution.xlsx
```

分布分析では、列名からパスワードやトークンなどの認証情報と判断した列について、Excel と JSON の最頻値や上位値を「（非表示）」とし、数値の範囲や日付の範囲も出力しません。件数、重複、文字数、出現割合は確認できます。任意の列名や自由記述の機密情報は検出できないことがあります。共有前には、結果ファイルやエラー詳細を含めて内容を確認してください。

## Base64 からの復元

xlsx と同じフォルダの `xlsx名_base64.txt` は、その xlsx とまったく同じ内容を Base64（改行なしの 1 行）にしたものです。

```
.\jmeter_base64_decode.bat                                            # docs・input の xlsx を復元（まだ無いものだけ）
.\jmeter_base64_decode.bat docs\JMeter_Scrn_Usage_Guide_base64.txt     # ファイルを指定
.\jmeter_base64_decode.bat -Clipboard -OutFile JMeter_Scrn_Usage_Guide.xlsx   # クリップボードから
```

既存の出力ファイルを置き換える場合は `-Force` を指定します。復元した内容を一時ファイルに書き終えてから置き換えます。復元元と同じパスやフォルダそのものを出力ファイルに指定すると、`-Force` があってもエラーで停止します。

改行や空白、URL セーフ形式に対応し、末尾の `=` が省略されていれば補います。余分な `=` がある場合や文字列の途中に `=` がある場合は、既存ファイルを変更せずにエラーを返します。

`jmeter_base64_decode.ps1` は ASCII の文字だけで書いているため、Web の画面からコピーしてメモ帳で保存し直しても（UTF-8・BOM なし）、Windows PowerShell 5.1 で文字化けせずに動作します。

## テスト

```
python -m unittest discover -s tests -v
```

`tests/test_report.py` は既知の件数や応答時間から結果ファイルを作り、出力された Excel のセル値、総合判定、照合結果を検証します。JMeter のインストールは不要です。

`tests/` のテストは、PowerShell の構文、テンプレートの作成と生成（Excel / CSV・差し込み要素の付け外しと警告）、Base64 の同一性と復元スクリプト、検証用の Web アプリ（`tests/mock_webapp.py`）に対する JMeter の CLI 実行（CSRF・Ajax・ファイル添付・セッション切れ・ログイン方式 each / once・停止の後のテスト終了処理）と、その結果からの Excel レポートの作成を確認します。JMeter を使うテストは、環境変数 JMETER_HOME（または `C:\tools\apache-jmeter-5.6.3` など）に JMeter 5.6.3 がある場合に実行します。
