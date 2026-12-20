# 修正指示: XML の JTL で成功サンプルの URL が消える

対象は `jmeter_report.ps1` の `Read-SampleXml`（2135–2245 行）と `Add-Sample`（1840–1849 行）。根拠は `02_第2パス_検証と結論.md` の H6。

## 症状

JTL が XML のとき、`Invoke-Report`（5514 行）は `Read-SampleXml $inp.Jtl $D 0` を呼ぶ。成功した最上位サンプルの URL が集計に残らない。埋め込みリソースの種類は拡張子で決まるため、CSS や JavaScript が「その他」になる。URL 列は空になる。

一時ディレクトリに次の形の `result.jtl` を置き、`jmeter_report.ps1` 2.0.0 を `-STA` で実行した。終了コードは 0。リポジトリ内のファイルは書いていない。

- 成功の最上位 `httpSample`、ラベル `検索`。URL は属性ではなく子要素 `java.net.URL` = `http://app.example.com/search`
- 成功の最上位 `httpSample`、ラベル `検索-0`。子要素の URL は `http://app.example.com/static/app.css`。経過 4 ms、受信 20 バイト
- `検索-0` の中に、入れ子の `httpSample`、ラベル `NESTED`、URL は `nested.js`

ログは「リクエスト 1 件、サブリクエスト 1 件」。Excel「埋め込みリソース」の URL 別の行は、親が「検索」、URL セルが空、種類が「その他（HTML・リダイレクトの各段など）」、件数 1、平均 4 ms、平均受信 20 バイト。ブック全体に `app.css`、`nested.js`、`NESTED` は無い。

CSV の JTL はこの経路を通らない。`Read-JtlCsv` は URL 列を読む。

## 原因

2187 行の `$want` は、`maxDetail` が 0 のとき失敗サンプルだけが真になる。成功側（2219–2224 行）は URL 引数を `''` にして `Skip()` する。子の `java.net.URL` を読まない。

1843–1845 行は、ラベルを初めて追加したときだけ `LInfo.Url` を代入する。最初のサンプルが成功だと URL は空で登録される。後の失敗サンプルが URL を渡しても、ラベルは既にあるので空のまま残る。

`Has.Url`（2208 行）も、`$want` が真のときしか立たない。成功だけの XML では URL を持っているのに、URL 列が無い扱いになり得る。

これは、6475 行の「XML 形式の JTL は最上位の sample / httpSample 要素の数」とは別である。最上位の件数から URL を捨てる、とは書いていない。

## 変更

### 1. 成功側で URL だけ読む

2219–2224 行の成功側で、`Add-Sample` に渡す URL を空のままにしない。リーダーがサンプル要素の上にいる状態から、子要素 `java.net.URL` のテキストだけを取る。

条件は次のとおり。

- `responseData`、`responseHeader`、`samplerData`、アサーション結果は DOM に載せない。成功サンプルの本文を詳細用に展開しない（`maxDetail` が 0 の JTL 読みでは、詳細リストへ成功を足さない既存の動きを保つ）。
- 入れ子の `httpSample` と `sample` は `Skip()` し、件数にも詳細にも足さない。深さ 1 だけを 1 件にする 2147 行の条件は変えない。
- 読み終えたリーダーの位置は、今の `Skip()` のあとと同じにする。サンプルの終了タグの次にあり、ループは今どおり `$more = -not $xr.EOF` で続ける。`Read()` を二重に呼ばない。
- 取れた URL が空でなければ `$hasUrl = $true` にする。
- 空要素のサンプルは URL 空のまま `Add-Sample` する。

失敗側と、`maxDetail` 未満で部分木を `XmlDocument` に載せる側（2188–2217 行）は、今どおり URL を読んでいる。そこは、下の `Add-Sample` の穴を埋えるために結果の URL が活きる。読み方を二重に変えなくてよい。

`error_detail.xml` の呼び出し（5549 行）は `$D` が null で `maxDetail` が 50 である。詳細 50 件までは今の `$want` 側を通る。この呼び出しの意味は変えない。

### 2. 空の URL を後から埋める

`Add-Sample` で、ラベルが既にあるとき、既存の `LInfo.Url` が空で、今回の URL が空でなければ、その URL を入れる。既に入っている URL は上書きしない。

```powershell
} elseif ([string]::IsNullOrEmpty([string]$D.LInfo[$li].Url) -and -not [string]::IsNullOrEmpty($url)) {
    $D.LInfo[$li].Url = $url
}
```

新規ラベルの代入（1845 行）は残す。`NonHttp` は、XML 読みが渡す `$isNonHttp` を今どおり優先する。URL の有無で `NonHttp` を再計算しない。

## 変えないもの

- 6475 行の文。入れ子を 1 件に数える変更はしない。
- CSV の `Read-JtlCsv`。
- 深さ 1 以外をサンプルとして数える変更。
- 失敗サンプルの詳細（アサーション、本文の切り詰め）の中身。

## 確認

`tests/test_report.py` に、XML の `result.jtl` を書いて `self.report()` するテストを足す。属性には URL を付けず、子要素 `java.net.URL` だけにする。

1. 成功だけの `検索` と `検索-0`（URL は `http://app.example.com/static/app.css`）を書く。`検索-0` の中に `NESTED` と `nested.js` を入れる。
2. 「埋め込みリソース」シートの URL 列に `http://app.example.com/static/app.css` があり、種類が `CSS` である。種類が「その他（HTML・リダイレクトの各段など）」だけ、にはならない。
3. ブックの文字列に `NESTED` と `nested.js` が無い。ログまたは件数は、リクエスト 1、サブリクエスト 1 のままである（入れ子を 3 件目にしない）。
4. 同じラベルで、1 件目が成功（URL は子要素の `.css`）、2 件目が失敗（URL は別の子要素）のとき、ラベルの URL は 1 件目の `.css` のままである。失敗側が先に空で登録された成功を上書きしない、というより、成功側が先に URL を書けていること。
5. 既存の `test_incomplete_xml_does_not_pass` と CSV の件数テストが、修正後も同じ期待値で通る。

実行は `python -m unittest tests.test_report`。今回の再現（URL 空、種類はその他、`NESTED` は非出現、サブリクエスト 1）が、修正後は URL と `CSS` に変わることが証拠である。
