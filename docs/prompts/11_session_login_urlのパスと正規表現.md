# 修正指示: session_login_url のパスと正規表現

対象は `jmeter_scrn_tool.ps1`。触る箇所は、設定の説明（165–172 行）、`Resolve-Settings` の正規表現検査（4473–4477 行）、`Get-LoginSpec`（4973–4982 行）、`Build-ScrnJmx` のパラメータ結合（5114–5127 行）、Groovy テンプレート `session_check`（1704 行）。根拠は `02_第2パス_検証と結論.md` の H4。

## 症状

説明文は次のとおり。

> 「/」で始めるとパスの一致（例: /login）、それ以外は URL に対する正規表現（例: /login\?.*timeout）

`Get-LoginSpec` は `/` で始まる値をすべてパスにし、最初の `?` より左だけを残して正規表現を空にする。説明の例 `/login\?.*timeout` はパス `/login\` になる。実行時の判定は `u.getPath() == loginPath` なので、実際のパス `/login` には一致しない。正規表現欄が空なので、URL への `find()` も走らない。

もう一つ、正規表現 `.*(login|signin).*` を生の `|` で他のフィールドとつなぐと、Groovy の `split('\\|', 6)` がフィールドをずらす。PowerShell で確認した分割は次のとおり。

```text
next_iteration||.*(login|signin).*|S01_,S02_|each|セッションがタイムアウト,別文言
```

| 添字 | 実際 | 役割 |
|---|---|---|
| 2 | `.*(login` | 正規表現がここで切れる |
| 3 | `signin).*` | 対象外ラベルが入るべき場所 |
| 4 | `S01_,S02_` | ログイン方式が入るべき場所 |
| 5 | `each` と文言が一つに連結 | 文言パーサはカンマだけを見るので、句「セッションがタイムアウト」を取り出せない |

## 原因

4976 行の条件が「`/` で始まる」だけである。5122 行が 6 フィールドをエスケープせずに `|` で連結する。1704 行の Groovy が `split('\\|', 6)` で、`\|` と `\\` を戻す処理が無い。文言フィールドの `\,` は、この split の余り（6 番目）に対する別のパーサである。

## 変更

### 1. パスと正規表現の分類

空欄は今どおり、処理区分「ログイン」の最初の GET のパスへ戻す。

空でない値は、次に一致するときだけリテラルパスとする。一致したら `?` より前をパス欄に入れ、正規表現欄は空にする。

```text
^/[^\\*?()\[\]{}|^$]*(\?[^\\*?()\[\]{}|^$]*)?$
```

PowerShell の単一引用符では、このパターンを次の文字列として書く。Windows PowerShell 5.1 で、下の表どおりに分類できることを確認済みである。

```powershell
'^/[^\\*?()\[\]{}|^$]*(\?[^\\*?()\[\]{}|^$]*)?$'
```

一致しない空でない値は、全体を正規表現欄に入れる。`?` で切らない。

| 入力 | 結果 |
|---|---|
| `/login` | パス `/login`、正規表現は空 |
| `/login.html`、`/login.jsp`、`/ログイン` | パス。ドットと非 ASCII はパスの文字として残す |
| `/login?timeout=1`、`/search?q=a+b` | パスは `/login`、`/search`。クエリは捨てる |
| `/login\?.*timeout`、`/login.*` | 値全体が正規表現 |
| `.*(login|signin).*` | 値全体が正規表現 |
| 空欄 | ログイン区間の最初の GET |

`.` を禁則にしない。`/login.html` を正規表現の `find()` にすると、`/app/login.html` にも部分一致し、`getPath()` の完全一致でなくなる。`+` もクエリ（`a+b`）のためにパスへ残す。`/login+` を量指定子として書きたい場合は `/login\+` と書き、バックスラッシュでリテラルパスから外す。

説明文（171 行）は、例 `/login` と `/login\?.*timeout` を残したまま、規則だけをこの分類に合わせる。`/` で始めることだけをパスの条件だと書かない。`Get-LoginSpec` の直前コメント（4973 行）も同じ規則にする。

### 2. パラメータのエスケープ

5122 行で連結する前に、先頭 5 フィールドだけをエスケープする。対象は動作、パス、正規表現、対象外ラベル（カンマ連結のあと）、ログイン方式。1 文字ずつ見て、`\` と `|` の前に `\` を足す。`Replace` を二段に掛けるより、この 1 回の走査にする（`\` を先に二重化してから `|` を逃す手順と結果は同じだが、走査の方が途中状態を誤らない）。

6 番目の文言（`$tparts` をカンマでつないだもの）はエスケープしない。`\,` は文言パーサのカンマであり、`\\,` にすると句が壊れる。

`session_login_url` や文言に `${` が含まれるときの既存の警告（5123 行）は残す。

### 3. Groovy の読み戻し

1704 行のテンプレートで、次の 2 行を置き換える。

```groovy
String[] p = (Parameters ?: '').split('\\|', 6)
def at = { int i -> p.length > i ? p[i].trim() : '' }
```

実行時の Groovy は次にする。テンプレートは JSON 文字列なので、ファイル上のバックスラッシュは、隣のスクリプトと同じ段数で重ねる。

```groovy
List<String> p = []
StringBuilder cur = new StringBuilder()
String raw = Parameters ?: ''
int seps = 0
for (int i = 0; i < raw.length(); i++) {
    char ch = raw.charAt(i)
    if (ch == ('\\' as char) && i + 1 < raw.length() && seps < 5) {
        char n = raw.charAt(i + 1)
        if (n == ('\\' as char) || n == ('|' as char)) {
            cur.append(n)
            i++
            continue
        }
    }
    if (ch == ('|' as char) && seps < 5) {
        p.add(cur.toString())
        cur.setLength(0)
        seps++
        continue
    }
    cur.append(ch)
}
p.add(cur.toString())
def at = { int i -> p.size() > i ? p[i].trim() : '' }
```

区切りが 5 個に達したあとの文字は、`|` も `\` もそのまま 6 番目へ入れる。そのあとにある `\,` の文言パーサは変えない。`at(0)` から `at(5)` の意味（動作、パス、正規表現、対象外、ログイン方式、文言）も変えない。

PowerShell で同じ走査を確認済みである。正規表現 `.*/(login|signin)(\?.*)?` はフィールド 2 に戻り、文言フィールドの `\,` は生のまま残る。

### 4. 保存時の検査

4473–4477 行のループは `embedded_include`、`embedded_exclude`、`session_login_url` をまとめて見ている。`/` で始まる値はコンパイルしない。`session_login_url` だけこのループから外す。リテラルパスならコンパイルしない。正規表現なら `[regex]::new` に失敗したとき、今と同じ文面で警告する。`embedded_include` と `embedded_exclude` の条件は変えない。

## 変えないもの

- パス一致は `getPath()` の完全一致のまま。末尾スラッシュ、大文字小文字、クエリの畳み込みは足さない。
- 正規表現は URL 全体への `find()` のまま。`matches()` に変えない。
- 文言の `\,`、対象外ラベルの前方一致、`login_judge` の 3 フィールド分割は触らない。
- 最終 URL はリダイレクト後、という既存の動きは触らない。

## 確認

`tests/test_generate.py` に次を足す。設定 CSV を変えて generate し、セッション切れ検出の `stringProp[@name='parameters']` を読む。

1. `session_login_url=/login` のとき、パラメータは `動作|/login||対象外|ログイン方式|文言` の形で、パス欄が `/login`、正規表現欄が空である。
2. `session_login_url=/login.html` と `/login?timeout=1` もパスである。後者のパス欄は `/login`。
3. `session_login_url=/login\?.*timeout` のとき、パス欄は空、正規表現欄は `/login\?.*timeout`（JMX に書いた値を読み戻した文字）。`/login\` というパス欄にならない。
4. `session_login_url=.*(login|signin).*` のとき、パラメータ文字列上の正規表現欄は `.*(login\|signin).*` になっている。生の `|` がフィールドを 7 個以上に割っていない。
5. 既定の `session_expired_texts` が、6 番目に `\,` を保ったまま残る。`セッションがタイムアウト` が `|` の後ろへずれない。
6. 生成された `session_check` の `script` に、`split('\\|', 6)` が残っていない。`${` も残っていない（既存の `test_generated_structure` がスクリプト中の `${` を禁止している）。

Groovy か Java で、エスケープ後のパラメータ文字列を上のパーサに通し、6 フィールドが動作、空、`.*(login|signin).*`、対象外、`each` または `once`、文言の順に戻ることを見る。

そのあと `python -m unittest tests.test_generate tests.test_syntax` を実行する。見本 JMX を手で直さず、必要なら generate で作り直す。
