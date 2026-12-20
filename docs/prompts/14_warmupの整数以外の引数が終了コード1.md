# 修正指示: warmup の整数以外の引数が終了コード 1 になる

対象は warmup の PowerShell 本体が持つ 4 つの数値引数である。根拠は `02_第2パス_検証と結論.md` の H20。`warmup.bat` の終了コードの受け渡しは変えない。

## 症状

`warmup/README.md` の終了コードは、0 がすべて成功、1 がチェック失敗、2 が引数・ファイル・curl の誤りである。`warmup.ps1` 104–107 行は、範囲外の整数だけを `Exit-Usage`（終了コード 2）にする。

87–90 行は次の 4 つが `[int]` である。

```powershell
[int]$MaxAttempts = 10,
[int]$IntervalSec = 3,
[int]$TimeoutSec = 5,
[int]$HttpTimeoutSec = 30,
```

整数へ変換できない値は、104 行より前に `ParameterArgumentTransformationError` で落ちる。`Exit-Usage` には届かない。

親の環境変数 `ERRORLEVEL=71` で、`cmd /d /c` から `warmup\warmup.bat` を実行した。

| 引数 | 終了コード | 画面 |
|---|---|---|
| `-MaxAttempts abc` | 1 | `ERROR:` の行は無い。引数変換の例外だけ |
| `-TimeoutSec xx` | 1 | 同上 |
| `-HttpTimeoutSec no` | 1 | 同上 |
| `-MaxAttempts 0` | 2 | `ERROR: -MaxAttempts must be an integer between 1 and 1000` |
| `-IntervalSec 1.5` | 2 | 束縛は成功し、対象が無いときの `ERROR: no targets given` |

`1.5` は整数ではないのに範囲チェックを通過している。`warmup.sh` 86–89 行は、同じ種類の値を `is_uint` で落とし、終了コード 2 にする。

終了コード 1 はチェック失敗である。引数の打ち間違いを、対象へ届かなかった失敗と分けられない。`&& jmeter` は 1 でも 2 でも JMeter を起動しないので、起動の抑止自体は残る。

`tests/test_syntax.py` は `-MaxAttempts 0` が 2 であることだけを見ている。`abc` は見ていない。

## 原因

`[int]` の束縛に失敗すると、スクリプト内の `Exit-Usage` は実行されない。PowerShell のその失敗の終了コードは 1 である。

## 変更

この 4 引数を `[string]` にし、既定は `'10'`、`'3'`、`'5'`、`'30'` にする。束縛のあと、`[int]::TryParse` で整数だけを受け取る。

```powershell
$parsed = 0
$ok = [int]::TryParse($MaxAttempts, [System.Globalization.NumberStyles]::Integer, [System.Globalization.CultureInfo]::InvariantCulture, [ref]$parsed)
if (-not $ok -or $parsed -lt 1 -or $parsed -gt 1000) { Exit-Usage '-MaxAttempts must be an integer between 1 and 1000' }
```

残り 3 つも同じにする。範囲は今の 104–107 行のまま（`IntervalSec` は 0 以上 3600 以下、`TimeoutSec` は 1 以上 300 以下、`HttpTimeoutSec` は 1 以上 3600 以下）。失敗はどれも `Exit-Usage` で終了コード 2 にする。

`NumberStyles.Integer` と不変文化にする。`abc`、`xx`、`1.5`、`10abc` は解析失敗である。桁区切りや小数への丸めはしない。先頭の符号は解析されるが、`-1` は今どおり範囲外で 2 になる。

解析した値を、以降のリトライ回数と比較に使う。引数変数を文字列のまま回数比較に使わない。

ファイル先頭の説明で、終了コードを「0 はすべて成功、1 はそれ以外」とだけ書いている行があれば、`warmup.bat` の先頭コメントと同じく、0 は成功、1 はチェック失敗、2 は使用法の誤り、に直す。ASCII のままにする。日本語のメッセージは足さない。

同じ ps1 が次の 3 箇所にある。3 箇所とも直す。1 箇所だけだと、次の generate が古い `[int]` を書き戻す。

| 箇所 | 役割 |
|---|---|
| `warmup/warmup.ps1` | 原本 |
| `output/warmup/warmup.ps1` | generate 済みの写し。`tests/test_syntax.py` が構文解析する |
| `jmeter_scrn_tool.ps1` の warmup テンプレート（2340 行付近の `ps1` 文字列） | `Write-Warmup` が出力する本文 |

テンプレートは JSON 文字列である。原本と、改行を LF にしたテンプレート本文が一致することを確認する。部分置換するときは、テンプレート側のバックスラッシュが一段多い。

`warmup.bat` と `output/warmup/warmup.bat` は、PowerShell の終了コードを返すだけなので変えない。`warmup.sh` の `is_uint` も変えない。

## 確認

親の `ERRORLEVEL=71` で、`tests/test_syntax.py` と同じ呼び出しを使う。

1. `warmup.bat -MaxAttempts abc`、`-TimeoutSec xx`、`-HttpTimeoutSec no`、`-IntervalSec 1.5` が、いずれも `ERROR:` を出して終了コード 2 になる。
2. `-MaxAttempts 0` は 2 のままである。既存の `test_batch_exit_code_ignores_inherited_errorlevel` に、`abc` が 2 である組を足す。`0` の組は残す。
3. 対象を渡さない `-MaxAttempts 10` は、今どおり `no targets given` で 2 になる。
4. generate した `output/warmup/warmup.ps1` に `[int]$MaxAttempts` が残っていない。テンプレートを直したあとで generate し、原本と写しの引数定義が同じであることを見る。
5. `python -m unittest tests.test_syntax` を実行する。

修正前の `-MaxAttempts abc` が 1 で `ERROR:` が無く、修正後は 2 で `ERROR:` があることが、この欠陥が直った証拠である。
