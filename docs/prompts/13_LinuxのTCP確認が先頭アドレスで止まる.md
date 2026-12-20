# 修正指示: Linux の TCP 確認が先頭アドレスで止まる

対象は `warmup/warmup.sh` の `check_target`（315–347 行）。根拠は `02_第2パス_検証と結論.md` の H19。`warmup.ps1` の接続順は見本であり、この指示では接続の実装を変えない。

## 症状

`getent ahosts` で得た IP は、表示用の `ips` に入るだけである。ポートがあるときの TCP は、ホスト名に対する次の 1 回だけである。

```sh
timeout "$TIMEOUT_SEC" bash -c 'exec 3<>"/dev/tcp/$1/$2"' _ "$host" "$port"
```

bash の `_netopen6`（`lib/sh/netopen.c`）は `getaddrinfo` の並びを、ブロッキングの `connect` で順に試す。先頭がすぐ拒否を返せば次へ進む。先頭がパケットを捨てると `connect` は戻らず、外側の `timeout` がプロセスごとを殺す。残りのアドレスは試されない。

glibc は A と AAAA があるとき、IPv6 を先に返すことが多い。AAAA が無応答で、A のポートが開いているホストでは次のように分かれる。

- `warmup.sh -t 5` は、IPv6 への接続が 5 秒で打ち切られ、IPv4 へ進まない。終了コード 1。表示は届く IPv4 を含んだまま `TCP ... timeout` になる。
- `warmup.ps1` 382–403 行は IPv4 を先にし、アドレスごとに `TimeoutSec` で待つ。同じホストは終了コード 0 になり得る。

JMeter（HttpClient 4）もアドレスを順に試す。Linux のウォームアップだけが、Windows と JMeter では届くホストを NG にする。

この確認は Windows 上で `warmup.sh` を実行していない。上記の分岐は、sh が IP を接続に使っていないことと、bash の逐次 `connect` から導いている。

## 原因

接続先がホスト名のままなので、アドレスごとの制限時間と、IPv4 を先にする順序が無い。表示用に作った IP 一覧が接続に使われていない。

## 変更

ポートがあるとき、`getent` の IP（既存の `awk` と同じく `$1` の重複を除いたもの）を、IPv4 を先、IPv6 を後にして、アドレスごとに接続する。

```sh
timeout "$TIMEOUT_SEC" bash -c 'exec 3<>"/dev/tcp/$1/$2"' _ "$ip" "$port"
```

条件は次のとおり。

- ホスト名への TCP 接続は残さない。DNS の成否は今どおり `getent` で見る。
- IPv6 はそのまま渡す。`2001:db8::1` は `/dev/tcp/2001:db8::1/443` になり、区切りの `/` はアドレス中に無い。括弧では囲まない。
- どれか 1 つが終了コード 0 なら、その時点で成功にする。経過時間は、今の `t2 - t1` と同じく TCP 試行の開始から成功まででよい。
- すべて失敗したときは、最後の結果が 124 なら今の `TCP $port timeout (${TIMEOUT_SEC}s)`、それ以外は `TCP $port connect failed` にする。
- アドレスが 0 件のときは、今の DNS 失敗の戻り（326–327 行）のままである。
- 1 アドレスあたりの制限は `$TIMEOUT_SEC` のままにする。アドレス数だけ待ちが伸びるのは、`warmup.ps1` がアドレスごとに `TimeoutSec` を待つことと揃える。全体を 1 回の `$TIMEOUT_SEC` にまとめない。
- `warmup.ps1` の `ConnectAsync` は変えない。

`warmup/README.md` の Windows 側（173 行付近）と Linux 側（208 行付近）の「1 回のチェックのタイムアウト」に、タイムアウトは名前解決 1 回と、返ったアドレスごとの TCP 接続に掛かる、と 1 文足す。全体の上限とは書かない。

## 確認

Linux で次を行う。このリポジトリの作業環境は Windows であり、ここは未実施のまま指示に残している。

1. 試験用の名前に A と AAAA を置く。AAAA だけを DROP し、IPv4 のポートは開いたままにする。
2. `warmup.sh -t 2 その名前:ポート` が終了コード 0 になり、表示が IPv4 への接続成功になる。
3. 修正前の同じ条件では終了コード 1 かつ `TCP ... timeout` になることと比べる。
4. IPv4 も閉じているときは終了コード 1 のままである。
5. ポート無しの名前は、今どおり DNS ができれば成功する。TCP は走らない。
6. `bash -n warmup/warmup.sh` が通る。

`warmup.ps1` と `output/warmup/warmup.ps1`、`jmeter_scrn_tool.ps1` の埋め込みには、この接続ループは無い。そちらは触らない。
