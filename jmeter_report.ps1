<#
.SYNOPSIS
    jmeter_report.ps1 v2.0.0（Windows 11 / Windows PowerShell 5.1・PowerShell 7）
    JMeter の画面テストの実行結果（JTL・ログ・実行情報）から、画面テスト結果の Excel レポートを作成します。

.DESCRIPTION
    jmeter_scrn_tool で生成した JMX を JMeter の GUI で実行した結果フォルダ（results\JMX名_日時\）を読み込み、
    次のシートを持つ Excel ブック（.xlsx）を出力します。Excel・追加モジュールは不要です（Meiryo UI・モノトーン）。
      サマリー（総合判定・主要指標・判定基準と結果・ポイント・問題点と推奨対応）／画面別統計（画面操作 = Transaction
      Controller ごとの応答時間と、画面操作を構成するリクエストの内訳）／リクエスト別統計／埋め込みリソース（画像・CSS・
      JavaScript・リダイレクトの各段）／時系列（グラフ）／周期・スパイク分析／応答時間分布／エラー分析（セッション切れ・
      画面検証エラー・エラー画面の検出を含む）／ログ分析／試験情報（実行情報 run_info.txt を含む）
    結果の行は「画面操作（S01_～）」「リクエスト（S01-1_～）」「サブリクエスト（S01-1_～-0 …）」に分けて集計し、
    同じ時間を二重に数えません（画面操作の行がない JTL は、リクエストを主な集計の単位にします）。
    レポートと同じフォルダに、そのレポートに実際に出力した表・グラフ・項目の一覧と説明（出力項目一覧: <レポート名>_Items.xlsx）も出力します。
    -Guide を指定すると、レポートの各数値項目の説明書（xlsx）と、その Base64 文字列（ファイル名_base64.txt）を出力します。

    入力（結果フォルダ内のファイルを自動で判別します）
      既定動作  : -i を省略した場合、選択ダイアログを表示します（output フォルダ配下の結果フォルダを自動で認識）。
                  選択したレポートは、既定で同階層の reports フォルダに出力します。
      結果フォルダ: result.jtl / error_detail.xml / scrn_result.log / run_info.txt / jmeter.log（テスト終了処理が作る写し）/
                  report\statistics.json（jmeter -g で HTML レポートを作った場合）

.EXAMPLE
    .\jmeter_report.bat
.EXAMPLE
    .\jmeter_report.bat -i output\results\scrn_test_20261218_100000
.EXAMPLE
    .\jmeter_report.bat -i output\results -Percentile 95 -ResponseTimeLimit 2000
.EXAMPLE
    .\jmeter_report.bat -Guide
#>
[CmdletBinding()]
param(
    [Parameter(Position = 0)][Alias('i')][string]$InputPath = '',
    [Alias('o')][string]$OutFile = '',
    [string]$Title = '',
    [ValidateScript({ $_ -ge 0 -and $_ -le 100 })][double]$ErrorRateLimit = 1.0,
    [ValidateSet(50, 90, 95, 99)][int]$Percentile = 90,
    [ValidateScript({ $_ -ge 0 -and $_ -le [double]::MaxValue })][double]$ResponseTimeLimit = 3000,
    [ValidateRange(0, 2147483647)][int]$ApdexSatisfied = 0,
    [ValidateRange(0, 2147483647)][int]$ApdexTolerated = 0,
    [ValidateRange(0, 2147483647)][int]$Interval = 0,
    [ValidateRange(0, 3600000)][int]$SlowThreshold = 0,
    [switch]$Base64,
    [switch]$Select,
    [switch]$Guide,
    [Alias('h')][switch]$Help
)

$ErrorActionPreference = 'Stop'
# 件数の多い処理（JTL の読み込み・集計、シートの XML の作成）の補助（C# 5。使うときに Initialize-Core で読み込む）
$script:CoreSource = @'
using System;
using System.Collections.Generic;
using System.Globalization;
using System.IO;
using System.Linq;
using System.Text;
using System.Text.RegularExpressions;
using System.Xml;

public static class ScrnArr {
    // 区切り文字の推定では先頭行だけを調べる。実際の読み込みでは引用符内の改行を含めて 1 件とする。
    public static string[] SplitCsvQuoted(string line, char delimiter) {
        return ReadRecord(line, delimiter, null);
    }
    public static string[] ReadRecord(string line, char delimiter, TextReader reader) {
        if (line.IndexOf('"') < 0) return line.Split(delimiter);
        var fields = new List<string>();
        int start = 0, continuations = 0;
        while (start <= line.Length) {
            int end = start;
            if (start < line.Length && line[start] == '"') {
                bool quoted = true;
                int lastQuote = start;
                StringBuilder parts = null;
                start++;
                for (end = start; ; end++) {
                    if (end == line.Length) {
                        if (!quoted) break;
                        if (reader == null || ++continuations > 5000) return null;
                        if (parts == null) parts = new StringBuilder();
                        parts.Append(line, start, end - start).Append('\n');
                        line = reader.ReadLine();
                        if (line == null) return null;
                        start = 0;
                        end = -1;
                    } else if (line[end] == '"') {
                        quoted = !quoted;
                        lastQuote = end;
                    } else if (!quoted && line[end] == delimiter) break;
                }
                string value = parts == null ? line.Substring(start, lastQuote - start)
                                             : parts.Append(line, start, lastQuote - start).ToString();
                value = value.Replace("\"\"", "\"");
                if (lastQuote + 1 < end) value += line.Substring(lastQuote + 1, end - lastQuote - 1);
                fields.Add(value);
            } else {
                while (end < line.Length && line[end] != delimiter) end++;
                fields.Add(line.Substring(start, end - start));
            }
            start = end + 1;
        }
        return fields.ToArray();
    }

    static readonly string[] DateFormats = {
        "yyyy/MM/dd HH:mm:ss.fff", "yyyy-MM-dd HH:mm:ss.fff", "yyyy/MM/dd HH:mm:ss",
        "yyyy-MM-dd HH:mm:ss", "yyyy-MM-dd'T'HH:mm:ss.fff", "MM/dd/yyyy HH:mm:ss"
    };
    static readonly CultureInfo Inv = CultureInfo.InvariantCulture;
    public static bool TryTimestamp(string value, out long time) {
        if (long.TryParse(value, NumberStyles.Integer, Inv, out time)) return time >= 0;
        DateTime dt;
        if (!DateTime.TryParseExact(value, DateFormats, Inv, DateTimeStyles.None, out dt)
            && !DateTime.TryParse(value, Inv, DateTimeStyles.None, out dt)) return false;
        try {
            time = new DateTimeOffset(dt).ToUnixTimeMilliseconds();
            return time >= 0;
        } catch (ArgumentException) { return false; }
    }
    // 行の先頭の「yyyy-MM-dd HH:mm:ss」+ 区切り + ミリ秒 3 桁（jmeter.log・結果ログ）
    static bool TryLineTime(string s, char separator, out DateTime time) {
        time = default(DateTime);
        if (s.Length < 23 || s[4] != '-' || s[7] != '-' || s[10] != ' ' || s[13] != ':' || s[16] != ':' || s[19] != separator) return false;
        int y = Number(s, 0, 4), mo = Number(s, 5, 2), d = Number(s, 8, 2), h = Number(s, 11, 2), mi = Number(s, 14, 2), se = Number(s, 17, 2), ms = Number(s, 20, 3);
        if (y < 1 || mo < 1 || mo > 12 || d < 1 || d > DateTime.DaysInMonth(y, mo) || h < 0 || h > 23 || mi < 0 || mi > 59 || se < 0 || se > 59 || ms < 0) return false;
        time = new DateTime(y, mo, d, h, mi, se, ms);
        return true;
    }
    static int Number(string s, int start, int count) {
        int n = 0;
        for (int i = start; i < start + count; i++) {
            if (!IsDigit(s[i])) return -1;
            n = n * 10 + s[i] - '0';
        }
        return n;
    }

    // ---- 読み込み（JTL の CSV・XML と結果ログで共通）
    static readonly Regex Spaces = new Regex(@"\s+", RegexOptions.CultureInvariant);
    static readonly Regex Numbers = new Regex("[0-9][0-9,.]*", RegexOptions.CultureInvariant);
    // 改行・連続する空白を 1 つの空白にして 1 行にする（max 文字を超える分は … で省略）
    public static string OneLine(string s, int max) {
        if (string.IsNullOrEmpty(s)) return "";
        bool plain = !char.IsWhiteSpace(s[0]) && !char.IsWhiteSpace(s[s.Length - 1]);
        for (int i = 1; plain && i < s.Length; i++)
            if (char.IsWhiteSpace(s[i]) && (s[i] != ' ' || s[i - 1] == ' ')) plain = false;
        string t = plain ? s : Spaces.Replace(s, " ").Trim();
        return max > 0 && t.Length > max ? t.Substring(0, max) + "…" : t;
    }

    static bool Has(string text, string pattern) {
        return Regex.IsMatch(text, pattern, RegexOptions.IgnoreCase | RegexOptions.CultureInvariant);
    }
    // エラーを分類する（HTTP 5xx / 4xx / 3xx・検証エラー・応答時間超過・タイムアウト・接続エラー・名前解決 / TLS・その他）
    public static string ErrorClass(string code, string message, string failure) {
        // 画面テストの検証（jmeter_scrn_tool の JMX）: セッション切れ検出・エラー文字列検出（Response Assertion の「含まない」）
        if (failure.Contains("セッション切れ")) return "ESES";
        int status;
        if (code.Length == 3 && int.TryParse(code, NumberStyles.None, Inv, out status)) {
            if (status < 400 && Has(failure, "expected not to (contain|match|equal)")) return "EERR";
            if (status >= 500) return "E5XX";
            if (status >= 400) return "E4XX";
            if (status >= 300 && failure.Length == 0) return "E3XX";
            if (Has(failure, "lasted too long")) return "EDUR";
            if (status >= 300) return "E3XX";
            return failure.Length != 0 ? "EASR" : "EOTH";
        }
        string all = code + " " + message + " " + failure;
        if (Has(all, "SocketTimeoutException|timed out|ConnectTimeout|TimeoutException")) return "ETMO";
        if (Has(all, "ConnectException|Connection refused|NoHttpResponseException|failed to respond|Connection reset|SocketException|Broken pipe|BindException|NoRouteToHost|ConnectionClosed|Connection closed")) return "ECON";
        if (Has(code + " " + message, "UnknownHostException|SSL|TLS|Certificate|handshake")) return "ENET";
        // 応答を受け取る前の例外（応答コード =「Non HTTP response code: 例外の名前」）は、検証の失敗メッセージがあっても
        // 応答内容の検証エラーではない
        if (code.StartsWith("Non HTTP response code", StringComparison.OrdinalIgnoreCase)) return "EOTH";
        if (Has(failure, "lasted too long")) return "EDUR";
        return failure.Length != 0 ? "EASR" : "EOTH";
    }

    // 種類ごとのエラー（分類 + 応答コード + メッセージ。数字は # に置き換えてまとめる）
    public sealed class ErrorGroup {
        public string Cls, Code, Msg, Fm;
        public long Count, First = long.MaxValue, Last = long.MinValue;
        public readonly Dictionary<int,long> ByLabel = new Dictionary<int,long>(), LFirst = new Dictionary<int,long>(), LLast = new Dictionary<int,long>();
        public ErrorGroup Select(int[] map) {
            var g = new ErrorGroup { Cls = Cls, Code = Code, Msg = Msg, Fm = Fm };
            foreach (var pair in ByLabel) {
                int label = map[pair.Key];
                if (label < 0) continue;
                g.ByLabel[label] = pair.Value;
                g.Count += pair.Value;
                g.LFirst[label] = LFirst[pair.Key];
                g.LLast[label] = LLast[pair.Key];
                g.First = Math.Min(g.First, LFirst[pair.Key]);
                g.Last = Math.Max(g.Last, LLast[pair.Key]);
            }
            return g.Count > 0 ? g : null;
        }
        // 件数の多いラベルの番号と件数（同じ件数なら、先に記録された順）
        public List<KeyValuePair<int,long>> TopLabels(int count) { return ByLabel.OrderByDescending(p => p.Value).Take(count).ToList(); }
    }
    public sealed class ErrorSample {
        public long Ts;
        public int Li, El;
        public string Code, Msg, Fm, Thread, Url, Cls;
        // 取り出したラベルの分だけの写し（map: 元のラベルの番号 → 新しい番号。対象外は -1）。対象外なら null
        public ErrorSample Select(int[] map) {
            if (map[Li] < 0) return null;
            var copy = (ErrorSample)MemberwiseClone();
            copy.Li = map[Li];
            return copy;
        }
    }
    public sealed class ErrorTable {
        // 同じ応答コード・メッセージのエラーは、分類と文字列の整形を 1 回だけ行う
        sealed class Kind { public ErrorGroup Group; public string Msg, Fm; }
        readonly Dictionary<string,ErrorGroup> groups;
        readonly List<ErrorSample> samples;
        readonly int limit;
        readonly Dictionary<string,Kind> kinds = new Dictionary<string,Kind>(StringComparer.Ordinal);
        public ErrorTable(Dictionary<string,ErrorGroup> groups, List<ErrorSample> samples, int limit) {
            this.groups = groups; this.samples = samples; this.limit = limit;
        }
        Kind Find(string code, string message, string failure) {
            string raw = code + '\u0001' + message + '\u0001' + failure;
            Kind kind;
            if (kinds.TryGetValue(raw, out kind)) return kind;
            string cls = ErrorClass(code, message, failure);
            kind = new Kind { Msg = OneLine(message, 200), Fm = OneLine(failure, 400) };
            string text = Numbers.Replace(kind.Fm.Length != 0 ? kind.Fm : kind.Msg, "#");
            if (text.Length > 120) text = text.Substring(0, 120);
            string key = cls + '\u0001' + code + '\u0001' + text;
            if (!groups.TryGetValue(key, out kind.Group))
                groups.Add(key, kind.Group = new ErrorGroup { Cls = cls, Code = code, Msg = kind.Msg, Fm = kind.Fm });
            if (kinds.Count >= 5000) kinds.Clear();
            kinds.Add(raw, kind);
            return kind;
        }
        public void Add(int label, long time, int elapsed, string code, string message, string failure, string thread, string url) {
            Kind kind = Find(code, message, failure);
            ErrorGroup g = kind.Group;
            g.Count++;
            g.First = Math.Min(g.First, time);
            g.Last = Math.Max(g.Last, time);
            long n;
            g.ByLabel.TryGetValue(label, out n);
            g.ByLabel[label] = n + 1;
            if (!g.LFirst.TryGetValue(label, out n) || time < n) g.LFirst[label] = time;
            if (!g.LLast.TryGetValue(label, out n) || time > n) g.LLast[label] = time;
            if (samples.Count < limit) samples.Add(new ErrorSample {
                Ts = time, Li = label, El = elapsed, Code = code, Msg = kind.Msg, Fm = kind.Fm, Thread = thread, Url = url, Cls = g.Cls });
        }
    }

    // 名前 → 番号の表。行の一部を文字列として切り出さずに引ける
    public sealed class NameTable {
        readonly List<string> names = new List<string>();
        readonly List<int> next = new List<int>();
        int[] buckets = new int[256];       // 番号 + 1（0 は空）
        public int Count { get { return names.Count; } }
        static int Hash(string s, int start, int end) {
            uint h = 2166136261;
            for (int i = start; i < end; i++) h = (h ^ s[i]) * 16777619;
            return (int)(h ^ (h >> 15));
        }
        public int Find(string s, int start, int end) {
            for (int i = buckets[Hash(s, start, end) & (buckets.Length - 1)] - 1; i >= 0; i = next[i]) {
                string name = names[i];
                if (name.Length == end - start && string.CompareOrdinal(name, 0, s, start, name.Length) == 0) return i;
            }
            return -1;
        }
        public int Add(string name) {
            if (names.Count == buckets.Length) {
                buckets = new int[buckets.Length * 2];
                for (int i = 0; i < names.Count; i++) Link(i, true);
            }
            names.Add(name);
            Link(names.Count - 1, false);
            return names.Count - 1;
        }
        void Link(int id, bool existing) {
            string name = names[id];
            int b = Hash(name, 0, name.Length) & (buckets.Length - 1);
            if (existing) next[id] = buckets[b] - 1; else next.Add(buckets[b] - 1);
            buckets[b] = id + 1;
        }
    }

    // ---- 集計データ（JTL・結果ログから作る共通の形式）
    // 列の有無。値のない列は 0 として平均・合計に含めず、レポートでも「-」と書く
    public sealed class Availability {
        public bool Latency, Connect, Threads, GrpThreads, Sent, Bytes, Url, Success = true;
    }
    // ラベル 1 種類の情報と、その全件の合計
    public sealed class LabelData {
        public string Name, Thread = "", Url = "";      // Thread・Url は、最初に記録された値
        public string Kind = "req";                     // tx = 画面操作 / req = リクエスト / sub = サブリクエスト
        public int Parent = -1;                         // サブリクエストの親のラベルの番号（種類ごとに分ける前の番号）
        public bool Tx, NonHttp;
        public int Min = int.MaxValue, Max;
        public long Count, Errors, Connections, First = long.MaxValue, Last;
        public double Sum, Bytes, Sent, Latency, Connect;
        public readonly Dictionary<string,long> Codes = new Dictionary<string,long>();
        // 同じ応答コードが続く間は、表を引かずに数える
        string runCode;
        long runCount;
        internal bool SameCode(string s, int start, int end) {
            return runCode != null && runCode.Length == end - start && string.CompareOrdinal(runCode, 0, s, start, runCode.Length) == 0;
        }
        internal void AddCode() { runCount++; }
        internal void AddCode(string code) {
            if (!string.Equals(code, runCode)) { Flush(); runCode = code; }
            runCount++;
        }
        internal void Flush() {
            if (runCount == 0) return;
            long n;
            Codes.TryGetValue(runCode, out n);
            Codes[runCode] = n + runCount;
            runCount = 0;
        }
    }
    public sealed class ThreadData {
        public string Name;
        public int Group, Max;      // スレッドグループの番号・同じグループで同時に動いた最大スレッド数
        public long Count;
    }
    public sealed class ThreadGroupData {
        public string Name;
        public int Max;
        public long Count;
    }
    // 1 件ごとの値（列ごとの配列。先頭の Count 件が有効）
    public sealed class Columns {
        public int Count;
        public long[] Ts, By, Sb;               // 開始時刻（エポックミリ秒）・受信バイト・送信バイト
        public int[] El, Li, Th, At, Lt, Cn;    // 応答時間・ラベルの番号・スレッドの番号（なければ -1）・同時スレッド数・Latency・Connect
        public bool[] Ok;
        public Columns(int capacity) {
            Ts = new long[capacity]; By = new long[capacity]; Sb = new long[capacity];
            El = new int[capacity]; Li = new int[capacity]; Th = new int[capacity];
            At = new int[capacity]; Lt = new int[capacity]; Cn = new int[capacity];
            Ok = new bool[capacity];
        }
        void Grow() {
            int size = Math.Max(1024, Count * 2);
            Array.Resize(ref Ts, size); Array.Resize(ref By, size); Array.Resize(ref Sb, size);
            Array.Resize(ref El, size); Array.Resize(ref Li, size); Array.Resize(ref Th, size);
            Array.Resize(ref At, size); Array.Resize(ref Lt, size); Array.Resize(ref Cn, size);
            Array.Resize(ref Ok, size);
        }
        public void EnsureCapacity(int capacity) {
            if (capacity <= Ts.Length) return;
            int size = Ts.Length == 0 ? 1024 : Ts.Length;
            while (size < capacity) size = size > int.MaxValue / 2 ? capacity : size * 2;
            Array.Resize(ref Ts, size); Array.Resize(ref By, size); Array.Resize(ref Sb, size);
            Array.Resize(ref El, size); Array.Resize(ref Li, size); Array.Resize(ref Th, size);
            Array.Resize(ref At, size); Array.Resize(ref Lt, size); Array.Resize(ref Cn, size);
            Array.Resize(ref Ok, size);
        }
        public void Add(long time, int elapsed, bool ok, int label, int thread, int all, long bytes, long sent, int latency, int connect) {
            if (Count == Ts.Length) Grow();
            int i = Count++;
            Ts[i] = time; El[i] = elapsed; Ok[i] = ok; Li[i] = label; Th[i] = thread; At[i] = all;
            By[i] = bytes; Sb[i] = sent; Lt[i] = latency; Cn[i] = connect;
        }
    }

    public sealed class SampleSet {
        public const int MaxErrorSamples = 200;
        public string Source = "", Format = "";
        public int Bad;                 // 読み込めない行の数
        public int Restored;            // 成功と記録されていたが、失敗したリクエストを含むため失敗とした画面操作の件数
        public bool XmlIncomplete, UsedResultLog;
        public double ApdexT = 500, ApdexF = 1500;
        public Availability Has = new Availability();
        public Columns Rows = new Columns(0);
        public readonly List<LabelData> Labels = new List<LabelData>();
        public readonly List<ThreadData> Threads = new List<ThreadData>();
        public readonly List<ThreadGroupData> Groups = new List<ThreadGroupData>();
        public readonly Dictionary<string,ErrorGroup> Errors = new Dictionary<string,ErrorGroup>(StringComparer.Ordinal);
        public readonly List<ErrorSample> ErrorSamples = new List<ErrorSample>();
        internal readonly NameTable LabelIds = new NameTable(), ThreadIds = new NameTable();
        int releasedCount;
        public int N { get { return Rows != null ? Rows.Count : releasedCount; } }
        public void Reserve(int capacity) { if (Rows != null && capacity > 0) Rows.EnsureCapacity(capacity); }
        public void ReleaseRows() { if (Rows != null) { releasedCount = Rows.Count; Rows = null; } }

        public int FindLabel(string name) { return LabelIds.Find(name, 0, name.Length); }
        internal int LabelId(string name) {
            int id = LabelIds.Find(name, 0, name.Length);
            if (id < 0) {
                id = LabelIds.Add(name);
                Labels.Add(new LabelData { Name = name });
            }
            return id;
        }
        internal int ThreadId(string name) {
            if (name.Length == 0) return -1;
            int id = ThreadIds.Find(name, 0, name.Length);
            if (id < 0) {
                id = ThreadIds.Add(name);
                Threads.Add(new ThreadData { Name = name });
            }
            return id;
        }
        // 検証済みの 1 件を追加する（応答コードは呼び出し元で数える）
        internal void Store(int li, int ti, long time, int elapsed, bool ok, int all, int group, long bytes, long sent, int latency, int connect) {
            LabelData l = Labels[li];
            l.Count++; l.Sum += elapsed; l.Bytes += bytes; l.Sent += sent;
            l.Latency += latency; l.Connect += connect;
            if (connect > 0) l.Connections++;
            if (!ok) l.Errors++;
            if (elapsed < l.Min) l.Min = elapsed;
            if (elapsed > l.Max) l.Max = elapsed;
            if (time < l.First) l.First = time;
            if (time + elapsed > l.Last) l.Last = time + elapsed;
            if (ti >= 0) {
                ThreadData t = Threads[ti];
                t.Count++;
                if (group > t.Max) t.Max = group;
            }
            Rows.Add(time, elapsed, ok, li, ti, all, bytes, sent, latency, connect);
        }

        // スレッド名「スレッドグループ名 1-1」→ スレッドグループ名（形が違うときは、スレッド名のまま）
        internal static string GroupName(string thread) {
            int p = thread.Length;
            while (p > 0 && IsDigit(thread[p - 1])) p--;
            if (p == thread.Length || p == 0 || thread[p - 1] != '-') return thread;
            int q = p - 1;
            while (q > 0 && IsDigit(thread[q - 1])) q--;
            return q == p - 1 || q == 0 || thread[q - 1] != ' ' ? thread : thread.Substring(0, q - 1);
        }
        // 読み込みの後に 1 回だけ呼ぶ: 応答コードの件数・ラベルの種類・スレッドグループを確定する。
        // サブリクエスト（リダイレクトの各段・埋め込みリソース）は、親のラベルに -0・-1 … が付いたラベル
        public void Complete() {
            foreach (LabelData l in Labels) { l.Flush(); l.Kind = l.Tx ? "tx" : "req"; }
            foreach (LabelData l in Labels) {
                int p = l.Name.Length;
                while (p > 0 && IsDigit(l.Name[p - 1])) p--;
                if (l.Tx || p == l.Name.Length || p < 2 || l.Name[p - 1] != '-') continue;
                int parent = LabelIds.Find(l.Name, 0, p - 1);
                if (parent >= 0 && !Labels[parent].Tx) { l.Kind = "sub"; l.Parent = parent; }
            }
            var index = new Dictionary<string,int>(StringComparer.Ordinal);
            foreach (ThreadData t in Threads) {
                string name = GroupName(t.Name);
                if (!index.TryGetValue(name, out t.Group)) {
                    index.Add(name, t.Group = Groups.Count);
                    Groups.Add(new ThreadGroupData { Name = name });
                }
                ThreadGroupData g = Groups[t.Group];
                g.Count += t.Count;
                g.Max = Math.Max(g.Max, t.Max);
            }
        }
        // 種類ごとに分ける（0 = 画面操作 / 1 = リクエスト / 2 = サブリクエスト）。ラベルの番号は、それぞれで振り直す
        public SampleSet[] Split() {
            var sets = new SampleSet[3];
            var maps = new int[3][];
            var sizes = new long[3];
            for (int k = 0; k < 3; k++) {
                sets[k] = new SampleSet { Source = Source, Format = Format, Bad = Bad, Restored = Restored, XmlIncomplete = XmlIncomplete,
                    UsedResultLog = UsedResultLog, ApdexT = ApdexT, ApdexF = ApdexF, Has = Has };
                sets[k].Threads.AddRange(Threads);
                foreach (ThreadGroupData g in Groups) sets[k].Groups.Add(new ThreadGroupData { Name = g.Name, Max = g.Max });
                maps[k] = new int[Labels.Count];
            }
            var kindOf = new int[Labels.Count];
            for (int i = 0; i < Labels.Count; i++) {
                LabelData l = Labels[i];
                int kind = kindOf[i] = l.Kind == "tx" ? 0 : l.Kind == "req" ? 1 : 2;
                for (int k = 0; k < 3; k++) maps[k][i] = k == kind ? sets[k].Labels.Count : -1;
                sets[kind].Labels.Add(l);
                sizes[kind] += l.Count;
            }
            for (int k = 0; k < 3; k++) sets[k].Rows = new Columns((int)sizes[k]);
            Columns r = Rows;
            for (int i = 0; i < r.Count; i++) {
                int label = r.Li[i], kind = kindOf[label], thread = r.Th[i];
                sets[kind].Rows.Add(r.Ts[i], r.El[i], r.Ok[i], maps[kind][label], thread, r.At[i], r.By[i], r.Sb[i], r.Lt[i], r.Cn[i]);
                if (thread >= 0) sets[kind].Groups[Threads[thread].Group].Count++;
            }
            for (int k = 0; k < 3; k++) {
                foreach (var pair in Errors) {
                    ErrorGroup g = pair.Value.Select(maps[k]);
                    if (g != null) sets[k].Errors.Add(pair.Key, g);
                }
                foreach (ErrorSample s in ErrorSamples) {
                    ErrorSample copy = s.Select(maps[k]);
                    if (copy != null) sets[k].ErrorSamples.Add(copy);
                }
            }
            return sets;
        }

        // ---- エラー・応答コードの集計（同じ件数のものは、先に記録された順）
        public List<ErrorGroup> ErrorsByCount() { return Errors.Values.OrderByDescending(g => g.Count).ToList(); }
        public List<ErrorSample> FirstErrorSamples(int max) { return ErrorSamples.OrderBy(s => s.Ts).Take(max).ToList(); }
        public List<string> TopCodes(int max) {
            var codes = new Dictionary<string,long>();
            foreach (LabelData l in Labels) foreach (var pair in l.Codes) {
                long n;
                codes.TryGetValue(pair.Key, out n);
                codes[pair.Key] = n + pair.Value;
            }
            return codes.OrderByDescending(p => p.Value).Take(max).Select(p => p.Key).ToList();
        }
        // ラベルの番号 → 分類ごとのエラー件数
        public Dictionary<int,Dictionary<string,long>> ErrorsByClass() {
            var result = new Dictionary<int,Dictionary<string,long>>();
            foreach (ErrorGroup g in Errors.Values) foreach (var pair in g.ByLabel) {
                Dictionary<string,long> classes;
                if (!result.TryGetValue(pair.Key, out classes)) result.Add(pair.Key, classes = new Dictionary<string,long>());
                long n;
                classes.TryGetValue(g.Cls, out n);
                classes[g.Cls] = n + pair.Value;
            }
            return result;
        }
        // ラベルごと（byScreen のときは画面操作の番号 S01 ごと）の、最も件数の多いエラーの種類
        public Dictionary<string,ErrorGroup> TopErrors(bool byScreen) {
            var result = new Dictionary<string,ErrorGroup>(StringComparer.Ordinal);
            var most = new Dictionary<string,long>(StringComparer.Ordinal);
            foreach (ErrorGroup g in Errors.Values) {
                var counts = new Dictionary<string,long>(StringComparer.Ordinal);
                foreach (var pair in g.ByLabel) {
                    string name = Labels[pair.Key].Name, key = byScreen ? ScreenId(name) : name;
                    if (byScreen && key.Length == 0) continue;
                    long n;
                    counts.TryGetValue(key, out n);
                    counts[key] = n + pair.Value;
                }
                foreach (var pair in counts) {
                    long n;
                    most.TryGetValue(pair.Key, out n);
                    if (pair.Value > n) { most[pair.Key] = pair.Value; result[pair.Key] = g; }
                }
            }
            return result;
        }
    }
    // 画面操作の番号（ラベル S01_… も、そのリクエスト S01-1_… も S01）。番号のないラベルは ""
    public static string ScreenId(string label) {
        if (label.Length == 0 || label[0] != 'S') return "";
        int end = DigitsEnd(label, 1), i = end;
        if (end == 1 || end == label.Length) return "";
        if (label[i] == '-') {
            i = DigitsEnd(label, end + 1);
            if (i == end + 1 || i == label.Length) return "";
        }
        return label[i] == '_' ? label.Substring(0, end) : "";
    }

    // エラーの詳細（error_detail.xml・結果ログの 1 件）
    public sealed class SampleDetail {
        public long Ts;
        public int El;
        public bool Ok;
        public string Label, Code, Msg, Thread, Url, Method, Query, ReqHeader, Sampler, Request, Response, RespHeader, Assertions;
    }

    // ---- 読み込み。集計しない場合（エラーの詳細・件数の照合だけに使う場合）は、target に null を渡す
    public sealed class SampleReader {
        readonly SampleSet set;
        readonly ErrorTable errors;
        // CSV の列の番号（無い列は -1）
        public int Timestamp = -1, Elapsed = -1, Label = -1, Code = -1, Message = -1, Thread = -1, Success = -1, Failure = -1, Bytes = -1, Sent = -1,
                   GroupThreads = -1, AllThreads = -1, Url = -1, Latency = -1, Connect = -1;
        public string[] Pending;        // 見出しのない CSV の 1 行目
        public int Count;               // XML のサンプルの件数
        public bool Truncated;          // XML が途中で終わっている
        public long Total, Ng, TxTotal, TxNg, BadLines;     // 結果ログの件数
        public readonly List<SampleDetail> Details = new List<SampleDetail>();
        const string TransactionMessage = "Number of samples in transaction", FailingMessage = "number of failing samples : ";
        static readonly long MaxTime = DateTimeOffset.MaxValue.AddDays(-1).ToUnixTimeMilliseconds();

        public SampleReader(SampleSet target) {
            set = target;
            if (target != null) errors = new ErrorTable(target.Errors, target.ErrorSamples, SampleSet.MaxErrorSamples);
        }

        static string Field(string[] fields, int i) {
            return i >= 0 && i < fields.Length ? fields[i] : "";
        }
        static bool Number(string s, out int n) {
            return int.TryParse(s, NumberStyles.Integer, Inv, out n) && n >= 0;
        }
        static bool Size(string s, out long n) {
            return long.TryParse(s, NumberStyles.Integer, Inv, out n) && n >= 0;
        }
        static bool Number(string[] fields, int i, out int n) {
            n = 0;
            return i < 0 || Number(fields[i], out n);
        }
        static bool Size(string[] fields, int i, out long n) {
            n = 0;
            return i < 0 || Size(fields[i], out n);
        }
        static bool IsTransaction(string message) { return message.StartsWith(TransactionMessage, StringComparison.Ordinal); }
        // 画面操作の応答メッセージにある、失敗したリクエストの件数が 1 以上か。
        // 途中で次の反復へ移ると、JMeter（Transaction Controller）は最後のリクエストの成否だけを success に書くため、件数でも判断する。
        static bool HasFailing(string message) {
            if (!IsTransaction(message)) return false;
            int p = message.IndexOf(FailingMessage, StringComparison.Ordinal);
            if (p < 0) return false;
            p += FailingMessage.Length;
            return p < message.Length && message[p] >= '1' && message[p] <= '9';
        }
        static bool IsSuccessCode(string code) {
            return code.Length == 3 && (code[0] == '2' || code[0] == '3') && IsDigit(code[1]) && IsDigit(code[2]);
        }
        static bool HasValue(string url) {
            return !string.IsNullOrWhiteSpace(url) && !string.Equals(url, "null", StringComparison.OrdinalIgnoreCase);
        }

        // ---- CSV
        bool Add(string[] f) {
            long time, bytes, sent;
            int elapsed, all, group, latency, connect;
            if (f == null || f.Length < minCols || !TryTimestamp(f[Timestamp], out time)
                || !Number(f, Elapsed, out elapsed) || time > MaxTime - elapsed
                || !Size(f, Bytes, out bytes) || !Size(f, Sent, out sent)
                || !Number(f, AllThreads, out all) || !Number(f, GroupThreads, out group)
                || !Number(f, Latency, out latency) || !Number(f, Connect, out connect)) return false;
            string code = Field(f, Code);
            bool ok;
            if (Success >= 0) {
                ok = string.Equals(f[Success], "true", StringComparison.OrdinalIgnoreCase);
                if (!ok && !string.Equals(f[Success], "false", StringComparison.OrdinalIgnoreCase)) return false;
            } else ok = IsSuccessCode(code);
            string thread = Field(f, Thread), url = Field(f, Url), message = Field(f, Message);
            if (ok && HasFailing(message)) { ok = false; set.Restored++; }
            int li = set.LabelId(f[Label]);
            LabelData l = set.Labels[li];
            if (l.Count == 0) l.Thread = thread;
            if (l.Url.Length == 0 && HasValue(url)) l.Url = url;
            if (IsTransaction(message)) l.Tx = true;
            l.AddCode(code);
            set.Store(li, set.ThreadId(thread), time, elapsed, ok, all, group, bytes, sent, latency, connect);
            if (!ok) errors.Add(li, time, elapsed, code, message, Field(f, Failure), thread, url);
            return true;
        }

        // 行の一部 → 0 以上の整数（数字だけでない・空・18 桁を超える場合は -1）
        static long Digits(string s, int start, int end) {
            if (start >= end || end - start > 18) return -1;
            long n = 0;
            for (int i = start; i < end; i++) {
                int d = s[i] - '0';
                if (d < 0 || d > 9) return -1;
                n = n * 10 + d;
            }
            return n;
        }
        int[] starts, ends;     // 列ごとの位置（調べていない列・無い列は 0 文字）
        int minCols;            // 1 行に必要な列の数（これより短い行は、途中で書き込みが止まった行とみなす）
        bool Take(string line, int column, long max, out long n) {
            n = 0;
            if (column < 0) return true;
            n = Digits(line, starts[column], ends[column]);
            return n >= 0 && n <= max;
        }
        // 成功した行（大半の行）を、列ごとの文字列を作らずに読む。初めてのラベル・スレッド、失敗した行、
        // 通常と違う書き方の値があるときは、何も変えずに false を返し、1 列ずつ文字列にする Add に任せる。
        bool AddPlain(string line, char delimiter) {
            int count = 0, start = 0;
            while (count < starts.Length && start <= line.Length) {
                int end, next;
                if (start < line.Length && line[start] == '"') {
                    // 値の中に引用符・改行がない、単純な引用符付きの列（Transaction Controller のメッセージなど）
                    end = line.IndexOf('"', ++start);
                    if (end < 0 || (end + 1 < line.Length && line[end + 1] != delimiter)) return false;
                    next = end + 2;
                } else {
                    end = line.IndexOf(delimiter, start);
                    if (end < 0) end = line.Length;
                    next = end + 1;
                }
                starts[count] = start;
                ends[count++] = end;
                start = next;
            }
            // 残りの列（sample_variables など）に引用符があれば、次の行へ続くことがある
            if (count < minCols || (start < line.Length && line.IndexOf('"', start) >= 0)) return false;
            for (int i = count; i < starts.Length; i++) starts[i] = ends[i] = 0;
            if (ends[Success] - starts[Success] != 4 || string.Compare(line, starts[Success], "true", 0, 4, StringComparison.OrdinalIgnoreCase) != 0) return false;
            long time, elapsed, bytes, sent, all, group, latency, connect;
            if (!Take(line, Timestamp, long.MaxValue, out time) || !Take(line, Elapsed, int.MaxValue, out elapsed) || time > MaxTime - elapsed
                || !Take(line, Bytes, long.MaxValue, out bytes) || !Take(line, Sent, long.MaxValue, out sent)
                || !Take(line, AllThreads, int.MaxValue, out all) || !Take(line, GroupThreads, int.MaxValue, out group)
                || !Take(line, Latency, int.MaxValue, out latency) || !Take(line, Connect, int.MaxValue, out connect)) return false;
            int li = set.LabelIds.Find(line, starts[Label], ends[Label]);
            if (li < 0) return false;
            LabelData l = set.Labels[li];
            if (l.Count == 0 || (l.Url.Length == 0 && Url >= 0 && starts[Url] < ends[Url]
                && !(ends[Url] - starts[Url] == 4 && string.Compare(line, starts[Url], "null", 0, 4, StringComparison.OrdinalIgnoreCase) == 0))) return false;
            if (!l.Tx && Message >= 0 && ends[Message] - starts[Message] >= TransactionMessage.Length
                && string.CompareOrdinal(line, starts[Message], TransactionMessage, 0, TransactionMessage.Length) == 0) return false;
            // 画面操作は、失敗したリクエストが 0 件（メッセージの末尾が「 0」）のときだけ、ここで成功とする
            if (l.Tx && Message >= 0 && !(ends[Message] - starts[Message] > 2 && line[ends[Message] - 1] == '0' && line[ends[Message] - 2] == ' ')) return false;
            int ti = -1;
            if (Thread >= 0 && starts[Thread] < ends[Thread]) {
                ti = set.ThreadIds.Find(line, starts[Thread], ends[Thread]);
                if (ti < 0) return false;
            }
            int from = Code >= 0 ? starts[Code] : 0, to = Code >= 0 ? ends[Code] : 0;
            if (l.SameCode(line, from, to)) l.AddCode();
            else l.AddCode(line.Substring(from, to - from));
            set.Store(li, ti, time, (int)elapsed, true, (int)all, (int)group, bytes, sent, (int)latency, (int)connect);
            return true;
        }
        // 最大 limit 件を読む。続きがあれば true
        public bool ReadBatch(TextReader reader, char delimiter, int limit) {
            if (starts == null) {
                minCols = new[] { Timestamp, Elapsed, Label, Code, Success, Bytes, Sent, GroupThreads, AllThreads, Latency, Connect }.Max() + 1;
                int columns = Math.Max(minCols, new[] { Message, Thread, Url }.Max() + 1);
                starts = new int[columns]; ends = new int[columns];
            }
            // success 列のない行は、1 列ずつ文字列にして読む
            bool plain = Success >= 0;
            int end = set.N + limit;
            while (set.N < end) {
                string[] fields = Pending;
                Pending = null;
                if (fields == null) {
                    string line = reader.ReadLine();
                    if (line == null) return false;
                    if (line.Length == 0) continue;
                    if (plain && AddPlain(line, delimiter)) continue;
                    fields = ReadRecord(line, delimiter, reader);
                }
                if (!Add(fields)) set.Bad++;
            }
            return true;
        }
        // CSV を読み終えたときに、列の有無を記録する。URL の列がある場合、URL のない種類は「HTTP 以外」とする
        public void EndCsv() {
            Availability has = set.Has;
            has.Url = Url >= 0; has.Success = Success >= 0;
            if (Url >= 0) foreach (LabelData l in set.Labels) l.NonHttp = l.Url.Length == 0;
            if (set.N == 0) return;
            has.Latency = Latency >= 0; has.Connect = Connect >= 0; has.Threads = AllThreads >= 0;
            has.GrpThreads = GroupThreads >= 0; has.Sent = Sent >= 0; has.Bytes = Bytes >= 0;
        }

        // XML・結果ログの 1 件を追加する
        void Add(long time, int elapsed, string label, bool ok, string code, string message, string failure, string thread,
                int group, int all, long bytes, long sent, int latency, int connect, string url, bool nonHttp) {
            int li = set.LabelId(label);
            LabelData l = set.Labels[li];
            if (l.Count == 0) {
                l.Thread = thread;
                l.NonHttp = nonHttp;
            }
            if (IsTransaction(message)) l.Tx = true;
            // 最初のサンプルで URL が空だったラベルは、後のサンプルの URL で埋める（既にある URL は上書きしない）
            if (l.Url.Length == 0) l.Url = url;
            l.AddCode(code);
            set.Store(li, set.ThreadId(thread), time, elapsed, ok, all, group, bytes, sent, latency, connect);
            if (!ok) errors.Add(li, time, elapsed, code, message, failure, thread, url);
        }

        // ---- XML（XML 形式の JTL・error_detail.xml）
        static string Attribute(XmlReader x, string name) { return x.GetAttribute(name) ?? ""; }
        static bool OptionalNumber(string s, out int n) { n = 0; return s == null || Number(s, out n); }
        static bool OptionalSize(string s, out long n) { n = 0; return s == null || Size(s, out n); }
        // 要素の文字列を読み、終了タグの次へ進む
        static string ReadText(XmlReader x) {
            if (x.IsEmptyElement) { x.Read(); return ""; }
            int depth = x.Depth;
            string first = null;
            StringBuilder parts = null;
            x.Read();
            while (x.Depth > depth) {
                if (x.NodeType == XmlNodeType.Text || x.NodeType == XmlNodeType.CDATA || x.NodeType == XmlNodeType.SignificantWhitespace) {
                    if (first == null) first = x.Value;
                    else { if (parts == null) parts = new StringBuilder(first); parts.Append(x.Value); }
                }
                x.Read();
            }
            x.Read();
            return parts != null ? parts.ToString() : first ?? "";
        }
        static string ReadAssertion(XmlReader x) {
            if (x.IsEmptyElement) { x.Read(); return null; }
            int depth = x.Depth;
            string name = null, message = null, failure = null, error = null;
            x.Read();
            while (x.Depth > depth) {
                if (x.NodeType != XmlNodeType.Element) { x.Read(); continue; }
                string tag = x.LocalName, text = ReadText(x);
                if (tag == "name") name = name ?? text;
                else if (tag == "failureMessage") message = message ?? text;
                else if (tag == "failure") failure = failure ?? text;
                else if (tag == "error") error = error ?? text;
            }
            x.Read();
            if (!string.Equals(failure, "true", StringComparison.OrdinalIgnoreCase)
                && !string.Equals(error, "true", StringComparison.OrdinalIgnoreCase)) return null;
            return OneLine(name + ": " + message, 400);
        }
        // サンプルの終了タグまで読む（空の要素ならその位置のまま）。必要な子要素だけを文字列にし、入れ子のサンプル・本文は読み飛ばす。
        // 終了タグを確認してから集計するため、次の要素の破損はこの 1 件に影響しない。
        static void ReadSample(XmlReader x, SampleDetail d, bool url, bool failures, bool all) {
            if (x.IsEmptyElement) return;
            int depth = x.Depth;
            List<string> messages = null;
            x.Read();
            while (x.Depth > depth) {
                if (x.NodeType != XmlNodeType.Element) { x.Read(); continue; }
                string tag = x.LocalName;
                if (url && d.Url == null && tag == "java.net.URL") d.Url = ReadText(x);
                else if (failures && tag == "assertionResult") {
                    string message = ReadAssertion(x);
                    if (message != null) { if (messages == null) messages = new List<string>(); messages.Add(message); }
                } else if (!all) x.Skip();
                else if (tag == "method" && d.Method == null) d.Method = ReadText(x);
                else if (tag == "queryString" && d.Query == null) d.Query = OneLine(ReadText(x), 600);
                else if (tag == "requestHeader" && d.ReqHeader == null) d.ReqHeader = OneLine(ReadText(x), 600);
                else if (tag == "samplerData" && d.Sampler == null) d.Sampler = OneLine(ReadText(x), 600);
                else if (tag == "responseData" && d.Response == null) d.Response = OneLine(ReadText(x), 600);
                else if (tag == "responseHeader" && d.RespHeader == null) d.RespHeader = OneLine(ReadText(x), 300);
                else x.Skip();
            }
            d.Assertions = messages != null ? string.Join(" / ", messages) : "";
        }
        static void ReadSampleLight(XmlReader x, bool needUrl, bool needFailures, out string urlOut, out string assertOut) {
            urlOut = ""; assertOut = "";
            if (x.IsEmptyElement) return;
            int depth = x.Depth;
            string foundUrl = null;
            List<string> messages = null;
            x.Read();
            while (x.Depth > depth) {
                if (x.NodeType != XmlNodeType.Element) { x.Read(); continue; }
                string tag = x.LocalName;
                if (needUrl && foundUrl == null && tag == "java.net.URL") foundUrl = ReadText(x);
                else if (needFailures && tag == "assertionResult") {
                    string message = ReadAssertion(x);
                    if (message != null) { if (messages == null) messages = new List<string>(); messages.Add(message); }
                } else x.Skip();
            }
            if (foundUrl != null) urlOut = foundUrl;
            if (messages != null) assertOut = string.Join(" / ", messages);
        }
        // 集計しない場合は、件数と詳細（先頭の maxDetail 件。原因の情報を持たない画面操作の行は除く）だけを読む
        public void ReadXml(string path, int maxDetail) {
            bool collect = set != null, hasUrl = false, hasSuccess = true, hasLatency = false, hasConnect = false, hasAll = false, hasGroup = false, hasSent = false, hasBytes = false;
            var settings = new XmlReaderSettings { DtdProcessing = DtdProcessing.Prohibit, CheckCharacters = false, IgnoreWhitespace = true };
            using (XmlReader x = XmlReader.Create(path, settings)) {
                try {
                    bool more = x.Read();
                    while (more) {
                        if (x.NodeType != XmlNodeType.Element || x.Depth != 1 || (x.LocalName != "httpSample" && x.LocalName != "sample")) {
                            more = x.Read();
                            continue;
                        }
                        if (!collect && Details.Count >= maxDetail) {
                            x.Skip();
                            Count++;
                            more = !x.EOF;
                            continue;
                        }
                        bool nonHttp = x.LocalName != "httpSample";
                        string s = x.GetAttribute("s"), code = Attribute(x, "rc"), message = Attribute(x, "rm");
                        long time, bytes = 0, sent = 0;
                        int elapsed, latency = 0, connect = 0, group = 0, all = 0;
                        string lt = x.GetAttribute("lt"), ct = x.GetAttribute("ct"), by = x.GetAttribute("by"), sby = x.GetAttribute("sby"),
                               ng = x.GetAttribute("ng"), na = x.GetAttribute("na");
                        if (!TryTimestamp(Attribute(x, "ts"), out time)) time = -1;
                        bool hasElapsed = int.TryParse(Attribute(x, "t"), NumberStyles.Integer, Inv, out elapsed);
                        bool ok = string.Equals(s, "true", StringComparison.OrdinalIgnoreCase);
                        if (collect) {
                            // 属性の省略は認める。値がある場合の条件は CSV の数値列とそろえる。
                            if (!hasElapsed || time < 0 || elapsed < 0 || time > MaxTime - elapsed
                                || (s != null && !ok && !string.Equals(s, "false", StringComparison.OrdinalIgnoreCase))
                                || !OptionalSize(by, out bytes) || !OptionalSize(sby, out sent) || !OptionalNumber(lt, out latency)
                                || !OptionalNumber(ct, out connect) || !OptionalNumber(ng, out group) || !OptionalNumber(na, out all)) {
                                set.Bad++;
                                x.Skip();
                                more = !x.EOF;
                                continue;
                            }
                            if (s == null) ok = IsSuccessCode(code);
                            if (ok && HasFailing(message)) { ok = false; set.Restored++; }
                        }
                        string label = Attribute(x, "lb"), thread = Attribute(x, "tn");
                        bool detail = Details.Count < maxDetail && !IsTransaction(message), failures = detail || (collect && !ok);
                        bool url = failures;
                        if (collect && !url) {
                            int id = set.FindLabel(label);
                            url = id < 0 || set.Labels[id].Url.Length == 0;
                        }
                        string urlVal, assertVal;
                        if (detail) {
                            var d = new SampleDetail { Ts = time, El = elapsed, Ok = ok, Label = label, Code = code, Msg = message, Thread = thread };
                            ReadSample(x, d, url, failures, true);
                            d.Url = d.Url ?? ""; d.Assertions = d.Assertions ?? "";
                            d.Method = d.Method ?? ""; d.Query = d.Query ?? ""; d.ReqHeader = d.ReqHeader ?? "";
                            d.Sampler = d.Sampler ?? ""; d.Response = d.Response ?? ""; d.RespHeader = d.RespHeader ?? "";
                            Details.Add(d);
                            urlVal = d.Url; assertVal = d.Assertions;
                        } else if (url || failures) {
                            ReadSampleLight(x, url, failures, out urlVal, out assertVal);
                        } else {
                            urlVal = ""; assertVal = "";
                            if (!x.IsEmptyElement) {
                                x.Skip();
                                Count++;
                                if (collect) {
                                    hasLatency |= lt != null; hasConnect |= ct != null; hasBytes |= by != null; hasSent |= sby != null;
                                    hasGroup |= ng != null; hasAll |= na != null; hasSuccess &= s != null;
                                    Add(time, elapsed, label, ok, code, message, "", thread, group, all, bytes, sent, latency, connect, "", nonHttp);
                                }
                                more = !x.EOF;
                                continue;
                            }
                        }
                        Count++;
                        if (collect) {
                            string target = string.Equals(urlVal, "null", StringComparison.OrdinalIgnoreCase) ? "" : urlVal;
                            hasUrl |= target.Length != 0;
                            hasLatency |= lt != null; hasConnect |= ct != null; hasBytes |= by != null; hasSent |= sby != null;
                            hasGroup |= ng != null; hasAll |= na != null; hasSuccess &= s != null;
                            Add(time, elapsed, label, ok, code, message, assertVal, thread, group, all, bytes, sent, latency, connect, target, nonHttp);
                        }
                        more = x.Read();
                    }
                } catch (XmlException) {
                    // 強制終了などで </testResults> がない場合は、読めたところまでを使う
                    Truncated = true;
                }
            }
            if (!collect) return;
            set.XmlIncomplete = Truncated;
            set.Has.Success = hasSuccess; set.Has.Url = hasUrl;
            if (set.N == 0) return;
            set.Has.Latency = hasLatency; set.Has.Connect = hasConnect; set.Has.Threads = hasAll;
            set.Has.GrpThreads = hasGroup; set.Has.Sent = hasSent; set.Has.Bytes = hasBytes;
        }

        // ---- 結果ログ（scrn_result.log。列: 日時・種別・結果・ステータス・応答時間ms・受信バイト・ラベル・リクエスト・スレッド・メッセージ）
        sealed class LogRow {
            public string[] Fields;
            public long Time, Bytes;
            public int Elapsed;
            public bool IsTx, Ok;
            public string Request = "", Response = "";
        }
        readonly int[] tabs = new int[10];
        // 集計しない場合は、種別ごとの件数と、失敗したリクエストの詳細（先頭の maxDetail 件）だけを読む。行の条件は、どちらも同じにする
        public void ReadLog(TextReader reader, int maxDetail) {
            LogRow row = null;
            string line;
            while ((line = reader.ReadLine()) != null) {
                if (line.Length == 0 || line.StartsWith("# ", StringComparison.Ordinal)) continue;
                if (line[0] == ' ' && (line.StartsWith("    >> ", StringComparison.Ordinal) || line.StartsWith("    << ", StringComparison.Ordinal))) {
                    // 失敗したリクエストの、送信した内容（>>）と応答（<<）
                    int pos = row != null && !row.Ok && !row.IsTx ? line.IndexOf(": ", StringComparison.Ordinal) : -1;
                    if (pos >= 0) {
                        string text = line.Substring(pos + 2).Replace("\\n", " ");
                        if (line[4] == '>') row.Request = text; else row.Response = text;
                    }
                    continue;
                }
                if (row != null) { AddLogRow(row, maxDetail); row = null; }
                if (line.StartsWith("日時\t種別\t結果\t", StringComparison.Ordinal)) continue;
                int count = 0;
                for (int i = line.IndexOf('\t'); i >= 0 && count < tabs.Length; i = line.IndexOf('\t', i + 1)) tabs[count++] = i;
                DateTime time = DateTime.MinValue;
                long elapsed = -1, bytes = -1;
                bool tx = false, ok = false;
                bool valid = count >= 8 && tabs[0] == 23 && TryLineTime(line, '.', out time) && time.Year > 1970 && time.Year < 9999;
                if (valid) {
                    tx = Same(line, 1, "画面操作");
                    ok = Same(line, 2, "OK");
                    elapsed = Digits(line, tabs[3] + 1, tabs[4]);
                    bytes = Digits(line, tabs[4] + 1, tabs[5]);
                    valid = (tx || Same(line, 1, "リクエスト")) && (ok || Same(line, 2, "NG")) && elapsed >= 0 && elapsed <= int.MaxValue && bytes >= 0;
                }
                if (!valid) { BadLines++; continue; }
                long epochMs;
                try { epochMs = new DateTimeOffset(time).ToUnixTimeMilliseconds(); }
                catch (ArgumentException) { BadLines++; continue; }
                if (tx && ok && count > 8 && HasFailing(line.Substring(tabs[8] + 1))) { ok = false; if (set != null) set.Restored++; }
                if (tx) { TxTotal++; if (!ok) TxNg++; }
                else { Total++; if (!ok) Ng++; }
                if (set != null || (!tx && !ok && Ng <= maxDetail)) {
                    row = new LogRow { Fields = line.Split('\t'), Time = epochMs, Bytes = bytes, Elapsed = (int)elapsed, IsTx = tx, Ok = ok };
                }
            }
            if (row != null) AddLogRow(row, maxDetail);
            if (set == null) return;
            set.Bad += (int)BadLines;
            set.UsedResultLog = true;
            set.Has.Url = true;
            set.Has.Bytes = set.N > 0;
        }
        bool Same(string line, int field, string value) {
            int start = tabs[field - 1] + 1;
            return tabs[field] - start == value.Length && string.CompareOrdinal(line, start, value, 0, value.Length) == 0;
        }
        void AddLogRow(LogRow row, int maxDetail) {
            string[] f = row.Fields;
            string message = f.Length > 9 ? (f.Length == 10 ? f[9] : string.Join("\t", f, 9, f.Length - 9)) : "", request = f[7];
            int p = request.IndexOf(' ');
            string url = p >= 0 ? request.Substring(p + 1) : "";
            // メッセージ = 応答メッセージ / 検証名: 検証メッセージ / …
            string failure = "", response = message;
            p = message.IndexOf(" / ", StringComparison.Ordinal);
            if (p >= 0) {
                response = message.Substring(0, p);
                if (!row.Ok) failure = message.Substring(p + 3);
            }
            if (!row.Ok && !row.IsTx && Details.Count < maxDetail) Details.Add(new SampleDetail {
                Ts = row.Time, El = row.Elapsed, Label = f[6], Code = f[3], Msg = message, Thread = f[8], Url = url, Method = "", Query = "", ReqHeader = "",
                Sampler = OneLine(row.Request, 600), Request = request, Response = OneLine(row.Response, 600), RespHeader = "", Assertions = OneLine(failure, 400) });
            if (set == null) return;
            Add(row.Time, row.Elapsed, f[6], row.Ok, f[3], response, failure, f[8], 0, 0, row.Bytes, 0, 0, 0, url,
                row.IsTx || url.Length == 0 || string.Equals(url, "null", StringComparison.OrdinalIgnoreCase));
            set.Labels[set.FindLabel(f[6])].Tx = row.IsTx;
        }
    }

    // ラベルの名前順。数字の続く部分は数値の大小で比べる（S01-2_ は S01-10_ より前、S99_ は S100_ より前）
    public static int CompareLabels(string a, string b) {
        int i = 0, j = 0;
        while (i < a.Length && j < b.Length) {
            if (IsDigit(a[i]) && IsDigit(b[j])) {
                int a1 = DigitsEnd(a, i), b1 = DigitsEnd(b, j);
                while (i < a1 - 1 && a[i] == '0') i++;
                while (j < b1 - 1 && b[j] == '0') j++;
                int d = a1 - i != b1 - j ? (a1 - i) - (b1 - j) : string.CompareOrdinal(a, i, b, j, a1 - i);
                if (d != 0) return d;
                i = a1; j = b1;
            } else {
                if (a[i] != b[j]) return a[i] - b[j];
                i++; j++;
            }
        }
        int rest = (a.Length - i) - (b.Length - j);
        return rest != 0 ? rest : string.CompareOrdinal(a, b);
    }
    static bool IsDigit(char c) { return c >= '0' && c <= '9'; }
    static int DigitsEnd(string s, int i) {
        while (i < s.Length && IsDigit(s[i])) i++;
        return i;
    }

    // ---- jmeter.log
    public sealed class LogLine {
        public DateTime Time;
        public string Level, Logger, Message;
    }
    // 同じ内容（数字の違いは無視）の WARN / ERROR / FATAL
    public sealed class LogGroup {
        public string Level, Logger, Message, Msg, Detail = "", Sev, Advice;
        public int Order;       // 種類が最初に出た順
        public long Count;
        public DateTime First, Last;
    }
    public sealed class LogSummary {
        public DateTime Time;
        public string Kind;
        public long N, Err;
        public int Sec;
        public double Tps, Avg, Min, Max, ErrPct;
        public int? Active, Started, Finished;
    }
    // 件数の多い行（WARN / ERROR・summariser）は読みながらまとめ、実行環境・開始と終了・停止の行だけを Read の戻り値で渡す。
    public sealed class JMeterLog {
        public long Lines;
        public DateTime? First, Last;
        public readonly Dictionary<string,long> Levels = new Dictionary<string,long>();
        public readonly List<LogGroup> Groups = new List<LogGroup>();
        public readonly List<LogSummary> Summaries = new List<LogSummary>();
        public LogSummary Total;
        public readonly List<string> Fatal = new List<string>();
        const string OutOfMemory = "OutOfMemoryError（JMeter のメモリ不足）";
        static readonly Regex SummaryLine = new Regex(@"^.*? ([+=])\s+(\d+) in (\d+):(\d+):(\d+) =\s*([\d.]+)/s Avg:\s*(\d+) Min:\s*(\d+) Max:\s*(\d+) Err:\s*(\d+) \(([\d.]+)%\)(?: Active: (\d+) Started: (\d+) Finished: (\d+))?", RegexOptions.CultureInvariant | RegexOptions.Compiled);
        static readonly Regex Cookies = new Regex("^Existing CookieManager (.+?) superseded by (.+)$", RegexOptions.CultureInvariant | RegexOptions.Compiled);
        static readonly Regex Notable = new Regex("^(Loading file: |Starting |All thread groups |Notifying test listeners |====|Command: )|stop|shut|Interrupting all threads", RegexOptions.IgnoreCase | RegexOptions.CultureInvariant | RegexOptions.Compiled);
        static readonly Regex Digits = new Regex(@"\d+", RegexOptions.CultureInvariant | RegexOptions.Compiled);
        readonly Dictionary<string,LogGroup> index = new Dictionary<string,LogGroup>(StringComparer.Ordinal);

        // 「2026-01-31 12:34:56,789 LEVEL ロガー: メッセージ」。ロガー名は空白を含むことがある（JSR223 要素の名前など）
        static LogLine Parse(string s) {
            DateTime time;
            if (s.Length < 28 || s[23] != ' ' || !TryLineTime(s, ',', out time)) return null;
            int end = s.IndexOf(' ', 24);
            if (end < 0) return null;
            string level = s.Substring(24, end - 24);
            if (level != "INFO" && level != "WARN" && level != "ERROR" && level != "DEBUG" && level != "FATAL" && level != "TRACE") return null;
            int colon = end + 2 < s.Length ? s.IndexOf(": ", end + 2, StringComparison.Ordinal) : -1;
            if (colon < 0) return null;
            return new LogLine { Time = time, Level = level, Logger = s.Substring(end + 1, colon - end - 1), Message = s.Substring(colon + 2) };
        }
        static double Value(Group g) { return double.Parse(g.Value, Inv); }
        static int? Count(Group g) { return g.Success ? int.Parse(g.Value, Inv) : (int?)null; }

        public IEnumerable<LogLine> Read(TextReader reader) {
            LogGroup current = null;        // 直前の WARN / ERROR（続く行 = スタックトレースなど）
            string raw;
            while ((raw = reader.ReadLine()) != null) {
                Lines++;
                LogLine line = Parse(raw);
                if (line == null) {
                    if (raw.Length == 0 || current == null) continue;
                    if (current.Detail.Length == 0) current.Detail = OneLine(raw, 300);
                    if (raw.IndexOf("OutOfMemoryError", StringComparison.OrdinalIgnoreCase) >= 0) Fatal.Add(OutOfMemory);
                    continue;
                }
                current = null;
                if (First == null) First = line.Time;
                Last = line.Time;
                long n;
                Levels.TryGetValue(line.Level, out n);
                Levels[line.Level] = n + 1;
                string m = line.Message;
                if (line.Logger.EndsWith("Summariser", StringComparison.OrdinalIgnoreCase)) Summarise(line);
                if (line.Level == "WARN" || line.Level == "ERROR" || line.Level == "FATAL") {
                    current = Group(line);
                    if (m.IndexOf("OutOfMemoryError", StringComparison.OrdinalIgnoreCase) >= 0) Fatal.Add(OutOfMemory);
                    if (m.IndexOf("Uncaught exception", StringComparison.OrdinalIgnoreCase) >= 0) Fatal.Add("Uncaught exception（JMeter 内部の例外）");
                    if (m.IndexOf("BindException", StringComparison.OrdinalIgnoreCase) >= 0
                        || m.IndexOf("Address already in use", StringComparison.OrdinalIgnoreCase) >= 0
                        || m.IndexOf("Too many open files", StringComparison.OrdinalIgnoreCase) >= 0) Fatal.Add(OneLine(m, 200));
                }
                if (line.Logger == "o.a.j.JMeter" || Notable.IsMatch(m)) yield return line;
            }
            // 重いレベル（FATAL → ERROR → WARN）から、件数の多い順。同じ件数なら、先に出た種類を先にする
            Groups.Sort((a, b) => {
                int c = Rank(a.Level).CompareTo(Rank(b.Level));
                if (c == 0) c = b.Count.CompareTo(a.Count);
                return c != 0 ? c : a.Order.CompareTo(b.Order);
            });
        }
        static int Rank(string level) { return level == "FATAL" ? 0 : level == "ERROR" ? 1 : 2; }
        LogGroup Group(LogLine line) {
            string text = Digits.Replace(OneLine(line.Message, 400), "#");
            if (text.Length > 140) text = text.Substring(0, 140);
            // 数字が違う管理名を同一視すると、異なる設定への切り替えも「情報」に紛れる。
            Match cookies = Cookies.Match(line.Message);
            if (cookies.Success && cookies.Groups[1].Value == cookies.Groups[2].Value) text = "同名 " + text;
            string key = line.Level + "|" + line.Logger + "|" + text;
            LogGroup g;
            if (!index.TryGetValue(key, out g)) {
                g = new LogGroup { Level = line.Level, Logger = line.Logger, Message = line.Message, Msg = OneLine(line.Message, 300), First = line.Time, Order = Groups.Count };
                index.Add(key, g);
                Groups.Add(g);
            }
            g.Count++;
            g.Last = line.Time;
            return g;
        }
        void Summarise(LogLine line) {
            Match m = SummaryLine.Match(line.Message);
            if (!m.Success) return;
            GroupCollection g = m.Groups;
            var row = new LogSummary { Time = line.Time, Kind = g[1].Value, N = long.Parse(g[2].Value, Inv),
                Sec = int.Parse(g[3].Value, Inv) * 3600 + int.Parse(g[4].Value, Inv) * 60 + int.Parse(g[5].Value, Inv),
                Tps = Value(g[6]), Avg = Value(g[7]), Min = Value(g[8]), Max = Value(g[9]), Err = long.Parse(g[10].Value, Inv), ErrPct = Value(g[11]),
                Active = Count(g[12]), Started = Count(g[13]), Finished = Count(g[14]) };
            if (row.Kind == "+") Summaries.Add(row); else Total = row;
        }
    }

    // ---- 統計値
    // 昇順の区間のパーセンタイル（JMeter の HTML レポートと同じ算出方法: 位置 = p × (件数 + 1) ÷ 100 で前後の値を直線補間）
    static double Percentile(int[] sorted, int start, int count, double p) {
        // 位置の整数部を引く際の桁落ちで、基準と同じ補間値を「超過」と判定しないようにする
        decimal pos = (decimal)p * (count + 1) / 100;
        if (pos < 1) return sorted[start];
        if (pos >= count) return sorted[start + count - 1];
        int i = (int)pos;
        decimal low = sorted[start + i - 1], high = sorted[start + i];
        return (double)(low + (pos - i) * (high - low));
    }
    // 昇順の区間で、limit 以下の件数
    static int CountUpTo(int[] sorted, int start, int count, double limit) {
        int low = 0, high = count;
        while (low < high) {
            int mid = (low + high) / 2;
            if (sorted[start + mid] <= limit) low = mid + 1; else high = mid;
        }
        return low;
    }
    // values を番号（group）ごとにまとめ、それぞれの中を昇順に並べる。番号 k の区間は starts[k] から
    static int[] SortByGroup(int[] values, int[] group, int count, int groups, out int[] starts) {
        starts = new int[groups + 1];
        for (int i = 0; i < count; i++) starts[group[i] + 1]++;
        for (int k = 0; k < groups; k++) starts[k + 1] += starts[k];
        var next = new int[groups];
        Array.Copy(starts, next, groups);
        var sorted = new int[count];
        for (int i = 0; i < count; i++) sorted[next[group[i]]++] = values[i];
        for (int k = 0; k < groups; k++) Array.Sort(sorted, starts[k], starts[k + 1] - starts[k]);
        return sorted;
    }

    public sealed class AnalysisOptions {
        public double Percentile = 90, Limit = 3000;        // 判定に使うパーセンタイル・応答時間の基準（ミリ秒）
        public int[] Bounds = new int[0];                   // 応答時間分布の区間の上限（ミリ秒。昇順）
        public int Interval, SlowMs;                        // 時系列の間隔（秒）・遅延サンプルの基準（ミリ秒）。0 は自動
        public double TimeToLive = 60000;                   // httpclient4.time_to_live（ミリ秒）
        public int SummariserInterval = 30;                 // summariser.interval（秒）
    }
    // 全体・ラベルごとの統計値（求められないものは null）
    public sealed class Stat {
        public int Ix;
        public string Label = "", Kind = "", Group = "";
        public LabelData Info;
        public long N, Err, OnTime, Satisfied, Tolerated;   // 件数・エラー・基準以内の成功・Apdex の「満足」と「許容」
        public double? ErrRate, ErrPct, Avg, Med, P75, P90, P95, P99, P999, Pct, Std, Tps, RxKBs, TxKBs, AvgBytes, AvgLat, AvgCon, CnRatio, Apdex, Within, Tail, DurSec;
        public int? Min, Max;
        public long? First, LastEnd;
        public long[] Dist;
        internal double M2;     // 平均との差の 2 乗の合計

        // ばらつき: 30 件以上で、99%tile が 500 ms 以上かつ中央値の 5 倍以上（一部のリクエストだけが遅い）
        public bool IsWide { get { return N >= 30 && Tail >= 5 && P99 >= 500; } }
        // 突出: 30 件以上で、ばらつきには当たらないが、最大が 3,000 ms 以上かつ 90%tile の 10 倍以上
        public bool IsPeaked { get { return N >= 30 && !IsWide && Max >= 3000 && P90 > 0 && Max >= P90 * 10; } }

        public Stat() { }
        internal Stat(LabelData l) {
            Info = l; Label = l.Name; N = l.Count; Err = l.Errors;
            if (N == 0) return;
            // Excel の比率と判定用の百分率を、それぞれ件数から求める（7 / 100 × 100 は 7 をわずかに超える）
            ErrRate = Err / (double)N; ErrPct = Err * 100.0 / N;
            Avg = l.Sum / N; Min = l.Min; Max = l.Max; First = l.First; LastEnd = l.Last;
            AvgBytes = l.Bytes / N; AvgLat = l.Latency / N; AvgCon = l.Connect / N; CnRatio = l.Connections / (double)N;
            double sec = (l.Last - l.First) / 1000.0;
            DurSec = sec;
            if (sec > 0) { Tps = N / sec; RxKBs = l.Bytes / 1024 / sec; TxKBs = l.Sent / 1024 / sec; }
        }
        // 昇順に並んだ応答時間から求める値: パーセンタイル・基準以内の割合・テール比（99%tile ÷ 中央値）・度数分布
        internal void SetDistribution(int[] sorted, int start, AnalysisOptions o) {
            int n = (int)N, below = 0;
            Med = Percentile(sorted, start, n, 50); P75 = Percentile(sorted, start, n, 75); P90 = Percentile(sorted, start, n, 90);
            P95 = Percentile(sorted, start, n, 95); P99 = Percentile(sorted, start, n, 99); P999 = Percentile(sorted, start, n, 99.9);
            Pct = Percentile(sorted, start, n, o.Percentile);
            Within = CountUpTo(sorted, start, n, o.Limit) / (double)n;
            if (Med > 0) Tail = P99 / Med;
            Dist = new long[o.Bounds.Length + 1];
            for (int k = 0; k < o.Bounds.Length; k++) {
                int c = CountUpTo(sorted, start, n, o.Bounds[k]);
                Dist[k] = c - below;
                below = c;
            }
            Dist[o.Bounds.Length] = n - below;
        }
        internal void SetApdexAndStd() {
            Apdex = (Satisfied + Tolerated / 2.0) / N;
            Std = Math.Sqrt(M2 / N);
        }
    }

    // 時系列の 1 区間
    public sealed class Bucket {
        public long Start, N, Err;
        public int Thr;             // 同時スレッド数の最大
        public double Tps, Rx, Tx, Seconds;     // 件/秒・KB/秒・実行していた時間（秒）
        public double? ErrRate, Avg, P90, P95, Con;
        public int? Max;
        internal double Sum, Bytes, Sent, Connect;
    }
    // 定常状態の最初の 1/3 と最後の 1/3 の比較（時間とともに遅くなっていないか）
    public sealed class Trend {
        public long From, To;       // 定常状態の範囲
        public double AvgFirst, AvgLast, TpsFirst, TpsLast;
        public double? RtRatio, TpsRatio;
        public readonly List<LabelTrend> Labels = new List<LabelTrend>();
    }
    public sealed class LabelTrend {
        public int Ix;
        public double First, Last;
        public double? Ratio;
    }
    // エラーの集中（全体の 10% の時間に、50% 以上のエラー）
    public sealed class ErrorBurst { public long Count, From, To; }

    // 集計データから、全体・ラベル別の統計値を求める。series: 時系列・前半と後半の比較・エラーの集中、spikes: 周期・スパイク分析も行う
    public sealed class Analysis {
        public readonly int N, L;
        public readonly bool Empty;
        public readonly Stat Total;
        public readonly List<Stat> Labels = new List<Stat>();
        public List<object> Findings = new List<object>();
        public readonly long MaxStart;      // 最後の開始時刻
        public readonly int MaxThreads;
        public List<Bucket> Buckets;
        public int BucketSec;
        public Trend Trend;
        public ErrorBurst Burst;
        public SpikeAnalysis Spike;
        long[] cellCount;                   // 区間 × ラベルの件数・応答時間の合計（大きすぎる場合は求めない）
        double[] cellSum;

        public Analysis(SampleSet d, AnalysisOptions o, bool series, bool spikes) {
            Columns r = d.Rows;
            N = r.Count; L = d.Labels.Count; Empty = N == 0;
            if (Empty) { Total = new Stat(); return; }
            var all = new LabelData();
            foreach (LabelData l in d.Labels) {
                all.Count += l.Count; all.Errors += l.Errors; all.Connections += l.Connections;
                all.Sum += l.Sum; all.Bytes += l.Bytes; all.Sent += l.Sent; all.Latency += l.Latency; all.Connect += l.Connect;
                all.Min = Math.Min(all.Min, l.Min); all.Max = Math.Max(all.Max, l.Max);
                all.First = Math.Min(all.First, l.First); all.Last = Math.Max(all.Last, l.Last);
                Labels.Add(new Stat(l) { Ix = Labels.Count, Group = SampleSet.GroupName(l.Thread),
                    Kind = l.Kind == "tx" ? "画面操作" : l.Kind == "sub" ? "サブリクエスト" : l.NonHttp ? "HTTP 以外" : "HTTP" });
            }
            Total = new Stat(all);
            for (int i = 0; i < N; i++) {
                int e = r.El[i];
                Stat s = Labels[r.Li[i]];
                MaxStart = Math.Max(MaxStart, r.Ts[i]);
                MaxThreads = Math.Max(MaxThreads, r.At[i]);
                double diff = e - s.Avg.Value;
                s.M2 += diff * diff;
                if (!r.Ok[i]) continue;
                if (e <= o.Limit) s.OnTime++;
                if (e <= d.ApdexT) s.Satisfied++; else if (e <= d.ApdexF) s.Tolerated++;
            }
            int[] starts;
            int[] sorted = SortByGroup(r.El, r.Li, N, L, out starts);
            foreach (Stat s in Labels) {
                s.SetDistribution(sorted, starts[s.Ix], o);
                s.SetApdexAndStd();
                Total.OnTime += s.OnTime; Total.Satisfied += s.Satisfied; Total.Tolerated += s.Tolerated;
                double diff = s.Avg.Value - Total.Avg.Value;
                Total.M2 += s.M2 + s.N * diff * diff;
            }
            Total.SetApdexAndStd();
            Array.Sort(sorted);
            Total.SetDistribution(sorted, 0, o);
            if (series) BuildSeries(d, o);
            if (spikes) Spike = new SpikeAnalysis(d, this, o);
        }

        // ---- 時系列（間隔は、300 区間以内になるように自動で決める）
        static readonly int[] Widths = { 1, 2, 5, 10, 15, 30, 60, 120, 300, 600, 900, 1800, 3600 };
        const int MaxBuckets = 5000;
        const long MaxCells = 3000000;
        void BuildSeries(SampleSet d, AnalysisOptions o) {
            Columns r = d.Rows;
            long first = Total.First.Value;
            double span = (MaxStart - first) / 1000.0;
            long width = o.Interval;
            if (width <= 0) foreach (int w in Widths) { width = w; if (Math.Ceiling((span + 1) / w) <= 300) break; }
            while (Math.Ceiling((span + 1) / width) > MaxBuckets) width *= 2;
            BucketSec = (int)width;
            width *= 1000;
            // 区間の境界は時刻に合わせる。境界ちょうどの開始は、次の区間に入れる
            long origin = first / width * width;
            int count = (int)((MaxStart - origin) / width) + 1;
            var index = new int[N];
            Buckets = new List<Bucket>(count);
            for (int b = 0; b < count; b++) Buckets.Add(new Bucket { Start = origin + b * width });
            if ((long)count * L <= MaxCells) { cellCount = new long[count * L]; cellSum = new double[count * L]; }
            for (int i = 0; i < N; i++) {
                int k = index[i] = (int)((r.Ts[i] - origin) / width), e = r.El[i];
                Bucket b = Buckets[k];
                b.N++;
                if (!r.Ok[i]) b.Err++;
                b.Sum += e; b.Bytes += r.By[i]; b.Sent += r.Sb[i]; b.Connect += r.Cn[i];
                if (b.Max == null || e > b.Max) b.Max = e;
                if (r.At[i] > b.Thr) b.Thr = r.At[i];
                if (cellCount != null) { int x = k * L + r.Li[i]; cellCount[x]++; cellSum[x] += e; }
            }
            int[] starts;
            int[] sorted = SortByGroup(r.El, index, N, count, out starts);
            for (int k = 0; k < count; k++) {
                Bucket b = Buckets[k];
                // 最初と最後の区間は、実行していた時間で割る（1 秒未満を 1 秒に切り上げると、端の区間の件/秒・KB/秒が小さくなる）。
                // 最後の区間は、最後の開始の 1 ミリ秒後まで（開始が同じミリ秒だけだと、時間が 0 になる）
                long from = Math.Max(b.Start, first), to = k == count - 1 ? Math.Min(b.Start + width, MaxStart + 1) : b.Start + width;
                b.Seconds = Math.Max(1, to - from) / 1000.0;
                b.Tps = b.N / b.Seconds; b.Rx = b.Bytes / 1024 / b.Seconds; b.Tx = b.Sent / 1024 / b.Seconds;
                if (b.N == 0) continue;
                int n = (int)b.N;
                b.ErrRate = b.Err / (double)n; b.Avg = b.Sum / n; b.Con = b.Connect / n;
                b.P90 = Percentile(sorted, starts[k], n, 90); b.P95 = Percentile(sorted, starts[k], n, 95);
            }
            FindTrend(d.Has.Threads, width);
            FindBurst(width);
        }
        List<Stat> byName;
        // ラベルの名前順（数字の部分は、数値の大小の順）
        public List<Stat> ByName { get { return byName ?? (byName = Labels.OrderBy(s => s.Label, Comparer<string>.Create(CompareLabels)).ToList()); } }
        public bool HasLabelSeries { get { return cellCount != null; } }
        // 1 区間の、ラベルごとの平均応答時間（記録のないラベルは null）
        public object[] LabelAverages(int bucket, int[] labels) {
            var values = new object[labels.Length];
            for (int i = 0; i < labels.Length; i++) {
                int x = bucket * L + labels[i];
                if (cellCount[x] > 0) values[i] = cellSum[x] / cellCount[x];
            }
            return values;
        }
        // 定常状態 = スレッド数が最大の 90% 以上の区間（最初と最後の区間は除く）
        void FindTrend(bool hasThreads, long width) {
            if (Buckets.Count < 8) return;
            int peak = Buckets.Max(b => b.Thr), from = -1, to = -1;
            for (int k = 1; k < Buckets.Count - 1; k++) {
                if (Buckets[k].N == 0 || (hasThreads && peak > 2 && Buckets[k].Thr < Math.Ceiling(peak * 0.9))) continue;
                if (from < 0) from = k;
                to = k;
            }
            if (from < 0) return;
            long start = Buckets[from].Start, end = Buckets[to].Start + width;
            double third = (end - start) / 3.0;
            if (end - start < 60000) return;
            var head = new List<int>();
            var tail = new List<int>();
            for (int k = from; k <= to; k++) {
                if (Buckets[k].Start + width <= start + third) head.Add(k);
                if (Buckets[k].Start >= end - third) tail.Add(k);
            }
            long headCount = head.Sum(k => Buckets[k].N), tailCount = tail.Sum(k => Buckets[k].N);
            if (head.Count < 2 || tail.Count < 2 || headCount == 0 || tailCount == 0) return;
            Trend = new Trend { From = start, To = end,
                AvgFirst = head.Sum(k => Buckets[k].Sum) / headCount, AvgLast = tail.Sum(k => Buckets[k].Sum) / tailCount,
                TpsFirst = headCount / head.Sum(k => Buckets[k].Seconds), TpsLast = tailCount / tail.Sum(k => Buckets[k].Seconds) };
            if (Trend.AvgFirst > 0) Trend.RtRatio = Trend.AvgLast / Trend.AvgFirst;
            Trend.TpsRatio = Trend.TpsLast / Trend.TpsFirst;
            if (cellCount == null) return;
            // ラベル別の比較（どのラベルが遅くなったか）
            for (int l = 0; l < L; l++) {
                long n1 = 0, n2 = 0;
                double s1 = 0, s2 = 0;
                foreach (int k in head) { n1 += cellCount[k * L + l]; s1 += cellSum[k * L + l]; }
                foreach (int k in tail) { n2 += cellCount[k * L + l]; s2 += cellSum[k * L + l]; }
                if (n1 < 10 || n2 < 10) continue;
                var t = new LabelTrend { Ix = l, First = s1 / n1, Last = s2 / n2 };
                if (t.First > 0) t.Ratio = t.Last / t.First;
                Trend.Labels.Add(t);
            }
        }
        void FindBurst(long width) {
            if (Total.Err < 10 || Buckets.Count < 10) return;
            int window = Math.Max(1, (int)Math.Round(Buckets.Count * 0.1, MidpointRounding.AwayFromZero)), last = 0;
            long best = 0, sum = 0;
            for (int k = 0; k < Buckets.Count; k++) {
                sum += Buckets[k].Err;
                if (k >= window) sum -= Buckets[k - window].Err;
                if (sum > best) { best = sum; last = k; }
            }
            if (best >= Total.Err * 0.5)
                Burst = new ErrorBurst { Count = best, From = Buckets[Math.Max(0, last - window + 1)].Start, To = Buckets[last].Start + width };
        }
    }

    // ---- 周期・スパイク分析（1 秒単位の遅延の集中・周期・原因の切り分け）
    //   遅いリクエスト = 応答時間が、ラベルごとの基準（-SlowThreshold の指定、または「中央値の 2 倍以上 かつ 中央値 + 200 ms 以上」）以上のリクエスト
    //   スパイクの秒 = 遅いリクエストが 3 件以上・その秒に開始したリクエストの 10% 以上で、偶然では起きにくい件数（λ + 4√λ + 1 件以上。
    //                  λ = スパイク以外の時間の遅延の割合 × その秒の件数）の秒
    //   スパイク     = スパイクの秒の連なり（間の 1 秒の空きまでは同じスパイク）。ピーク = スパイクの中で遅いリクエストが最も多い秒
    //   周期         = 山の間隔が、候補の周期の 1～4 倍 ± 5%（最小 1 秒）に入る数が最も多い候補（間隔の 6 割以上が当てはまる場合だけ）
    //   開始の空白   = 開始時刻の連続する 2 件の差の最大。スパイク中だけ大きい場合は、JMeter（負荷をかける側）の一時停止の兆候
    public struct Second {
        public int N, Max, New, Slow, SlowNew, SlowMax;     // 件数・最大応答時間・新規接続と、そのうちの遅いリクエストの値
        public double Sum, SlowSum, SlowConnect, SlowLatency;
    }
    public sealed class Spike {
        public int S, E, Peak;              // 最初・最後・山の秒（分析の開始からの秒数）
        public long PeakMs;                 // 山の時刻
        public int Som, Dur, Max;           // ピークが毎分の何秒目か・継続時間（秒）・最大応答時間
        public long N, Slow;                // 件数・遅いリクエストの件数
        public double? SlowAvg, SlowCn, SlowWait, NewShare;     // 遅いリクエストの平均・平均 Connect・平均応答待ち・新規接続の割合
        public int? Gap, StartGap;          // 前のピークからの間隔（秒）・開始の空白（ミリ秒）
        public bool Stall;                  // 開始が止まっている
        internal readonly Dictionary<int,int> SlowByLabel = new Dictionary<int,int>();
        public int SlowLabels { get { return SlowByLabel.Count; } }
        // 遅延の多いラベルの番号と件数
        public List<KeyValuePair<int,int>> Top(int count) {
            return SlowByLabel.OrderByDescending(p => p.Value).ThenBy(p => p.Key).Take(count).ToList();
        }
    }
    // ラベル別の遅いリクエスト。増分（Inc～）= 遅いリクエストと、通常のリクエストの平均の差
    public sealed class SpikeLabel {
        public int Ix;
        public long N, Slow, SpN, SpSlow;               // 件数・遅延の件数と、そのうちのスパイク中
        public long Limit;                              // 遅延の基準（ミリ秒）
        public double SlowRate, NewAll;                 // 遅延の割合・新規接続の割合（全体）
        public double? SlowAvg, NormAvg, Inc, IncCn, IncWait, IncRecv, NewSlow, SpRate, OutRate;
        public bool? Part;                              // スパイクで遅延したか（スパイク中の件数が少なく判断できないときは null）
        internal long SlowNew;
        internal double SlowSum, SlowConnect, SlowLatency;
    }
    public sealed class Quantiles {
        public readonly int N;
        public readonly double? P10, P50, P90;
        internal readonly int[] Sorted;
        internal Quantiles(List<int> values) {
            Sorted = values.ToArray();
            Array.Sort(Sorted);
            N = Sorted.Length;
            if (N == 0) return;
            P10 = Percentile(Sorted, 0, N, 10); P50 = Percentile(Sorted, 0, N, 50); P90 = Percentile(Sorted, 0, N, 90);
        }
    }
    public sealed class IntervalCount {
        public int Seconds, Count;
        public double Share;
    }
    public sealed class SpikeAnalysis {
        const int MaxSeconds = 604800, MaxPeriod = 1800, WindowSeconds = 600;
        public readonly bool Available;
        public readonly long Base;          // 分析の開始の時刻（秒の区切り）
        public readonly int NSec;
        public readonly Second[] Seconds;
        public readonly bool HasLatency, HasConnect, HasThreads;
        public readonly List<SpikeLabel> Labels = new List<SpikeLabel>();
        // 遅いリクエスト
        public long SlowTotal;
        public double SlowRatio, NewAll;                // 全体に対する割合・全体の新規接続の割合
        public double? SlowAvg, NewSlow, Inc, IncCn, IncWait, IncRecv;
        public string Cause = "";                       // 増分の主な内訳: connect / wait / recv
        public bool ConnSlow;                           // 新規接続のリクエストに偏って遅延している
        // スパイク
        public readonly bool[] IsSpike;
        public int SpikeSeconds, SpikeMax;
        public readonly List<Spike> Events = new List<Spike>();
        public double? SpikeShare, SpikeSlowAvg;        // 遅いリクエストのうちスパイク中の割合・スパイク中の遅いリクエストの平均
        public int[] Window;                            // 1 秒ごとの推移を示す範囲（最初と最後の秒）
        // 間隔・周期・毎分の何秒目か
        public double? IntervalMedian, Period, PeriodShare, PhaseShare, SummSlotShare;
        public int PeriodMatched, PhaseSec, PhaseCount, SummSlot;
        public List<IntervalCount> Intervals = new List<IntervalCount>();
        public readonly long[] SomN = new long[60], SomSlow = new long[60];
        public readonly int[] SomEv = new int[60];
        // JMeter 側の一時停止の兆候
        public double? Util, GapBase, GapSpike;         // スレッドの使用率・開始の空白の中央値（通常の 1 秒間・スパイク中）
        public int StallEvents;
        public bool StallSuspect;
        // スレッドごとの新規接続・遅延の間隔（ミリ秒）
        public Quantiles IvNew, IvSlow;
        public double? TtlShare;
        public bool TtlMatch;
        public readonly double TtlLo, TtlHi;            // httpclient4.time_to_live と一致するとみなす範囲（ミリ秒）

        readonly SampleSet set;
        readonly Columns rows;
        readonly int[] spikeAt;                         // 秒 → スパイクの番号（スパイクの外は -1）

        internal SpikeAnalysis(SampleSet d, Analysis a, AnalysisOptions o) {
            set = d; rows = d.Rows;
            HasLatency = d.Has.Latency; HasConnect = d.Has.Connect; HasThreads = d.Threads.Count > 0;
            Base = a.Total.First.Value / 1000 * 1000;
            long seconds = (a.MaxStart - Base) / 1000 + 1;
            // 7 日を超える範囲（別々の実行をつないだ JTL など）は、1 秒ごとの配列が大きくなるため分析しない
            if (seconds > MaxSeconds) return;
            Available = true;
            NSec = (int)seconds;
            Seconds = new Second[NSec];
            IsSpike = new bool[NSec];
            spikeAt = new int[NSec];
            // 接続は time_to_live を過ぎた後の最初の送信で作り直されるため、間隔は time_to_live ～ time_to_live + 送信の間隔になる
            TtlLo = o.TimeToLive * 0.95; TtlHi = o.TimeToLive * 1.25 + 5000;
            foreach (Stat s in a.Labels) Labels.Add(new SpikeLabel { Ix = s.Ix, N = s.N, NewAll = s.CnRatio.Value,
                Limit = o.SlowMs > 0 ? o.SlowMs : (long)Math.Ceiling(Math.Max(2.0 * s.Med.Value, s.Med.Value + 200.0)) });
            NewAll = a.Total.CnRatio.Value;
            CountSeconds();
            FindSpikes(a.N);
            DescribeSpikes();
            FindPeriod();
            FindPhase(o.SummariserInterval);
            FindStalls(a);
            FindReconnects(o.TimeToLive);
            CompareSlowAndNormal(a);
            ChooseWindow();
        }

        void CountSeconds() {
            var newTimes = new long[set.Threads.Count];
            var slowTimes = new long[set.Threads.Count];
            var newIntervals = new List<int>();
            var slowIntervals = new List<int>();
            for (int i = 0; i < rows.Count; i++) {
                long time = rows.Ts[i];
                int e = rows.El[i], connect = rows.Cn[i], latency = rows.Lt[i], thread = rows.Th[i], q = (int)((time - Base) / 1000);
                Second s = Seconds[q];
                s.N++; s.Sum += e;
                if (e > s.Max) s.Max = e;
                if (connect > 0) { s.New++; AddInterval(newTimes, thread, time, newIntervals); }
                SpikeLabel l = Labels[rows.Li[i]];
                if (e >= l.Limit) {
                    s.Slow++; s.SlowSum += e; s.SlowConnect += connect; s.SlowLatency += latency;
                    l.Slow++; l.SlowSum += e; l.SlowConnect += connect; l.SlowLatency += latency;
                    if (e > s.SlowMax) s.SlowMax = e;
                    if (connect > 0) { s.SlowNew++; l.SlowNew++; }
                    AddInterval(slowTimes, thread, time, slowIntervals);
                }
                Seconds[q] = s;
            }
            IvNew = new Quantiles(newIntervals);
            IvSlow = new Quantiles(slowIntervals);
        }
        static void AddInterval(long[] last, int thread, long time, List<int> intervals) {
            if (thread < 0) return;
            if (last[thread] > 0 && time > last[thread]) intervals.Add((int)(time - last[thread]));
            if (time >= last[thread]) last[thread] = time;
        }

        // スパイクの秒: ばらばらに起きる遅延（スレッドごとの再接続など）が、たまたま同じ秒に重なっただけの秒は数えない。
        // 1 回目は全体の遅延の割合で判定し、2 回目は 1 回目のスパイクの秒を除いた割合で判定し直す（スパイク自体で割合が上がるため）
        void FindSpikes(int total) {
            SlowTotal = Labels.Sum(l => l.Slow);
            SlowRatio = SlowTotal / (double)total;
            double rate = SlowRatio;
            for (int pass = 0; pass < 2; pass++) {
                long count = 0, slow = 0;
                SpikeSeconds = 0;
                for (int q = 0; q < NSec; q++) {
                    int n = Seconds[q].N, v = Seconds[q].Slow;
                    double expected = n * rate;
                    IsSpike[q] = v >= 3 && v >= 0.1 * n && v >= expected + 4.0 * Math.Sqrt(expected) + 1.0;
                    if (IsSpike[q]) SpikeSeconds++; else { count += n; slow += v; }
                }
                if (count > 0) rate = slow / (double)count;
            }
            for (int q = 0; q < NSec; q++) {
                if (!IsSpike[q]) continue;
                Spike last = Events.Count > 0 ? Events[Events.Count - 1] : null;
                if (last != null && q - last.E <= 2) last.E = q; else Events.Add(new Spike { S = q, E = q });
            }
        }
        void DescribeSpikes() {
            for (int q = 0; q < NSec; q++) spikeAt[q] = -1;
            long slowIn = 0;
            double sumIn = 0;
            for (int k = 0; k < Events.Count; k++) {
                Spike ev = Events[k];
                double sum = 0, connect = 0, latency = 0;
                long slowNew = 0;
                ev.Peak = ev.S;
                for (int q = ev.S; q <= ev.E; q++) {
                    Second s = Seconds[q];
                    spikeAt[q] = k;
                    ev.N += s.N; ev.Slow += s.Slow; slowNew += s.SlowNew;
                    sum += s.SlowSum; connect += s.SlowConnect; latency += s.SlowLatency;
                    ev.Max = Math.Max(ev.Max, s.Max);
                    // スパイク中の遅いリクエストの最大（基準はラベルごとのため、最大のリクエストが遅いリクエストとは限らない）
                    SpikeMax = Math.Max(SpikeMax, s.SlowMax);
                    if (s.Slow > Seconds[ev.Peak].Slow) ev.Peak = q;
                }
                ev.PeakMs = Base + ev.Peak * 1000L;
                ev.Som = (int)(ev.PeakMs / 1000 % 60);
                ev.Dur = ev.E - ev.S + 1;
                ev.SlowAvg = sum / ev.Slow; ev.SlowCn = connect / ev.Slow; ev.SlowWait = (latency - connect) / ev.Slow; ev.NewShare = slowNew / (double)ev.Slow;
                if (k > 0) ev.Gap = ev.Peak - Events[k - 1].Peak;
                slowIn += ev.Slow; sumIn += sum;
            }
            if (SlowTotal > 0) SpikeShare = slowIn / (double)SlowTotal;
            if (slowIn > 0) SpikeSlowAvg = sumIn / slowIn;
            if (Events.Count == 0) return;
            for (int i = 0; i < rows.Count; i++) {
                int k = spikeAt[(int)((rows.Ts[i] - Base) / 1000)];
                if (k < 0) continue;
                SpikeLabel l = Labels[rows.Li[i]];
                l.SpN++;
                if (rows.El[i] < l.Limit) continue;
                l.SpSlow++;
                int n;
                Events[k].SlowByLabel.TryGetValue(l.Ix, out n);
                Events[k].SlowByLabel[l.Ix] = n + 1;
            }
        }

        // 間隔（秒）が、周期の 1～4 倍 ± 5%（最小 1 秒）に当てはまる場合の倍数（当てはまらなければ 0）
        static int Multiple(int interval, double period) {
            double m = Math.Round(interval / period);
            return m >= 1 && m <= 4 && Math.Abs(interval - period * m) <= Math.Max(1.0, period * m * 0.05) ? (int)m : 0;
        }
        void FindPeriod() {
            if (Events.Count < 3) return;
            var gaps = Events.Skip(1).Select(e => e.Gap.Value).ToList();
            IntervalMedian = new Quantiles(gaps).P50;
            Intervals = gaps.GroupBy(g => g).OrderByDescending(g => g.Count()).ThenBy(g => g.Key).Take(10)
                .Select(g => new IntervalCount { Seconds = g.Key, Count = g.Count(), Share = g.Count() / (double)gaps.Count }).ToList();
            if (Events.Count < 4) return;
            // 候補の周期（3～1800 秒）ごとに、当てはまる間隔の数を数える（countUpTo[k] = k 秒未満の間隔の数）
            var countUpTo = new int[MaxPeriod * 5 + 3];
            foreach (int g in gaps) if (g < countUpTo.Length - 1) countUpTo[g + 1]++;
            for (int k = 1; k < countUpTo.Length; k++) countUpTo[k] += countUpTo[k - 1];
            var scores = new int[MaxPeriod + 1];
            for (int c = 3; c <= MaxPeriod; c++) for (int m = 1; m <= 4; m++) {
                int tolerance = Math.Max(1, c * m / 20);
                scores[c] += countUpTo[Math.Min(countUpTo.Length - 1, c * m + tolerance + 1)] - countUpTo[c * m - tolerance];
            }
            // 最大の数の 95% 以上の候補のうち、最も長いもの（c / 2・c / 3 などの約数の候補ではなく）を選び、
            // 当てはまった間隔 ÷ 倍数の平均で周期を求め直す
            int best = scores.Max();
            if (best == 0) return;
            int candidate = MaxPeriod;
            while (scores[candidate] < 0.95 * best) candidate--;
            var parts = gaps.Where(g => Multiple(g, candidate) > 0).Select(g => g / (double)Multiple(g, candidate)).ToList();
            if (parts.Count == 0) return;
            double period = parts.Sum() / parts.Count;
            PeriodMatched = gaps.Count(g => Multiple(g, period) > 0);
            PeriodShare = PeriodMatched / (double)gaps.Count;
            if (PeriodShare >= 0.6) Period = period;
        }
        // 毎分の何秒目か（時刻の秒ごとの件数・遅延の件数・スパイクのピークの数）
        void FindPhase(int summariser) {
            int first = (int)(Base / 1000 % 60);
            for (int q = 0; q < NSec; q++) { int s = (first + q) % 60; SomN[s] += Seconds[q].N; SomSlow[s] += Seconds[q].Slow; }
            foreach (Spike ev in Events) SomEv[ev.Som]++;
            if (Events.Count < 3) return;
            // ピークが最も多く集まる 3 秒（前後 1 秒）の幅。同じ数なら、中心の秒のピークが多い方（ピークの秒そのものを中心にする）
            for (int s = 0; s < 60; s++) {
                int n = SomEv[(s + 59) % 60] + SomEv[s] + SomEv[(s + 1) % 60];
                if (n > PhaseCount || (n == PhaseCount && SomEv[s] > SomEv[PhaseSec])) { PhaseCount = n; PhaseSec = s; }
            }
            PhaseShare = PhaseCount / (double)Events.Count;
            // summariser の区切り（時刻の summariser.interval 秒ごと）のどれに山が入るか
            if (summariser <= 0 || summariser >= 60 || 60 % summariser != 0) return;
            var slots = new int[60 / summariser];
            foreach (Spike ev in Events) slots[ev.Som / summariser]++;
            for (int k = 1; k < slots.Length; k++) if (slots[k] > slots[SummSlot]) SummSlot = k;
            SummSlotShare = slots[SummSlot] / (double)Events.Count;
        }

        // 昇順の開始時刻で、from ～ to に重なる空白（連続する 2 件の差）の最大。左端と同時刻の開始が複数あっても、そこに至る空白を数える
        static int? MaxGap(long[] starts, long from, long to) {
            int low = 0, high = starts.Length;
            while (low < high) {
                int mid = low + (high - low) / 2;
                if (starts[mid] < from) low = mid + 1; else high = mid;
            }
            int? max = null;
            for (int k = Math.Max(1, low); k < starts.Length && starts[k - 1] <= to; k++) {
                int gap = (int)(starts[k] - starts[k - 1]);
                if (max == null || gap > max) max = gap;
            }
            return max;
        }
        void FindStalls(Analysis a) {
            double threads = a.MaxThreads > 0 ? a.MaxThreads : set.Threads.Count, span = a.Total.LastEnd.Value - a.Total.First.Value;
            if (threads > 0 && span > 0) Util = set.Labels.Sum(l => l.Sum) / (threads * span);
            if (Events.Count == 0) return;
            var starts = new long[rows.Count];
            Array.Copy(rows.Ts, starts, rows.Count);
            Array.Sort(starts);
            // 基準: スパイクの前後 2 秒を除く、2 件以上の秒から最大 200 秒を等間隔に選び、その 1 秒間の最大の空白の中央値を求める
            var normal = new List<int>();
            for (int q = 0; q < NSec; q++) {
                bool near = false;
                for (int k = Math.Max(0, q - 2); k <= Math.Min(NSec - 1, q + 2) && !near; k++) near = spikeAt[k] >= 0;
                if (!near && Seconds[q].N >= 2) normal.Add(q);
            }
            var gaps = new List<int>();
            for (int k = 0; k < normal.Count; k += Math.Max(1, (int)Math.Ceiling(normal.Count / 200.0))) {
                int? gap = MaxGap(starts, Base + normal[k] * 1000L, Base + normal[k] * 1000L + 999);
                if (gap != null) gaps.Add(gap.Value);
            }
            GapBase = new Quantiles(gaps).P50;
            var spikeGaps = new List<int>();
            foreach (Spike ev in Events) {
                // スパイクの 1 秒前から 1 秒後まで
                ev.StartGap = MaxGap(starts, Base + (ev.S - 1) * 1000L, Base + (ev.E + 2) * 1000L - 1);
                if (ev.StartGap == null) continue;
                spikeGaps.Add(ev.StartGap.Value);
                ev.Stall = GapBase > 0 && ev.StartGap >= Math.Max(300.0, 4.0 * GapBase.Value);
                if (ev.Stall) StallEvents++;
            }
            GapSpike = new Quantiles(spikeGaps).P50;
            // スパイクの半数以上（2 回以上）で開始が止まり、スレッドの多くが応答待ちではない（使用率 50% 以下）
            StallSuspect = StallEvents >= 2 && StallEvents >= 0.5 * Events.Count && !(Util > 0.5);
        }

        void FindReconnects(double timeToLive) {
            if (IvNew.N == 0 || timeToLive <= 0) return;
            TtlShare = IvNew.Sorted.Count(v => v >= TtlLo && v <= TtlHi) / (double)IvNew.N;
            TtlMatch = IvNew.N >= 10 && IvNew.P50 >= TtlLo && IvNew.P50 <= TtlHi;
        }
        // 遅いリクエストと通常のリクエストの平均の差（増分）を、接続・応答待ち・受信に分ける
        void CompareSlowAndNormal(Analysis a) {
            double weight = 0, total = 0, connect = 0, wait = 0, receive = 0;
            long slowNew = 0;
            double slowSum = 0;
            foreach (SpikeLabel l in Labels) {
                LabelData d = set.Labels[l.Ix];
                double slow = l.Slow, normal = l.N - l.Slow, outside = l.N - l.SpN;
                slowNew += l.SlowNew; slowSum += l.SlowSum;
                l.SlowRate = slow / l.N;
                if (slow > 0) { l.NewSlow = l.SlowNew / slow; l.SlowAvg = l.SlowSum / slow; }
                if (normal > 0) l.NormAvg = (d.Sum - l.SlowSum) / normal;
                if (slow > 0 && normal > 0) {
                    double c1 = HasConnect ? l.SlowConnect / slow : 0, c2 = HasConnect ? (d.Connect - l.SlowConnect) / normal : 0;
                    double w1 = l.SlowLatency / slow, w2 = (d.Latency - l.SlowLatency) / normal;
                    l.Inc = l.SlowAvg - l.NormAvg;
                    l.IncCn = c1 - c2;
                    l.IncWait = (w1 - c1) - (w2 - c2);
                    l.IncRecv = (l.SlowAvg - w1) - (l.NormAvg - w2);
                    weight += slow; total += l.Inc.Value * slow; connect += l.IncCn.Value * slow; wait += l.IncWait.Value * slow; receive += l.IncRecv.Value * slow;
                }
                if (l.SpN > 0) l.SpRate = l.SpSlow / (double)l.SpN;
                if (outside > 0) l.OutRate = (l.Slow - l.SpSlow) / outside;
                // スパイクで遅延したラベル: スパイク中の件数が 5 件以上で、スパイク中の遅延の割合が 10% 以上かつスパイク外の 3 倍以上
                if (l.SpN >= 5) l.Part = l.SpRate >= 0.1 && (!l.OutRate.HasValue || l.SpRate.Value >= 3.0 * l.OutRate.Value);
            }
            if (SlowTotal > 0) { SlowAvg = slowSum / SlowTotal; NewSlow = slowNew / (double)SlowTotal; }
            // 新規接続の遅延: 遅いリクエストの半数以上が新規接続で、全体の新規接続の割合の 2 倍以上
            ConnSlow = HasConnect && SlowTotal >= 20 && NewSlow >= 0.5 && NewSlow >= 2 * NewAll;
            if (weight == 0) return;
            Inc = total / weight; IncCn = connect / weight; IncWait = wait / weight; IncRecv = receive / weight;
            // 主な内訳は、増分の最も大きいもの（Latency 列がない JTL は判断しない。Connect 列がない場合、応答待ちは接続を含む）
            if (HasLatency && Inc > 0)
                Cause = HasConnect && IncCn >= IncWait && IncCn >= IncRecv ? "connect" : IncWait >= IncRecv ? "wait" : "recv";
        }
        // 1 秒ごとの推移を示す範囲: スパイクのピークが最も多く入る 10 分間（全体が 10 分以内なら全体）
        void ChooseWindow() {
            if (Events.Count == 0) return;
            int start = 0, most = 0, j = 0;
            for (int k = 0; k < Events.Count && NSec > WindowSeconds; k++) {
                int peak = Events[k].Peak;
                while (j < Events.Count && Events[j].Peak < peak + WindowSeconds) j++;
                if (j - k <= most) continue;
                most = j - k;
                // 最後のピークが収まる範囲で、最初のピークの前を最大 30 秒表示する
                start = Math.Max(peak - 30, Events[j - 1].Peak - WindowSeconds + 1);
            }
            start = Math.Max(0, Math.Min(start, NSec - WindowSeconds));
            Window = new[] { start, Math.Min(NSec, start + WindowSeconds) - 1 };
        }
    }

    // ---- xlsx: 文字の幅・折り返し・シートの XML
    // 1 文字（UTF-16 の 1 単位）の幅。Excel の列幅の単位で、Meiryo UI 10pt を Excel で実測した値
    static readonly double[] CharWidth = CharWidths();
    static void SetWidth(double[] table, string chars, double width) {
        foreach (char c in chars) table[c] = width;
    }
    static double[] CharWidths() {
        var t = new double[65536];
        for (int i = 0; i < t.Length; i++) {
            if (i < 128) t[i] = i >= '0' && i <= '9' ? 1.054 : i >= 'A' && i <= 'Z' ? 1.1 : i >= 'a' && i <= 'z' ? 0.97 : 0.72;
            else if (i >= 0xDC00 && i <= 0xDFFF) t[i] = 0.0;
            else if (i >= 0xFF61 && i <= 0xFF9F) t[i] = 0.86;
            else if (i >= 0x3040 && i <= 0x30FF) t[i] = 1.3;
            else t[i] = 1.64;
        }
        SetWidth(t, "MW", 1.45); SetWidth(t, "I", 0.45); SetWidth(t, "J", 0.8); SetWidth(t, "mw", 1.5); SetWidth(t, "ijl", 0.37);
        SetWidth(t, "ftr", 0.62); SetWidth(t, "scz", 0.8); SetWidth(t, " ", 0.564); SetWidth(t, ".,!", 0.59); SetWidth(t, "'", 0.37);
        SetWidth(t, "/\"", 0.76); SetWidth(t, "?", 0.86); SetWidth(t, "{}", 0.97); SetWidth(t, "*$_\\", 1.054); SetWidth(t, "&", 1.15);
        SetWidth(t, "=<>^#+~", 1.35); SetWidth(t, "@", 1.64); SetWidth(t, "%", 1.74);
        SetWidth(t, "・「」『』", 0.86); SetWidth(t, "、。", 1.1); SetWidth(t, "≦≧", 1.35);
        return t;
    }
    // Excel の折り返しを再現して行数を求める: 英数字の語はまとめて次の行へ送り（行より長い語は途中で分割）、
    // 全角の文字は 1 文字ずつ折り返す。幅には 4% の余裕を見込む。
    public static int WrapLines(string text, double width, double size) {
        if (string.IsNullOrEmpty(text)) return 1;
        double usable = Math.Max(1.0, width - 0.35), k = 1.04 * size / 10.0, line = 0, word = 0;
        int lines = 1;
        for (int i = 0; ; i++) {
            char c = i < text.Length ? text[i] : '\n';
            if (c == '\r') continue;
            if (c < 0x80 && c != ' ' && c != '\n') { word += CharWidth[c] * k; continue; }
            if (word > 0) {
                if (line + word <= usable) line += word;
                else if (word <= usable) { lines++; line = word; }
                else { double total = line + word; lines += (int)Math.Floor(total / usable); line = total % usable; }
                word = 0;
            }
            if (c == '\n') {
                if (i >= text.Length) return lines;
                lines++;
                line = 0;
                continue;
            }
            double w = CharWidth[c] * k;
            if (c == ' ' || line + w <= usable) line += w;
            else { lines++; line = w; }
        }
    }

    // 残りの内容（limit > 0 のときは、その先頭の limit バイト）が UTF-8 として正しいか
    public static bool IsUtf8(System.IO.Stream stream, long limit) {
        var decoder = new UTF8Encoding(false, true).GetDecoder();
        var bytes = new byte[(int)Math.Min(1048576L, Math.Max(4096L, stream.Length))];
        var chars = new char[bytes.Length + 4];
        try {
            long read = 0;
            for (int n; (n = stream.Read(bytes, 0, bytes.Length)) > 0; ) {
                decoder.GetChars(bytes, 0, n, chars, 0, false);
                read += n;
                if (limit > 0 && read >= limit) return true;    // 続きがあるため、末尾の途中で切れた文字は調べない
            }
            decoder.GetChars(bytes, 0, 0, chars, 0, true);
            return true;
        } catch (DecoderFallbackException) { return false; }
    }

    // XML に書けるようにエスケープする（改行は \n にそろえ、書けない制御文字・対になっていないサロゲートは除く）
    public static string Escape(string s) {
        if (string.IsNullOrEmpty(s)) return "";
        StringBuilder o = null;
        int done = 0;
        for (int i = 0; i < s.Length; i++) {
            char c = s[i];
            if (c >= ' ' && c != '&' && c != '<' && c != '>' && c != '"' && c < '\uD800') continue;
            string x = "";
            if (c == '&') x = "&amp;";
            else if (c == '<') x = "&lt;";
            else if (c == '>') x = "&gt;";
            else if (c == '"') x = "&quot;";
            else if (c == '\t' || c == '\n') continue;
            else if (c == '\r') { if (i + 1 >= s.Length || s[i + 1] != '\n') x = "\n"; }
            else if (c >= '\uE000' && c < '\uFFFE') continue;
            else if (char.IsHighSurrogate(c) && i + 1 < s.Length && char.IsLowSurrogate(s[i + 1])) { i++; continue; }
            if (o == null) o = new StringBuilder(s.Length + 16);
            o.Append(s, done, i - done).Append(x);
            done = i + 1;
        }
        return o == null ? s : o.Append(s, done, s.Length - done).ToString();
    }

    // 共有文字列（同じ文字列は同じ番号）
    public sealed class SharedStrings {
        readonly Dictionary<string,int> index = new Dictionary<string,int>(StringComparer.Ordinal);
        readonly List<string> items = new List<string>();
        long refs;
        public int Add(string s) {
            refs++;
            int i;
            if (!index.TryGetValue(s, out i)) { i = items.Count; index.Add(s, i); items.Add(s); }
            return i;
        }
        public string ToXml() {
            var o = new StringBuilder("<?xml version=\"1.0\" encoding=\"UTF-8\" standalone=\"yes\"?>\n<sst xmlns=\"http://schemas.openxmlformats.org/spreadsheetml/2006/main\" count=\"");
            o.Append(refs).Append("\" uniqueCount=\"").Append(items.Count).Append("\">");
            foreach (string s in items) {
                string x = Escape(s);
                bool keep = x.Length > 0 && (char.IsWhiteSpace(x[0]) || char.IsWhiteSpace(x[x.Length - 1]) || x.IndexOf('\n') >= 0);
                o.Append(keep ? "<si><t xml:space=\"preserve\">" : "<si><t>").Append(x).Append("</t></si>");
            }
            return o.Append("</sst>").ToString();
        }
    }

    // 1 シートの内容（セルの値とスタイル名・結合・列幅・行の高さ）と、その XML。セルのキーは行 × 16384 + 列。
    public sealed class SheetCells {
        struct Cell { public object Value; public string Style; }
        public struct Style {
            public int Xf;          // styles.xml の番号
            public bool Wrap;
            public double Size, LineHeight;
            public string Format;   // 表示形式（なければ null）
        }
        readonly Dictionary<long,Cell> cells = new Dictionary<long,Cell>();
        public readonly Dictionary<int,double> ColumnWidths = new Dictionary<int,double>(), RowHeights = new Dictionary<int,double>();  // 明示した幅・高さ
        readonly List<int[]> merges = new List<int[]>();
        readonly HashSet<string> mergeKeys = new HashSet<string>();
        readonly Dictionary<long,int> mergedTo = new Dictionary<long,int>();    // 1 行の結合: 左端のセル → 右端の列
        readonly HashSet<long> tallMerges = new HashSet<long>();                // 2 行以上の結合の左上（行の高さの計算の対象外）
        public int MaxRow = 1, MaxCol = 1;
        long[] keys;
        int[] styleOf;
        public string[] StyleNames;     // 行・列の順に初めて使われた順
        Style[] styles;

        static long Key(int r, int c) { return (long)r * 16384 + c; }
        public void Set(int r, int c, object value, string style) {
            cells[Key(r, c)] = new Cell { Value = value, Style = style };
            if (r > MaxRow) MaxRow = r;
            if (c > MaxCol) MaxCol = c;
        }
        // 1 行に続くセル（結合しない）: 値は左端、スタイルは範囲内のすべてのセルに設定
        public void SetLine(int r, int c1, int c2, object value, string style) {
            for (int c = c1; c <= c2; c++) Set(r, c, c == c1 ? value : null, style);
        }
        // 1 行に並べた値（スタイルは共通）
        public void SetValues(int r, int c, object[] values, string style) {
            foreach (object v in values) Set(r, c++, v, style);
        }
        // 結合セル: 値は左上、スタイル（罫線・塗り）は範囲内のすべてのセルに設定
        public void SetRange(int r1, int c1, int r2, int c2, object value, string style) {
            for (int r = r1; r <= r2; r++) for (int c = c1; c <= c2; c++) Set(r, c, r == r1 && c == c1 ? value : null, style);
            // 同じ範囲を 2 回結合すると Excel が開けないファイルになるため、登録は 1 回だけ
            if ((r2 <= r1 && c2 <= c1) || !mergeKeys.Add(r1 + "," + c1 + "," + r2 + "," + c2)) return;
            merges.Add(new[] { r1, c1, r2, c2 });
            if (r2 == r1) mergedTo[Key(r1, c1)] = c2; else tallMerges.Add(Key(r1, c1));
        }
        // 表の 1 行。values の要素が Hashtable の場合は、値（V）と強調（W = 警告色・WB = 警告色の太字・B = 太字・NV = アクセント）
        public void AddRow(int r, int c, object[] values, int[] spans, string style, string[] formats, string tail) {
            for (int k = 0; k < spans.Length; k++) {
                object v = k < values.Length ? Unwrap(values[k]) : null;
                string st = style + formats[k];
                var marked = v as System.Collections.IDictionary;
                if (marked != null) {
                    if (marked.Contains("W")) st += ".w";
                    if (marked.Contains("WB")) st += ".wb";
                    if (marked.Contains("B")) st += ".b";
                    if (marked.Contains("NV")) st += ".nvb";
                    v = marked["V"];
                }
                SetRange(r, c, r, c + spans[k] - 1, v, st + tail);
                c += spans[k];
            }
        }

        static System.Reflection.PropertyInfo baseObject;
        // PowerShell が値を包む PSObject は、中の値を使う
        public static object Unwrap(object v) {
            if (v == null || v.GetType().FullName != "System.Management.Automation.PSObject") return v;
            if (baseObject == null) baseObject = v.GetType().GetProperty("BaseObject");
            return baseObject.GetValue(v, null);
        }
        // 書き出しの準備。StyleNames の各スタイルを SetStyle で指定してから Write を呼ぶ
        public void Prepare() {
            keys = new long[cells.Count];
            cells.Keys.CopyTo(keys, 0);
            Array.Sort(keys);
            styleOf = new int[keys.Length];
            var names = new List<string>();
            var index = new Dictionary<string,int>(StringComparer.Ordinal);
            for (int i = 0; i < keys.Length; i++) {
                string name = cells[keys[i]].Style;
                int n;
                if (!index.TryGetValue(name, out n)) { n = names.Count; index.Add(name, n); names.Add(name); }
                styleOf[i] = n;
            }
            StyleNames = names.ToArray();
            styles = new Style[StyleNames.Length];
        }
        public void SetStyle(int i, int xf, bool wrap, double size, double lineHeight, string format) {
            styles[i] = new Style { Xf = xf, Wrap = wrap, Size = size, LineHeight = lineHeight, Format = string.IsNullOrEmpty(format) ? null : format };
        }
        double ColumnWidth(int c) {
            double w;
            return ColumnWidths.TryGetValue(c, out w) ? w : 8.09;       // 設定していない列は Excel の既定値
        }
        // 折り返しの行数の計算に使う、表示用の文字列
        static string DisplayText(object v, string format) {
            string s = v as string;
            if (s != null) return s;
            if (v is DateTime) return "2026/01/01 00:00:00";
            double d = Convert.ToDouble(v, Inv);
            if (format == "0.00%") return (d * 100).ToString("0.00", Inv) + "%";
            return format != null ? d.ToString("#,##0.00", Inv) : d.ToString(Inv);
        }
        // 折り返し・大きい文字のセルがある行の高さ（明示した行はそのまま）
        SortedDictionary<int,double> Heights() {
            var heights = new SortedDictionary<int,double>(RowHeights);
            for (int i = 0; i < keys.Length; i++) {
                Style st = styles[styleOf[i]];
                if (!st.Wrap && st.Size <= 10.5) continue;
                long key = keys[i];
                int r = (int)(key / 16384), c = (int)(key % 16384);
                object v = st.Wrap ? Unwrap(cells[key].Value) : null;
                if ((v == null && st.Size <= 10.5) || RowHeights.ContainsKey(r) || tallMerges.Contains(key)) continue;
                double h = st.LineHeight;
                if (v != null) {
                    double w = 0;
                    int last;
                    if (!mergedTo.TryGetValue(key, out last)) last = c;
                    for (int k = c; k <= last; k++) w += ColumnWidth(k);
                    int lines = WrapLines(DisplayText(v, st.Format), w, st.Size);
                    h *= lines;
                    if (lines > 1) h += 2.4;
                }
                double old;
                if (h > 14.41 && (!heights.TryGetValue(r, out old) || old < h)) heights[r] = h;
            }
            return heights;
        }
        // 列番号（1 始まり）→ 列の文字（1 → A、27 → AA）
        public static string ColumnName(int c) {
            string s = "";
            for (; c > 0; c = (c - 1) / 26) s = (char)('A' + (c - 1) % 26) + s;
            return s;
        }
        // 行・列 → セル番地（例: B3）
        public static string CellName(int r, int c) { return ColumnName(c) + r.ToString(Inv); }
        static void Row(StringBuilder o, int r, double height, bool open) {
            o.Append("<row r=\"").Append(r).Append('"');
            if (height > 0) o.Append(" ht=\"").Append(Math.Min(409.0, height).ToString("0.0", Inv)).Append("\" customHeight=\"1\"");
            o.Append(open ? ">" : "/>");
        }
        public void Write(StringBuilder o, SharedStrings strings) {
            var names = new Dictionary<int,string>();
            int row = -1;
            using (var heights = Heights().GetEnumerator()) {
                bool more = heights.MoveNext();
                for (int i = 0; i < keys.Length; i++) {
                    int r = (int)(keys[i] / 16384), c = (int)(keys[i] % 16384);
                    if (r != row) {
                        if (row >= 0) o.Append("</row>");
                        for (; more && heights.Current.Key < r; more = heights.MoveNext()) Row(o, heights.Current.Key, heights.Current.Value, false);
                        double height = 0;
                        if (more && heights.Current.Key == r) { height = heights.Current.Value; more = heights.MoveNext(); }
                        Row(o, r, height, true);
                        row = r;
                    }
                    string name;
                    if (!names.TryGetValue(c, out name)) names.Add(c, name = ColumnName(c));
                    o.Append("<c r=\"").Append(name).Append(r).Append("\" s=\"").Append(styles[styleOf[i]].Xf);
                    object v = Unwrap(cells[keys[i]].Value);
                    string s = v as string;
                    if (s != null && s.Length != 0) {
                        if (s.Length > 32000) s = s.Substring(0, 32000) + "…";
                        o.Append("\" t=\"s\"><v>").Append(strings.Add(s)).Append("</v></c>");
                        continue;
                    }
                    if (v is bool) { o.Append("\" t=\"b\"><v>").Append((bool)v ? '1' : '0').Append("</v></c>"); continue; }
                    double d = v == null || s != null ? double.NaN : v is DateTime ? ((DateTime)v).ToOADate() : Convert.ToDouble(v, Inv);
                    if (double.IsNaN(d) || double.IsInfinity(d)) o.Append("\"/>");
                    else o.Append("\"><v>").Append(d.ToString("R", Inv)).Append("</v></c>");
                }
                if (row >= 0) o.Append("</row>");
                for (; more; more = heights.MoveNext()) Row(o, heights.Current.Key, heights.Current.Value, false);
            }
        }
        // 結合の XML。重なる結合は Excel が修復の対象にするため、先に登録したものだけを残す（安全策）
        public string MergeXml() {
            if (merges.Count == 0) return "";
            var covered = new HashSet<long>();
            var o = new StringBuilder();
            int count = 0;
            foreach (int[] m in merges) {
                bool hit = false;
                for (int r = m[0]; r <= m[2] && !hit; r++) for (int c = m[1]; c <= m[3] && !hit; c++) hit = covered.Contains(Key(r, c));
                if (hit) continue;
                for (int r = m[0]; r <= m[2]; r++) for (int c = m[1]; c <= m[3]; c++) covered.Add(Key(r, c));
                o.Append("<mergeCell ref=\"").Append(ColumnName(m[1])).Append(m[0]).Append(':').Append(ColumnName(m[3])).Append(m[2]).Append("\"/>");
                count++;
            }
            return "<mergeCells count=\"" + count + "\">" + o + "</mergeCells>";
        }
    }

    // 1 シートに出力した項目（表の列・項目名・指標・グラフなど）の記録。出力項目一覧（_Items.xlsx）は、この記録から作る
    public sealed class ItemLog {
        struct Entry { public string Section, SectionKey, Kind, Key, Label; public int Row, Col; }
        readonly List<Entry> entries = new List<Entry>();
        public string Section = "", SectionKey = "";    // これから記録する項目がある表・グラフの見出しと、一覧での名前
        public void Add(string kind, string key, string label, int row, int col) {
            entries.Add(new Entry { Section = Section, SectionKey = SectionKey, Kind = kind, Key = key, Label = string.IsNullOrEmpty(label) ? key : label, Row = row, Col = col });
        }
        // 同じ表の同じ項目をまとめ、シートでの位置（行・列。同じ位置は記録した順）に並べる
        public List<ItemGroup> Groups() {
            var groups = new List<ItemGroup>();
            var index = new Dictionary<string,ItemGroup>(StringComparer.Ordinal);
            foreach (Entry e in entries.OrderBy(x => x.Row).ThenBy(x => x.Col)) {
                string id = e.SectionKey + "\t" + e.Kind + "\t" + e.Key;
                ItemGroup g;
                if (!index.TryGetValue(id, out g)) {
                    index.Add(id, g = new ItemGroup { SectionKey = e.SectionKey, Kind = e.Kind, Key = e.Key, Position = e.Row > 0 && e.Col > 0 ? SheetCells.CellName(e.Row, e.Col) : "" });
                    groups.Add(g);
                }
                if (!g.Sections.Contains(e.Section)) g.Sections.Add(e.Section);
                if (!g.Labels.Contains(e.Label)) g.Labels.Add(e.Label);
            }
            return groups;
        }
    }
    public sealed class ItemGroup {
        public string SectionKey, Kind, Key, Position;  // Position: 最初に出てくるセル
        public readonly List<string> Sections = new List<string>(), Labels = new List<string>();
    }
    // 項目の説明（シート・表・項目名・単位・説明・見方・注意点の配列）を探す。
    // 探す順: シート・表 → シート・* → *・表 → *・*（表は、名前の先頭が一致するもの）
    public sealed class ItemDescriptions {
        readonly Dictionary<string,List<string[]>> index = new Dictionary<string,List<string[]>>(StringComparer.Ordinal);
        public ItemDescriptions(object[] entries) {
            foreach (object entry in entries) {
                object[] e = (object[])SheetCells.Unwrap(entry);
                object names = SheetCells.Unwrap(e[2]);
                foreach (object name in names as object[] ?? new[] { names }) {
                    string id = e[0] + "|" + name;
                    List<string[]> list;
                    if (!index.TryGetValue(id, out list)) index.Add(id, list = new List<string[]>());
                    list.Add(new[] { Convert.ToString(e[1]), Convert.ToString(e[3]), Convert.ToString(e[4]), Convert.ToString(e[5]), Convert.ToString(e[6]) });
                }
            }
        }
        // 単位・説明・見方・注意点（なければ null）。{P} などは values の値に置き換える
        public string[] Find(string sheet, string section, string key, System.Collections.IDictionary values) {
            string[] found = null;
            foreach (string s in new[] { sheet, "*" }) {
                List<string[]> list;
                if (!index.TryGetValue(s + "|" + key, out list)) continue;
                found = list.Find(e => e[0] != "*" && section.StartsWith(e[0], StringComparison.Ordinal)) ?? list.Find(e => e[0] == "*");
                if (found != null) break;
            }
            return found == null ? null : found.Skip(1).Select(t => Expand(t, values)).ToArray();
        }
        public static string Expand(string text, System.Collections.IDictionary values) {
            if (text.IndexOf('{') < 0) return text;
            foreach (System.Collections.DictionaryEntry v in values) text = text.Replace((string)v.Key, Convert.ToString(v.Value, Inv));
            return text;
        }
    }

    // グラフの系列に埋め込む値（Excel が再計算する前の表示用）の XML。$null・NaN の点は省く
    public static string ChartCache(System.Collections.IList values, bool text, string format) {
        var o = new StringBuilder(text ? "<c:strCache>" : "<c:numCache><c:formatCode>" + Escape(format) + "</c:formatCode>");
        o.Append("<c:ptCount val=\"").Append(values.Count).Append("\"/>");
        for (int i = 0; i < values.Count; i++) {
            object v = SheetCells.Unwrap(values[i]);
            if (v == null) continue;
            string s;
            if (text) s = Escape(Convert.ToString(v, Inv));
            else {
                double d = Convert.ToDouble(v, Inv);
                if (double.IsNaN(d) || double.IsInfinity(d)) continue;
                s = d.ToString("R", Inv);
            }
            o.Append("<c:pt idx=\"").Append(i).Append("\"><c:v>").Append(s).Append("</c:v></c:pt>");
        }
        return o.Append(text ? "</c:strCache>" : "</c:numCache>").ToString();
    }
}
'@
# C# の補助（$script:CoreSource）を使えるようにする。
# コンパイルには 0.5 秒前後かかるため、できた DLL を %LOCALAPPDATA%\JMeterScrnReport\cache に残し、次回からはそれを読み込む。
# ファイル名は「.NET の版_ソースのハッシュ値」で、どちらかが変わると作り直す（同じ版の古い DLL は消す）。
# 保存や読み込みができない環境（書き込みの権限がない・DLL の実行が制限されているなど）では、毎回メモリの中でコンパイルする
function Initialize-Core {
    Add-Type -AssemblyName System.IO.Compression
    if ('ScrnArr' -as [type]) { return }
    $options = @{ TypeDefinition = $script:CoreSource }
    # Windows PowerShell 5.1 は、既定で参照しないライブラリを指定する（PowerShell 7 は .NET の全ライブラリを参照する）
    if ($PSVersionTable.PSVersion.Major -lt 6) { $options.ReferencedAssemblies = @('System.Core', 'System.Xml') }
    $tmp = $null
    try {
        if ($env:LOCALAPPDATA) {
            $dir = [System.IO.Path]::Combine($env:LOCALAPPDATA, 'JMeterScrnReport', 'cache')
            $sha = [System.Security.Cryptography.SHA256]::Create()
            try { $hash = $sha.ComputeHash([System.Text.Encoding]::UTF8.GetBytes($script:CoreSource)) } finally { $sha.Dispose() }
            $runtime = 'ScrnArr_' + [Environment]::Version + '_'
            $dll = [System.IO.Path]::Combine($dir, $runtime + [BitConverter]::ToString($hash, 0, 8).Replace('-', '') + '.dll')
            if (-not [System.IO.File]::Exists($dll)) {
                [void][System.IO.Directory]::CreateDirectory($dir)
                $tmp = [System.IO.Path]::Combine($dir, 'tmp_' + [Guid]::NewGuid().ToString('N') + '.dll')
                Add-Type @options -OutputAssembly $tmp -OutputType Library
                # 同時に起動した別のレポート作成が先に保存していた場合は、そちらを使う
                try { [System.IO.File]::Move($tmp, $dll) } catch { if (-not [System.IO.File]::Exists($dll)) { throw } }
                foreach ($old in [System.IO.Directory]::GetFiles($dir, $runtime + '*.dll')) {
                    if ($old -ne $dll) { try { [System.IO.File]::Delete($old) } catch { } }
                }
            }
            [void][System.Reflection.Assembly]::LoadFrom($dll)
        }
    } catch {
        # 下で、メモリの中でコンパイルする
    } finally {
        if ($tmp -and [System.IO.File]::Exists($tmp)) { try { [System.IO.File]::Delete($tmp) } catch { } }
    }
    if (-not ('ScrnArr' -as [type])) { Add-Type @options }
}

$script:Version = '2.0.0'
$script:ToolName = 'jmeter_report.ps1'
$script:ScriptDir = if ($PSScriptRoot) { $PSScriptRoot } else { (Get-Location).Path }
$script:Inv = [System.Globalization.CultureInfo]::InvariantCulture
$script:Ord = [System.StringComparison]::Ordinal
$script:GuideName = 'JMeter_Report_Metrics_Guide'

# ---- 配色（モノトーン基調）。文字色・アクセント・警告/注意の 3 色と、白・グレーの塗りだけを使う
$script:CText = '333333'      # 文字色（濃いグレー）
$script:CAccent = '1A2B4C'    # アクセント（ミッドナイトネイビー）
$script:CWarn = '800020'      # 警告・注意（バーガンディ）
$script:CWhite = 'FFFFFF'
$script:CFill = 'F2F2F2'      # 見出し・キーのセル
$script:CZebra = 'F7F7F7'     # 表の 1 行おきの塗り
$script:CSub = 'EBEBEB'       # 小計の行
$script:CLine = 'C8C8C8'      # 罫線
$script:FontName = 'Meiryo UI'

# ============================================================================= 共通: 文字列・数値

# [INFO] の行を表示する
function Write-Info([string]$m) { Write-Host ('[INFO] ' + $m) }
# [WARN] の行を表示する
function Write-Warn([string]$m) { Write-Host ('[WARN] ' + $m) -ForegroundColor Yellow }
# 利用者に伝える入力・操作の誤り（[ERROR] として表示）の例外を作る
function New-ToolError([string]$m) { return [System.InvalidOperationException]::new($m) }
# XML に書けるようにエスケープする（書けない制御文字・対になっていないサロゲートは除く）
function XEsc([string]$s) { return [ScrnArr]::Escape($s) }
# 相対パス → 絶対パス（存在しないパスでもよい）
function FullPath([string]$p) { return $ExecutionContext.SessionState.Path.GetUnresolvedProviderPathFromPSPath($p) }
# 改行・連続する空白を 1 つの空白にして 1 行にする（$max 文字を超える分は … で省略）
function OneLine([string]$s, [int]$max = 300) { return [ScrnArr]::OneLine($s, $max) }
$script:NonZeroDigits = [char[]]'123456789'
# 数値 → 表示形式（$fmt）の文字列。表示の桁で 0 に丸まる負の値は「-0.0」ではなく「0.0」と書く
# （PowerShell 7 の .NET は -0.04 を '-0.0' と書き、Windows PowerShell 5.1 は '0.0' と書く。どちらでも同じ表示にする）
function Format-Num([double]$v, [string]$fmt) {
    $s = $v.ToString($fmt, $script:Inv)
    # 0 の数字だけの負の表示（-0・-0.0 など）だけを対象にする（-∞ などの符号は残す）
    if ($s.Length -gt 1 -and $s[0] -eq [char]'-' -and $s.IndexOf([char]'0') -gt 0 -and $s.IndexOfAny($script:NonZeroDigits) -lt 0) { $s = $s.Substring(1) }
    return $s
}
# 数値 → 整数の表示（3 桁区切り。$null は -）
function N0($v) { if ($null -eq $v) { return '-' }; return (Format-Num ([double]$v) '#,##0') }
# 判定基準は小数指定もそのまま表示する。小数は 15 桁（double の精度）で書く: 計算した値（基準の 80% など）の 2 進数の誤差を、
# PowerShell 7 の既定（往復できる最短の桁）のように「2000.2400000000002」と書かない
function Format-Limit([double]$v) { return $v.ToString('#,##0.##########', $script:Inv) }
# 数値 → 小数 1 桁の表示（3 桁区切り。$null は -）
function N1($v) { if ($null -eq $v) { return '-' }; return (Format-Num ([double]$v) '#,##0.0') }
# 数値 → 小数 2 桁の表示（3 桁区切り。$null は -）
function N2($v) { if ($null -eq $v) { return '-' }; return (Format-Num ([double]$v) '#,##0.00') }
function Ms($v) {
    # 応答時間（ms）の表示: 100ms 以上は整数、未満は小数 1 桁
    if ($null -eq $v) { return '-' }
    $d = [double]$v
    if ([Math]::Abs($d) -ge 100) { return (Format-Num $d '#,##0') + ' ms' }
    return (Format-Num $d '#,##0.0') + ' ms'
}
function Pc($ratio, [int]$dec = 2) {
    # 比率（0.0123）→ 1.23%。小数 2 桁（既定）の表示では、0.01% 未満は小数 3 桁で書く。
    # 0 でない値は、指定の桁（$dec）で 0 に丸まる場合（0.000%・0.0%・0% になる場合）、0 でない桁が出るまで桁を増やす
    # （0.0001% のエラー率を 0.000% と書かない。大きい値ほど 0 と表示されることもない）
    if ($null -eq $ratio) { return '-' }
    $p = [double]$ratio * 100
    $d = $dec
    if ($p -gt 0 -and $p -lt 0.01 -and $d -eq 2) { $d = 3 }
    $s = Format-Num $p ('0.' + ('0' * $d))
    while ($p -ne 0 -and $d -lt 12 -and $s.IndexOfAny($script:NonZeroDigits) -lt 0) {
        $d++
        $s = Format-Num $p ('0.' + ('0' * $d))
    }
    return ($s + '%')
}
function SgnPc([double]$pct) {
    # 変化率（%）→ +12.3%。表示の桁で 0.0 に丸まる値は、符号を付けずに 0.0% と書く（+0.0%・-0.0% と書かない）
    $s = Format-Num $pct '0.0'
    if ($pct -gt 0 -and $s.IndexOfAny($script:NonZeroDigits) -ge 0) { $s = '+' + $s }
    return $s + '%'
}
# スループット（件/秒）の表示
function Tps($v) { if ($null -eq $v) { return '-' }; return (Format-Num ([double]$v) '#,##0.00') + ' 件/秒' }
function Format-Throughput($value, [bool]$screen) {
    if ($null -eq $value) { return '算出不可（計測時間が 0 秒）' }
    if ($screen) { return (N1 ($value * 60)) + ' 件/分' }
    return (Tps $value)
}
# 1 秒未満の正の秒数 → ミリ秒（0 秒と件数/秒が矛盾して見えないようにする）
function Get-SubSecondMs([double]$sec) {
    $ms = [int](Round-HalfUp ($sec * 1000))
    if ($ms -lt 1) { $ms = 1 }
    return $ms
}
# 秒 → h:mm:ss（1 秒未満は 0:00:00.mmm。四捨五入で 1000 ms になる値は 1 秒）
function Hms([double]$sec) {
    if ($sec -lt 0) { $sec = 0 }
    if ($sec -gt 0 -and $sec -lt 1) {
        $ms = Get-SubSecondMs $sec
        if ($ms -lt 1000) { return ('0:00:00.' + $ms.ToString('000', $script:Inv)) }
        $sec = 1
    }
    $s = [long](Round-HalfUp $sec)
    return [string]::Format($script:Inv, '{0}:{1:00}:{2:00}', [long][Math]::Floor($s / 3600), [long][Math]::Floor(($s % 3600) / 60), $s % 60)
}
function DurJa([double]$sec) {
    # 3725 → 1 時間 2 分 5 秒。1 秒未満はミリ秒（0 秒へ丸めない。四捨五入で 1000 ms になる値は 1 秒）
    if ($sec -gt 0 -and $sec -lt 1) {
        $ms = Get-SubSecondMs $sec
        if ($ms -lt 1000) { return ($ms.ToString($script:Inv) + ' ミリ秒') }
        $sec = 1
    }
    # 0 を double にする。[Math]::Max(0, 2.5) は int 側に束縛され、2.5 が先に 2 へ丸まる
    $s = [long](Round-HalfUp ([Math]::Max(0.0, [double]$sec)))
    $h = [long][Math]::Floor($s / 3600); $m = [long][Math]::Floor(($s % 3600) / 60); $x = $s % 60
    if ($h -gt 0) { return ('{0} 時間 {1} 分 {2} 秒' -f $h, $m, $x) }
    if ($m -gt 0) { return ('{0} 分 {1} 秒' -f $m, $x) }
    return ('{0} 秒' -f $x)
}
# エポックミリ秒 → ローカル時刻の日時（範囲外は安全な境界に丸める）
function FromEpoch([long]$ms) {
    if ($ms -lt 0L) { $ms = 0L }
    elseif ($ms -gt 253402214400000L) { $ms = 253402214400000L }
    return [DateTimeOffset]::FromUnixTimeMilliseconds($ms).ToLocalTime().DateTime
}
# エポックミリ秒 → yyyy/MM/dd HH:mm:ss
function DtText([long]$ms) { return (FromEpoch $ms).ToString('yyyy/MM/dd HH:mm:ss', $script:Inv) }
function ParseD([string]$s) {
    # 数値文字列 → double（空・不正は $null）
    if ($null -eq $s) { return $null }
    $t = $s.Trim()
    if ($t.Length -eq 0) { return $null }
    $d = 0.0
    if ([double]::TryParse($t, [System.Globalization.NumberStyles]::Float, $script:Inv, [ref]$d) -and
        -not [double]::IsNaN($d) -and -not [double]::IsInfinity($d)) { return $d }
    return $null
}
# 割り算（どちらかが $null、または 0 で割る場合は $null）
function Div($a, $b) { if ($null -eq $a -or $null -eq $b -or [double]$b -eq 0) { return $null }; return [double]$a / [double]$b }
# 四捨五入（0.5 は 0 から遠い側。2.5 → 3、0.02625 を小数 4 桁で 0.0263）。
# [Math]::Round の既定は偶数側で、2.5 秒が 2 秒、0.02625 件/秒が 0.0262 件/秒になる。
# レポートの値は、学校で習う四捨五入（Java の HALF_UP と同じ）にそろえる。
function Round-HalfUp($v, [int]$digits = 0) { return [Math]::Round([double]$v, $digits, [System.MidpointRounding]::AwayFromZero) }

# ---- 文字コードの判別（BOM → UTF-8 として正しいか → CP932）
function Get-Cp932 {
    # PowerShell 7（.NET）では、コードページの文字コードを登録してから使う
    try { return [System.Text.Encoding]::GetEncoding(932) } catch { }
    try {
        [System.Text.Encoding]::RegisterProvider([System.Text.CodePagesEncodingProvider]::Instance)
        return [System.Text.Encoding]::GetEncoding(932)
    } catch { }
    return [System.Text.UTF8Encoding]::new($false)
}
# ファイルの文字コードを判別する（BOM → UTF-8 として正しいか → CP932）。$limit > 0 のときは先頭の $limit バイトだけ調べる
function Get-TextEncoding([string]$path, [long]$limit = 0) {
    $fs = [System.IO.File]::OpenRead($path)
    try {
        $head = [byte[]]::new(4)
        $n = $fs.Read($head, 0, 4)
        if ($n -ge 3 -and $head[0] -eq 0xEF -and $head[1] -eq 0xBB -and $head[2] -eq 0xBF) { return [System.Text.UTF8Encoding]::new($false) }
        if ($n -ge 2 -and $head[0] -eq 0xFF -and $head[1] -eq 0xFE) { return [System.Text.Encoding]::Unicode }
        if ($n -ge 2 -and $head[0] -eq 0xFE -and $head[1] -eq 0xFF) { return [System.Text.Encoding]::BigEndianUnicode }
        $fs.Position = 0
        if ([ScrnArr]::IsUtf8($fs, $limit)) { return [System.Text.UTF8Encoding]::new($false) }
        return (Get-Cp932)
    } finally {
        $fs.Dispose()
    }
}
# ファイル全体を、判別した文字コードで読む（先頭の BOM は除く）
function Read-AllText([string]$path) {
    $enc = Get-TextEncoding $path
    $t = [System.IO.File]::ReadAllText($path, $enc)
    if ($t.Length -gt 0 -and $t[0] -eq [char]0xFEFF) { $t = $t.Substring(1) }
    return $t
}


$script:LineH = @{ 8 = 11.4; 9 = 12.6; 10 = 14.4; 11 = 15.0; 12 = 16.2; 14 = 18.6; 16 = 22.8; 18 = 24.6; 20 = 27.0; 22 = 30.0; 24 = 31.8; 28 = 38.4 }
# フォントサイズ → 1 行の高さ（ポイント。Excel の実測値、無いサイズは 1.36 倍）
function Get-LineH([double]$sz) {
    $k = [int][Math]::Round($sz)
    if ($script:LineH.ContainsKey($k)) { return [double]$script:LineH[$k] }
    return [Math]::Round($sz * 1.36, 1)
}

# ============================================================================= xlsx: スタイル
$script:NumFmts = @{
    'int' = '#,##0'; 'd1' = '#,##0.0'; 'd2' = '#,##0.00'; 'd3' = '0.000'; 'd4' = '#,##0.0000';
    'pct' = '0.00%'; 'pct1' = '0.0%'; 'pct3' = '0.000%'; 'spct' = '+0.00%;-0.00%;0.00%';
    'dt' = 'yyyy/mm/dd hh:mm:ss'; 'tm' = 'hh:mm:ss'; 'dur' = '[h]:mm:ss'; 'sd2' = '+#,##0.00;-#,##0.00;0.00';
    'x2' = '0.00"倍"'; 'txt' = '@'
}
# 日時（表示形式 dt）の列の幅の最小値（結合した列の幅の合計。Excel の列幅の単位）。日時は数値のため、列の幅が
# 足りないと Excel は「########」と表示する。日時の文字列の幅（約 18.3。Meiryo UI 10pt の実測値）に、表示倍率
# （既定 90%）・画面の拡大率による文字の幅の違いを見込んだ余裕（約 2 割）を加える
$script:DtMinW = 22
$script:StyleCache = @{}
# スタイル名（'td.r.int' のように「基本.修飾.修飾」と書く）→ フォント・塗り・罫線・表示形式・配置の設定
function Resolve-Style([string]$name) {
    if ($script:StyleCache.ContainsKey($name)) { return $script:StyleCache[$name] }
    $t = $name.Split('.')
    $s = @{ sz = 10.0; b = $false; i = $false; u = $false; color = $script:CText; fill = $null; border = 'none'; nf = $null
        h = $null; v = 'center'; wrap = $false; indent = 0 }
    switch -CaseSensitive ($t[0]) {
        'td' { $s.border = 'thin' }
        'th' { $s.b = $true; $s.color = $script:CWhite; $s.fill = $script:CAccent; $s.border = 'th'; $s.h = 'center'; $s.wrap = $true }
        'tot' { $s.b = $true; $s.fill = $script:CFill; $s.border = 'tot' }
        'sub' { $s.b = $true; $s.fill = $script:CSub; $s.border = 'thin' }
        'kvk' { $s.b = $true; $s.fill = $script:CFill; $s.border = 'thin'; $s.wrap = $true }
        'kvv' { $s.border = 'thin'; $s.wrap = $true }
        'title' { $s.sz = 18; $s.b = $true; $s.color = $script:CAccent }
        'h2' { $s.sz = 12; $s.b = $true; $s.color = $script:CAccent; $s.border = 'h2' }
        'h3' { $s.b = $true; $s.color = $script:CAccent }
        'note' { $s.sz = 9; $s.wrap = $true; $s.v = 'top' }
        'kpil' { $s.sz = 9; $s.fill = $script:CFill; $s.border = 'kpiTop'; $s.h = 'center' }
        'kpiv' { $s.sz = 18; $s.b = $true; $s.color = $script:CAccent; $s.fill = $script:CFill; $s.border = 'kpiMid'; $s.h = 'center' }
        'kpiu' { $s.sz = 9; $s.fill = $script:CFill; $s.border = 'kpiBot'; $s.h = 'center'; $s.wrap = $true }
        'vok' { $s.sz = 24; $s.b = $true; $s.color = $script:CWhite; $s.fill = $script:CAccent; $s.border = 'vok'; $s.h = 'center' }
        'vng' { $s.sz = 24; $s.b = $true; $s.color = $script:CWarn; $s.fill = $script:CFill; $s.border = 'vng'; $s.h = 'center' }
        'vtx' { $s.wrap = $true; $s.border = 'thin' }
        'link' { $s.u = $true; $s.color = $script:CAccent }
        'cover' { $s.sz = 20; $s.b = $true; $s.color = $script:CAccent }
        default { }
    }
    for ($k = 1; $k -lt $t.Length; $k++) {
        $m = $t[$k]
        if ($script:NumFmts.ContainsKey($m)) { $s.nf = $script:NumFmts[$m]; continue }
        switch -CaseSensitive ($m) {
            'l' { $s.h = 'left' }
            'c' { $s.h = 'center' }
            'r' { $s.h = 'right' }
            'top' { $s.v = 'top' }
            'wrap' { $s.wrap = $true }
            'w' { $s.color = $script:CWarn }
            'wb' { $s.color = $script:CWarn; $s.b = $true }
            'b' { $s.b = $true }
            'nv' { $s.color = $script:CAccent }
            'nvb' { $s.color = $script:CAccent; $s.b = $true }
            'wh' { $s.color = $script:CWhite }
            'i' { $s.i = $true }
            'z' { if ($null -eq $s.fill) { $s.fill = $script:CZebra } }
            'g' { $s.fill = $script:CFill }
            'nf' { $s.fill = $null }
            's9' { $s.sz = 9 }
            's11' { $s.sz = 11 }
            's12' { $s.sz = 12 }
            's14' { $s.sz = 14 }
            's16' { $s.sz = 16 }
            's20' { $s.sz = 20 }
            'ind1' { $s.indent = 1 }
            'ind2' { $s.indent = 2 }
            'link' { $s.u = $true; $s.color = $script:CAccent }
            'nb' { $s.border = 'none' }
            'bb' { $s.border = 'bottom' }
            default { }
        }
    }
    if ($s.indent -gt 0 -and $null -eq $s.h) { $s.h = 'left' }
    $script:StyleCache[$name] = $s
    return $s
}
# 罫線の種類 → styles.xml の <border>
function Border-Xml([string]$kind) {
    $L = $script:CLine
    $sides = @{}
    switch ($kind) {
        'thin' { $sides = @{ left = @('thin', $L); right = @('thin', $L); top = @('thin', $L); bottom = @('thin', $L) } }
        'th' { $sides = @{ left = @('thin', '4A5A78'); right = @('thin', '4A5A78'); top = @('thin', $script:CAccent); bottom = @('thin', $script:CAccent) } }
        'tot' { $sides = @{ left = @('thin', $L); right = @('thin', $L); top = @('medium', $script:CAccent); bottom = @('thin', $L) } }
        'h2' { $sides = @{ bottom = @('medium', $script:CAccent) } }
        'bottom' { $sides = @{ bottom = @('thin', $L) } }
        'kpiTop' { $sides = @{ left = @('thin', $L); right = @('thin', $L); top = @('medium', $script:CAccent) } }
        'kpiMid' { $sides = @{ left = @('thin', $L); right = @('thin', $L) } }
        'kpiBot' { $sides = @{ left = @('thin', $L); right = @('thin', $L); bottom = @('thin', $L) } }
        'vok' { $sides = @{ left = @('medium', $script:CAccent); right = @('medium', $script:CAccent); top = @('medium', $script:CAccent); bottom = @('medium', $script:CAccent) } }
        'vng' { $sides = @{ left = @('medium', $script:CWarn); right = @('medium', $script:CWarn); top = @('medium', $script:CWarn); bottom = @('medium', $script:CWarn) } }
        default { }
    }
    $o = '<border>'
    foreach ($side in @('left', 'right', 'top', 'bottom')) {
        if ($sides.ContainsKey($side)) { $o += '<' + $side + ' style="' + $sides[$side][0] + '"><color rgb="FF' + $sides[$side][1] + '"/></' + $side + '>' }
        else { $o += '<' + $side + '/>' }
    }
    return $o + '<diagonal/></border>'
}
# ブックのスタイル表（フォント・塗り・罫線・表示形式・セルの書式の一覧）を作る
function New-StyleTable {
    $t = @{
        Fonts = [System.Collections.Generic.List[string]]::new(); FontIx = @{}
        Fills = [System.Collections.Generic.List[string]]::new(); FillIx = @{}
        Borders = [System.Collections.Generic.List[string]]::new(); BorderIx = @{}
        NumFmts = [System.Collections.Generic.List[string]]::new(); NumFmtIx = @{}
        Xfs = [System.Collections.Generic.List[string]]::new(); XfIx = @{}
    }
    $t.Fills.Add('<fill><patternFill patternType="none"/></fill>')
    $t.Fills.Add('<fill><patternFill patternType="gray125"/></fill>')
    [void](Get-XfIndex $t 'n')
    return $t
}
# スタイル名 → セルの書式の番号（初めてのスタイルはスタイル表に追加する）
function Get-XfIndex($t, [string]$name) {
    if ($t.XfIx.ContainsKey($name)) { return $t.XfIx[$name] }
    $s = Resolve-Style $name
    $fk = [string]::Format($script:Inv, '{0}|{1}|{2}|{3}|{4}', $s.sz, $s.b, $s.i, $s.u, $s.color)
    if (-not $t.FontIx.ContainsKey($fk)) {
        $x = '<font>'
        if ($s.b) { $x += '<b/>' }
        if ($s.i) { $x += '<i/>' }
        if ($s.u) { $x += '<u/>' }
        $x += '<sz val="' + ([double]$s.sz).ToString($script:Inv) + '"/><color rgb="FF' + $s.color + '"/><name val="' + $script:FontName + '"/><family val="3"/><charset val="128"/></font>'
        $t.FontIx[$fk] = $t.Fonts.Count
        $t.Fonts.Add($x)
    }
    $fillId = 0
    if ($s.fill) {
        if (-not $t.FillIx.ContainsKey($s.fill)) {
            $t.FillIx[$s.fill] = $t.Fills.Count
            $t.Fills.Add('<fill><patternFill patternType="solid"><fgColor rgb="FF' + $s.fill + '"/><bgColor indexed="64"/></patternFill></fill>')
        }
        $fillId = $t.FillIx[$s.fill]
    }
    if (-not $t.BorderIx.ContainsKey($s.border)) {
        $t.BorderIx[$s.border] = $t.Borders.Count
        $t.Borders.Add((Border-Xml $s.border))
    }
    $numId = 0
    if ($s.nf) {
        if (-not $t.NumFmtIx.ContainsKey($s.nf)) {
            $t.NumFmtIx[$s.nf] = 164 + $t.NumFmts.Count
            $t.NumFmts.Add('<numFmt numFmtId="' + (164 + $t.NumFmts.Count) + '" formatCode="' + (XEsc $s.nf) + '"/>')
        }
        $numId = $t.NumFmtIx[$s.nf]
    }
    $a = [System.Collections.Generic.List[string]]::new()
    if ($s.h) { $a.Add('horizontal="' + $s.h + '"') }
    if ($s.v) { $a.Add('vertical="' + $s.v + '"') }
    if ($s.wrap) { $a.Add('wrapText="1"') }
    if ($s.indent -gt 0) { $a.Add('indent="' + $s.indent + '"') }
    $x = '<xf numFmtId="' + $numId + '" fontId="' + $t.FontIx[$fk] + '" fillId="' + $fillId + '" borderId="' + $t.BorderIx[$s.border] + '" xfId="0"'
    if ($numId -ne 0) { $x += ' applyNumberFormat="1"' }
    $x += ' applyFont="1" applyFill="1" applyBorder="1"'
    if ($a.Count -gt 0) { $x += ' applyAlignment="1"><alignment ' + ($a -join ' ') + '/></xf>' } else { $x += '/>' }
    $t.XfIx[$name] = $t.Xfs.Count
    $t.Xfs.Add($x)
    return $t.XfIx[$name]
}
# styles.xml を作る
function Get-StylesXml($t) {
    $o = [System.Text.StringBuilder]::new()
    [void]$o.Append('<?xml version="1.0" encoding="UTF-8" standalone="yes"?>' + "`n")
    [void]$o.Append('<styleSheet xmlns="http://schemas.openxmlformats.org/spreadsheetml/2006/main">')
    if ($t.NumFmts.Count -gt 0) { [void]$o.Append('<numFmts count="' + $t.NumFmts.Count + '">' + ($t.NumFmts -join '') + '</numFmts>') }
    [void]$o.Append('<fonts count="' + $t.Fonts.Count + '">' + ($t.Fonts -join '') + '</fonts>')
    [void]$o.Append('<fills count="' + $t.Fills.Count + '">' + ($t.Fills -join '') + '</fills>')
    [void]$o.Append('<borders count="' + $t.Borders.Count + '">' + ($t.Borders -join '') + '</borders>')
    [void]$o.Append('<cellStyleXfs count="1"><xf numFmtId="0" fontId="0" fillId="0" borderId="0"/></cellStyleXfs>')
    [void]$o.Append('<cellXfs count="' + $t.Xfs.Count + '">' + ($t.Xfs -join '') + '</cellXfs>')
    [void]$o.Append('<cellStyles count="1"><cellStyle name="Normal" xfId="0" builtinId="0"/></cellStyles>')
    [void]$o.Append('<dxfs count="0"/><tableStyles count="0" defaultTableStyle="TableStyleMedium2" defaultPivotStyle="PivotStyleLight16"/>')
    [void]$o.Append('</styleSheet>')
    return $o.ToString()
}

# ============================================================================= xlsx: シート
function New-Book([string]$title) {
    return @{ Title = $title; Sheets = [System.Collections.Generic.List[object]]::new() }
}
# ブックにシートを追加する（セル・列幅・行の高さ・結合・リンク・グラフ・固定行などの入れ物）
function New-Sheet($book, [string]$name) {
    $cells = [ScrnArr+SheetCells]::new()
    $sh = @{
        Name = $name
        Cells = $cells; ColW = $cells.ColumnWidths; RowH = $cells.RowHeights
        Links = [System.Collections.Generic.List[object]]::new()
        Charts = [System.Collections.Generic.List[object]]::new()
        DataBars = [System.Collections.Generic.List[object]]::new()
        Toc = [System.Collections.Generic.List[string]]::new()
        # 出力した項目の記録（表の列・項目名・主要指標・グラフなど）。出力項目一覧（_Items.xlsx）はこの記録から作る
        Items = [ScrnArr+ItemLog]::new()
        FreezeRows = 0; FreezeCols = 0
        Filter = $null; PrintRows = $null; TabColor = $null; Zoom = 90
        Landscape = $true
    }
    $book.Sheets.Add($sh)
    return $sh
}
# セルに値とスタイル名を設定する（値: 文字列・数値・真偽値・日時・$null）
function SetC($sh, [int]$r, [int]$c, $v, [string]$st = 'n') { $sh.Cells.Set($r, $c, $v, $st) }
# 結合セルに値とスタイル名を設定する
function SetM($sh, [int]$r1, [int]$c1, [int]$r2, [int]$c2, $v, [string]$st = 'n') { $sh.Cells.SetRange($r1, $c1, $r2, $c2, $v, $st) }
# 列幅を設定する
function SetW($sh, [int]$c, [double]$w) { $sh.ColW[$c] = $w }
# 列 $c1 から順に列幅を設定する
function SetWs($sh, [int]$c1, $widths) { $c = $c1; foreach ($w in $widths) { $sh.ColW[$c] = [double]$w; $c++ } }
# 行の高さを設定する（設定した行は自動計算しない）
function SetH($sh, [int]$r, [double]$h) { $sh.RowH[$r] = $h }
# 行・列 → セル番地（例: B3）
function CRef([int]$r, [int]$c) { return [ScrnArr+SheetCells]::CellName($r, $c) }
function ARef($sh, [int]$r1, [int]$c1, [int]$r2, [int]$c2) {
    # グラフの参照式: 'シート名'!$B$5:$B$20
    return "'" + $sh.Name.Replace("'", "''") + "'!`$" + [ScrnArr+SheetCells]::ColumnName($c1) + '$' + $r1 + ':$' + [ScrnArr+SheetCells]::ColumnName($c2) + '$' + $r2
}
# 列幅（設定していない列は Excel の既定値）
function Get-ColWidth($sh, [int]$c) { if ($sh.ColW.ContainsKey($c)) { return $sh.ColW[$c] }; return 8.09 }
# 列 $c1 ～ $c2（結合して 1 つの値を表示する列）の幅の合計が $min に満たない場合は、足りない分を各列に等分して広げる
function Set-MinWidth($sh, [int]$c1, [int]$c2, [double]$min) {
    $w = 0.0
    for ($c = $c1; $c -le $c2; $c++) { $w += Get-ColWidth $sh $c }
    if ($w -ge $min) { return }
    $add = ($min - $w) / ($c2 - $c1 + 1)
    for ($c = $c1; $c -le $c2; $c++) { SetW $sh $c ((Get-ColWidth $sh $c) + $add) }
}

# シートの XML（表示設定・列幅・行とセル・フィルタ・結合・データバー・リンク・印刷設定・グラフへの参照）を作る
function Get-SheetXml($sh, $sst, $styles, [int]$sheetNo, [bool]$selected, [bool]$hasDrawing) {
    $o = [System.Text.StringBuilder]::new()
    [void]$o.Append('<?xml version="1.0" encoding="UTF-8" standalone="yes"?>' + "`n")
    [void]$o.Append('<worksheet xmlns="http://schemas.openxmlformats.org/spreadsheetml/2006/main" xmlns:r="http://schemas.openxmlformats.org/officeDocument/2006/relationships">')
    [void]$o.Append('<sheetPr>')
    if ($sh.TabColor) { [void]$o.Append('<tabColor rgb="FF' + $sh.TabColor + '"/>') }
    [void]$o.Append('<pageSetUpPr fitToPage="1"/></sheetPr>')
    [void]$o.Append('<dimension ref="A1:' + (CRef $sh.Cells.MaxRow $sh.Cells.MaxCol) + '"/>')
    $sel = ''
    if ($selected) { $sel = ' tabSelected="1"' }
    [void]$o.Append('<sheetViews><sheetView showGridLines="0"' + $sel + ' zoomScale="' + $sh.Zoom + '" zoomScaleNormal="' + $sh.Zoom + '" workbookViewId="0">')
    $fr = [int]$sh.FreezeRows
    $fc = [int]$sh.FreezeCols
    if ($fr -gt 0 -or $fc -gt 0) {
        $tl = CRef ($fr + 1) ($fc + 1)
        if ($fr -gt 0 -and $fc -gt 0) {
            [void]$o.Append('<pane xSplit="' + $fc + '" ySplit="' + $fr + '" topLeftCell="' + $tl + '" activePane="bottomRight" state="frozen"/>')
            [void]$o.Append('<selection pane="topRight"/><selection pane="bottomLeft"/><selection pane="bottomRight" activeCell="' + $tl + '" sqref="' + $tl + '"/>')
        } elseif ($fr -gt 0) {
            [void]$o.Append('<pane ySplit="' + $fr + '" topLeftCell="' + $tl + '" activePane="bottomLeft" state="frozen"/>')
            [void]$o.Append('<selection pane="bottomLeft" activeCell="' + $tl + '" sqref="' + $tl + '"/>')
        } else {
            [void]$o.Append('<pane xSplit="' + $fc + '" topLeftCell="' + $tl + '" activePane="topRight" state="frozen"/>')
            [void]$o.Append('<selection pane="topRight" activeCell="' + $tl + '" sqref="' + $tl + '"/>')
        }
    } else {
        [void]$o.Append('<selection activeCell="A1" sqref="A1"/>')
    }
    [void]$o.Append('</sheetView></sheetViews>')
    [void]$o.Append('<sheetFormatPr defaultRowHeight="14.4"/>')
    if ($sh.ColW.Count -gt 0) {
        [void]$o.Append('<cols>')
        $cols = [System.Collections.Generic.List[int]]::new()
        foreach ($c in $sh.ColW.Keys) { $cols.Add($c) }
        $cols.Sort()
        foreach ($c in $cols) { [void]$o.Append('<col min="' + $c + '" max="' + $c + '" width="' + ([double]$sh.ColW[$c]).ToString('0.##', $script:Inv) + '" customWidth="1"/>') }
        [void]$o.Append('</cols>')
    }
    [void]$o.Append('<sheetData>')
    $cells = $sh.Cells
    $cells.Prepare()
    for ($i = 0; $i -lt $cells.StyleNames.Length; $i++) {
        $name = $cells.StyleNames[$i]
        $s = Resolve-Style $name
        $cells.SetStyle($i, (Get-XfIndex $styles $name), $s.wrap, $s.sz, (Get-LineH $s.sz), $s.nf)
    }
    $cells.Write($o, $sst)
    [void]$o.Append('</sheetData>')
    if ($sh.Filter) { [void]$o.Append('<autoFilter ref="' + $sh.Filter + '"/>') }
    [void]$o.Append($cells.MergeXml())
    $prio = 1
    foreach ($db in $sh.DataBars) {
        [void]$o.Append('<conditionalFormatting sqref="' + $db[0] + '"><cfRule type="dataBar" priority="' + $prio + '"><dataBar><cfvo type="num" val="0"/><cfvo type="max"/><color rgb="FF' + $db[1] + '"/></dataBar></cfRule></conditionalFormatting>')
        $prio++
    }
    if ($sh.Links.Count -gt 0) {
        [void]$o.Append('<hyperlinks>')
        foreach ($l in $sh.Links) {
            # リンク先: @(セル, シート名) はそのシートの A1、@(セル, シート名, 番地) はそのシートの指定したセル
            # （@(セル, シート名, 番地, 表示する文字) は表示する文字も指定）
            $cell = 'A1'
            if ($l.Count -gt 2 -and $l[2]) { $cell = [string]$l[2] }
            $disp = [string]$l[1]
            if ($l.Count -gt 3 -and $l[3]) { $disp = [string]$l[3] }
            [void]$o.Append('<hyperlink ref="' + $l[0] + '" location="' + (XEsc ("'" + ([string]$l[1]).Replace("'", "''") + "'!" + $cell)) + '" display="' + (XEsc $disp) + '"/>')
        }
        [void]$o.Append('</hyperlinks>')
    }
    [void]$o.Append('<pageMargins left="0.4" right="0.4" top="0.55" bottom="0.55" header="0.25" footer="0.25"/>')
    $orient = 'landscape'
    if (-not $sh.Landscape) { $orient = 'portrait' }
    [void]$o.Append('<pageSetup paperSize="9" orientation="' + $orient + '" fitToWidth="1" fitToHeight="0"/>')
    # 文字の大きさの指定（&9）の直後に数字が続くと「&91」= 91pt になるため、空白で区切る
    [void]$o.Append('<headerFooter><oddFooter>&amp;L&amp;9 ' + (XEsc $sh.Name) + '&amp;R&amp;9 &amp;P / &amp;N</oddFooter></headerFooter>')
    if ($hasDrawing) { [void]$o.Append('<drawing r:id="rId1"/>') }
    [void]$o.Append('</worksheet>')
    return $o.ToString()
}

# ============================================================================= xlsx: グラフ（DrawingML）
function Chart-TextXml([int]$sz, [string]$color, [bool]$bold) {
    $b = ''
    if ($bold) { $b = ' b="1"' }
    return '<c:txPr><a:bodyPr/><a:lstStyle/><a:p><a:pPr><a:defRPr sz="' + $sz + '"' + $b + '><a:solidFill><a:srgbClr val="' + $color + '"/></a:solidFill>' +
        '<a:latin typeface="' + $script:FontName + '"/><a:ea typeface="' + $script:FontName + '"/><a:cs typeface="' + $script:FontName + '"/></a:defRPr></a:pPr><a:endParaRPr lang="ja-JP"/></a:p></c:txPr>'
}
# グラフ・軸のタイトルの XML
function Chart-TitleXml([string]$text, [int]$sz, [string]$color) {
    return '<c:title><c:tx><c:rich><a:bodyPr/><a:lstStyle/><a:p><a:pPr><a:defRPr sz="' + $sz + '" b="1"><a:solidFill><a:srgbClr val="' + $color + '"/></a:solidFill>' +
        '<a:latin typeface="' + $script:FontName + '"/><a:ea typeface="' + $script:FontName + '"/></a:defRPr></a:pPr><a:r><a:rPr lang="ja-JP" sz="' + $sz + '" b="1"><a:solidFill><a:srgbClr val="' + $color + '"/></a:solidFill>' +
        '<a:latin typeface="' + $script:FontName + '"/><a:ea typeface="' + $script:FontName + '"/></a:rPr><a:t>' + (XEsc $text) + '</a:t></a:r></a:p></c:rich></c:tx><c:overlay val="0"/></c:title>'
}
function Get-ChartXml($ch) {
    # $ch: Type（line / col / colStack / bar）, Title, CatRef, Cats（文字列の配列）, Series（Name, NameRef, Ref, Values, Color, Dash）, YTitle, YFmt, XTitle
    $o = [System.Text.StringBuilder]::new()
    [void]$o.Append('<?xml version="1.0" encoding="UTF-8" standalone="yes"?>' + "`n")
    [void]$o.Append('<c:chartSpace xmlns:c="http://schemas.openxmlformats.org/drawingml/2006/chart" xmlns:a="http://schemas.openxmlformats.org/drawingml/2006/main" xmlns:r="http://schemas.openxmlformats.org/officeDocument/2006/relationships">')
    [void]$o.Append('<c:date1904 val="0"/><c:lang val="ja-JP"/><c:roundedCorners val="0"/>')
    [void]$o.Append('<c:chart>')
    [void]$o.Append((Chart-TitleXml $ch.Title 1100 $script:CAccent))
    [void]$o.Append('<c:autoTitleDeleted val="0"/><c:plotArea><c:layout/>')
    $type = [string]$ch.Type
    if ($type -eq 'line') {
        [void]$o.Append('<c:lineChart><c:grouping val="standard"/><c:varyColors val="0"/>')
    } else {
        $dir = 'col'
        if ($type -eq 'bar') { $dir = 'bar' }
        $grp = 'clustered'
        if ($type -eq 'colStack' -or $type -eq 'barStack') { $grp = 'stacked' }
        if ($type -eq 'barStack') { $dir = 'bar' }
        [void]$o.Append('<c:barChart><c:barDir val="' + $dir + '"/><c:grouping val="' + $grp + '"/><c:varyColors val="0"/>')
    }
    $i = 0
    foreach ($s in $ch.Series) {
        [void]$o.Append('<c:ser><c:idx val="' + $i + '"/><c:order val="' + $i + '"/>')
        if ($s.NameRef) {
            [void]$o.Append('<c:tx><c:strRef><c:f>' + (XEsc $s.NameRef) + '</c:f>' + [ScrnArr]::ChartCache(@($s.Name), $true, '') + '</c:strRef></c:tx>')
        } else {
            [void]$o.Append('<c:tx><c:v>' + (XEsc $s.Name) + '</c:v></c:tx>')
        }
        $color = [string]$s.Color
        if ($type -eq 'line') {
            $dash = 'solid'
            if ($s.Dash) { $dash = [string]$s.Dash }
            $wd = 19050
            if ($s.Width) { $wd = [int]$s.Width }
            [void]$o.Append('<c:spPr><a:ln w="' + $wd + '" cap="rnd"><a:solidFill><a:srgbClr val="' + $color + '"/></a:solidFill><a:prstDash val="' + $dash + '"/><a:round/></a:ln></c:spPr>')
            [void]$o.Append('<c:marker><c:symbol val="none"/></c:marker>')
        } else {
            [void]$o.Append('<c:spPr><a:solidFill><a:srgbClr val="' + $color + '"/></a:solidFill><a:ln><a:noFill/></a:ln></c:spPr><c:invertIfNegative val="0"/>')
        }
        [void]$o.Append('<c:cat><c:strRef><c:f>' + (XEsc $ch.CatRef) + '</c:f>' + [ScrnArr]::ChartCache(@($ch.Cats), $true, '') + '</c:strRef></c:cat>')
        [void]$o.Append('<c:val><c:numRef><c:f>' + (XEsc $s.Ref) + '</c:f>' + [ScrnArr]::ChartCache(@($s.Values), $false, 'General') + '</c:numRef></c:val>')
        if ($type -eq 'line') { [void]$o.Append('<c:smooth val="0"/>') }
        [void]$o.Append('</c:ser>')
        $i++
    }
    if ($type -eq 'line') {
        [void]$o.Append('<c:marker val="1"/><c:axId val="500000001"/><c:axId val="500000002"/></c:lineChart>')
    } else {
        $ov = ''
        if ($type -eq 'colStack' -or $type -eq 'barStack') { $ov = '<c:overlap val="100"/>' }
        [void]$o.Append('<c:gapWidth val="60"/>' + $ov + '<c:axId val="500000001"/><c:axId val="500000002"/></c:barChart>')
    }
    $catPos = 'b'
    $valPos = 'l'
    $catOrient = 'minMax'
    $catCross = 'autoZero'
    if ($type -eq 'bar' -or $type -eq 'barStack') { $catPos = 'l'; $valPos = 'b'; $catOrient = 'maxMin'; $catCross = 'max' }
    $axLine = '<c:spPr><a:ln w="9525"><a:solidFill><a:srgbClr val="BFBFBF"/></a:solidFill></a:ln></c:spPr>'
    [void]$o.Append('<c:catAx><c:axId val="500000001"/><c:scaling><c:orientation val="' + $catOrient + '"/></c:scaling><c:delete val="0"/><c:axPos val="' + $catPos + '"/>')
    if ($ch.XTitle) { [void]$o.Append((Chart-TitleXml $ch.XTitle 900 $script:CText)) }
    [void]$o.Append('<c:numFmt formatCode="General" sourceLinked="0"/><c:majorTickMark val="none"/><c:minorTickMark val="none"/><c:tickLblPos val="low"/>' + $axLine)
    [void]$o.Append((Chart-TextXml 800 $script:CText $false))
    [void]$o.Append('<c:crossAx val="500000002"/><c:crosses val="' + $catCross + '"/><c:auto val="0"/><c:lblAlgn val="ctr"/><c:lblOffset val="100"/>')
    # 項目（時刻）のラベルが重ならないよう間引く（折れ線は 6 個程度、縦棒は 8 個程度）
    $n = @($ch.Cats).Count
    $skip = 1
    if ($type -eq 'line' -and $n -gt 8) { $skip = [int][Math]::Ceiling($n / 6.0) }
    elseif ($type -eq 'col' -and $n -gt 12) { $skip = [int][Math]::Ceiling($n / 8.0) }
    if ($skip -gt 1) { [void]$o.Append('<c:tickLblSkip val="' + $skip + '"/><c:tickMarkSkip val="' + $skip + '"/>') }
    [void]$o.Append('<c:noMultiLvlLbl val="0"/></c:catAx>')
    $yfmt = '#,##0'
    if ($ch.YFmt) { $yfmt = [string]$ch.YFmt }
    [void]$o.Append('<c:valAx><c:axId val="500000002"/><c:scaling><c:orientation val="minMax"/>')
    if ($null -ne $ch.YMin) { [void]$o.Append('<c:min val="' + ([double]$ch.YMin).ToString('R', $script:Inv) + '"/>') }
    [void]$o.Append('</c:scaling><c:delete val="0"/><c:axPos val="' + $valPos + '"/>')
    [void]$o.Append('<c:majorGridlines><c:spPr><a:ln w="6350"><a:solidFill><a:srgbClr val="E3E3E3"/></a:solidFill></a:ln></c:spPr></c:majorGridlines>')
    if ($ch.YTitle) { [void]$o.Append((Chart-TitleXml $ch.YTitle 900 $script:CText)) }
    [void]$o.Append('<c:numFmt formatCode="' + (XEsc $yfmt) + '" sourceLinked="0"/><c:majorTickMark val="none"/><c:minorTickMark val="none"/><c:tickLblPos val="nextTo"/>')
    [void]$o.Append('<c:spPr><a:ln w="9525"><a:noFill/></a:ln></c:spPr>')
    [void]$o.Append((Chart-TextXml 800 $script:CText $false))
    [void]$o.Append('<c:crossAx val="500000001"/><c:crosses val="autoZero"/><c:crossBetween val="between"/></c:valAx>')
    [void]$o.Append('<c:spPr><a:noFill/><a:ln><a:noFill/></a:ln></c:spPr></c:plotArea>')
    if (@($ch.Series).Count -gt 1 -or $ch.Legend) {
        [void]$o.Append('<c:legend><c:legendPos val="b"/><c:overlay val="0"/>' + (Chart-TextXml 800 $script:CText $false) + '</c:legend>')
    }
    [void]$o.Append('<c:plotVisOnly val="1"/><c:dispBlanksAs val="gap"/></c:chart>')
    [void]$o.Append('<c:spPr><a:solidFill><a:srgbClr val="FFFFFF"/></a:solidFill><a:ln w="9525"><a:solidFill><a:srgbClr val="D9D9D9"/></a:solidFill></a:ln></c:spPr>')
    [void]$o.Append((Chart-TextXml 900 $script:CText $false))
    [void]$o.Append('</c:chartSpace>')
    return $o.ToString()
}
function Add-Chart($sh, [int]$col1, [int]$row1, [int]$col2, [int]$row2, $spec) {
    # 位置はセル（1 始まり）: 左上 (col1,row1) ～ 右下 (col2,row2) の手前まで
    $spec.Anchor = @(($col1 - 1), ($row1 - 1), ($col2 - 1), ($row2 - 1))
    $sh.Charts.Add($spec)
    # 出力項目一覧の記録（タイトルにパーセンタイルなどの値が入るグラフは、Key に一覧での項目名を指定する）
    $key = [string]$spec.Title
    if ($spec.Key) { $key = [string]$spec.Key }
    Add-Item $sh 'グラフ' $key ([string]$spec.Title) $row1 $col1
}
# シート上のグラフの配置（左上・右下のセル）の XML
function Get-DrawingXml($sh, [int]$firstChartNo) {
    $o = [System.Text.StringBuilder]::new()
    [void]$o.Append('<?xml version="1.0" encoding="UTF-8" standalone="yes"?>' + "`n")
    [void]$o.Append('<xdr:wsDr xmlns:xdr="http://schemas.openxmlformats.org/drawingml/2006/spreadsheetDrawing" xmlns:a="http://schemas.openxmlformats.org/drawingml/2006/main">')
    $i = 1
    foreach ($ch in $sh.Charts) {
        $a = $ch.Anchor
        [void]$o.Append('<xdr:twoCellAnchor editAs="oneCell"><xdr:from><xdr:col>' + $a[0] + '</xdr:col><xdr:colOff>0</xdr:colOff><xdr:row>' + $a[1] + '</xdr:row><xdr:rowOff>0</xdr:rowOff></xdr:from>')
        [void]$o.Append('<xdr:to><xdr:col>' + $a[2] + '</xdr:col><xdr:colOff>0</xdr:colOff><xdr:row>' + $a[3] + '</xdr:row><xdr:rowOff>0</xdr:rowOff></xdr:to>')
        [void]$o.Append('<xdr:graphicFrame macro=""><xdr:nvGraphicFramePr><xdr:cNvPr id="' + ($i + 1) + '" name="' + (XEsc ('グラフ ' + $i)) + '"/><xdr:cNvGraphicFramePr/></xdr:nvGraphicFramePr>')
        [void]$o.Append('<xdr:xfrm><a:off x="0" y="0"/><a:ext cx="0" cy="0"/></xdr:xfrm><a:graphic><a:graphicData uri="http://schemas.openxmlformats.org/drawingml/2006/chart">')
        [void]$o.Append('<c:chart xmlns:c="http://schemas.openxmlformats.org/drawingml/2006/chart" xmlns:r="http://schemas.openxmlformats.org/officeDocument/2006/relationships" r:id="rId' + $i + '"/>')
        [void]$o.Append('</a:graphicData></a:graphic></xdr:graphicFrame><xdr:clientData/></xdr:twoCellAnchor>')
        $i++
    }
    [void]$o.Append('</xdr:wsDr>')
    return $o.ToString()
}

# ============================================================================= xlsx: ブックの保存（ZIP）
function Save-Book($book, [string]$path) {
    $styles = New-StyleTable
    $sst = [ScrnArr+SharedStrings]::new()
    $parts = [System.Collections.Generic.List[object]]::new()
    $ct = [System.Text.StringBuilder]::new()
    [void]$ct.Append('<?xml version="1.0" encoding="UTF-8" standalone="yes"?>' + "`n")
    [void]$ct.Append('<Types xmlns="http://schemas.openxmlformats.org/package/2006/content-types">')
    [void]$ct.Append('<Default Extension="rels" ContentType="application/vnd.openxmlformats-package.relationships+xml"/><Default Extension="xml" ContentType="application/xml"/>')
    [void]$ct.Append('<Override PartName="/xl/workbook.xml" ContentType="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet.main+xml"/>')
    $chartNo = 1
    $drawNo = 1
    $n = $book.Sheets.Count
    $defNames = [System.Collections.Generic.List[string]]::new()
    for ($i = 0; $i -lt $n; $i++) {
        $sh = $book.Sheets[$i]
        $hasDrawing = ($sh.Charts.Count -gt 0)
        $parts.Add(@(('xl/worksheets/sheet' + ($i + 1) + '.xml'), (Get-SheetXml $sh $sst $styles ($i + 1) ($i -eq 0) $hasDrawing)))
        [void]$ct.Append('<Override PartName="/xl/worksheets/sheet' + ($i + 1) + '.xml" ContentType="application/vnd.openxmlformats-officedocument.spreadsheetml.worksheet+xml"/>')
        if ($hasDrawing) {
            $parts.Add(@(('xl/worksheets/_rels/sheet' + ($i + 1) + '.xml.rels'),
                ('<?xml version="1.0" encoding="UTF-8" standalone="yes"?>' + "`n" + '<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships">' +
                    '<Relationship Id="rId1" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/drawing" Target="../drawings/drawing' + $drawNo + '.xml"/></Relationships>')))
            $parts.Add(@(('xl/drawings/drawing' + $drawNo + '.xml'), (Get-DrawingXml $sh $chartNo)))
            [void]$ct.Append('<Override PartName="/xl/drawings/drawing' + $drawNo + '.xml" ContentType="application/vnd.openxmlformats-officedocument.drawing+xml"/>')
            $rel = [System.Text.StringBuilder]::new()
            [void]$rel.Append('<?xml version="1.0" encoding="UTF-8" standalone="yes"?>' + "`n" + '<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships">')
            $k = 1
            foreach ($chs in $sh.Charts) {
                [void]$rel.Append('<Relationship Id="rId' + $k + '" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/chart" Target="../charts/chart' + $chartNo + '.xml"/>')
                $parts.Add(@(('xl/charts/chart' + $chartNo + '.xml'), (Get-ChartXml $chs)))
                [void]$ct.Append('<Override PartName="/xl/charts/chart' + $chartNo + '.xml" ContentType="application/vnd.openxmlformats-officedocument.drawingml.chart+xml"/>')
                $chartNo++
                $k++
            }
            [void]$rel.Append('</Relationships>')
            $parts.Add(@(('xl/drawings/_rels/drawing' + $drawNo + '.xml.rels'), $rel.ToString()))
            $drawNo++
        }
        if ($sh.PrintRows) {
            $defNames.Add('<definedName name="_xlnm.Print_Titles" localSheetId="' + $i + '">' + (XEsc ("'" + $sh.Name.Replace("'", "''") + "'!" + $sh.PrintRows)) + '</definedName>')
        }
        if ($sh.Filter) {
            $fr = $sh.Filter.Split(':')
            $abs = '$' + ([regex]::Replace($fr[0], '([A-Z]+)([0-9]+)', '$1$$$2')) + ':$' + ([regex]::Replace($fr[1], '([A-Z]+)([0-9]+)', '$1$$$2'))
            $defNames.Add('<definedName name="_xlnm._FilterDatabase" localSheetId="' + $i + '" hidden="1">' + (XEsc ("'" + $sh.Name.Replace("'", "''") + "'!" + $abs)) + '</definedName>')
        }
    }
    [void]$ct.Append('<Override PartName="/xl/styles.xml" ContentType="application/vnd.openxmlformats-officedocument.spreadsheetml.styles+xml"/>')
    [void]$ct.Append('<Override PartName="/xl/sharedStrings.xml" ContentType="application/vnd.openxmlformats-officedocument.spreadsheetml.sharedStrings+xml"/>')
    [void]$ct.Append('<Override PartName="/docProps/core.xml" ContentType="application/vnd.openxmlformats-package.core-properties+xml"/>')
    [void]$ct.Append('<Override PartName="/docProps/app.xml" ContentType="application/vnd.openxmlformats-officedocument.extended-properties+xml"/>')
    [void]$ct.Append('</Types>')
    $wb = [System.Text.StringBuilder]::new()
    [void]$wb.Append('<?xml version="1.0" encoding="UTF-8" standalone="yes"?>' + "`n")
    [void]$wb.Append('<workbook xmlns="http://schemas.openxmlformats.org/spreadsheetml/2006/main" xmlns:r="http://schemas.openxmlformats.org/officeDocument/2006/relationships">')
    [void]$wb.Append('<workbookPr/><bookViews><workbookView xWindow="0" yWindow="0" windowWidth="28800" windowHeight="15600" activeTab="0"/></bookViews><sheets>')
    for ($i = 0; $i -lt $n; $i++) { [void]$wb.Append('<sheet name="' + (XEsc $book.Sheets[$i].Name) + '" sheetId="' + ($i + 1) + '" r:id="rId' + ($i + 1) + '"/>') }
    [void]$wb.Append('</sheets>')
    if ($defNames.Count -gt 0) { [void]$wb.Append('<definedNames>' + ($defNames -join '') + '</definedNames>') }
    [void]$wb.Append('<calcPr calcId="191029"/></workbook>')
    $wr = [System.Text.StringBuilder]::new()
    [void]$wr.Append('<?xml version="1.0" encoding="UTF-8" standalone="yes"?>' + "`n" + '<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships">')
    for ($i = 0; $i -lt $n; $i++) {
        [void]$wr.Append('<Relationship Id="rId' + ($i + 1) + '" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/worksheet" Target="worksheets/sheet' + ($i + 1) + '.xml"/>')
    }
    [void]$wr.Append('<Relationship Id="rId' + ($n + 1) + '" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/styles" Target="styles.xml"/>')
    [void]$wr.Append('<Relationship Id="rId' + ($n + 2) + '" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/sharedStrings" Target="sharedStrings.xml"/>')
    [void]$wr.Append('</Relationships>')
    $now = [DateTime]::UtcNow.ToString('yyyy-MM-ddTHH:mm:ssZ', $script:Inv)
    $core = '<?xml version="1.0" encoding="UTF-8" standalone="yes"?>' + "`n" +
        '<cp:coreProperties xmlns:cp="http://schemas.openxmlformats.org/package/2006/metadata/core-properties" xmlns:dc="http://purl.org/dc/elements/1.1/" ' +
        'xmlns:dcterms="http://purl.org/dc/terms/" xmlns:dcmitype="http://purl.org/dc/dcmitype/" xmlns:xsi="http://www.w3.org/2001/XMLSchema-instance">' +
        '<dc:title>' + (XEsc $book.Title) + '</dc:title><dc:creator>' + (XEsc ($script:ToolName + ' ' + $script:Version)) + '</dc:creator>' +
        '<dcterms:created xsi:type="dcterms:W3CDTF">' + $now + '</dcterms:created><dcterms:modified xsi:type="dcterms:W3CDTF">' + $now + '</dcterms:modified></cp:coreProperties>'
    $app = '<?xml version="1.0" encoding="UTF-8" standalone="yes"?>' + "`n" +
        '<Properties xmlns="http://schemas.openxmlformats.org/officeDocument/2006/extended-properties" xmlns:vt="http://schemas.openxmlformats.org/officeDocument/2006/docPropsVTypes">' +
        '<Application>Microsoft Excel</Application></Properties>'
    $rels = '<?xml version="1.0" encoding="UTF-8" standalone="yes"?>' + "`n" + '<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships">' +
        '<Relationship Id="rId1" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/officeDocument" Target="xl/workbook.xml"/>' +
        '<Relationship Id="rId2" Type="http://schemas.openxmlformats.org/package/2006/relationships/metadata/core-properties" Target="docProps/core.xml"/>' +
        '<Relationship Id="rId3" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/extended-properties" Target="docProps/app.xml"/></Relationships>'
    $all = [System.Collections.Generic.List[object]]::new()
    $all.Add(@('[Content_Types].xml', $ct.ToString()))
    $all.Add(@('_rels/.rels', $rels))
    $all.Add(@('docProps/app.xml', $app))
    $all.Add(@('docProps/core.xml', $core))
    $all.Add(@('xl/workbook.xml', $wb.ToString()))
    $all.Add(@('xl/_rels/workbook.xml.rels', $wr.ToString()))
    foreach ($p in $parts) { $all.Add($p) }
    $all.Add(@('xl/styles.xml', (Get-StylesXml $styles)))
    $all.Add(@('xl/sharedStrings.xml', $sst.ToXml()))
    $ms = [System.IO.MemoryStream]::new()
    try {
        $zip = [System.IO.Compression.ZipArchive]::new($ms, [System.IO.Compression.ZipArchiveMode]::Create, $true)
        try {
            $enc = [System.Text.UTF8Encoding]::new($false)
            foreach ($p in $all) {
                $entry = $zip.CreateEntry([string]$p[0], [System.IO.Compression.CompressionLevel]::Optimal)
                $st = $entry.Open()
                try {
                    $bytes = $enc.GetBytes([string]$p[1])
                    $st.Write($bytes, 0, $bytes.Length)
                } finally {
                    $st.Dispose()
                }
            }
        } finally {
            $zip.Dispose()
        }
        $data = $ms.ToArray()
    } finally {
        $ms.Dispose()
    }
    Write-BytesSafe $path $data
    return $data
}
function Write-BytesSafe([string]$path, [byte[]]$data) {
    # 同一フォルダ内の一時ファイルに書いてから置換する（既存ファイルの途中消失を防ぎ、ロック時は分かるエラーにする）
    $full = FullPath $path
    $dir = [System.IO.Path]::GetDirectoryName($full)
    if ($dir -and -not (Test-Path -LiteralPath $dir)) { [void][System.IO.Directory]::CreateDirectory($dir) }
    $tmpDir = if ($dir) { $dir } else { '.' }
    $tmp = [System.IO.Path]::Combine($tmpDir, '.' + [System.IO.Path]::GetFileName($full) + '.' + [Guid]::NewGuid().ToString('N') + '.tmp')
    try {
        $fs = [System.IO.FileStream]::new($tmp, [System.IO.FileMode]::CreateNew, [System.IO.FileAccess]::Write, [System.IO.FileShare]::None)
        try {
            $fs.Write($data, 0, $data.Length)
            $fs.Flush($true)
        } finally {
            $fs.Dispose()
        }
        if ([System.IO.File]::Exists($full)) {
            try {
                [System.IO.File]::Replace($tmp, $full, [NullString]::Value)
            } catch [System.UnauthorizedAccessException] {
                # Windows では通常の書き込みが可能でも、置換時の権限のコピーだけが拒否されることがある。
                # 所有者・グループ・アクセス規則が既に同じ通常ファイルに限り、メタデータの再適用を省いて再試行する。
                if ($env:OS -ne 'Windows_NT' -or ([IO.File]::GetAttributes($full) -band
                    ([IO.FileAttributes]::ReadOnly -bor [IO.FileAttributes]::ReparsePoint -bor [IO.FileAttributes]::Encrypted))) { throw }
                $getAcl = {
                    param([string]$file)
                    $acl = if ($PSVersionTable.PSEdition -eq 'Desktop') { [IO.File]::GetAccessControl($file) }
                           else { [IO.FileSystemAclExtensions]::GetAccessControl([IO.FileInfo]$file) }
                    return $acl.GetSecurityDescriptorSddlForm([System.Security.AccessControl.AccessControlSections]::All)
                }
                $destAcl = & $getAcl $full
                if (-not $destAcl -or $destAcl -cne (& $getAcl $tmp)) { throw }
                [System.IO.File]::Replace($tmp, $full, [NullString]::Value, $true)
            } catch [System.PlatformNotSupportedException] {
                $bak = $full + '.bak_' + [Guid]::NewGuid().ToString('N')
                [System.IO.File]::Move($full, $bak)
                try {
                    [System.IO.File]::Move($tmp, $full)
                    Remove-Item -LiteralPath $bak -Force -ErrorAction SilentlyContinue
                } catch {
                    if (-not [System.IO.File]::Exists($full) -and [System.IO.File]::Exists($bak)) {
                        try { [System.IO.File]::Move($bak, $full) } catch { }
                    }
                    throw
                }
            }
        } else {
            [System.IO.File]::Move($tmp, $full)
        }
    } catch {
        if ([System.IO.File]::Exists($tmp)) { Remove-Item -LiteralPath $tmp -Force -ErrorAction SilentlyContinue }
        throw (New-ToolError ('ファイルに書き込めません（Excel などで開いている場合は閉じてください）: ' + $full + ' / ' + $_.Exception.Message))
    }
}
function Write-Base64File([string]$xlsxPath, [byte[]]$data) {
    # GitHub のコピーボタンでコピー → 貼り付けた文字列から復元できるよう、改行なしの 1 行で出力する
    $dir = [System.IO.Path]::GetDirectoryName((FullPath $xlsxPath))
    $name = [System.IO.Path]::GetFileNameWithoutExtension($xlsxPath) + '_base64.txt'
    $out = Join-Path $dir $name
    $b64 = [Convert]::ToBase64String($data)
    Write-BytesSafe $out ([System.Text.Encoding]::ASCII.GetBytes($b64))
    return $out
}

# ============================================================================= 入力: 結果フォルダのファイルの判別
function New-FileEntry([string]$kind, [string]$path, [string]$use) {
    $fi = Get-Item -LiteralPath $path
    return @{ Kind = $kind; Path = $fi.FullName; Name = $fi.Name; Size = [long]$fi.Length; Time = $fi.LastWriteTime; Use = $use; Rows = $null }
}
# ファイルの 1 行目が JTL の見出し行（timeStamp・elapsed を含む）、または XML の宣言（XML 形式の JTL）か
function Test-JtlHeader([string]$path) {
    try {
        $sr = [System.IO.StreamReader]::new($path, [System.Text.UTF8Encoding]::new($false), $true)
        try {
            do { $h = $sr.ReadLine() } while ($null -ne $h -and $h.Trim().Length -eq 0)
        } finally { $sr.Dispose() }
        if ($null -eq $h) { return $false }
        $t = $h.TrimStart([char]0xFEFF).TrimStart()
        return ($t.IndexOf('elapsed') -ge 0 -and $t.IndexOf('timeStamp') -ge 0) -or $t.StartsWith('<?xml') -or $t.StartsWith('<testResults')
    } catch { return $false }
}
function Test-ResultSampleFile($file) {
    return ($file.Extension -eq '.jtl' -or $file.Name -eq 'scrn_result.log' -or
        ($file.Extension -eq '.csv' -and (Test-JtlHeader $file.FullName)))
}
# JTL 1 行目から区切り文字を引用符対応で判別する（引用フィールド内のカンマや数字での誤検出を防ぐ）
function Get-JtlDelimiter([string]$head) {
    $dlm = [char]','
    $best = 0
    foreach ($cand in @([char]',', [char]"`t", [char]';', [char]'|')) {
        $fields = [ScrnArr]::SplitCsvQuoted($head, $cand)
        # 見出しがなく、先頭レコードの引用符が次の行に続く場合も日時と応答時間は判別できる。
        if ($null -eq $fields) { $fields = $head.Split($cand) }
        $hasTs = $false; $hasEl = $false
        for ($fi = 0; $fi -lt $fields.Length; $fi++) {
            $nm = $fields[$fi].Trim().Trim('"')
            if ($nm -eq 'timeStamp') { $hasTs = $true }
            elseif ($nm -eq 'elapsed') { $hasEl = $true }
        }
        if ($hasTs -and $hasEl) { return $cand }
        if ($fields.Length -ge 3) {
            $f0 = $fields[0].Trim().Trim('"')
            $f1 = $fields[1].Trim().Trim('"')
            if ($f1 -match '^\d+$' -and ($f0 -match '^\d+$' -or $f0 -match '^\d{4}[-/]\d{1,2}[-/]\d{1,2}[ T]\d{2}:\d{2}')) {
                return $cand
            }
        }
        if ($fields.Length -gt $best) { $best = $fields.Length; $dlm = $cand }
    }
    return $dlm
}
# フォルダ指定・JTL の直接指定・選択ダイアログで、集計する実行と付随ファイルをそろえる。
#   jmeter_scrn_tool の JMX（GUI で実行）の結果フォルダ（results\JMX名_日時\）: result.jtl・error_detail.xml・scrn_result.log・run_info.txt・jmeter.log
#   jmeter -n -t … -l で実行した結果: 指定した JTL（*.jtl・JTL の見出しのある *.csv）と jmeter*.log
function Select-ResultFiles($files, $inp, [string]$explicitJtl = '') {
    $byName = @{}
    foreach ($f in $files) {
        if (-not $byName.ContainsKey($f.Name)) { $byName[$f.Name] = $f.FullName }
    }
    $inp.JtlAll = $byName['result_all.jtl']
    $inp.Jtl = $explicitJtl
    if (-not $inp.Jtl -and -not $inp.ExplicitApiLog) {
        $inp.Jtl = $byName['result.jtl']
        if (-not $inp.Jtl) {
            foreach ($f in $files) {
                if ($f.Extension -eq '.jtl' -and $f.Name -ne 'result_all.jtl') { $inp.Jtl = $f.FullName; break }
            }
        }
        if (-not $inp.Jtl) {
            foreach ($f in $files) {
                if ($f.Extension -eq '.csv' -and (Test-JtlHeader $f.FullName)) { $inp.Jtl = $f.FullName; break }
            }
        }
        if (-not $inp.Jtl) { $inp.Jtl = $inp.JtlAll }
    }
    $leaf = [System.IO.Path]::GetFileName($inp.Dir)
    $inp.RunId = if ($leaf) { $leaf } else { 'root' }
    $inp.Log = $byName['jmeter.log']
    if (-not $inp.Log) {
        foreach ($f in $files) {
            if ($f.Name -like 'jmeter*.log' -and $f.Name -ne 'jmeter_gui.log') { $inp.Log = $f.FullName; break }
        }
    }
    $inp.ApiLog = if ($inp.ExplicitApiLog) { $inp.ExplicitApiLog } else { $byName['scrn_result.log'] }
    $inp.ErrXml = $byName['error_detail.xml']
    $inp.RunInfo = $byName['run_info.txt']
}

# 結果フォルダの中のファイルを種類（JTL・ログ・実行情報・HTML レポートの統計など）ごとに判別する
# ファイルを新しい順に並べる条件（更新日時が同じときは名前の順）
$script:NewestFirst = @(@{ Expression = 'LastWriteTime'; Descending = $true }, @{ Expression = 'Name'; Descending = $false })
function Find-Inputs([string]$inputPath) {
    # フォルダ名の末尾の \ や /（Tab キーの補完で付く）は除く。付いたままだと RUN ID（フォルダ名）が空になり、
    # 既定のレポート名が JMeter_Report_.xlsx になる。"...\" と指定したときに .bat 経由で末尾に残る " も除く
    $unquoted = $inputPath.Trim().TrimEnd('"')
    $trimmed = $unquoted.TrimEnd('\', '/')
    if ($trimmed -match '^[A-Za-z]:$') { $inputPath = $trimmed + '\' }
    elseif ($trimmed) { $inputPath = $trimmed }
    else { $inputPath = $unquoted }
    $full = FullPath $inputPath
    if (-not (Test-Path -LiteralPath $full)) { throw (New-ToolError ('入力が見つかりません: ' + $inputPath)) }
    $inp = @{ Dir = $null; Jtl = $null; Log = $null; Stats = $null; ApiLog = $null; ErrXml = $null; RunInfo = $null; RunId = ''
        Files = [System.Collections.Generic.List[object]]::new(); SubReports = [System.Collections.Generic.List[string]]::new()
        JtlAll = $null; Notes = [System.Collections.Generic.List[string]]::new(); ExplicitApiLog = $null }
    $explicitJtl = $null
    if (Test-Path -LiteralPath $full -PathType Leaf) {
        $inp.Dir = [System.IO.Path]::GetDirectoryName($full)
        if ([System.IO.Path]::GetFileName($full) -ieq 'scrn_result.log') {
            $inp.ExplicitApiLog = $full
        } else {
            $explicitJtl = $full
        }
    } else {
        $inp.Dir = $full
        # レポートを保存するとフォルダの更新日時が変わる。実行日時を優先し、日時のない名前では結果ファイルの更新日時を使う。
        $has = Get-ChildItem -LiteralPath $full -File -ErrorAction SilentlyContinue |
            Where-Object { Test-ResultSampleFile $_ } | Select-Object -First 1
        if (-not $has) {
            $sub = @(Get-ChildItem -LiteralPath $full -Directory -ErrorAction SilentlyContinue | ForEach-Object {
                    $sample = Get-ChildItem -LiteralPath $_.FullName -File -ErrorAction SilentlyContinue |
                        Where-Object { Test-ResultSampleFile $_ } | Sort-Object $script:NewestFirst | Select-Object -First 1
                    if ($sample) {
                        $stamp = $sample.LastWriteTime
                        if ($_.Name -match '_(\d{8}_\d{6})$') {
                            $date = Try-ParseRunTimestamp $Matches[1]
                            if ($date) { $stamp = $date }
                        }
                        [pscustomobject]@{ FullName = $_.FullName; Stamp = $stamp }
                    }
                } | Sort-Object Stamp, FullName -Descending | Select-Object -First 1)
            if ($sub.Count -gt 0) {
                $inp.Dir = $sub[0].FullName
                Write-Info ('結果ファイルのある最も新しいフォルダを使います: ' + $inp.Dir)
            }
        }
    }
    $files = @(Get-ChildItem -LiteralPath $inp.Dir -File -ErrorAction SilentlyContinue | Sort-Object $script:NewestFirst)
    Select-ResultFiles $files $inp $explicitJtl
    # HTML レポート（statistics.json）: report\ / report_all\ を優先（jmeter -g result.jtl -o report で作った場合）
    $dirs = @(Get-ChildItem -LiteralPath $inp.Dir -Directory -ErrorAction SilentlyContinue)
    foreach ($dn in @('report', 'report_all')) {
        $p = Join-Path (Join-Path $inp.Dir $dn) 'statistics.json'
        if (-not $inp.Stats -and (Test-Path -LiteralPath $p)) { $inp.Stats = $p }
    }
    foreach ($dd in $dirs) {
        $p = Join-Path $dd.FullName 'statistics.json'
        if ((Test-Path -LiteralPath $p) -and $p -ne $inp.Stats) {
            if (-not $inp.Stats) { $inp.Stats = $p } else { $inp.SubReports.Add($p) }
        }
    }
    # 入力ファイルの一覧（試験情報シート）。使ったファイルを役割の順に、そのあとにほかのファイルを名前の順に並べる
    $roles = @($inp.Jtl, $inp.ApiLog, $inp.ErrXml, $inp.RunInfo, $inp.Log)
    $ordered = @(foreach ($p in $roles) { if ($p) { $files | Where-Object { $_.FullName -eq $p } } }) + @($files | Where-Object { $roles -notcontains $_.FullName } | Sort-Object Name)
    foreach ($f in $ordered) {
        $kind = ''
        $use = '使用'
        $p = $f.FullName
        if ($p -eq $inp.Jtl) { $kind = 'JTL（全画面操作・リクエストの結果）' }
        elseif ($f.Extension -eq '.jtl' -and $f.Name -eq 'result_all.jtl') { $kind = 'JTL（全件のリスナー）'; $use = '未使用（集計の重複を避けるため）' }
        elseif ($f.Extension -eq '.jtl') { $kind = 'JTL'; $use = '未使用（別の JTL を集計）' }
        elseif ($p -eq $inp.Log) { $kind = 'JMeter ログ（このテストの分の写し）' }
        elseif ($f.Name -like 'jmeter*.log') { $kind = 'JMeter ログ'; $use = '未使用（別のログを使用）' }
        elseif ($p -eq $inp.ApiLog) { $kind = '結果ログ（scrn_result.log）' }
        elseif ($p -eq $inp.ErrXml) { $kind = 'エラー詳細（XML）' }
        elseif ($p -eq $inp.RunInfo) { $kind = '実行情報（run_info.txt）' }
        elseif ($f.Extension -eq '.xlsx' -or $f.Name -like '*_base64.txt' -or $f.Name -like '*.tmp*') { continue }
        else { $kind = 'その他'; $use = '未使用' }
        $inp.Files.Add((New-FileEntry $kind $p $use))
    }
    if ($explicitJtl -and -not ($inp.Files | Where-Object { $_.Path -eq $explicitJtl })) { $inp.Files.Insert(0, (New-FileEntry 'JTL（全画面操作・リクエストの結果）' $explicitJtl '使用')) }
    if ($inp.Stats) { $inp.Files.Add((New-FileEntry 'HTML レポートの統計（statistics.json）' $inp.Stats '使用（件数・エラー件数の照合）')) }
    foreach ($p in $inp.SubReports) { $inp.Files.Add((New-FileEntry 'HTML レポートの統計（別）' $p '参考（一覧のみ）')) }
    return $inp
}

# ============================================================================= 入力: jmeter.log
$script:CookieManagerNote = '件数は、HTTPSamplerBase.setCookieManager が、設定済みのクッキー管理を設定し直した回数です（JMX にあるクッキー管理の数や、リダイレクトの回数ではありません）。'
function Get-LogAdvice([string]$level, [string]$msg) {
    # よく出るメッセージの意味と影響（ログ分析シートの「説明・影響」）
    if ($msg -match 'OutOfMemoryError') { return @('重大', 'JMeter（負荷をかける側）のメモリ不足です。結果が欠けている可能性があります。ヒープ（HEAP）を増やすか、リスナーを減らして再実行してください。') }
    if ($msg -match 'Uncaught exception') { return @('重大', 'JMeter 内部で予期しない例外が発生しました。直後の行のスタックトレースを確認してください。') }
    if ($msg -match 'BindException|Address already in use|Too many open files') { return @('重大', 'JMeter（負荷をかける側）のマシンで、使えるポートの数、または同時に開けるファイルの数が上限に達しています。KeepAlive（接続の再利用）の設定と、OS の上限を確認してください。') }
    if ($msg -match '^\[セッション切れ検出\]') { return @('警告', 'セッション切れ検出（差し込み要素 session_check）が、ログイン画面に戻された応答、またはタイムアウトの文言を検出しました。セッションのタイムアウト時間・同じユーザーの同時ログイン・ロードバランサの振り分け（スティッキーセッション）を確認してください。') }
    if ($msg -match '^\[ログイン失敗\]') { return @('警告', 'ログインの行の検証（画面検証文字列・期待ステータス）が失敗しました。テストデータ（ユーザー・パスワード）・CSRF トークン（token_carry）・同時ログインの制限を確認してください。') }
    if ($msg -match '^\[変数加算\]') { return @('警告', '画面一覧の「変数加算」で、加算する変数の値が整数ではないため計算できませんでした。加算後の変数を使う次の画面には NOT_FOUND が送られています。抽出の式と、抽出元の画面が正しく表示されているかを確認してください。') }
    if ($msg -match '^\[画面テスト\]|^\[結果ログ\]') { return @('情報', 'jmeter_scrn_tool の JMX のテスト開始処理・終了処理・結果ログ出力のメッセージです。') }
    if ($msg -cmatch '^Existing CookieManager (.+?) superseded by (.+)$') {
        if ($Matches[1] -ceq $Matches[2]) {
            return @('情報', ($script:CookieManagerNote + '同じ名前のクッキー管理を設定し直したもので、設定が同じであれば、セッションには影響しません。'))
        }
        return @('注意', ($script:CookieManagerNote + '別の名前のクッキー管理に置き換わっているため、クッキー管理を置いた位置と、セッションが維持されているかを確認してください。'))
    }
    if ($msg -match 'Existing HeaderManager|merged with') { return @('情報', '複数のヘッダ管理が、結合して使われています。通常は結果に影響しません。') }
    if ($msg -match 'Problem in JSR223 script|ScriptException|groovy\.lang\.') { return @('警告', 'JSR223（Groovy）スクリプトでエラーが発生しました。スクリプトの処理（変数の設定など）が、途中で止まっている可能性があります。') }
    if ($msg -match 'Error generating the report|ReportGenerator') { return @('警告', 'HTML レポートの作成でエラーが発生しました。JTL から jmeter -g で作り直せます。') }
    if ($msg -match '^Interrupting: ') { return @('情報', 'GUI の「停止」（または stoptest）で、実行中のリクエストを中断しました。中断したリクエストはエラーとして記録されることがあります（実行中のリクエストの完了を待って終える場合は「シャットダウン」を使います）。') }
    if ($msg -match 'Stopping the test|stopTest|Shutdown|Interrupting') { return @('情報', 'テストが、停止操作（GUI の停止・シャットダウンなど）または停止条件で終了しています。無限ループの設定で GUI から停止した場合は、予定どおりの終了です。') }
    if ($msg -match 'Could not find|FileNotFound|No such file') { return @('警告', 'ファイルが見つかりません（データファイル・トークンのファイルなど）。パスと配置を確認してください。') }
    if ($msg -match 'ログイン応答の解析に失敗|解析に失敗') { return @('注意', 'スクリプトが応答を解析できませんでした（エラーの応答を受け取った場合など）。') }
    if ($level -eq 'ERROR' -or $level -eq 'FATAL') { return @('警告', 'JMeter がエラーを記録しています。メッセージの内容と、結果への影響を確認してください。') }
    return @('注意', 'JMeter が警告を記録しています。必要に応じて、メッセージの内容を確認してください。')
}
function Get-WarnSummary($log) {
    $total = [int]$log.Levels['WARN']
    $info = 0; $cookies = 0
    foreach ($group in $log.Groups) {
        if ($group.Level -ne 'WARN' -or $group.Sev -ne '情報') { continue }
        $info += $group.Count
        if ($group.Msg.StartsWith('Existing CookieManager ', $script:Ord)) { $cookies += $group.Count }
    }
    $text = 'JMeter の WARN が ' + (N0 $total) + ' 件（情報 ' + (N0 $info) + ' 件、要確認 ' + (N0 ($total - $info)) + ' 件）あります。'
    if ($cookies -gt 0) {
        $text += 'このうち ' + (N0 $cookies) + ' 件は、同じ名前のクッキー管理を設定し直したという記録です（設定が同じであれば、セッションには影響しません）。'
    }
    return $text + '内容はログ分析シートで確認できます。'
}
# jmeter.log を読み、実行環境・WARN / ERROR（同じ内容はまとめる）・summariser の行・開始と終了・停止の記録を取り出す
function Read-JMeterLog([string]$path) {
    $log = @{ Path = $path; Version = ''; Java = ''; Os = ''; MaxMem = $null; Cpu = ''; Encoding = ''; Jmx = ''; Host = ''
        Props = [System.Collections.Specialized.OrderedDictionary]::new(); PropFiles = [System.Collections.Generic.List[string]]::new()
        Levels = [ordered]@{ ERROR = 0; WARN = 0; INFO = 0; DEBUG = 0 }
        ThreadGroups = [System.Collections.Generic.List[object]]::new(); Started = $null; EndOfTest = $null
        TestEnd = ''; Stopped = $false; StopKind = '' }
    $reader = [ScrnArr+JMeterLog]::new()
    $sr = [System.IO.StreamReader]::new($path, (Get-TextEncoding $path 1048576), $true, 1048576)
    $pendingRamp = $null
    try {
        foreach ($line in $reader.Read($sr)) {
            $t = $line.Time
            $lg = $line.Logger
            $msg = $line.Message
            if ($lg -eq 'o.a.j.JMeter') {
                if ($msg -match '^Version (\S+)') { $log.Version = $Matches[1] }
                elseif ($msg -match '^java\.version=(.*)$') { $log.Java = $Matches[1] }
                elseif ($msg -match '^os\.name=(.*)$') { $log.Os = $Matches[1] }
                elseif ($msg -match '^Max memory\s*=\s*(\d+)') { $log.MaxMem = [double]$Matches[1] }
                elseif ($msg -match '^Available Processors\s*=\s*(\d+)') { $log.Cpu = $Matches[1] }
                elseif ($msg -match '^file\.encoding=(.*)$') { $log.Encoding = $Matches[1] }
                elseif ($msg -match '^IP: (\S+) Name: (\S+)') { $log.Host = $Matches[2] }
                elseif ($msg -match '^Setting (?:JMeter|Global) property: ([^=]+)=(.*)$') { $log.Props[$Matches[1]] = $Matches[2] }
                elseif ($msg -match '^Loading additional properties from: (.*)$') { $log.PropFiles.Add($Matches[1].Trim()) }
            }
            if ($msg.StartsWith('Loading file: ')) { $log.Jmx = $msg.Substring(14).Trim() }
            elseif ($msg -match '^Starting thread group\.\.\. number=\d+ threads=\d+ ramp-up=(\d+)') {
                $rSec = [int]$Matches[1]
                # JMeter 5.6.3 は「Starting thread group...」を「Starting N threads for group ...」より前に出力するため保留して次へ紐付ける
                $pendingRamp = $rSec
            }
            elseif ($msg -match '^Starting (\d+) threads for group (.*)\.$') {
                $log.ThreadGroups.Add(@{ Name = $Matches[2]; Threads = [int]$Matches[1]; Ramp = $pendingRamp; Time = $t })
                $pendingRamp = $null
            }
            elseif ($msg.StartsWith('All thread groups have been started')) { $log.Started = $t }
            elseif ($msg.StartsWith('Notifying test listeners of end of test')) { $log.EndOfTest = $t }
            # 停止操作・停止条件による終了。JMeter 5.6.3 のログ: shutdown.sh / shutdown.cmd =「Command: Shutdown received from …」、
            # stoptest.sh / stoptest.cmd =「Command: StopTestNow received from …」、エラー時の動作のテスト停止 =「Shutdown Test detected by thread」、
            # 即時停止 =「Stop Test Now detected by thread」、GUI の 停止 =「Stopping test」、GUI の シャットダウン =「Shutting test down」。
            # 予定どおりの終了（持続時間の終わり）は「Stopping because end time detected by thread」のため含めない
            elseif ($msg -match '^Command: (Shutdown|StopTestNow) received|(Shutdown Test|Stop Test Now|Stop Test) detected by thread|^Stopping test$|^Shutting test down$|Stopping the test|Shutdown hook|stopTest|Interrupting all threads') {
                $log.Stopped = $true
                $kind = '停止操作'
                if ($msg -eq 'Stopping test') { $kind = 'GUI の「停止」' }
                elseif ($msg -eq 'Shutting test down') { $kind = 'GUI の「シャットダウン」' }
                elseif ($msg -match '^Command: Shutdown received') { $kind = 'シャットダウン（shutdown コマンド）' }
                elseif ($msg -match '^Command: StopTestNow received') { $kind = '即時停止（stoptest コマンド）' }
                elseif ($msg -match 'Shutdown Test detected by thread|Stop Test detected by thread') { $kind = 'エラー時の動作（テストの停止）' }
                elseif ($msg -match 'Stop Test Now detected by thread') { $kind = 'エラー時の動作（テストの即時停止）' }
                if (-not $log.StopKind -or $log.StopKind -eq '停止操作') { $log.StopKind = $kind }
            }
            if ($msg.StartsWith('==== テスト終了') -or $msg.StartsWith('==== 画面テスト終了')) { $log.TestEnd = $msg }
        }
    } finally {
        $sr.Dispose()
    }
    foreach ($level in $reader.Levels.Keys) { $log.Levels[$level] = $reader.Levels[$level] }
    foreach ($g in $reader.Groups) { $g.Sev, $g.Advice = Get-LogAdvice $g.Level $g.Message }
    $log.Lines = $reader.Lines; $log.First = $reader.First; $log.Last = $reader.Last
    $log.Groups = $reader.Groups; $log.Summ = $reader.Summaries; $log.SummTotal = $reader.Total; $log.Fatal = $reader.Fatal
    return $log
}

# ============================================================================= 入力: 集計データ（JTL・結果ログ → ScrnArr の SampleSet）
# エラーの分類（エラー分析シートの「分類」）
$script:ErrClasses = [ordered]@{
    'ESES' = 'セッション切れ（ログイン画面に戻された）'; 'E5XX' = 'HTTP 5xx（サーバエラー）'; 'E4XX' = 'HTTP 4xx（リクエストエラー）'; 'E3XX' = 'HTTP 3xx（リダイレクト）'
    'EERR' = 'エラー画面・エラー文字列の検出'; 'EASR' = '画面検証エラー（期待した画面・文字列でない）'; 'EDUR' = '応答時間超過（検証）'; 'ETMO' = 'タイムアウト'; 'ECON' = '接続エラー'
    'ENET' = '名前解決・TLS エラー'; 'EOTH' = 'その他'
}
function ParseJtlTime([string]$s) {
    $ts = 0L
    if ([ScrnArr]::TryTimestamp($s, [ref]$ts)) { return $ts }
    throw 'timestamp'
}

# ---- JTL（CSV）。区切り文字と列の判別は PowerShell、行ごとの検証と集計は ScrnArr の SampleReader で行う
function Read-JtlCsv([string]$path, $D) {
    $D.Format = 'CSV'
    $fileLen = (New-Object System.IO.FileInfo($path)).Length
    if ($fileLen -gt 131072) {
        $est = [int][Math]::Min(2000000L, [Math]::Max(4096L, [long]($fileLen / 110)))
        $D.Reserve($est)
    }
    $enc = Get-TextEncoding $path 4194304
    $sr = [System.IO.StreamReader]::new($path, $enc, $true, 1048576)
    try {
        do { $head = $sr.ReadLine() } while ($null -ne $head -and $head.Trim().Length -eq 0)
        if ($null -eq $head) { return }
        if ($head.Length -gt 0 -and $head[0] -eq [char]0xFEFF) { $head = $head.Substring(1) }
        # ※ PowerShell の変数名は大文字・小文字を区別しないため、$D（集計データ）と別の名前を使う
        $dlm = Get-JtlDelimiter $head
        $cols = [ScrnArr]::ReadRecord($head, $dlm, $sr)
        if ($null -eq $cols) { throw (New-ToolError ('JTL の先頭レコードの引用符が閉じていません: ' + $path)) }
        $ix = @{}
        for ($k = 0; $k -lt $cols.Length; $k++) { $nm = $cols[$k].Trim().Trim('"'); if (-not $ix.ContainsKey($nm)) { $ix[$nm] = $k } }
        $pending = $null
        if (-not ($ix.ContainsKey('timeStamp') -and $ix.ContainsKey('elapsed'))) {
            # 見出し行がない JTL（print_field_names=false）。JMeter の既定順。
            # 先頭 13 列（timeStamp ～ allThreads）は URL の有無で変わらない。
            # 14 列目は URL がなければ Latency（非負整数）。非整数（URL・相対パス・null 等）なら URL あり。
            # 14 列目が空で曖昧な場合のみ、17 列以上かつ 15 列目が整数または空のとき URL ありとみなす。
            # 実在しない列にインデックスを振ると、短い行が「列不足」で全件除外される。
            $withUrl = @('timeStamp', 'elapsed', 'label', 'responseCode', 'responseMessage', 'threadName', 'dataType', 'success', 'failureMessage', 'bytes', 'sentBytes', 'grpThreads', 'allThreads', 'URL', 'Latency', 'IdleTime', 'Connect')
            $noUrl = @('timeStamp', 'elapsed', 'label', 'responseCode', 'responseMessage', 'threadName', 'dataType', 'success', 'failureMessage', 'bytes', 'sentBytes', 'grpThreads', 'allThreads', 'Latency', 'IdleTime', 'Connect')
            $c13 = if ($cols.Length -gt 13) { $cols[13].Trim() } else { '' }
            $c14 = if ($cols.Length -gt 14) { $cols[14].Trim() } else { '' }
            $hasUrl = $cols.Length -gt 13 -and (
                ($c13.Length -gt 0 -and $c13 -notmatch '^\d+$') -or
                ($cols.Length -ge 17 -and $c13 -eq '' -and ($c14 -eq '' -or $c14 -match '^\d+$'))
            )
            $def = if ($hasUrl) { $withUrl } else { $noUrl }
            $ix = @{}
            $nMap = [Math]::Min($def.Length, $cols.Length)
            for ($k = 0; $k -lt $nMap; $k++) { $ix[$def[$k]] = $k }
            $pending = $cols
        }
        if (-not $ix.ContainsKey('label')) { throw (New-ToolError ('JTL に label 列がありません: ' + $path)) }
        $csv = [ScrnArr+SampleReader]::new($D)
        $csv.Pending = $pending
        foreach ($c in @(@('Timestamp', 'timeStamp'), @('Elapsed', 'elapsed'), @('Label', 'label'), @('Code', 'responseCode'), @('Message', 'responseMessage'),
                @('Thread', 'threadName'), @('Success', 'success'), @('Failure', 'failureMessage'), @('Bytes', 'bytes'), @('Sent', 'sentBytes'),
                @('GroupThreads', 'grpThreads'), @('AllThreads', 'allThreads'), @('Url', 'URL'), @('Latency', 'Latency'), @('Connect', 'Connect'))) {
            if ($ix.ContainsKey($c[1])) { $csv.($c[0]) = $ix[$c[1]] }
        }
        $sw = [System.Diagnostics.Stopwatch]::StartNew()
        do {
            $more = $csv.ReadBatch($sr, $dlm, 25000)
            if ($more -and ($D.N % 250000) -eq 0) { Write-Info ([string]::Format($script:Inv, 'JTL 読み込み中: {0:N0} 件（{1:N0} 秒）', $D.N, $sw.Elapsed.TotalSeconds)) }
        } while ($more)
        $csv.EndCsv()
    } finally {
        $sr.Dispose()
    }
}

# ---- XML（JTL を XML で保存した場合・error_detail.xml）。$D が $null のときは、詳細（先頭の $maxDetail 件）と件数だけを読む
function Read-SampleXml([string]$path, $D, [int]$maxDetail) {
    $reader = [ScrnArr+SampleReader]::new($D)
    if ($null -ne $D) { $D.Format = 'XML' }
    $reader.ReadXml($path, $maxDetail)
    return $reader
}

# ---- HTML レポートの statistics.json
function Read-Statistics([string]$path) {
    $json = (Read-AllText $path) | ConvertFrom-Json
    $map = [System.Collections.Generic.Dictionary[string,object]]::new()
    foreach ($p in $json.PSObject.Properties) {
        $v = $p.Value
        $map[$p.Name] = @{ N = $v.sampleCount; Err = $v.errorCount }
    }
    return $map
}

# SEND_ONLY 実行時の一時 JMX 名（.run_<RUN_ID>__<元のJMX名>.jmx）から元の JMX ファイル名を復元する
function Get-OriginalJmxFileName([string]$jmxPath) {
    if (-not $jmxPath) { return '' }
    $nm = [System.IO.Path]::GetFileName($jmxPath.Replace('/', '\'))
    if ($nm -match '^\.run_.+?__(.+\.jmx)$') { return $Matches[1] }
    return $nm
}
function Read-JmxInfo([string]$jmxPath, [string]$resultDir) {
    # テストプラン名（JMX の TestPlan の testname）。JMX はログの Loading file のパス → 結果フォルダの 1～2 つ上を探す
    $cands = [System.Collections.Generic.List[string]]::new()
    if ($jmxPath) {
        $cands.Add($jmxPath)
        $nmRaw = [System.IO.Path]::GetFileName($jmxPath.Replace('/', '\'))
        $nmOrig = Get-OriginalJmxFileName $jmxPath
        $names = [System.Collections.Generic.List[string]]::new()
        if ($nmOrig) { $names.Add($nmOrig) }
        if ($nmRaw -and $nmRaw -ne $nmOrig) { $names.Add($nmRaw) }
        $dirOf = [System.IO.Path]::GetDirectoryName($jmxPath.Replace('/', '\'))
        if ($dirOf -and $nmOrig -and $nmOrig -ne $nmRaw) { $cands.Add((Join-Path $dirOf $nmOrig)) }
        foreach ($nm in $names) {
            foreach ($up in @('.', '..', '..\..')) { $cands.Add((Join-Path (Join-Path $resultDir $up) $nm)) }
        }
    }
    foreach ($p in $cands) {
        try {
            if (-not (Test-Path -LiteralPath $p -PathType Leaf)) { continue }
            $fs = [System.IO.File]::OpenRead($p)
            try { $buf = [byte[]]::new(65536); $n = $fs.Read($buf, 0, $buf.Length) } finally { $fs.Dispose() }
            $head = [System.Text.Encoding]::UTF8.GetString($buf, 0, $n)
            $m = [regex]::Match($head, '<TestPlan [^>]*testname="([^"]*)"')
            if ($m.Success) { return @{ Name = [System.Net.WebUtility]::HtmlDecode($m.Groups[1].Value); Path = (FullPath $p) } }
        } catch { }
    }
    return $null
}

# ============================================================================= 分析: 統計値・時系列・周期・スパイク
# リクエスト向けのプロパティは画面操作の合計時間には適用しない。
function Set-ApdexThresholds($D, $props, [bool]$screen) {
    if ($screen) {
        $D.ApdexT = [Math]::Floor($ResponseTimeLimit / 3.0)
        $D.ApdexF = $ResponseTimeLimit
        $sourceT = $sourceF = '画面操作の基準から算出'
    } else {
        $sourceT = $sourceF = 'リクエストの既定'
        $x = 0
        if ([int]::TryParse($props['jmeter.reportgenerator.apdex_satisfied_threshold'], [ref]$x) -and $x -ge 0) {
            $D.ApdexT = $x; $sourceT = 'プロパティ'
        }
        if ([int]::TryParse($props['jmeter.reportgenerator.apdex_tolerated_threshold'], [ref]$x) -and $x -ge 0) {
            $D.ApdexF = $x; $sourceF = 'プロパティ'
        }
    }
    if ($ApdexSatisfied -gt 0) { $D.ApdexT = $ApdexSatisfied; $sourceT = 'パラメータ' }
    if ($ApdexTolerated -gt 0) { $D.ApdexF = $ApdexTolerated; $sourceF = 'パラメータ' }
    if ($D.ApdexF -lt $D.ApdexT) { $D.ApdexF = 3.0 * $D.ApdexT; $sourceF = 'T の 3 倍' }
    if ($sourceT -eq $sourceF) { return $sourceT }
    return 'T は' + $sourceT + '、F は' + $sourceF
}

function Get-ApdexJudge($value) {
    if ($value -lt 0.70) { return '警告' }
    if ($value -lt 0.85) { return '注意' }
    return 'OK'
}
# Apdex の値 → 評価（非常に良い / 良い / 普通 / 悪い / 許容できない）
function Get-ApdexRating($v) {
    if ($null -eq $v) { return '-' }
    if ($v -ge 0.94) { return '非常に良い' }
    if ($v -ge 0.85) { return '良い' }
    if ($v -ge 0.70) { return '普通' }
    if ($v -ge 0.50) { return '悪い' }
    return '許容できない'
}
$script:DistBins = @(100, 200, 300, 500, 1000, 2000, 3000, 5000, 10000)
# 応答時間の度数分布の区間の名前。応答時間（elapsed）は 1 ms 単位の整数で、度数分布は「直前の境界を超え、境界以下」を数えるため、
# 最初の区間は「0 ～ 境界」、2 番目以降は「直前の境界 + 1 ～ 境界」と書く（同じ境界の値を、隣り合う 2 つの区間の名前に出さない）
function Get-DistLabels {
    $l = [System.Collections.Generic.List[string]]::new()
    $prev = -1
    foreach ($b in $script:DistBins) { $l.Add((N0 ($prev + 1)) + ' ～ ' + (N0 $b) + ' ms'); $prev = $b }
    $l.Add((N0 $prev) + ' ms 超')
    return , $l.ToArray()
}
# 統計値を求める（計算は ScrnArr の Analysis）。$series: 時系列・前半と後半の比較・エラーの集中、$spikes: 周期・スパイク分析も行う
function Get-Analysis($D, $opt, [bool]$series, [bool]$spikes) {
    $options = [ScrnArr+AnalysisOptions]@{ Percentile = $opt.Pct; Limit = $opt.RtLimit; Bounds = $script:DistBins; Interval = $opt.Interval
        SlowMs = $opt.SlowMs; TimeToLive = $opt.Ttl; SummariserInterval = $opt.SummInt }
    return [ScrnArr+Analysis]::new($D, $options, $series, $spikes)
}

# ============================================================================= 分析: 問題点・総合判定
function Add-Finding($A, [string]$sev, [string]$area, [string]$target, [string]$text, [string]$action) {
    $A.Findings.Add(@{ Sev = $sev; Area = $area; Target = $target; Text = $text; Action = $action })
}
# 1 種類の指摘に挙げるラベルの数。ラベルが多い試験でも、サマリーの表が読める長さに収まるようにする
$script:MaxLabelFindings = 15
# ラベルごとの指摘を加える。ラベルが多い場合は $key（統計値の名前）の大きいものを選び、残りは数だけを 1 行にまとめる
#   $stats: 指摘するラベルの統計値（ラベルの名前順）、$make: 統計値 → @(内容, 推奨される対応)、$rest: 残りの行の内容、$sheet: 残りを確認するシート
function Add-LabelFindings($A, [string]$sev, [string]$area, $stats, [string]$key, [scriptblock]$make, [string]$rest, [string]$sheet) {
    $stats = @($stats)
    $keep = @{}
    foreach ($s in ($stats | Sort-Object @{ Expression = $key; Descending = $true }, Ix | Select-Object -First $script:MaxLabelFindings)) { $keep[$s.Ix] = $true }
    foreach ($s in $stats) {
        if (-not $keep.ContainsKey($s.Ix)) { continue }
        $text, $action = & $make $s
        Add-Finding $A $sev $area $s.Label $text $action
    }
    $more = $stats.Count - $keep.Count
    if ($more -gt 0) { Add-Finding $A $sev $area ('ほか ' + $more + ' 種類') $rest ($sheet + 'シートの「判定」と「コメント」の列で確認してください。') }
}
$script:Severities = @('重大', '警告', '注意', '情報')    # 重い順
$script:ClassAdvice = @{
    'E5XX' = 'サーバ内部のエラーです。同じ時刻のアプリケーション・Web/AP サーバ・DB のログで例外やリソース不足（コネクションプール・スレッド・メモリ）を確認してください。'
    'E4XX' = 'リクエストが受け付けられていません。401/403 は認証（トークンの期限切れ・権限）、404 は URL、400/422 は送信データ、429 は流量制限を確認してください。'
    'E3XX' = 'リダイレクトの応答です。URL の誤り（末尾の / や http/https）、またはログインページへの転送（認証切れ）を確認してください。'
    'ESES' = 'セッションが切れてログイン画面に戻されています（差し込み要素 session_check が検出）。セッションのタイムアウト時間・ログインの成否・クッキー管理（cookie_manager）・同時ログインの制限（同じユーザーで複数スレッドがログインしていないか。テストデータの共有範囲 csv_share_mode）を確認してください。'
    'EERR' = 'HTTP 200 などの正常な応答の中に、エラー画面・入力エラーの文字列（画面一覧の「エラー検出文字列」・設定 error_texts）があります。結果ツリー・error_detail.xml で応答の画面を確認し、テストデータ・入力値・サーバのエラーを確認してください。'
    'EASR' = '応答は返っていますが、期待した画面ではありません（画面検証文字列・期待ステータスと異なる）。ログイン・CSRF トークン（token_carry）・前の画面から取り出した値（抽出）・テストデータを確認してください。'
    'EDUR' = '応答時間の上限（応答時間検証）を超えたため失敗として記録されています。遅い応答の原因（サーバの処理・待ち）を確認してください。'
    'ETMO' = '応答または接続がタイムアウトしました。サーバの過負荷・処理の停止、または RESPONSE_TIMEOUT / CONNECT_TIMEOUT の値を確認してください。'
    'ECON' = '接続が拒否・切断されました。サーバ・ロードバランサの停止や接続数の上限、KeepAlive のタイムアウトの不一致を確認してください。'
    'ENET' = '名前解決または TLS（証明書・プロトコル）のエラーです。HOST の設定・DNS・証明書を確認してください。'
    'EOTH' = 'エラーのメッセージ（エラー分析シート）を確認してください。応答コードが「Non HTTP response code: 例外の名前」の場合は、応答を受け取る前に失敗しています（URISyntaxException・IllegalArgumentException は、URL に置換されていない変数 ${…} や URL に使えない文字がある場合に発生します）。'
}
# エラーの種類の表示用の名前（分類 + 応答コード + メッセージ）
function Get-ErrorTitle($g) {
    $t = $script:ErrClasses[$g.Cls]
    if ($g.Code) { $t += ' ' + $g.Code }
    if ($g.Msg -and $g.Msg -ne $g.Code) { $t += ' ' + $g.Msg }
    return (OneLine $t 120)
}
# 統計値から問題点・リスク（重大 / 警告 / 注意）と推奨される対応を洗い出す
function Get-Findings($A, $D, $ctx) {
    $U = $(if ($ctx.Screen) { '画面操作' } else { 'リクエスト' })
    $statSheet = if ($ctx.Screen) { '画面別統計' } else { 'リクエスト別統計' }
    $opt = $ctx.Opt
    $P = [int]$opt.Pct
    $lim = [double]$opt.RtLimit
    $elim = [double]$opt.ErrLimit
    $T = $A.Total
    if ($A.Empty) {
        # 確認先は、このレポートに出力するものだけを案内する（jmeter.log がなければログ分析シートに内容はない）
        $where = 'jmeter.log（JMeter の -j で出力したログ）の ERROR のメッセージ'
        if ($ctx.Log) { $where = 'ログ分析シートの ERROR のメッセージ' }
        if ($D.Bad -gt 0) {
            Add-Finding $A '重大' 'データ' '全体' ('結果ファイルから読み込めるリクエストがありません。読み込めない行が ' + (N0 $D.Bad) + ' 行ありました（途中で切れた行、応答時間が数値でない行、見出しのない JTL で列の順序が既定と異なる場合など）。') 'JTL の 1 行目が見出し（timeStamp・elapsed などの列名）になっているか、見出しがない場合は JMeter の既定の列順になっているかを確認してください。'
        } else {
            Add-Finding $A '重大' 'データ' '全体' '結果ファイルに、リクエストの記録が 1 件もありません。テストが実行されていないか、最初のリクエストの前に停止しています。' ($where + 'を確認し、原因を取り除いてから再実行してください。')
        }
    } else {
        # ---- エラー率
        if ($T.ErrPct -gt $elim) {
            Add-Finding $A '重大' 'エラー' '全体' ('エラー率が ' + (Pc $T.ErrRate) + '（' + (N0 $T.N) + ' 件中 ' + (N0 $T.Err) + ' 件）で、基準（' + $elim + '% 以下）を超えています。') ('エラー分析シートで、エラーの種類・発生した' + $U + '・時間帯を確認し、原因を取り除いてから再試験してください。')
        } elseif ($T.Err -gt 0) {
            Add-Finding $A '警告' 'エラー' '全体' ('エラーが ' + (N0 $T.Err) + ' 件（エラー率 ' + (Pc $T.ErrRate) + '）発生しています。基準の ' + $elim + '% 以下は満たしています。') 'エラーの原因が試験データ・試験環境によるものか、システムの問題かを切り分けてください。'
        } else {
            Add-Finding $A '情報' 'エラー' '全体' ('エラーはありませんでした（' + (N0 $T.N) + ' 件すべてが成功）。') '-'
        }
        $bad = @($A.ByName | Where-Object { $_.N -gt 0 -and $_.ErrPct -gt $elim })
        if ($bad.Count -gt 0) {
            # 画面操作の行は原因を持たないため、同じ番号（S01）のリクエストで最も多いエラーを挙げる
            $topErrors = if ($ctx.Screen) { $ctx.DReq.TopErrors($true) } else { $D.TopErrors($false) }
            Add-LabelFindings $A '重大' 'エラー' $bad 'ErrPct' {
                param($s)
                $g = $null
                [void]$topErrors.TryGetValue($(if ($ctx.Screen) { [ScrnArr]::ScreenId($s.Label) } else { $s.Label }), [ref]$g)
                $txt = 'エラー率が ' + (Pc $s.ErrRate) + '（' + (N0 $s.N) + ' 件中 ' + (N0 $s.Err) + ' 件）で、基準（' + $elim + '% 以下）を超えています。'
                if ($g) { ($txt + '主なエラーは「' + (Get-ErrorTitle $g) + '」です。'), $script:ClassAdvice[$g.Cls] } else { $txt, '-' }
            } ('エラー率が基準（' + $elim + '% 以下）を超えた' + $U + 'が、ほかにもあります。') $statSheet
        }
        # エラーの種類ごとの説明（画面操作の行は原因を持たないため、画面テストではリクエストのエラーで分類する）
        $errSrc = $D; $errTot = [double]$T.Err; $errWho = 'エラー'
        if ($ctx.Screen -and $ctx.DReq) { $errSrc = $ctx.DReq; $errTot = [double]$ctx.AReq.Total.Err; $errWho = 'リクエストのエラー' }
        $byCls = [ordered]@{}
        foreach ($g in $errSrc.Errors.Values) { if ($byCls.Contains($g.Cls)) { $byCls[$g.Cls] += $g.Count } else { $byCls[$g.Cls] = $g.Count } }
        # ---- 画面テスト: セッション・ログイン（run_info.txt のテスト終了処理の件数）・埋め込みリソース
        $ri = $ctx.RunInfo
        $nLoginNg = 0L; $nLoginOk = 0L; $nSes = 0L
        if ($ri) {
            [void][long]::TryParse((Get-HashValue $ri 'login_ng' '0'), [ref]$nLoginNg)
            [void][long]::TryParse((Get-HashValue $ri 'login_ok' '0'), [ref]$nLoginOk)
            [void][long]::TryParse((Get-HashValue $ri 'session_expired' '0'), [ref]$nSes)
        }
        foreach ($cls in $script:ErrClasses.Keys) {
            if (-not $byCls.Contains($cls) -or $errTot -le 0) { continue }
            $sev = '注意'
            if ($cls -eq 'E5XX' -or $cls -eq 'ETMO' -or $cls -eq 'ECON' -or $cls -eq 'ESES') { $sev = '警告' }
            $msgCls = if ($byCls[$cls] -eq $errTot) { $errWho + ' ' + (N0 $errTot) + ' 件は、すべてこの種類です。' } else { $errWho + ' ' + (N0 $errTot) + ' 件のうち ' + (N0 $byCls[$cls]) + ' 件（' + (Pc ($byCls[$cls] / $errTot) 1) + '）がこの種類です。' }
            if ($cls -eq 'ESES' -and $nSes -gt 0) { $msgCls += '（run_info.txt のセッション切れ検出: ' + (N0 $nSes) + ' 回）' }
            Add-Finding $A $sev 'エラー' $script:ErrClasses[$cls] $msgCls $script:ClassAdvice[$cls]
        }
        if ($nSes -gt 0 -and -not $byCls.Contains('ESES')) {
            Add-Finding $A '警告' 'セッション' '全体' ('セッション切れ（ログイン画面に戻された、またはタイムアウトの文言が表示された）を ' + (N0 $nSes) + ' 回検出しました（run_info.txt の記録）。') $script:ClassAdvice['ESES']
        }
        if ($nLoginNg -gt 0) {
            $txtL = 'ログインに ' + (N0 $nLoginNg) + ' 回失敗し、' + (N0 $nLoginOk) + ' 回成功しました（run_info.txt の記録）。'
            Add-Finding $A '警告' 'ログイン' '全体' $txtL 'テストデータ（ユーザー・パスワード）・ログインの行の画面検証文字列・CSRF トークンの引継ぎ（token_carry）・同じユーザーの同時ログインの制限（csv_share_mode）を確認してください。失敗の詳細は jmeter.log の「[ログイン失敗]」の行（ログ分析シート）にあります。'
        } elseif ($nLoginOk -gt 0) {
            Add-Finding $A '情報' 'ログイン' '全体' ('ログインは ' + (N0 $nLoginOk) + ' 回すべて成功しました。') '-'
        }
        if ($ctx.ASub -and -not $ctx.ASub.Empty -and $ctx.ASub.Total.Err -gt 0) {
            Add-Finding $A '注意' '埋め込みリソース' '全体' ('埋め込みリソースとリダイレクトの取得 ' + (N0 $ctx.ASub.Total.N) + ' 件のうち ' + (N0 $ctx.ASub.Total.Err) + ' 件が失敗しました。') '埋め込みリソースシートで URL を確認してください。存在しない画像・CSS・JavaScript（404）や、外部サイトのリソースを取得していることがあります（取得する URL は、設定 embedded_include / embedded_exclude で絞り込めます）。'
        }
        if ($A.Burst) {
            Add-Finding $A '注意' 'エラー' '全体' ('エラー ' + (N0 $T.Err) + ' 件のうち ' + (N0 $A.Burst.Count) + ' 件が ' + (FromEpoch $A.Burst.From).ToString('HH:mm:ss', $script:Inv) + ' ～ ' + (FromEpoch $A.Burst.To).ToString('HH:mm:ss', $script:Inv) + ' に集中しています。') '同じ時刻のサーバ側の事象（再起動・GC・バッチ処理・スケールイン・ネットワークの切断）を確認してください。'
        }
        # ---- 応答時間
        $active = @($A.ByName | Where-Object { $_.N -gt 0 })
        $worst = $null
        foreach ($s in $active) { if ($null -eq $worst -or $s.Pct -gt $worst.Pct) { $worst = $s } }
        $over = @($active | Where-Object { $_.Pct -gt $lim })
        $near = @($active | Where-Object { $_.Pct -le $lim -and $_.Pct -gt $lim * 0.8 })
        if ($over.Count -gt 0) {
            Add-LabelFindings $A '重大' '応答時間' $over 'Pct' {
                param($s)
                $act = 'サーバ側の処理時間（AP・DB・外部連携）を確認してください。'
                if ($D.Has.Latency -and $s.AvgLat -gt 0 -and $s.AvgLat -ge $s.Avg * 0.8) { $act = '応答時間の 80% 以上が、最初の 1 バイトを受け取るまでの時間です。サーバ側の処理時間、通信の遅延、接続にかかる時間を確認してください。' }
                if ($D.Has.Connect -and $s.AvgCon -gt 0 -and $s.AvgCon -ge $s.Avg * 0.3) { $act = '接続の確立（Connect）に時間がかかっています。KeepAlive・TLS・ロードバランサの設定を確認してください。' }
                ('第 ' + $P + ' パーセンタイルが ' + (Format-Limit $s.Pct) + ' ms で、基準の ' + (Format-Limit $lim) + ' ms を超えています（平均 ' + (Ms $s.Avg) + '、最大 ' + (Ms $s.Max) + '）。'), $act
            } ('第 ' + $P + ' パーセンタイルが基準の ' + (Format-Limit $lim) + ' ms を超えた' + $U + 'が、ほかにもあります。') $statSheet
        } elseif ($worst) {
            Add-Finding $A '情報' '応答時間' '全体' ([string]$A.L + ' 種類すべての' + $U + 'で、第 ' + $P + ' パーセンタイルが基準（' + (Format-Limit $lim) + ' ms 以下）を満たしています。最も長いのは「' + $worst.Label + '」の ' + (Ms $worst.Pct) + ' です。') '-'
        }
        if ($near.Count -gt 0) {
            Add-LabelFindings $A '注意' '応答時間' $near 'Pct' {
                param($s)
                ('第 ' + $P + ' パーセンタイルは ' + (Format-Limit $s.Pct) + ' ms です。基準の ' + (Format-Limit $lim) + ' ms 以内ですが、その 80%（' + (Format-Limit ($lim * 0.8)) + ' ms）を超えています。'), '負荷を増やしても基準を満たすか、スレッド数を段階的に増やして確認してください。'
            } ('第 ' + $P + ' パーセンタイルが基準の 80%（' + (Format-Limit ($lim * 0.8)) + ' ms）を超えた' + $U + 'が、ほかにもあります。') $statSheet
        }
        # ばらつき（遅い側の 1% が中央値の 5 倍以上）と、突出（最大だけが第 90 パーセンタイルの 10 倍以上）
        $wide = @($active | Where-Object { $_.IsWide })
        $peak = @($active | Where-Object { $_.IsPeaked })
        if ($wide.Count -gt 0) {
            Add-LabelFindings $A '注意' 'ばらつき' $wide 'Tail' {
                param($s)
                ('応答時間のばらつきが大きく、第 99 パーセンタイル（' + (Ms $s.P99) + '）が中央値（' + (Ms $s.Med) + '）の ' + (N1 $s.Tail) + ' 倍です。'), '一部のリクエストだけが遅くなる要因（GC による一時停止（STW）・ロック待ち・DB の遅いクエリ・コネクションプールの待ち・外部サービスの応答の遅れ）を確認してください。'
            } ('応答時間のばらつきが大きい' + $U + 'が、ほかにもあります。') $statSheet
        }
        if ($peak.Count -gt 0) {
            Add-LabelFindings $A '注意' '突出' $peak 'Max' {
                param($s)
                ('最大応答時間（' + (Ms $s.Max) + '）が、第 90 パーセンタイル（' + (Ms $s.P90) + '）の ' + (N1 ($s.Max / $s.P90)) + ' 倍と突出しています。'), '突出した時刻を時系列シートで確認し、同じ時刻のサーバのログ・リソース（CPU・GC・ディスク）を調べてください。'
            } ('最大応答時間が突出した' + $U + 'が、ほかにもあります。') $statSheet
        }
        # ---- 安定性（定常状態の最初の 1/3 と最後の 1/3）
        $r = $A.Trend
        if ($r -and $null -ne $r.RtRatio) {
            $lead = '定常状態（' + (FromEpoch $r.From).ToString('HH:mm:ss', $script:Inv) + ' ～ ' + (FromEpoch $r.To).ToString('HH:mm:ss', $script:Inv) + '）の最初の 1/3 と最後の 1/3 を比べると、'
            $slower = @($r.Labels | Where-Object { $null -ne $_.Ratio -and $_.Ratio -ge 1.2 -and ($_.Last - $_.First) -ge 30 } | Sort-Object @{ Expression = 'Ratio'; Descending = $true }, Ix | Select-Object -First 5)
            foreach ($x in $slower) {
                Add-Finding $A '警告' '安定性' $D.Labels[$x.Ix].Name ($lead + '平均応答時間が ' + (Ms $x.First) + ' から ' + (Ms $x.Last) + ' に増加（悪化）しています（' + (SgnPc (($x.Ratio - 1) * 100)) + '）。') ('この' + $U + 'は、時間とともに遅くなっています。処理の内容（DB の検索・データ量の増加・コネクションプール・キャッシュ）を確認し、長時間の試験（ロングラン）で再確認してください。')
            }
            $chg = ($r.RtRatio - 1) * 100
            $fromTo = (Ms $r.AvgFirst) + ' から ' + (Ms $r.AvgLast)
            if ($r.RtRatio -ge 1.2 -and ($r.AvgLast - $r.AvgFirst) -ge 30) {
                Add-Finding $A '警告' '安定性' '定常状態' ($lead + '全体の平均応答時間が ' + $fromTo + ' に増加（悪化）しています（' + (SgnPc $chg) + '）。') 'メモリリーク・コネクションプールの枯渇・キャッシュや DB の肥大化など、時間とともに悪化する要因を確認してください。長時間の試験（ロングラン）での再確認をお勧めします。'
            } elseif ($r.RtRatio -le 0.8 -and ($r.AvgFirst - $r.AvgLast) -ge 30) {
                Add-Finding $A '情報' '安定性' '定常状態' ($lead + '全体の平均応答時間が ' + $fromTo + ' に短縮（改善）しています（' + (SgnPc $chg) + '）。ウォームアップやキャッシュの効果と考えられます。') '-'
            } else {
                Add-Finding $A '情報' '安定性' '定常状態' ($lead + '全体の平均応答時間に大きな差はありません（' + (Ms $r.AvgFirst) + ' → ' + (Ms $r.AvgLast) + '、' + (SgnPc $chg) + '）。') '-'
            }
            if ($null -ne $r.TpsRatio -and $r.TpsRatio -lt 0.8) {
                Add-Finding $A '注意' '安定性' '定常状態' ($lead + 'スループットが ' + (Format-Throughput $r.TpsFirst $ctx.Screen) + ' から ' + (Format-Throughput $r.TpsLast $ctx.Screen) + ' に下がっています（' + (SgnPc (($r.TpsRatio - 1) * 100)) + '）。') '時系列シートで下がった時間帯を特定し、応答時間、動作中のスレッド数、思考時間の設定、JMeter 側の負荷を確認してください。'
            }
        }
        # ---- 周期・スパイク（1 秒単位の遅延の集中。説明書の R26: スパイク・周期 / R27: 新規接続の遅延 / R28: JMeter 側の一時停止の兆候）
        $spk = $ctx.AReq.Spike
        if ($spk -and $spk.Available) {
            $nEv = $spk.Events.Count
            if ($nEv -ge 3) {
                $txt = 'スパイク（遅いリクエストが 1 秒間に集中した時間）が ' + (N0 $nEv) + ' 回発生しました'
                if ($null -ne $spk.Period) { $txt = 'スパイク（遅いリクエストが 1 秒間に集中した時間）が、' + (Get-SpikePeriodText $spk) + 'の周期で ' + (N0 $nEv) + ' 回発生しました' }
                if ($spk.PhaseShare -ge 0.6) { $txt += '（毎分 ' + (Sec2 $spk.PhaseSec) + ' 秒前後）' }
                $txt += '。遅いリクエスト ' + (N0 $spk.SlowTotal) + ' 件の ' + (Pc $spk.SpikeShare 0) + ' がスパイク中に集中し、その応答時間は平均 ' + (Ms $spk.SpikeSlowAvg) + '、最大 ' + (Ms $spk.SpikeMax) + ' です。'
                $cn0 = Get-SpikeCauseName $spk
                if ($cn0) { $txt += '遅れの主な内訳は、' + $cn0 + 'です。' }
                if ($spk.StallSuspect) { $act = 'スパイク中にリクエストの開始が途切れているため、まず JMeter（負荷をかける側）の一時停止（GC による一時停止（STW）・CPU 不足）を確認してください（JMeter の GC ログ: 環境変数 JVM_ARGS に -Xlog:gc*:file=gc.log:time,uptime を指定）。' }
                elseif ($spk.Cause -eq 'connect') { $act = 'JMeter の接続の作り直し（httpclient4.time_to_live）・TLS・名前解決・ロードバランサの接続処理を確認し、-Jhttpclient4.time_to_live で値を変えるとスパイクの間隔も変わるかを確かめてください。' }
                elseif ($spk.Cause -eq 'wait') { $act = '周期・スパイク分析シートの時刻（毎分の何秒目か・スパイクの一覧）と同じ時刻に、サーバ側で動いた処理（AP サーバの GC による一時停止（STW）、コネクションプールの検査やアイドル接続の整理、接続の取得待ち、DB のイベントやロック待ち、オートスケール、監視の収集など）を、ログ・メトリクスで確認してください。' }
                elseif ($spk.Cause -eq 'recv') { $act = '応答の大きさ・帯域と、サーバが送信の途中で止まっていないかを確認してください。' }
                else { $act = '周期・スパイク分析シートの時刻と同じ時刻の、サーバ側のログ・メトリクスを確認してください。' }
                Add-Finding $A '注意' 'スパイク・周期' '全体' $txt $act
            }
            if ($spk.ConnSlow) {
                $txt = '遅いリクエストの ' + (Pc $spk.NewSlow 0) + ' が新規接続（接続を新しく確立したリクエスト。Connect > 0）です（リクエスト全体では ' + (Pc $spk.NewAll 1) + '）。'
                if ($spk.HasThreads -and $spk.IvNew.N -ge 10) { $txt += 'スレッドごとの再接続の間隔は、中央値で ' + (N1 ($spk.IvNew.P50 / 1000.0)) + ' 秒です（httpclient4.time_to_live は ' + (N0 $opt.Ttl) + ' ms）。' }
                $act = '接続の確立が遅い原因（TLS のハンドシェイク・名前解決・ロードバランサ・送信元のポート）を確認してください。'
                if ($spk.TtlMatch) { $act += '再接続の間隔が httpclient4.time_to_live と一致するため、JMeter が定期的に接続を作り直すときに遅れています（-Jhttpclient4.time_to_live で値を変えると、遅れる間隔も変わるかを確認）。' }
                Add-Finding $A '注意' '接続' '全体' $txt $act
            }
            if ($spk.StallSuspect) {
                Add-Finding $A '注意' '実行環境' 'JMeter' ('スパイク ' + (N0 $nEv) + ' 回のうち ' + (N0 $spk.StallEvents) + ' 回で、リクエストの開始が途切れています（開始の空白の最大は、スパイク中が ' + (N0 $spk.GapSpike) + ' ms、通常の 1 秒間が ' + (N0 $spk.GapBase) + ' ms。いずれも中央値）。') 'JMeter（負荷をかける側）が一時停止していた可能性があります（GC による一時停止（STW）・CPU 不足・仮想マシンの一時停止）。JMeter の GC ログ（環境変数 JVM_ARGS に -Xlog:gc*:file=gc.log:time,uptime を指定）と CPU・メモリを確認し、応答時間に負荷をかける側の停止が含まれていないか確かめてください。'
            }
        }
        # ---- 接続・Apdex・件数
        if ($D.Has.Connect -and $T.AvgCon -ge 50 -and $T.Avg -gt 0 -and $T.AvgCon -ge $T.Avg * 0.2) {
            Add-Finding $A '注意' '接続' '全体' ('接続の確立（Connect）に、平均 ' + (Ms $T.AvgCon) + '（平均応答時間の ' + (Pc ($T.AvgCon / $T.Avg) 0) + '）かかっています。新規接続の割合は ' + (Pc $T.CnRatio 1) + ' です。') 'KeepAlive（接続の再利用）が無効になっていないか、TLS のハンドシェイク・ロードバランサ・プロキシの処理を確認してください。'
        }
        $rating = Get-ApdexRating $T.Apdex
        $apJudge = Get-ApdexJudge $T.Apdex
        if ($apJudge -eq '警告') {
            Add-Finding $A '警告' 'Apdex' '全体' ('Apdex（T=' + (Format-Limit $D.ApdexT) + ' ms・F=' + (Format-Limit $D.ApdexF) + ' ms）が ' + $T.Apdex.ToString('0.000', $script:Inv) + '（' + $rating + '）です。') ('遅い、または失敗した' + $U + 'の割合が大きく、利用者の不満が大きい状態です。' + $statSheet + 'シートで Apdex の低い' + $U + 'を確認し、そこから改善してください。')
        } elseif ($apJudge -eq '注意') {
            Add-Finding $A '注意' 'Apdex' '全体' ('Apdex（T=' + (Format-Limit $D.ApdexT) + ' ms・F=' + (Format-Limit $D.ApdexF) + ' ms）が ' + $T.Apdex.ToString('0.000', $script:Inv) + '（' + $rating + '）です。') ($statSheet + 'シートで Apdex の低い' + $U + 'を確認し、満足（T 以下）の割合を上げる余地がないか検討してください。')
        } else {
            Add-Finding $A '情報' 'Apdex' '全体' ('Apdex（T=' + (Format-Limit $D.ApdexT) + ' ms・F=' + (Format-Limit $D.ApdexF) + ' ms）は ' + $T.Apdex.ToString('0.000', $script:Inv) + '（' + $rating + '）です。') '-'
        }
        $low = @($active | Where-Object { $_.N -lt 30 } | ForEach-Object { $_.Label + '（' + $_.N + ' 件）' })
        if ($low.Count -gt 0) {
            $txt = ($low | Select-Object -First 8) -join '、'
            if ($low.Count -gt 8) { $txt += '、ほか ' + ($low.Count - 8) + ' 種類' }
            Add-Finding $A '情報' 'データ量' '全体' ('件数が 30 件未満の' + $U + 'は、少数の遅い応答でパーセンタイルが大きく変わります。対象は ' + $txt + 'です。') '実行時間を延ばすなどして、件数を増やしてください。'
        }
        if ($D.Bad -gt 0) {
            Add-Finding $A '警告' 'データ' $D.Source ('読み込めない行が ' + (N0 $D.Bad) + ' 行あり、集計から除きました。') 'その行の列と値を確認してください。テストの終了前にコピーしたファイルの場合は、終了後のファイルで作り直してください。'
        }
        if (-not $D.Has.Success) {
            Add-Finding $A '警告' 'データ' $D.Source '成否の列がないため、応答コードが 2xx または 3xx の行を成功と推定しました。画面検証の失敗は、成功に数えられています。' '成否（CSV の success 列、XML の s 属性）を保存する設定にして、再試験してください。'
        }
        if ($ctx.Screen -and $T.Err -eq 0 -and $ctx.AReq.Total.Err -gt 0) {
            Add-Finding $A '警告' 'データ' '画面操作とリクエスト' ('画面操作の失敗は 0 件ですが、リクエストは ' + (N0 $ctx.AReq.Total.Err) + ' 件失敗しています。') 'エラー分析シートで、画面操作の範囲に含まれないリクエストの失敗や、途中で中断された画面操作がないか確認してください。'
        }
    }
    if ($D.XmlIncomplete) {
        Add-Finding $A '警告' 'データ' $D.Source 'XML を最後まで読み取れなかったため、読み取れた範囲だけを集計しています。' 'テストが最後まで終わっているか（ファイルの末尾が </testResults> か）を確認してください。'
    }
    # ---- JMeter ログ
    $log = $ctx.Log
    if ($log) {
        foreach ($f in @($log.Fatal | Select-Object -Unique)) {
            Add-Finding $A '重大' '実行環境' 'JMeter' ('jmeter.log に重大なエラーがあります: ' + $f) '結果が欠けている可能性があります。原因を取り除いてから再実行してください。'
        }
        $fatN = if ($log.Levels.Contains('FATAL')) { [int]$log.Levels['FATAL'] } else { 0 }
        if ($fatN -gt 0) {
            $topF = @($log.Groups | Where-Object { $_.Level -eq 'FATAL' } | Select-Object -First 1)
            $txtF = 'jmeter.log に FATAL が ' + (N0 $fatN) + ' 件あります'
            if ($topF.Count -gt 0) { $txtF += '（主なもの: ' + (OneLine $topF[0].Msg 120) + '）' }
            Add-Finding $A '重大' '実行環境' 'JMeter' ($txtF + '。') 'ログ分析シートでメッセージと説明を確認してください。'
        }
        $errN = [int]$log.Levels['ERROR']
        if ($errN -gt 0) {
            $top = @($log.Groups | Where-Object { $_.Level -eq 'ERROR' } | Select-Object -First 1)
            $txt = 'jmeter.log に ERROR が ' + (N0 $errN) + ' 件あります'
            if ($top.Count -gt 0) { $txt += '（主なもの: ' + (OneLine $top[0].Msg 120) + '）' }
            Add-Finding $A '警告' '実行環境' 'JMeter' ($txt + '。') 'ログ分析シートでメッセージと説明を確認してください。'
        }
        foreach ($g in @($log.Groups | Where-Object { $_.Level -eq 'WARN' -and ($_.Sev -eq '警告' -or $_.Sev -eq '重大') })) {
            Add-Finding $A '注意' '実行環境' 'JMeter' ('jmeter.log の警告: ' + (OneLine $g.Msg 140) + '（' + (N0 $g.Count) + ' 件）') $g.Advice
        }
        if ($log.Stopped) {
            $loopsV = ''
            if ($ctx.RunInfo) { $loopsV = [string](Get-HashValue $ctx.RunInfo 'loops' '') }
            $kind = if ($log.StopKind) { $log.StopKind } else { '停止操作' }
            if ($loopsV -eq '-1') {
                Add-Finding $A '情報' '実行' 'JMeter' ('テストは、' + $kind + 'で終了しています。ループ回数が無限（-1）の設定のため、予定どおりの終了です。') '「停止」は実行中のリクエストを中断するため、停止した時刻のリクエストがエラーになることがあります。エラー分析シートで、最後の時刻のエラーが停止によるものか確認してください（実行中のリクエストの完了を待って終える場合は「シャットダウン」を使います）。'
            } else {
                Add-Finding $A '注意' '実行' 'JMeter' ('テストは、' + $kind + 'で終了しています（設定したループ回数: ' + $(if ($loopsV) { $loopsV } else { '不明' }) + '）。') '予定どおりの終了か確認してください。途中で停止した場合は、必要な件数・時間を測定できているかも確認してください。'
            }
        }
    }
    # ---- データの照合
    foreach ($file in $ctx.ReadWarnings.Keys) {
        Add-Finding $A '警告' 'データ' $file $ctx.ReadWarnings[$file] 'ファイルが壊れていないか、テストの終了後にコピーしたものかを確認し、レポートを作り直してください。'
    }
    foreach ($c in $ctx.Checks) {
        if ($c.Result -eq '差あり') {
            Add-Finding $A '警告' 'データ' $c.Item ('比較先のファイルと件数が一致しません（集計元 ' + $c.A + '、比較先 ' + $c.B + '）。' + $c.Note) '同じ実行の結果ファイルか、書き込みが途中のファイルでないかを確認してください。'
        }
    }
    # 並べ替え: 重要度 → 加えた順
    $sorted = [System.Collections.Generic.List[object]]::new()
    foreach ($sev in $script:Severities) { foreach ($f in $A.Findings) { if ($f.Sev -eq $sev) { $sorted.Add($f) } } }
    $A.Findings = $sorted
}
# 問題点の重さから総合判定（合格 / 要確認 / 不合格）を決める
function Get-Verdict($A) {
    $crit = @($A.Findings | Where-Object { $_.Sev -eq '重大' }).Count
    $warn = @($A.Findings | Where-Object { $_.Sev -eq '警告' }).Count
    $caut = @($A.Findings | Where-Object { $_.Sev -eq '注意' }).Count
    if ($crit -gt 0) { return @{ Level = '不合格'; Crit = $crit; Warn = $warn; Caut = $caut } }
    if ($warn -gt 0) { return @{ Level = '要確認'; Crit = $crit; Warn = $warn; Caut = $caut } }
    return @{ Level = '合格'; Crit = $crit; Warn = $warn; Caut = $caut }
}

# ============================================================================= 画面テスト: 結果の行の種類（画面操作 / リクエスト / サブリクエスト）
# jmeter_scrn_tool の JMX の結果（result.jtl）には、次の 3 種類の行があります。
#   画面操作     : Transaction Controller の行（ラベル S01_画面ID_画面名_操作。応答メッセージが「Number of samples in transaction : …」）。
#                  画面操作のリクエストの応答時間の合計（思考時間は含まない）
#   リクエスト   : HTTP リクエストの行（ラベル S01-1_リクエスト名）。リダイレクト・埋め込みリソースの取得を含む応答時間
#   サブリクエスト: リクエストの中のリダイレクトの各段・埋め込みリソース（画像・CSS・JavaScript）の行（ラベル S01-1_リクエスト名-0・-1 …）
# 画面操作の行がある場合は、画面操作を主な集計の単位（サマリー・時系列・応答時間分布）にし、リクエストは「リクエスト別統計」、
# サブリクエストは「埋め込みリソース」シートで別に集計します（同じ時間を二重に数えないため）。
# 種類の判別と分割は、ScrnArr の SampleSet（Complete・Split）で行う。
# run_info.txt（jmeter_scrn_tool の JMX のテスト開始処理・テスト終了処理が出力する実行情報。名前=値）を読む
function Read-RunInfo([string]$path) {
    $h = [ordered]@{}
    foreach ($line in (Read-AllText $path).Split([char]10)) {
        $t2 = $line.Trim()
        if ($t2.Length -eq 0 -or $t2.StartsWith('#')) { continue }
        $p = $t2.IndexOf('=')
        if ($p -gt 0) { $h[$t2.Substring(0, $p).Trim()] = $t2.Substring($p + 1).Trim() }
    }
    return $h
}

# ============================================================================= レポート: 画面別統計
function Build-ScreenSheet($book, $Rep) {
    $sh = New-Sheet $book '画面別統計'
    $A = $Rep.A; $P = [int]$Rep.Opt.Pct; $lim = [double]$Rep.Opt.RtLimit; $elim = [double]$Rep.Opt.ErrLimit
    $AR = $Rep.AReq
    $last = 19
    $r = Sheet-Header $sh '画面別の統計（画面操作）' $Rep.TitleLine ('画面操作（画面一覧で画面ID・画面名・操作が同じ行のまとまり。JMeter の Transaction Controller）ごとの件数・エラー・応答時間です。応答時間は、その画面操作で送ったリクエスト（リダイレクト・埋め込みリソース・Ajax を含む）の応答時間の合計で、思考時間は含みません。' + (Get-CriteriaNote $Rep)) $last
    # 画面操作の番号 → リクエストの一覧（ラベルの名前順）
    $reqOf = @{}
    if ($AR) {
        foreach ($s0 in $AR.ByName) {
            $gid = [ScrnArr]::ScreenId($s0.Label)
            if (-not $gid) { continue }
            if (-not $reqOf.ContainsKey($gid)) { $reqOf[$gid] = [System.Collections.Generic.List[object]]::new() }
            $reqOf[$gid].Add($s0)
        }
    }
    $cols = @((Col 'No' 'int' 'c'), (Col '画面操作（ラベル）' '' '' 1 $true), (Col 'リクエスト数' 'int'), (Col '件数' 'int'), (Col 'エラー' 'int'), (Col 'エラー率' 'pct'),
        (Col '平均(ms)' 'd1'), (Col '最小(ms)' 'int'), (Col '中央値(ms)' 'd1'), (Col '90%tile(ms)' 'd1'), (Col '95%tile(ms)' 'd1'), (Col '99%tile(ms)' 'd1'), (Col '最大(ms)' 'int'),
        (Col '標準偏差(ms)' 'd1'), (Col 'スループット(件/分)' 'd1'), (Col 'Apdex' 'd3'), (Col '判定' '' 'c'), (Col 'コメント' '' '' 1 $true))
    SetWs $sh 2 @(5, 38, 8, 8.5, 7.5, 8.5, 8.5, 7.5, 8.5, 8.5, 8.5, 8.5, 8.5, 8.5, 10, 7, 7, 40)
    $rows = [System.Collections.Generic.List[object]]::new()
    $labels = $A.ByName
    $no = 1
    foreach ($s in $labels) {
        $jg = Get-LabelJudge $s $Rep
        $err = $s.Err; $errR = $s.ErrRate
        if ($s.Err -gt 0) { $err = Cv $s.Err 'w'; $errR = Cv $s.ErrRate 'w' }
        if ($null -ne $s.ErrPct -and $s.ErrPct -gt $elim) { $errR = Cv $s.ErrRate 'wb' }
        $pv = @($s.P90, $s.P95, $s.P99)
        $pIdx = @{ 90 = 0; 95 = 1; 99 = 2 }
        if ($pIdx.ContainsKey($P) -and $null -ne $s.Pct -and $s.Pct -gt $lim) { $pv[$pIdx[$P]] = Cv $s.Pct 'wb' }
        $med = $s.Med
        if ($P -eq 50 -and $null -ne $s.Pct -and $s.Pct -gt $lim) { $med = Cv $s.Med 'wb' }
        $ap = $s.Apdex
        if ($null -ne $s.Apdex -and $s.Apdex -lt 0.85) { $ap = Cv $s.Apdex 'w' }
        $cm = $jg[1]
        if ($jg[0] -ne 'OK') { $cm = Cv $jg[1] 'w' }
        $gid = [ScrnArr]::ScreenId($s.Label)
        $nReq = '-'
        if ($gid -and $reqOf.ContainsKey($gid)) { $nReq = $reqOf[$gid].Count }
        $tpm = $null
        if ($null -ne $s.Tps) { $tpm = $s.Tps * 60 }
        $rows.Add(@($no, $s.Label, $nReq, $s.N, $err, $errR, $s.Avg, $s.Min, $med, $pv[0], $pv[1], $pv[2], $s.Max, $s.Std, $tpm, $ap, (JudgeCv $jg[0]), $cm))
        $no++
    }
    $T = $A.Total
    if (-not $A.Empty) {
        $tpmT = $null
        if ($null -ne $T.Tps) { $tpmT = $T.Tps * 60 }
        $rows.Add(@{ Style = 'tot'; Values = @('', '全体（合計）', '', $T.N, $T.Err, $T.ErrRate, $T.Avg, $T.Min, $T.Med, $T.P90, $T.P95, $T.P99, $T.Max, $T.Std, $tpmT, $T.Apdex, '', '') })
    }
    $tb = Write-Table $sh $r 2 $cols $rows
    if ($A.Empty) { Add-Toc $sh '画面操作の記録がないため、集計値はありません' } else { Add-Toc $sh '画面操作ごとの件数・エラー率・応答時間（平均・パーセンタイル）・スループット（件/分）・Apdex・判定' }
    $sh.FreezeRows = $tb.HeaderRow
    $sh.FreezeCols = 3
    $sh.PrintRows = '$' + $tb.HeaderRow + ':$' + $tb.HeaderRow
    if ($labels.Count -gt 0) {
        $sh.Filter = (CRef $tb.HeaderRow 2) + ':' + (CRef ($tb.FirstRow + $labels.Count - 1) $last)
        $pc = @{ 50 = 10; 90 = 11; 95 = 12; 99 = 13 }
        $col = $pc[$P]
        $sh.DataBars.Add(@(((CRef $tb.FirstRow $col) + ':' + (CRef ($tb.FirstRow + $labels.Count - 1) $col)), '8D99AE'))
        $sh.DataBars.Add(@(((CRef $tb.FirstRow 7) + ':' + (CRef ($tb.FirstRow + $labels.Count - 1) 7)), 'B3868F'))
    }
    $r = $tb.NextRow
    # ---- グラフ: 画面操作ごとの平均と判定のパーセンタイル
    if ($labels.Count -gt 0) {
        $n = [Math]::Min($labels.Count, 30)
        $cats = [System.Collections.Generic.List[string]]::new()
        $vAvg = [System.Collections.Generic.List[object]]::new(); $vPct = [System.Collections.Generic.List[object]]::new()
        for ($k = 0; $k -lt $n; $k++) { $cats.Add([string]$labels[$k].Label); $vAvg.Add($labels[$k].Avg); $vPct.Add($labels[$k].Pct) }
        $fr = $tb.FirstRow; $lr = $tb.FirstRow + $n - 1
        $pcol = @{ 50 = 10; 90 = 11; 95 = 12; 99 = 13 }[$P]
        $h = [Math]::Max(14, $n + 6)
        $r = H2 $sh $r '画面操作ごとの応答時間（グラフ）' $last
        Add-Toc $sh '平均と判定のパーセンタイルのグラフ'
        Add-Chart $sh 2 $r 12 ($r + $h) @{ Type = 'bar'; Title = ('画面操作の応答時間（平均・' + $P + '%tile・ms）'); Key = '画面操作の応答時間（グラフ）'; CatRef = (ARef $sh $fr 3 $lr 3); Cats = $cats.ToArray(); YFmt = '#,##0'
            Series = @(@{ Name = '平均'; NameRef = (ARef $sh $tb.HeaderRow 8 $tb.HeaderRow 8); Ref = (ARef $sh $fr 8 $lr 8); Values = $vAvg.ToArray(); Color = '7D8AA3' },
                @{ Name = ($P.ToString() + '%tile'); NameRef = (ARef $sh $tb.HeaderRow $pcol $tb.HeaderRow $pcol); Ref = (ARef $sh $fr $pcol $lr $pcol); Values = $vPct.ToArray(); Color = $script:CAccent }) }
        $r += $h + 2
    }
    # ---- 画面操作の内訳（リクエスト）
    if ($AR -and $labels.Count -gt 0) {
        $r = H2 $sh $r '画面操作の内訳（リクエスト）' $last
        Add-Toc $sh '画面操作の内訳（リクエストごとの平均応答時間と割合）'
        $r = Note $sh $r '画面操作で送ったリクエスト（ラベル S01-1_～）ごとの件数・応答時間と、画面操作の平均応答時間に占める割合です。割合の大きいリクエストほど、画面の応答時間に大きく影響しています（画像・CSS などの内訳は埋め込みリソースシート）。' $last
        $rows = [System.Collections.Generic.List[object]]::new()
        foreach ($s in $labels) {
            $gid = [ScrnArr]::ScreenId($s.Label)
            if (-not $gid -or -not $reqOf.ContainsKey($gid)) { continue }
            foreach ($q in $reqOf[$gid]) {
                $share = $null
                if ($null -ne $s.Avg -and $s.Avg -gt 0 -and $null -ne $q.Avg) { $share = ([double]$q.Avg * [double]$q.N / [Math]::Max(1.0, [double]$s.N)) / [double]$s.Avg }
                $errQ = $q.ErrRate
                if ($q.Err -gt 0) { $errQ = Cv $q.ErrRate 'w' }
                $rows.Add(@($s.Label, $q.Label, $q.N, $errQ, $q.Avg, $q.Pct, $q.Max, $share))
            }
        }
        $t2 = Write-Table $sh $r 2 @((Col '画面操作' '' '' 1 $true), (Col 'リクエスト（ラベル）' '' '' 4 $true), (Col '件数' 'int'), (Col 'エラー率' 'pct'), (Col '平均(ms)' 'd1'),
            (Col ($P.ToString() + '%tile(ms)') 'd1' '' 1 $false '判定のパーセンタイル(ms)'), (Col '最大(ms)' 'int'), (Col '画面操作に占める割合' 'pct1')) $rows
        $r = $t2.NextRow
    }
}

# ============================================================================= レポート: 埋め込みリソース
# サブリクエスト（リダイレクトの各段・埋め込みリソース。ラベル S01-1_リクエスト名-0・-1 …）を、URL の種類・URL ごとに集計する
function Get-ResourceType([string]$url) {
    # クエリ（?）・パスのパラメータ（;jsessionid=…）・フラグメント（#）を除いたパスの拡張子で判別する
    $ext = [regex]::Match($url, '^[^?;#]*\.([A-Za-z0-9]{1,6})(?:[?;#]|$)').Groups[1].Value.ToLowerInvariant()
    if (@('png', 'jpg', 'jpeg', 'gif', 'svg', 'webp', 'ico', 'bmp', 'avif') -contains $ext) { return '画像' }
    if ($ext -eq 'css') { return 'CSS' }
    if (@('js', 'mjs') -contains $ext) { return 'JavaScript' }
    if (@('woff', 'woff2', 'ttf', 'otf', 'eot') -contains $ext) { return 'フォント' }
    return 'その他（HTML・リダイレクトの各段など）'
}
function Build-ResourceSheet($book, $Rep) {
    $AS = $Rep.ASub
    $DS = $Rep.DSub
    if ($null -eq $AS -or $AS.Empty) { return }
    $sh = New-Sheet $book '埋め込みリソース'
    $P = [int]$Rep.Opt.Pct
    $last = 12
    $r = Sheet-Header $sh '埋め込みリソース・リダイレクト（サブリクエスト）' $Rep.TitleLine '画像・CSS・JavaScript の取得やリダイレクトなど、リクエストの中で送ったサブリクエストの集計です。これらの時間は、親のリクエストの応答時間に含まれています（足し合わせると二重に数えることになります）。種類と URL は、同じラベルで最初に記録された URL を示します。受信サイズの「-」は、記録がないことを示します。' $last
    SetWs $sh 2 @(5, 30, 44, 9, 8, 8.5, 8.5, 8.5, 9, 11, 9)
    # ---- 種類別
    $byType = [ordered]@{}
    foreach ($s in $AS.Labels) {
        $tp = Get-ResourceType $s.Info.Url
        if (-not $byType.Contains($tp)) { $byType[$tp] = @{ N = 0L; Err = 0L; Sum = 0.0; Max = 0; Bytes = 0.0 } }
        $x = $byType[$tp]
        $x.N += $s.N; $x.Err += $s.Err
        if ($null -ne $s.Avg) { $x.Sum += [double]$s.Avg * $s.N }
        if ($null -ne $s.Max -and $s.Max -gt $x.Max) { $x.Max = $s.Max }
        if ($null -ne $s.AvgBytes) { $x.Bytes += [double]$s.AvgBytes * $s.N }
    }
    $r = H2 $sh $r '種類別の集計' $last
    Add-Toc $sh '種類別の集計（画像・CSS・JavaScript など）'
    $rows = [System.Collections.Generic.List[object]]::new()
    foreach ($tp in $byType.Keys) {
        $x = $byType[$tp]
        $avg = $null; $ab = $null; $er = $null
        if ($x.N -gt 0) { $avg = $x.Sum / $x.N; $ab = $x.Bytes / $x.N; $er = $x.Err / [double]$x.N }
        if (-not $DS.Has.Bytes) { $ab = '-' }
        if ($x.Err -gt 0) { $er = Cv $er 'w' }
        $rows.Add(@($tp, $x.N, $x.Err, $er, $avg, $x.Max, $ab))
    }
    $tb = Write-Table $sh $r 2 @((Col '種類' '' '' 2 $true), (Col '件数' 'int'), (Col 'エラー' 'int'), (Col 'エラー率' 'pct'), (Col '平均(ms)' 'd1'), (Col '最大(ms)' 'int'), (Col '平均受信サイズ(バイト)' 'int')) $rows
    $r = $tb.NextRow
    # ---- URL 別（応答時間の合計が大きい順）
    $r = H2 $sh $r 'サブリクエスト別の集計（応答時間の合計が長い順）' $last 'サブリクエスト別の集計'
    Add-Toc $sh 'サブリクエスト別の集計（URL・件数・応答時間・受信サイズ）'
    $list = @($AS.Labels | Where-Object { $_.N -gt 0 } | Sort-Object @{ Expression = { $_.Avg * $_.N }; Descending = $true }, Label, Ix | Select-Object -First 50)
    $rows = [System.Collections.Generic.List[object]]::new()
    $no = 1
    foreach ($s in $list) {
        $parent = ''
        if ($s.Info.Parent -ge 0 -and $Rep.DAll) { $parent = $Rep.DAll.Labels[$s.Info.Parent].Name }
        $er = $s.ErrRate
        if ($s.Err -gt 0) { $er = Cv $s.ErrRate 'w' }
        $tp = Get-ResourceType $s.Info.Url
        $ab = if ($DS.Has.Bytes) { $s.AvgBytes } else { '-' }
        $rows.Add(@($no, $parent, ([string]$s.Info.Url), $tp, $s.N, $er, $s.Avg, $s.Pct, $s.Max, $ab, ([double]$s.Avg * $s.N / 1000.0)))
        $no++
    }
    $t2 = Write-Table $sh $r 2 @((Col 'No' 'int' 'c'), (Col '親のリクエスト' '' '' 1 $true), (Col 'URL' '' '' 1 $true), (Col '種類' '' '' 1 $true), (Col '件数' 'int'), (Col 'エラー率' 'pct'), (Col '平均(ms)' 'd1'),
        (Col ($P.ToString() + '%tile(ms)') 'd1' '' 1 $false '判定のパーセンタイル(ms)'), (Col '最大(ms)' 'int'), (Col '平均受信サイズ(バイト)' 'int'), (Col '応答時間の合計(秒)' 'd1')) $rows
    $r = $t2.NextRow
    if ($AS.Labels.Count -gt 50) { $r = Note $sh ($r - 1) ('サブリクエスト ' + $AS.Labels.Count + ' 種類のうち、応答時間の合計が長い 50 種類を表示しています。') $last; $r++ }
}

# ---- 結果ログ（scrn_result.log。jmeter_scrn_tool の JMX の「結果ログ出力」）
#   列: 日時・種別（画面操作 / リクエスト）・結果・ステータス・応答時間ms・受信バイト・ラベル・リクエスト（メソッド URL）・スレッド・メッセージ
# $D が $null のときは、件数の照合とエラーの詳細（失敗したリクエストの先頭の $maxDetail 件）だけに使う
function Read-ScrnResultLog([string]$path, $D, [int]$maxDetail) {
    $reader = [ScrnArr+SampleReader]::new($D)
    if ($null -ne $D) { $D.Format = '結果ログ' }
    $sr = [System.IO.StreamReader]::new($path, (Get-TextEncoding $path 1048576), $true, 1048576)
    try { $reader.ReadLog($sr, $maxDetail) } finally { $sr.Dispose() }
    return $reader
}

# ============================================================================= レポート: 共通の部品
function Sheet-Header($sh, [string]$title, [string]$sub, [string]$desc, [int]$lastCol, [string]$key = '') {
    SetW $sh 1 1.6
    SetC $sh 1 2 $title 'title'
    SetH $sh 1 30
    SetM $sh 2 2 2 $lastCol $sub 'n.s9.wrap'
    if ($desc) { SetM $sh 3 2 3 $lastCol $desc 'note' }
    Set-Sec $sh $title $key
    return 5
}
# 中見出しを書く。戻り値は次の行番号
# $key: 出力項目一覧での表の名前（見出しに件数・秒数などの値が入る場合に、値を含まない名前を指定する）
function H2($sh, [int]$r, [string]$text, [int]$lastCol, [string]$key = '') {
    $sh.Cells.SetLine($r, 2, $lastCol, $text, 'h2')
    SetH $sh $r 21
    Set-Sec $sh $text $key
    return $r + 1
}
# ---- 出力項目の記録（出力項目一覧 _Items.xlsx の元）
# これから書く表・グラフの見出し（$key は一覧での名前。省略時は見出しと同じ）
function Set-Sec($sh, [string]$text, [string]$key = '') {
    $sh.Items.Section = $text
    $sh.Items.SectionKey = if ($key) { $key } else { $text }
}
# 出力した項目を 1 つ記録する
#   $kind : 列（表の列）/ 項目（項目名と値）/ 指標（主要指標のタイル）/ グラフ / 判定項目 / 行（合計の行など）/ 判定 / 文章
#   $key  : 一覧での項目名（説明を引く名前）。$label: レポートの表記（省略時は $key）。$r・$c: レポートでの位置
function Add-Item($sh, [string]$kind, [string]$key, [string]$label = '', [int]$r = 0, [int]$c = 0) { $sh.Items.Add($kind, $key, $label, $r, $c) }
# このシートに実際に出力した内容を記録する。サマリーの「シートの構成」はこの記録から作るため、
# 出力していない内容（入力ファイルがない場合の表など）が目次に載ることはない
function Add-Toc($sh, [string]$text) { $sh.Toc.Add($text) }
# 注記（折り返す説明文）を書く。戻り値は次の行番号
function Note($sh, [int]$r, [string]$text, [int]$lastCol, [string]$st = 'note') {
    SetM $sh $r 2 $r $lastCol $text $st
    return $r + 1
}
# 表の列の定義（見出し・表示形式・配置・結合する列数・折り返し）を作る
# $item: 出力項目一覧での項目名（見出しがラベル・応答コード・パーセンタイルの値などで変わる列に指定する。省略時は見出し）
function Col([string]$h, [string]$f = '', [string]$a = '', [int]$span = 1, [bool]$wrap = $false, [string]$item = '') {
    return @{ H = $h; F = $f; A = $a; Span = $span; Wrap = $wrap; K = $item }
}
function Cv($v, [string]$flag) {
    # 表のセルの値 + 強調（w = 警告・注意の文字色 / wb = 太字 / nv = アクセント）
    $h = @{ V = $v }
    switch ($flag) { 'w' { $h.W = $true } 'wb' { $h.WB = $true } 'nv' { $h.NV = $true } 'b' { $h.B = $true } default { } }
    return $h
}
# 判定（OK / NG など）のセルの値と強調の指定を作る
function JudgeCv([string]$j) {
    if ($j -eq 'OK' -or $j -eq '合格') { return (Cv $j 'nv') }
    if ($j -eq 'NG' -or $j -eq '不合格' -or $j -eq '重大') { return (Cv $j 'wb') }
    if ($j -eq '注意' -or $j -eq '警告' -or $j -eq '要確認' -or $j -eq '差あり') { return (Cv $j 'w') }
    return (Cv $j '')
}
# 表（見出し行 + データ行）を書く。戻り値は次の行番号
function Write-Table($sh, [int]$r, [int]$c0, $cols, $rows) {
    $c = $c0
    foreach ($col in $cols) {
        $span = [int]$col.Span
        if ($span -gt 1) { SetM $sh $r $c $r ($c + $span - 1) $col.H 'th' } else { SetC $sh $r $c $col.H 'th' }
        # 日時の列は、日時が「########」と表示されない幅にする（列幅はシートで共通のため、同じ列を使うほかの表の列も広がる）
        if ($col.F -eq 'dt') { Set-MinWidth $sh $c ($c + $span - 1) $script:DtMinW }
        $sh.Items.Add('列', $(if ($col.K) { $col.K } else { $col.H }), $col.H, $r, $c)
        $c += $span
    }
    $lastCol = $c - 1
    $hr = $r
    $r++
    $i = 0
    # 列ごとのスタイル（表示形式・配置・折り返し）と結合する列数
    $spans = [int[]]::new($cols.Count)
    $formats = [string[]]::new($cols.Count)
    $k = 0
    foreach ($col in $cols) {
        $f = ''
        if ($col.F) { $f = '.' + $col.F }
        if ($col.A) { $f += '.' + $col.A }
        if ($col.Wrap) { $f += '.wrap' }
        $spans[$k] = $col.Span; $formats[$k] = $f
        $k++
    }
    $cells = $sh.Cells
    foreach ($row in $rows) {
        $z = ''
        if (($i % 2) -eq 1) { $z = '.z' }
        $base = 'td'
        $vals = $row
        if ($row -is [hashtable]) {
            $vals = $row.Values
            if ($row.Style) {
                $base = $row.Style; $z = ''
                # 合計・小計の行は、行の名前（最初の文字列の値）を、その値のある列の位置で出力項目として記録する
                $c1 = $c0
                for ($k = 0; $k -lt $cols.Count -and $k -lt $vals.Count; $k++) {
                    $v0 = $vals[$k]
                    if ($v0 -is [string] -and $v0.Length -gt 0) { Add-Item $sh '行' $v0 $v0 $r $c1; break }
                    $c1 += $spans[$k]
                }
            }
        }
        $cells.AddRow($r, $c0, $vals, $spans, $base, $formats, $z)
        $r++
        $i++
    }
    if ($i -eq 0) {
        SetM $sh $r $c0 $r $lastCol 'データがありません。' 'td.c'
        $r++
    }
    return @{ HeaderRow = $hr; FirstRow = $hr + 1; LastRow = $r - 1; NextRow = $r + 1; LastCol = $lastCol }
}
# 「項目名 | 値」の 1 行を書く
function KV($sh, [int]$r, [int]$c1, [int]$c2, [int]$c3, [int]$c4, [string]$key, $val, [string]$vst = 'kvv') {
    SetM $sh $r $c1 $r $c2 $key 'kvk'
    SetM $sh $r $c3 $r $c4 $val $vst
    Add-Item $sh '項目' $key $key $r $c1
}
# 応答時間（ms）の表示形式（100 ms 未満は小数 1 桁、それ以外は整数）
function MsF($v) { if ($null -ne $v -and [Math]::Abs([double]$v) -lt 100) { return 'd1' }; return 'int' }
# 画面別統計・リクエスト別統計の説明文に添える、判定の基準とパーセンタイルの読み方
function Get-CriteriaNote($Rep) {
    $P = [string]$Rep.Opt.Pct
    return ('判定の基準は、エラー率 ' + $Rep.Opt.ErrLimit + '% 以下、' + $P + '%tile ' + (Format-Limit $Rep.Opt.RtLimit) + ' ms 以下です。基準を超えた値は警告色で示します。' +
        $P + '%tile は第 ' + $P + ' パーセンタイル（全体の ' + $P + '% がこの値以下になる応答時間）です。')
}
# ラベル 1 件の判定（OK / 注意 / NG）と理由（エラー率・応答時間の基準と比べる）
function Get-LabelJudge($s, $Rep) {
    if ($s.N -le 0) { return @('－', 'データなし') }
    $lim = [double]$Rep.Opt.RtLimit
    $pct = [string]$Rep.Opt.Pct + '%tile'
    $ng = [System.Collections.Generic.List[string]]::new()
    $warn = [System.Collections.Generic.List[string]]::new()
    if ($s.ErrPct -gt [double]$Rep.Opt.ErrLimit) { $ng.Add('エラー率が基準超過') }
    elseif ($s.Err -gt 0) { $warn.Add('エラーあり（' + (N0 $s.Err) + ' 件）') }
    if ($s.Pct -gt $lim) { $ng.Add($pct + ' が基準超過') }
    elseif ($s.Pct -gt $lim * 0.8) { $warn.Add($pct + ' が基準の 80% 超') }
    if ($s.IsWide) { $warn.Add('ばらつき大（99%tile が中央値の ' + (N1 $s.Tail) + ' 倍）') }
    if ($s.IsPeaked) { $warn.Add('最大が突出（90%tile の ' + (N1 ($s.Max / $s.P90)) + ' 倍）') }
    if ($s.Apdex -lt 0.85) { $warn.Add('Apdex 低下（' + $s.Apdex.ToString('0.00', $script:Inv) + ' < 0.85）') }
    $notes = [System.Collections.Generic.List[string]]::new()
    $notes.AddRange($ng); $notes.AddRange($warn)
    if ($s.N -lt 30) { $notes.Add('件数が少ないため参考値') }
    if ($s.Kind -eq 'HTTP 以外') { $notes.Add('HTTP 以外の処理') }
    if ($notes.Count -eq 0) { $notes.Add('基準を満たしています') }
    $judge = if ($ng.Count -gt 0) { 'NG' } elseif ($warn.Count -gt 0) { '注意' } else { 'OK' }
    return @($judge, ($notes -join '／'))
}

# ============================================================================= レポート: サマリー
function Get-OutcomeText($Rep) {
    $t = $Rep.A.Total
    $lim = Format-Limit $Rep.Opt.RtLimit
    if ($t.OnTime -eq $t.N) { return ($Rep.Unit + ' ' + (N0 $t.N) + ' 件は、すべて ' + $lim + ' ms 以内に成功しました。') }
    return ($Rep.Unit + ' ' + (N0 $t.N) + ' 件のうち、' + $lim + ' ms 以内に成功したのは ' + (N0 $t.OnTime) + ' 件（' + (Pc ($t.OnTime / [double]$t.N)) +
        '）です。残りは、' + $lim + ' ms を超えて成功したものが ' + (N0 ($t.N - $t.Err - $t.OnTime)) + ' 件、失敗したものが ' + (N0 $t.Err) + ' 件です。')
}
# ポイント（数値から読み取れること）の文
function Get-Points($Rep) {
    $U = [string]$Rep.Unit
    $A = $Rep.A; $D = $Rep.D; $T = $A.Total; $P = [int]$Rep.Opt.Pct; $lim = [double]$Rep.Opt.RtLimit
    $pts = [System.Collections.Generic.List[string]]::new()
    if ($A.Empty) {
        $where = if ($Rep.Log) { 'ログ分析シート' } else { 'jmeter.log' }
        $pts.Add('集計できる記録がないため、統計値を算出できません。' + $where + 'で、停止した原因を確認してください。')
        return , $pts
    }
    $first = FromEpoch $T.First; $end = FromEpoch $T.LastEnd
    $endFormat = if ($first.Date -eq $end.Date) { 'HH:mm:ss' } else { 'yyyy/MM/dd HH:mm:ss' }
    $txt = (DtText $T.First) + ' ～ ' + $end.ToString($endFormat, $script:Inv) + '（' + (DurJa $T.DurSec) + '）に、' + $A.L + ' 種類の' + $U + 'を計 ' + (N0 $T.N) + ' 件記録しました。'
    if ($D.Has.Threads -and $A.MaxThreads -gt 0) { $txt += '同時に動いたスレッド数は最大 ' + (N0 $A.MaxThreads) + '、' }
    $pts.Add($txt + '平均スループットは ' + (Format-Throughput $T.Tps $Rep.Screen) + 'です。')
    $pts.Add((Get-OutcomeText $Rep))
    if ($T.Err -gt 0 -or ($Rep.Screen -and $Rep.AReq.Total.Err -gt 0)) {
        # 画面操作の行はエラーの原因を持たないため、画面テストではリクエストのエラーから主な原因を挙げる
        $errD = $D; $errN = $T.Err; $errWho = 'エラー'
        $txt = 'エラーは ' + (N0 $T.Err) + ' 件（エラー率 ' + (Pc $T.ErrRate) + '）でした。'
        if ($Rep.Screen) {
            $errD = $Rep.DReq; $errN = $Rep.AReq.Total.Err; $errWho = 'リクエストのエラー'
            $txt = '失敗した画面操作は ' + (N0 $T.Err) + ' 件（エラー率 ' + (Pc $T.ErrRate) + '）、失敗したリクエストは ' + (N0 $errN) + ' 件でした。'
        }
        $top = $errD.ErrorsByCount() | Select-Object -First 1
        if ($top) {
            $txt += '最も多いエラーは「' + (Get-ErrorTitle $top) + '」で、' + $errWho + 'の ' + (Pc ($top.Count / [double]$errN) 0) + '（' + (N0 $top.Count) + ' 件）を占めます。主に「' +
                $errD.Labels[$top.TopLabels(1)[0].Key].Name + '」で発生しています。'
        }
        $pts.Add($txt)
    }
    $percentile = '第 ' + $P + ' パーセンタイル'
    $txt = '全体の応答時間は、平均 ' + (Ms $T.Avg) + '、中央値 ' + (Ms $T.Med)
    if ($P -ne 50) { $txt += '、' + $percentile + ' ' + (Ms $T.Pct) }
    $pts.Add($txt + '、最大 ' + (Ms $T.Max) + ' でした。合否は、全体の値ではなく、' + $U + 'の種類ごとの' + $percentile + 'で判定します。')
    $act = @($A.ByName | Where-Object { $_.N -gt 0 })
    if ($act.Count -ge 2) {
        $slowest = $fastest = $act[0]
        foreach ($s in $act) {
            if ($s.Pct -gt $slowest.Pct) { $slowest = $s }
            if ($s.Pct -lt $fastest.Pct) { $fastest = $s }
        }
        $pts.Add($percentile + 'が最も長いのは「' + $slowest.Label + '」（' + (Ms $slowest.Pct) + '）、最も短いのは「' + $fastest.Label + '」（' + (Ms $fastest.Pct) + '）です。')
    }
    $over = @($act | Where-Object { $_.Pct -gt $lim } | ForEach-Object { $_.Label })
    if ($over.Count -gt 0) {
        $more = if ($over.Count -gt 5) { '、ほか ' + ($over.Count - 5) + ' 種類' } else { '' }
        $pts.Add($U + ' ' + $act.Count + ' 種類のうち ' + $over.Count + ' 種類で、' + $percentile + 'が基準の ' + (Format-Limit $lim) + ' ms を超えました（' + (($over | Select-Object -First 5) -join '、') + $more + '）。')
    } else {
        $pts.Add($U + ' ' + $act.Count + ' 種類のすべてで、' + $percentile + 'が基準の ' + (Format-Limit $lim) + ' ms 以内でした。')
    }
    # 応答時間の内訳は、接続・応答待ち・受信の記録のあるリクエストの値で書く（画面操作の行の Latency・Connect は合計のため）
    $TR = $Rep.AReq.Total; $has = $Rep.DReq.Has
    if ($has.Latency -and $TR.Avg -gt 0) {
        $recv = [Math]::Max(0.0, $TR.Avg - $TR.AvgLat)
        if ($has.Connect) {
            $con = $TR.AvgCon
            $wait = [Math]::Max(0.0, $TR.AvgLat - $con)
            $dom = '応答待ち'
            if ($con -ge $wait -and $con -ge $recv) { $dom = '接続の確立' } elseif ($recv -ge $wait) { $dom = '応答の受信' }
            $pts.Add('リクエストの平均応答時間の内訳は、接続 ' + (Ms $con) + '、応答待ち（送信してから最初の 1 バイトまで）' + (Ms $wait) + '、受信 ' + (Ms $recv) + ' です。最も長いのは' + $dom + 'です。')
        } else {
            $pts.Add('リクエストの開始から最初の 1 バイトを受け取るまでに平均 ' + (Ms $TR.AvgLat) + '、その後の受信に平均 ' + (Ms $recv) + ' かかりました（接続の時間は、分けて記録されていません）。')
        }
    }
    $r = $A.Trend
    if ($r -and $null -ne $r.RtRatio) {
        $txt = '定常状態の最初の 1/3 と最後の 1/3 を比べると、平均応答時間は ' + (Ms $r.AvgFirst) + ' → ' + (Ms $r.AvgLast) + '（' + (SgnPc (($r.RtRatio - 1) * 100)) + '）、スループットは ' +
            (Format-Throughput $r.TpsFirst $Rep.Screen) + ' → ' + (Format-Throughput $r.TpsLast $Rep.Screen) + 'でした。'
        $x = $r.Labels | Where-Object { $_.Ratio -ge 1.1 } | Sort-Object @{ Expression = 'Ratio'; Descending = $true }, Ix | Select-Object -First 1
        if ($x) { $txt += '遅くなった割合が最も大きい' + $U + 'は「' + $D.Labels[$x.Ix].Name + '」（' + (Ms $x.First) + ' → ' + (Ms $x.Last) + '、' + (SgnPc (($x.Ratio - 1) * 100)) + '）です。' }
        $pts.Add($txt)
    }
    # 周期・スパイク（1 秒単位の集中）: 3 回以上ある場合だけ
    $spk = $Rep.AReq.Spike
    if ($spk -and $spk.Available -and $spk.Events.Count -ge 3) {
        $txt = 'スパイク（遅いリクエストが 1 秒間に集中した時間）を ' + (N0 $spk.Events.Count) + ' 回検出しました。'
        $when = [System.Collections.Generic.List[string]]::new()
        if ($null -ne $spk.Period) { $when.Add((Get-SpikePeriodText $spk) + 'の周期') }
        if ($spk.PhaseShare -ge 0.6) { $when.Add('毎分 ' + (Sec2 $spk.PhaseSec) + ' 秒前後') }
        if ($when.Count -gt 0) { $txt += '発生のしかたは、' + ($when -join '・') + 'です。' }
        $cause = Get-SpikeCauseName $spk
        if ($cause) { $txt += '遅れの主な内訳は、' + $cause + 'です。' }
        $pts.Add($txt + '詳しくは周期・スパイク分析シートを参照してください。')
    }
    $pts.Add('Apdex は ' + $T.Apdex.ToString('0.000', $script:Inv) + '（' + (Get-ApdexRating $T.Apdex) + '）です。成功した' + $U + 'のうち、' + (Format-Limit $D.ApdexT) + ' ms 以下を「満足」、' + (Format-Limit $D.ApdexF) + ' ms 以下を「許容」、それより遅いものと失敗を「不満」として算出しています。')
    foreach ($f in $A.Findings) {
        if ($f.Sev -eq '情報' -and ($f.Area -eq 'データ量' -or $f.Area -eq 'ログイン' -or $f.Area -eq '実行')) { $pts.Add($f.Text) }
    }
    $compared = @($Rep.Checks | Where-Object { $_.Result -ne '参考' })
    $different = @($compared | Where-Object { $_.Result -eq '差あり' }).Count
    if ($different -gt 0) {
        $pts.Add('「' + $D.Source + '」の件数を、ほかのファイルと ' + $compared.Count + ' 項目で照合し、' + $different + ' 項目に差がありました。内容は、試験情報シートの「データの照合」で確認してください。')
    } elseif ($compared.Count -gt 0) {
        $pts.Add('「' + $D.Source + '」の件数は、ほかのファイルと照合した ' + $compared.Count + ' 項目のすべてで一致しました（試験情報シートの「データの照合」）。')
    }
    return , $pts
}

# 判定基準と結果（エラー率・応答時間）の一覧を作る
function Get-Criteria($Rep) {
    $U = [string]$Rep.Unit
    $A = $Rep.A; $T = $A.Total; $P = [int]$Rep.Opt.Pct; $lim = [double]$Rep.Opt.RtLimit; $elim = [double]$Rep.Opt.ErrLimit
    $list = [System.Collections.Generic.List[object]]::new()
    if ($A.Empty) {
        $list.Add(@{ Item = 'リクエストの記録'; Std = '1 件以上'; Act = '0 件'; Judge = 'NG'; Note = '集計できる記録がありません。入力ファイルと実行ログを確認してください。' })
    } else {
        $j = 'OK'
        if ($T.ErrPct -gt $elim) { $j = 'NG' } elseif ($T.Err -gt 0) { $j = '警告' }
        $list.Add(@{ Item = 'エラー率（全体）'; Std = [string]$elim + '% 以下'; Act = (Pc $T.ErrRate) + '（' + (N0 $T.Err) + ' 件）'; Judge = $j; Note = $(if ($U -eq '画面操作') { 'リクエストが 1 つでも失敗した画面操作を、エラーとして数えます（HTTP エラー・画面検証の失敗・セッション切れ・タイムアウトなど）。' } else { '失敗したリクエスト（HTTP エラー・検証の失敗・タイムアウトなど）を、エラーとして数えます。' }) })
        $act = @($A.ByName | Where-Object { $_.N -gt 0 })
        $errOver = @($act | Where-Object { $_.ErrPct -gt $elim })
        $j = if ($errOver.Count -gt 0) { 'NG' } elseif ($T.Err -gt 0) { '警告' } else { 'OK' }
        $errNote = '1 種類でも基準を超えると NG です。'
        if ($errOver.Count -gt 0) {
            $highest = $errOver[0]
            foreach ($s in $errOver) { if ($s.ErrPct -gt $highest.ErrPct) { $highest = $s } }
            $errNote = '最も高いのは「' + $highest.Label + '」の ' + (Pc $highest.ErrRate) + ' です。'
        }
        $list.Add(@{ Item = 'エラー率（' + $U + '別）'; Key = 'エラー率（種類別）'; Std = '種類ごとに ' + $elim + '% 以下'
            Act = '超過 ' + $errOver.Count + ' 種類（' + $act.Count + ' 種類中）'; Judge = $j; Note = $errNote })
        $worst = $null
        foreach ($s in $act) { if ($null -eq $worst -or $s.Pct -gt $worst.Pct) { $worst = $s } }
        $over = @($act | Where-Object { $_.Pct -gt $lim }).Count
        $j = 'OK'
        if ($worst.Pct -gt $lim) { $j = 'NG' } elseif ($worst.Pct -gt $lim * 0.8) { $j = '注意' }
        $list.Add(@{ Item = '応答時間の第 ' + $P + ' パーセンタイル（' + $U + '別の最大値）'; Key = ('応答時間のパーセンタイル（' + $U + '別の最大）'); Std = (Format-Limit $lim) + ' ms 以下'; Act = (Format-Limit $worst.Pct) + ' ms'; Judge = $j; Note = '最も長いのは「' + $worst.Label + '」です。' })
        $j = 'OK'
        if ($over -gt 0) { $j = 'NG' }
        $list.Add(@{ Item = ('応答時間の基準を超えた' + $U); Std = '0 種類'; Act = [string]$over + ' 種類（' + $act.Count + ' 種類中）'; Judge = $j; Note = '第 ' + $P + ' パーセンタイルが ' + (Format-Limit $lim) + ' ms を超えた' + $U + 'の種類数です。' })
    }
    if ($Rep.Log) {
        $e = [int]$Rep.Log.Levels['ERROR']
        $fat = if ($Rep.Log.Levels.Contains('FATAL')) { [int]$Rep.Log.Levels['FATAL'] } else { 0 }
        $j = 'OK'
        if ($Rep.Log.Fatal.Count -gt 0 -or $fat -gt 0) { $j = 'NG' } elseif ($e -gt 0) { $j = '警告' }
        $actLog = 'ERROR ' + (N0 $e) + ' 件 / WARN ' + (N0 ([int]$Rep.Log.Levels['WARN'])) + ' 件'
        if ($fat -gt 0) { $actLog = 'FATAL ' + (N0 $fat) + ' 件 / ' + $actLog }
        $list.Add(@{ Item = 'JMeter ログのエラー'; Std = 'ERROR 0 件'; Act = $actLog; Judge = $j; Note = 'ERROR が 1 件でもあれば警告、メモリ不足・FATAL など、結果に影響する重大なエラーがあれば NG です。' })
    }
    if (-not $A.Empty) {
        $r = $A.Trend
        if ($r -and $null -ne $r.RtRatio) {
            $j = 'OK'
            if ($r.RtRatio -ge 1.2 -and ($r.AvgLast - $r.AvgFirst) -ge 30) { $j = '警告' }
            $act2 = (SgnPc (($r.RtRatio - 1) * 100)) + '（' + (Ms $r.AvgFirst) + ' → ' + (Ms $r.AvgLast) + '）'
            $list.Add(@{ Item = '応答時間の安定性'; Std = '増加が 20% 未満または 30 ms 未満'; Act = $act2; Judge = $j; Note = '定常状態の最初の 1/3 と最後の 1/3 の、平均応答時間の比較です（全' + $U + '）。' })
        } else {
            $list.Add(@{ Item = '応答時間の安定性'; Std = '増加が 20% 未満または 30 ms 未満'; Act = '－'; Judge = '－'; Note = '定常状態が 60 秒未満か、比較に必要なデータが足りないため、判定していません。' })
        }
        $j = Get-ApdexJudge $A.Total.Apdex
        $list.Add(@{ Item = 'Apdex（T=' + (Format-Limit $Rep.D.ApdexT) + ' ms）'; Key = 'Apdex（全体）'; Std = '0.85 以上（良い）'; Act = $A.Total.Apdex.ToString('0.000', $script:Inv) + '（' + (Get-ApdexRating $A.Total.Apdex) + '）'; Judge = $j; Note = '0.70 未満は「警告」（総合判定は「要確認」）、0.70 以上 0.85 未満は「注意」です。' })
    }
    return , $list
}
# 「サマリー」シート（総合判定・概要・主要指標・判定基準と結果・ポイント・問題点・ラベル別の結果）を作る
function Build-Summary($book, $Rep) {
    $U = [string]$Rep.Unit
    $sh = New-Sheet $book 'サマリー'
    $sh.TabColor = $script:CAccent
    $A = $Rep.A; $D = $Rep.D; $T = $A.Total; $P = [int]$Rep.Opt.Pct; $lim = [double]$Rep.Opt.RtLimit
    SetW $sh 1 1.6
    for ($c = 2; $c -le 13; $c++) { SetW $sh $c 11.6 }
    SetC $sh 1 2 'JMeter 画面テスト結果レポート' 'title'
    SetH $sh 1 32
    SetM $sh 2 2 2 13 ($Rep.TitleLine) 'n.s9.wrap'
    SetM $sh 3 2 3 13 ('試験結果の要約です。出力した項目の説明は「' + $Rep.ItemsName + '」、数値の意味と算出方法は説明書「' + $script:GuideName + '.xlsx」で確認できます。') 'note'
    $r = H2 $sh 5 '総合判定' 13
    $v = $Rep.Verdict
    $vst = 'vng'
    if ($v.Level -eq '合格') { $vst = 'vok' }
    SetM $sh $r 2 ($r + 3) 4 $v.Level $vst
    Add-Item $sh '判定' '総合判定' '' $r 2
    Add-Item $sh '文章' '判定の理由' '' $r 5
    $reason = [System.Collections.Generic.List[string]]::new()
    if ($v.Level -eq '合格') {
        $reason.Add('すべての' + $U + 'で、エラー率と応答時間の第 ' + $P + ' パーセンタイルが基準を満たしました。')
        if ($Rep.Log -and [int]$Rep.Log.Levels['WARN'] -gt 0) {
            $reason.Add((Get-WarnSummary $Rep.Log))
        }
    }
    elseif ($v.Level -eq '要確認') {
        $firstWarn = $A.Findings | Where-Object { $_.Sev -eq '警告' } | Select-Object -First 1
        $target = if ($firstWarn.Target -eq '全体') { '' } else { $firstWarn.Target + ': ' }
        $moreWarn = if ($v.Warn -gt 1) { '（ほか警告 ' + ($v.Warn - 1) + ' 件）' } else { '' }
        $reason.Add('確認が必要な点があります。' + (OneLine ($target + $firstWarn.Text) 110) + $moreWarn)
    }
    else {
        $ngItems = @($Rep.Criteria | Where-Object { $_.Judge -eq 'NG' } | ForEach-Object { $_.Item })
        if ($ngItems.Count -gt 0) { $reason.Add('基準を満たしていない項目は、「' + ($ngItems -join '」「') + '」です。') }
        else { $reason.Add('結果に影響する重大な問題があります。下の「問題点・リスクと推奨対応」を確認してください。') }
    }
    $reason.Add('指摘事項は、重大 ' + $v.Crit + ' 件、警告 ' + $v.Warn + ' 件、注意 ' + $v.Caut + ' 件です。')
    if (-not $A.Empty) {
        $reason.Add($U + ' ' + (N0 $T.N) + ' 件・エラー率 ' + (Pc $T.ErrRate) + '・第 ' + $P + ' パーセンタイル ' + (Ms $T.Pct) + '・スループット ' + (Format-Throughput $T.Tps $Rep.Screen))
    }
    $vtx = 'vtx'
    if ($v.Level -ne '合格') { $vtx = 'vtx.w' }
    $reasonText = $reason -join "`n"
    SetM $sh $r 5 ($r + 3) 13 $reasonText $vtx
    $estLines = [ScrnArr]::WrapLines($reasonText, 96.0, 10.0)
    $reasonHeight = [Math]::Max(19.5, [Math]::Ceiling(($estLines * 15.5 + 10.0) / 4.0))
    for ($k = 0; $k -lt 4; $k++) { SetH $sh ($r + $k) $reasonHeight }
    $r += 5
    # ---- 試験の概要
    $r = H2 $sh $r '試験の概要' 13
    $O = $Rep.Overview
    for ($k = 0; $k -lt $O.Count; $k += 2) {
        $kv1 = $O[$k]
        if ($k + 1 -lt $O.Count) {
            KV $sh $r 2 3 4 7 $kv1[0] $kv1[1]
            $kv2 = $O[$k + 1]
            KV $sh $r 8 9 10 13 $kv2[0] $kv2[1]
        } else {
            # 最後の 1 項目（結果フォルダなど長い値）は横幅いっぱいに表示する
            KV $sh $r 2 3 4 13 $kv1[0] $kv1[1]
        }
        $r++
    }
    $r++
    # ---- 主要指標
    $r = H2 $sh $r '主要指標' 13
    $tiles = [System.Collections.Generic.List[object]]::new()
    # (名前, 値, 表示形式, 単位・補足, 警告色にするか, 出力項目一覧での項目名（省略時は名前）)
    if ($A.Empty) {
        $tiles.Add(@($(if ($Rep.Screen) { '画面操作の総数' } else { '総リクエスト数' }), 0, 'int', '件', $true, ''))
    } else {
        $errFlag = ($T.ErrPct -gt [double]$Rep.Opt.ErrLimit)
        $tiles.Add(@($(if ($Rep.Screen) { '画面操作の総数' } else { '総リクエスト数' }), $T.N, 'int', ('件（成功 ' + (N0 ($T.N - $T.Err)) + '・エラー ' + (N0 $T.Err) + '）'), $false, ''))
        $tiles.Add(@('エラー率', $T.ErrRate, 'pct', ('基準 ' + $Rep.Opt.ErrLimit + '% 以下'), ($errFlag -or $T.Err -gt 0), ''))
        $tpsDisp = if ($null -eq $T.Tps) { '-' } else { $T.Tps }
        if ($Rep.Screen) {
            if ($null -ne $T.Tps) { $tpsDisp = $T.Tps * 60 }
            $tiles.Add(@('スループット（平均）', $tpsDisp, 'd1', '件/分（画面操作）', $false, ''))
        }
        else { $tiles.Add(@('スループット（平均）', $tpsDisp, 'd2', '件/秒', $false, '')) }
        $apNote = (Get-ApdexRating $T.Apdex) + "`nT=" + (Format-Limit $D.ApdexT) + ' ms / F=' + (Format-Limit $D.ApdexF) + " ms`n" + $Rep.ApdexSource
        $tiles.Add(@('Apdex', $T.Apdex, 'd3', $apNote, ($T.Apdex -lt 0.85), ''))
        $tiles.Add(@('平均応答時間', $T.Avg, (MsF $T.Avg), 'ms', $false, ''))
        $tiles.Add(@(($P.ToString() + '%tile 応答時間'), $T.Pct, (MsF $T.Pct), ('ms（基準 ' + (Format-Limit $lim) + ' 以下）'), ($T.Pct -gt $lim), '判定のパーセンタイル応答時間'))
        $p2 = 99
        if ($P -eq 99) { $p2 = 95 }
        $v2 = $T.P99
        if ($p2 -eq 95) { $v2 = $T.P95 }
        $tiles.Add(@(($p2.ToString() + '%tile 応答時間'), $v2, (MsF $v2), 'ms', $false, '比較のパーセンタイル応答時間'))
        $tiles.Add(@('最大応答時間', $T.Max, 'int', 'ms', $false, ''))
    }
    $ti = 0
    foreach ($tile in $tiles) {
        $row = $r + [int][Math]::Floor($ti / 4) * 4
        $c1 = 2 + ($ti % 4) * 3
        $valStyle = 'kpiv.' + $tile[2]
        if ($tile[4]) { $valStyle = 'kpiv.wb.' + $tile[2] }
        SetM $sh $row $c1 $row ($c1 + 2) $tile[0] 'kpil'
        SetM $sh ($row + 1) $c1 ($row + 1) ($c1 + 2) $tile[1] $valStyle
        SetM $sh ($row + 2) $c1 ($row + 2) ($c1 + 2) $tile[3] 'kpiu'
        SetH $sh ($row + 1) 30
        if ($tile[0] -eq 'Apdex') { SetH $sh ($row + 2) 64 }
        $tk = [string]$tile[0]
        if ($tile[5]) { $tk = [string]$tile[5] }
        Add-Item $sh '指標' $tk ([string]$tile[0]) $row $c1
        $ti++
    }
    $r += [int][Math]::Ceiling($tiles.Count / 4.0) * 4
    # ---- 判定基準と結果
    $r = H2 $sh $r '判定基準と結果' 13
    $rows = [System.Collections.Generic.List[object]]::new()
    foreach ($cr in $Rep.Criteria) { $rows.Add(@($cr.Item, $cr.Std, $cr.Act, (JudgeCv $cr.Judge), $cr.Note)) }
    $tb = Write-Table $sh $r 2 @((Col '判定項目' '' '' 3 $true), (Col '基準' '' 'c' 2), (Col '実績' '' 'c' 2), (Col '判定' '' 'c'), (Col '補足' '' '' 4 $true)) $rows
    # 判定項目（表の行）も出力項目として記録する（項目名に基準の値が入るものは、値を含まない名前で引く）
    $rr = $tb.FirstRow
    foreach ($cr in $Rep.Criteria) {
        $ck = [string]$cr.Item
        if ($cr.Key) { $ck = [string]$cr.Key }
        Add-Item $sh '判定項目' $ck ([string]$cr.Item) $rr 2
        $rr++
    }
    $r = $tb.NextRow
    $r = Note $sh ($r - 1) '判定の基準は、レポート作成時のオプション（-ErrorRateLimit / -Percentile / -ResponseTimeLimit）で変更できます。詳しくは、試験情報シートの「このレポートの判定基準」を参照してください。' 13
    $r++
    # ---- ポイント
    $r = H2 $sh $r 'ポイント（数値から読み取れること）' 13
    if ($Rep.Points.Count -gt 0) { Add-Item $sh '文章' 'ポイント（番号付きの文）' '' $r 2 }
    $k = 1
    foreach ($pt in $Rep.Points) {
        SetM $sh $r 2 $r 13 ([string]$k + '. ' + $pt) 'n.wrap.top'
        $r++
        $k++
    }
    $r++
    # ---- 問題点・リスクと推奨対応
    $r = H2 $sh $r '問題点・リスクと推奨対応' 13
    $rows = [System.Collections.Generic.List[object]]::new()
    foreach ($f in $A.Findings) {
        if ($f.Sev -eq '情報') { continue }
        $rows.Add(@((JudgeCv $f.Sev), $f.Area, $f.Target, $f.Text, $f.Action))
    }
    if ($rows.Count -eq 0) { $rows.Add(@((Cv '－' 'nv'), '－', '－', '問題点は検出されませんでした。', '－')) }
    $tb = Write-Table $sh $r 2 @((Col '重要度' '' 'c'), (Col '観点' '' 'c' 1 $true), (Col '対象' '' '' 2 $true), (Col '内容（根拠の数値）' '' '' 4 $true), (Col '推奨される対応' '' '' 4 $true)) $rows
    $r = $tb.NextRow
    $r = Note $sh ($r - 1) '総合判定は、「重大」が 1 件でもあれば不合格、「重大」がなく「警告」があれば要確認、どちらもなければ合格です。「注意」は総合判定に影響しません。' 13
    $r++
    # ---- ラベル別の結果（概要）
    $r = H2 $sh $r ($U + '別の結果（概要）') 13
    $rows = [System.Collections.Generic.List[object]]::new()
    $labels = $A.ByName
    $shown = 0
    foreach ($s in $labels) {
        if ($shown -ge 40) { break }
        $jg = Get-LabelJudge $s $Rep
        $errV = $s.ErrRate
        if ($null -ne $s.ErrPct -and $s.ErrPct -gt [double]$Rep.Opt.ErrLimit) { $errV = Cv $s.ErrRate 'wb' }
        elseif ($s.Err -gt 0) { $errV = Cv $s.ErrRate 'w' }
        $pV = $s.Pct
        if ($null -ne $s.Pct -and $s.Pct -gt $lim) { $pV = Cv $s.Pct 'wb' }
        $rate = $s.Tps
        if ($Rep.Screen -and $null -ne $rate) { $rate *= 60 }
        $rows.Add(@($s.Label, $s.N, $errV, $s.Avg, $pV, $s.Max, $rate, $s.Apdex, (JudgeCv $jg[0])))
        $shown++
    }
    $rateCol = if ($Rep.Screen) { Col '件/分' 'd1' } else { Col '件/秒' 'd2' }
    $tb = Write-Table $sh $r 2 @((Col ($U + '（ラベル）') '' '' 4 $true), (Col '件数' 'int'), (Col 'エラー率' 'pct'), (Col '平均(ms)' 'd1'), (Col ($P.ToString() + '%tile(ms)') 'd1' '' 1 $false '判定のパーセンタイル(ms)'), (Col '最大(ms)' 'int'), $rateCol, (Col 'Apdex' 'd3'), (Col '判定' '' 'c')) $rows
    $r = $tb.NextRow
    if ($labels.Count -gt 40) { $r = Note $sh ($r - 1) ($U + 'が ' + $labels.Count + ' 種類あるため、先頭の 40 種類だけを表示しています（すべての結果は' + $(if ($Rep.Screen) { '画面別統計' } else { 'リクエスト別統計' }) + 'シート）。') 13; $r++ }
    # ---- シートの構成
    $r = H2 $sh $r 'シートの構成' 13
    $rows = [System.Collections.Generic.List[object]]::new()
    foreach ($e in $Rep.Toc) { $rows.Add(@($e[0], $e[1])) }
    $tb = Write-Table $sh $r 2 @((Col 'シート' '' '' 3), (Col '内容' '' '' 9 $true)) $rows
    $rr = $tb.FirstRow
    $ri = 0
    foreach ($e in $Rep.Toc) {
        $lst = if (($ri % 2) -eq 1) { 'td.link.z' } else { 'td.link' }
        SetM $sh $rr 2 $rr 4 $e[0] $lst
        $sh.Links.Add(@((CRef $rr 2), $e[0]))
        $rr++
        $ri++
    }
}

# ============================================================================= レポート: リクエスト別統計
function Build-ApiSheet($book, $Rep) {
    $U = 'リクエスト'
    $sh = New-Sheet $book ($U + '別統計')
    $A = $Rep.A; $D = $Rep.D; $P = [int]$Rep.Opt.Pct; $lim = [double]$Rep.Opt.RtLimit; $elim = [double]$Rep.Opt.ErrLimit
    $last = 25
    $r = Sheet-Header $sh ($U + '別の統計') $Rep.TitleLine ('リクエスト（JMeter のラベル = HTTP リクエストの名前）ごとの件数・エラー・応答時間・スループットです。' + (Get-CriteriaNote $Rep) + 'パーセンタイルは、記録された全件から求めています（JMeter の HTML レポートとの違いは説明書を参照）。') $last
    $cols = @((Col 'No' 'int' 'c'), (Col ($U + '（ラベル）') '' '' 1 $true), (Col '区分' '' 'c' 1 $true), (Col 'スレッドグループ' '' '' 1 $true), (Col '件数' 'int'), (Col 'エラー' 'int'), (Col 'エラー率' 'pct'),
        (Col '平均(ms)' 'd1'), (Col '最小(ms)' 'int'), (Col '中央値(ms)' 'd1'), (Col '90%tile(ms)' 'd1'), (Col '95%tile(ms)' 'd1'), (Col '99%tile(ms)' 'd1'), (Col '最大(ms)' 'int'),
        (Col '標準偏差(ms)' 'd1'), (Col 'スループット(件/秒)' 'd2'), (Col '受信(KB/秒)' 'd2'), (Col '送信(KB/秒)' 'd2'), (Col '平均受信サイズ(バイト)' 'int'), (Col '平均Latency(ms)' 'd1'),
        (Col '平均Connect(ms)' 'd1'), (Col 'Apdex' 'd3'), (Col '判定' '' 'c'), (Col 'コメント' '' '' 1 $true))
    SetWs $sh 2 @(5, 34, 8, 14, 9, 7.5, 8.5, 8.5, 7.5, 8.5, 8.5, 8.5, 8.5, 8.5, 8.5, 10, 8.5, 8.5, 10, 9, 9, 7, 7, 42)
    $rows = [System.Collections.Generic.List[object]]::new()
    $labels = $A.ByName
    $no = 1
    foreach ($s in $labels) {
        $jg = Get-LabelJudge $s $Rep
        $grp = $s.Group
        $err = $s.Err; $errR = $s.ErrRate
        if ($s.Err -gt 0) { $err = Cv $s.Err 'w'; $errR = Cv $s.ErrRate 'w' }
        if ($null -ne $s.ErrPct -and $s.ErrPct -gt $elim) { $errR = Cv $s.ErrRate 'wb' }
        $pv = @($s.P90, $s.P95, $s.P99)
        $pIdx = @{ 90 = 0; 95 = 1; 99 = 2 }
        if ($pIdx.ContainsKey($P) -and $null -ne $s.Pct -and $s.Pct -gt $lim) { $pv[$pIdx[$P]] = Cv $s.Pct 'wb' }
        $med = $s.Med
        if ($P -eq 50 -and $null -ne $s.Pct -and $s.Pct -gt $lim) { $med = Cv $s.Med 'wb' }
        $lat = $s.AvgLat; $con = $s.AvgCon
        if (-not $D.Has.Latency) { $lat = '-' }
        if (-not $D.Has.Connect) { $con = '-' }
        $tx = $s.TxKBs; $rx = $s.RxKBs; $ab = $s.AvgBytes
        if (-not $D.Has.Sent) { $tx = '-' }
        if (-not $D.Has.Bytes) { $rx = '-'; $ab = '-' }
        $ap = $s.Apdex
        if ($null -ne $s.Apdex -and $s.Apdex -lt 0.85) { $ap = Cv $s.Apdex 'w' }
        $cm = $jg[1]
        if ($jg[0] -ne 'OK') { $cm = Cv $jg[1] 'w' }
        $rows.Add(@($no, $s.Label, $s.Kind, $grp, $s.N, $err, $errR, $s.Avg, $s.Min, $med, $pv[0], $pv[1], $pv[2], $s.Max, $s.Std, $s.Tps, $rx, $tx, $ab, $lat, $con, $ap, (JudgeCv $jg[0]), $cm))
        $no++
    }
    $T = $A.Total
    if (-not $A.Empty) {
        $lat = $T.AvgLat; $con = $T.AvgCon; $tx = $T.TxKBs; $rx = $T.RxKBs; $ab = $T.AvgBytes
        if (-not $D.Has.Latency) { $lat = '-' }
        if (-not $D.Has.Connect) { $con = '-' }
        if (-not $D.Has.Sent) { $tx = '-' }
        if (-not $D.Has.Bytes) { $rx = '-'; $ab = '-' }
        $rows.Add(@{ Style = 'tot'; Values = @('', '全体（合計）', '', '', $T.N, $T.Err, $T.ErrRate, $T.Avg, $T.Min, $T.Med, $T.P90, $T.P95, $T.P99, $T.Max, $T.Std, $T.Tps, $rx, $tx, $ab, $lat, $con, $T.Apdex, '', '') })
    }
    $tb = Write-Table $sh $r 2 $cols $rows
    if ($A.Empty) { Add-Toc $sh 'リクエストの記録がないため、集計値はありません' } else { Add-Toc $sh ($U + 'ごとの件数・エラー率・応答時間（平均・パーセンタイル）・スループット・Apdex・判定') }
    $sh.FreezeRows = $tb.HeaderRow
    $sh.FreezeCols = 3
    $sh.PrintRows = '$' + $tb.HeaderRow + ':$' + $tb.HeaderRow
    if ($labels.Count -gt 0) {
        $sh.Filter = (CRef $tb.HeaderRow 2) + ':' + (CRef ($tb.FirstRow + $labels.Count - 1) $last)
        $pc = @{ 50 = 11; 90 = 12; 95 = 13; 99 = 14 }
        $col = $pc[$P]
        $sh.DataBars.Add(@(((CRef $tb.FirstRow $col) + ':' + (CRef ($tb.FirstRow + $labels.Count - 1) $col)), '8D99AE'))
        $sh.DataBars.Add(@(((CRef $tb.FirstRow 8) + ':' + (CRef ($tb.FirstRow + $labels.Count - 1) 8)), 'B3868F'))
    }
    $r = $tb.NextRow
    # ---- 応答時間の内訳
    if ($D.Has.Latency -and -not $A.Empty) {
        $r = H2 $sh $r '応答時間の内訳（平均）' $last
        Add-Toc $sh '応答時間の内訳（接続・応答待ち・受信）'
        $bdNote = '応答時間は、接続（Connect）、応答待ち（Latency − Connect。送信してから最初の 1 バイトを受け取るまで）、受信（応答時間 − Latency。残りを受け取る時間）に分けられます。長い部分が、応答時間の主な要因です。応答待ちが長い場合はサーバ側の処理、接続が長い場合は接続の確立（KeepAlive・TLS）、受信が長い場合は応答のサイズ・帯域を確認します。'
        if (-not $D.Has.Connect) { $bdNote += 'この JTL には Connect 列がないため、接続と新規接続の割合は「-」とし、応答待ちに接続の時間を含めています。' }
        $r = Note $sh $r $bdNote $last
        $rows = [System.Collections.Generic.List[object]]::new()
        $no = 1
        foreach ($s in $labels) {
            if ($s.N -le 0) { continue }
            $conNum = if ($D.Has.Connect) { [double]$s.AvgCon } else { 0.0 }
            $wait = [Math]::Max(0.0, [double]$s.AvgLat - $conNum)
            $recv = [Math]::Max(0.0, [double]$s.Avg - [double]$s.AvgLat)
            $tot = [double]$s.Avg
            $conDisp = if ($D.Has.Connect) { $conNum } else { '-' }
            $conPct = if ($D.Has.Connect) { Div $conNum $tot } else { '-' }
            $cnRat = if ($D.Has.Connect) { $s.CnRatio } else { '-' }
            $rows.Add(@($no, $s.Label, $conDisp, $wait, $recv, $tot, $conPct, (Div $wait $tot), (Div $recv $tot), $cnRat))
            $no++
        }
        $t2 = Write-Table $sh $r 2 @((Col 'No' 'int' 'c'), (Col ($U + '（ラベル）') '' '' 1 $true), (Col '接続(ms)' 'd1'), (Col '応答待ち(ms)' 'd1'), (Col '受信(ms)' 'd1'), (Col '平均応答時間(ms)' 'd1'),
            (Col '接続の割合' 'pct1'), (Col '応答待ちの割合' 'pct1'), (Col '受信の割合' 'pct1'), (Col '新規接続の割合' 'pct1')) $rows
        if ($rows.Count -gt 0) {
            $n = [Math]::Min($rows.Count, 30)
            $cats = [System.Collections.Generic.List[string]]::new()
            $v1 = [System.Collections.Generic.List[object]]::new(); $v2 = [System.Collections.Generic.List[object]]::new(); $v3 = [System.Collections.Generic.List[object]]::new()
            for ($k = 0; $k -lt $n; $k++) {
                $cats.Add([string]$rows[$k][1])
                if ($D.Has.Connect) { $v1.Add($rows[$k][2]) }
                $v2.Add($rows[$k][3]); $v3.Add($rows[$k][4])
            }
            $fr = $t2.FirstRow; $lr = $t2.FirstRow + $n - 1
            $h = [Math]::Max(14, $n + 6)
            $bdSeries = if ($D.Has.Connect) {
                @(@{ Name = '接続'; NameRef = (ARef $sh $t2.HeaderRow 4 $t2.HeaderRow 4); Ref = (ARef $sh $fr 4 $lr 4); Values = $v1.ToArray(); Color = $script:CAccent },
                  @{ Name = '応答待ち'; NameRef = (ARef $sh $t2.HeaderRow 5 $t2.HeaderRow 5); Ref = (ARef $sh $fr 5 $lr 5); Values = $v2.ToArray(); Color = '7D8AA3' },
                  @{ Name = '受信'; NameRef = (ARef $sh $t2.HeaderRow 6 $t2.HeaderRow 6); Ref = (ARef $sh $fr 6 $lr 6); Values = $v3.ToArray(); Color = 'BFBFBF' })
            } else {
                @(@{ Name = '応答待ち'; NameRef = (ARef $sh $t2.HeaderRow 5 $t2.HeaderRow 5); Ref = (ARef $sh $fr 5 $lr 5); Values = $v2.ToArray(); Color = '7D8AA3' },
                  @{ Name = '受信'; NameRef = (ARef $sh $t2.HeaderRow 6 $t2.HeaderRow 6); Ref = (ARef $sh $fr 6 $lr 6); Values = $v3.ToArray(); Color = 'BFBFBF' })
            }
            Add-Chart $sh 13 $t2.HeaderRow 25 ($t2.HeaderRow + $h) @{ Type = 'barStack'; Title = '応答時間の内訳（平均・ms）'; CatRef = (ARef $sh $fr 3 $lr 3); Cats = $cats.ToArray(); YFmt = '#,##0'; Series = $bdSeries }
            $r = [Math]::Max($t2.NextRow, $t2.HeaderRow + $h + 2)
        } else { $r = $t2.NextRow }
    }
    # ---- スレッドグループ
    if ($D.Groups.Count -gt 0) {
        $r = H2 $sh $r 'スレッドグループ別の集計（JTL のスレッド名から集計）' $last
        Add-Toc $sh 'スレッドグループ別のスレッド数と件数'
        $rows = [System.Collections.Generic.List[object]]::new()
        $plan = @{}
        if ($Rep.Log) { foreach ($tg in $Rep.Log.ThreadGroups) { $plan[$tg.Name] = $tg } }
        foreach ($g in $D.Groups) {
            $pl = '-'; $rp = '-'
            if ($plan.ContainsKey($g.Name)) { $pl = $plan[$g.Name].Threads; if ($null -ne $plan[$g.Name].Ramp) { $rp = $plan[$g.Name].Ramp } }
            $rows.Add(@($g.Name, $pl, $rp, $(if ($D.Has.GrpThreads) { $g.Max } else { '-' }), $g.Count))
        }
        $t3 = Write-Table $sh $r 2 @((Col 'スレッドグループ' '' '' 2 $true), (Col '起動したスレッド数（ログ）' 'int'), (Col 'Ramp-Up(秒)' 'int'), (Col '同時に動いた最大スレッド数' 'int'), (Col '件数' 'int')) $rows
        $r = $t3.NextRow
    }
}

# ============================================================================= レポート: 時系列
function Build-TimeSeries($book, $Rep) {
    $U = [string]$Rep.Unit
    $sh = New-Sheet $book '時系列'
    $A = $Rep.A; $D = $Rep.D
    $bl = $A.Buckets
    # スループットの単位は、サマリー・画面別統計と同じにする（画面操作は件/分、リクエストは件/秒）
    $perMinute = [bool]$Rep.Screen
    $tpsUnit = if ($perMinute) { '件/分' } else { '件/秒' }
    $tpsHead = 'スループット(' + $tpsUnit + ')'
    $cols = [System.Collections.Generic.List[object]]::new()
    $cols.Add((Col '時刻' '' 'c')); $cols.Add((Col '経過' '' 'c'))
    foreach ($x in @((Col '件数' 'int'), (Col $tpsHead $(if ($perMinute) { 'd1' } else { 'd2' })), (Col 'エラー' 'int'), (Col 'エラー率' 'pct'), (Col '平均(ms)' 'd1'), (Col '90%tile(ms)' 'd1'), (Col '95%tile(ms)' 'd1'), (Col '最大(ms)' 'int'))) { $cols.Add($x) }
    if ($D.Has.Threads) { $cols.Add((Col 'スレッド数' 'int')) }
    if ($D.Has.Bytes) { $cols.Add((Col '受信(KB/秒)' 'd2')) }
    if ($D.Has.Sent) { $cols.Add((Col '送信(KB/秒)' 'd2')) }
    if ($D.Has.Connect) { $cols.Add((Col '平均Connect(ms)' 'd1')) }
    $last = 1 + $cols.Count
    $last = [Math]::Max($last, 15)
    # 取得していない受信量は 0 と区別し、列とグラフを省く。
    $fourth = if ($D.Has.Threads) { '・スレッド数' } elseif ($D.Has.Bytes) { '・受信量' } else { '' }
    $desc = $U + 'の件数・応答時間・エラーなどの推移です。'
    if (-not $A.Empty) {
        $desc = $U + 'を開始時刻の ' + $A.BucketSec + ' 秒ごとに集計し、件数・応答時間・エラーなどの推移を示します。立ち上がり・定常・終了の様子と、応答時間の増加、エラーの集中、スループットの低下が起きた時刻を確認できます。' +
            '時刻は区間の始まりです。最初と最後の区間のスループットは、実際に動いていた時間で割っています。'
        # 集計の間隔が長いと、短いスパイクは各区間の平均に埋もれる（1 秒単位の分析は別のシート）
        $desc += '数秒だけ遅くなるスパイクとその周期は、' + $(if ($A.BucketSec -ge 30) { 'この ' + $A.BucketSec + ' 秒の間隔では平均に埋もれるため、' } else { '' }) + '周期・スパイク分析シートで確認してください。'
    }
    $shTitle = '時系列（スループット・応答時間・エラー' + $fourth + 'の推移）'
    $r = Sheet-Header $sh $shTitle $Rep.TitleLine $desc $last '推移のグラフ'
    $widths = [System.Collections.Generic.List[double]]::new()
    foreach ($c in $cols) { $widths.Add(9.5) }
    SetWs $sh 2 $widths
    if ($A.Empty) { [void](Note $sh $r 'リクエストの記録がないため、データはありません。' $last); Add-Toc $sh 'リクエストの記録がないため、データはありません'; return }
    Add-Toc $sh ([string]$A.BucketSec + ' 秒ごとのスループット・応答時間・エラー' + $fourth + '（グラフと表）')
    $chartTop = $r
    $tableTop = $chartTop + 35
    $isMulti = ((FromEpoch $bl[0].Start).Date -ne (FromEpoch $bl[$bl.Count - 1].Start).Date)
    $t0 = $A.Total.First
    $rows = [System.Collections.Generic.List[object]]::new()
    $cats = [System.Collections.Generic.List[string]]::new()
    $nBuckets = $bl.Count
    $tpsValues = [object[]]::new($nBuckets)
    $avgValues = [object[]]::new($nBuckets)
    $p90Values = [object[]]::new($nBuckets)
    $errValues = [object[]]::new($nBuckets)
    $thrValues = if ($D.Has.Threads) { [object[]]::new($nBuckets) } else { $null }
    $rxValues = if (-not $D.Has.Threads -and $D.Has.Bytes) { [object[]]::new($nBuckets) } else { $null }
    $bi = 0
    foreach ($o in $bl) {
        $dt = FromEpoch $o.Start
        $tm = $dt.ToString('HH:mm:ss', $script:Inv)
        if ($isMulti) {
            $tmFmt = if ($A.BucketSec -lt 60) { 'MM/dd HH:mm:ss' } else { 'MM/dd HH:mm' }
            $tm = $dt.ToString($tmFmt, $script:Inv)
        }
        $cats.Add($tm)
        $tpsVal = if ($perMinute) { $o.Tps * 60 } else { $o.Tps }
        $tpsValues[$bi] = $tpsVal
        $avgValues[$bi] = $o.Avg
        $p90Values[$bi] = $o.P90
        $errValues[$bi] = $o.Err
        if ($null -ne $thrValues) { $thrValues[$bi] = $o.Thr }
        if ($null -ne $rxValues) { $rxValues[$bi] = $o.Rx }
        $bi++
        $vals = [System.Collections.Generic.List[object]]::new()
        $vals.Add($tm); $vals.Add((Hms (($o.Start - $t0) / 1000.0)))
        $er = $o.Err
        if ($o.Err -gt 0) { $er = Cv $o.Err 'w' }
        $vals.Add($o.N); $vals.Add($tpsVal); $vals.Add($er); $vals.Add($o.ErrRate); $vals.Add($o.Avg); $vals.Add($o.P90); $vals.Add($o.P95); $vals.Add($o.Max)
        if ($D.Has.Threads) { $vals.Add($o.Thr) }
        if ($D.Has.Bytes) { $vals.Add($o.Rx) }
        if ($D.Has.Sent) { $vals.Add($o.Tx) }
        if ($D.Has.Connect) { $vals.Add($o.Con) }
        $rows.Add($vals.ToArray())
    }
    $r = H2 $sh ($tableTop - 1) ('集計表（' + $A.BucketSec + ' 秒ごと）') $last '集計表'
    $tb = Write-Table $sh $tableTop 2 $cols $rows
    # ウィンドウ枠は固定しない: グラフが表の上にあるため、表の見出し行で固定すると固定範囲がグラフ全体になり、
    # スクロールしても下の表だけが動いて、グラフ全体を確認できなくなる（印刷時の見出し行の繰り返しは設定する）
    $sh.PrintRows = '$' + $tb.HeaderRow + ':$' + $tb.HeaderRow
    $fr = $tb.FirstRow
    $lr = $tb.FirstRow + $rows.Count - 1
    # 列の位置
    $ci = @{}
    $c = 2
    foreach ($x in $cols) { $ci[$x.H] = $c; $c++ }
    $catRef = ARef $sh $fr 2 $lr 2
    $catArr = $cats.ToArray()
    # グラフは表より上（シートの見出しの下）にあるため、出力項目一覧ではシートの見出しの下のグラフとして記録する
    Set-Sec $sh $shTitle '推移のグラフ'
    $cA = $ci[$tpsHead]
    Add-Chart $sh 2 $chartTop 9 ($chartTop + 16) @{ Type = 'line'; Title = 'スループット（' + $tpsUnit + '）'; Key = 'スループット（グラフ）'; CatRef = $catRef; Cats = $catArr; YFmt = '#,##0.0'
        Series = @(@{ Name = 'スループット'; Ref = (ARef $sh $fr $cA $lr $cA); Values = $tpsValues; Color = $script:CAccent; Width = 22225 }) }
    $cB = $ci['平均(ms)']; $cC = $ci['90%tile(ms)']
    Add-Chart $sh 9 $chartTop 16 ($chartTop + 16) @{ Type = 'line'; Title = '応答時間（ms）'; CatRef = $catRef; Cats = $catArr; YFmt = '#,##0'
        Series = @(@{ Name = '平均'; Ref = (ARef $sh $fr $cB $lr $cB); Values = $avgValues; Color = $script:CAccent; Width = 22225 },
            @{ Name = '90%tile'; Ref = (ARef $sh $fr $cC $lr $cC); Values = $p90Values; Color = '8C8C8C'; Dash = 'dash' }) }
    $cE = $ci['エラー']
    Add-Chart $sh 2 ($chartTop + 17) 9 ($chartTop + 33) @{ Type = 'col'; Title = 'エラー件数'; CatRef = $catRef; Cats = $catArr; YFmt = '#,##0'
        Series = @(@{ Name = 'エラー'; Ref = (ARef $sh $fr $cE $lr $cE); Values = $errValues; Color = $script:CWarn }) }
    if ($D.Has.Threads) {
        $cT = $ci['スレッド数']
        Add-Chart $sh 9 ($chartTop + 17) 16 ($chartTop + 33) @{ Type = 'line'; Title = '同時に動いているスレッド数'; CatRef = $catRef; Cats = $catArr; YFmt = '#,##0'
            Series = @(@{ Name = 'スレッド数'; Ref = (ARef $sh $fr $cT $lr $cT); Values = $thrValues; Color = '4A5A78'; Width = 22225 }) }
    } elseif ($D.Has.Bytes) {
        $cR = $ci['受信(KB/秒)']
        Add-Chart $sh 9 ($chartTop + 17) 16 ($chartTop + 33) @{ Type = 'line'; Title = '受信量（KB/秒）'; CatRef = $catRef; Cats = $catArr; YFmt = '#,##0.0'
            Series = @(@{ Name = '受信'; Ref = (ARef $sh $fr $cR $lr $cR); Values = $rxValues; Color = '4A5A78'; Width = 22225 }) }
    }
    # ---- ラベル別の平均応答時間の推移（表の右側）
    if ($A.HasLabelSeries) {
        $labels = $A.ByName
        $max = [Math]::Min(20, $labels.Count)
        $c0 = $last + 2
        Add-Toc $sh ($U + '別の平均応答時間')
        SetM $sh ($tableTop - 1) $c0 ($tableTop - 1) ($c0 + $max) (($U + '別の平均応答時間（ms）')) 'h3'
        Set-Sec $sh ($U + '別の平均応答時間（ms）')
        SetC $sh $tableTop $c0 '時刻' 'th'
        Add-Item $sh '列' '時刻' '' $tableTop $c0
        SetW $sh $c0 9.5
        for ($k = 0; $k -lt $max; $k++) { SetC $sh $tableTop ($c0 + 1 + $k) $labels[$k].Label 'th'; SetW $sh ($c0 + 1 + $k) 12; Add-Item $sh '列' ($U + 'ごとの列') ([string]$labels[$k].Label) $tableTop ($c0 + 1 + $k) }
        $rr = $fr
        $i = 0
        $ixs = [int[]]@($labels | Select-Object -First $max | ForEach-Object { $_.Ix })
        foreach ($o in $bl) {
            $z = ''
            if (($i % 2) -eq 1) { $z = '.z' }
            $sh.Cells.Set($rr, $c0, $cats[$i], 'td.c' + $z)
            $sh.Cells.SetValues($rr, $c0 + 1, $A.LabelAverages($i, $ixs), 'td.d1' + $z)
            $rr++
            $i++
        }
        if ($labels.Count -gt $max) { SetM $sh ($lr + 1) $c0 ($lr + 1) ($c0 + $max) ($U + 'が ' + $labels.Count + ' 種類あるため、先頭の ' + $max + ' 種類だけを表示しています。') 'note' }
    }
}

# ============================================================================= レポート: 周期・スパイク分析
# 遅延の主な内訳の表示名（SpikeAnalysis の Cause）
function Get-SpikeCauseName($SP) {
    switch ($SP.Cause) {
        'connect' { return '接続の確立（Connect）' }
        'wait' { if ($SP.HasConnect) { return 'サーバの応答待ち（最初の 1 バイトまで）' } else { return 'サーバの応答待ち（接続の確立を含む）' } }
        'recv' { return '応答の受信' }
    }
    return ''
}
function Get-SpikePeriodText($SP) {
    if ($null -eq $SP.Period) { return '' }
    return ('約 ' + (N1 $SP.Period) + ' 秒')
}
# 秒（0～59）→ 2 桁の文字列
function Sec2([int]$s) { return $s.ToString('00', $script:Inv) }
# スパイクの周期が、接続の最大再利用時間（time_to_live）に近いか
function Test-SpikeNearTtl($SP) {
    return ($null -ne $SP.Period -and $SP.Period * 1000.0 -ge $SP.TtlLo -and $SP.Period * 1000.0 -le $SP.TtlHi)
}
# 遅れの内訳の時間。±0.05 ms 未満は 0 とする（丸めの誤差で「-0.0 ms」と表示しない）
function Get-DiffText($v) {
    if ([Math]::Abs([double]$v) -lt 0.05) { return (Ms 0.0) }
    return (Ms $v)
}
# 間隔の分布 → 「中央値 61.1 秒（第 10～90 パーセンタイルは 60.1～61.9 秒、220 回）」
function Get-IntervalText($iv) {
    return ('中央値 ' + (N1 ($iv.P50 / 1000.0)) + ' 秒（第 10～90 パーセンタイルは ' + (N1 ($iv.P10 / 1000.0)) + '～' + (N1 ($iv.P90 / 1000.0)) + ' 秒、' + (N0 $iv.N) + ' 回）')
}
# 周期・スパイク分析の「判定のまとめ」（項目名, 値, 警告色にするか）と「所見」（文）
function Get-SpikeSummary($Rep) {
    $D = $Rep.D; $SP = $Rep.A.Spike; $opt = $Rep.Opt
    $kv = [System.Collections.Generic.List[object]]::new()
    $notes = [System.Collections.Generic.List[string]]::new()
    $nEv = $SP.Events.Count
    $slow = [long]$SP.SlowTotal
    # ---- 遅いリクエストの基準・件数
    if ($opt.SlowMs -gt 0) {
        $rule = '応答時間が ' + (N0 $opt.SlowMs) + ' ms 以上のもの'
        $kv.Add(@('遅いリクエストの基準', ($rule + '（-SlowThreshold で指定）'), $false))
    } else {
        $rule = '応答時間が、同じリクエストの中央値の 2 倍以上、かつ中央値より 200 ms 以上長いもの'
        $kv.Add(@('遅いリクエストの基準', ($rule + '（リクエストごとの値は、下の「遅いリクエストの内訳」の表で確認できます。-SlowThreshold で ms を指定することもできます）'), $false))
    }
    $sv = (N0 $slow) + ' 件（全体の ' + (Pc $SP.SlowRatio) + '）'
    if ($slow -gt 0) { $sv += '、平均 ' + (Ms $SP.SlowAvg) }
    $kv.Add(@('遅いリクエスト', $sv, $false))
    if ($slow -eq 0) { $notes.Add('遅いリクエスト（' + $rule + '）はありませんでした。') }
    else { $notes.Add('遅いリクエスト（' + $rule + '）は ' + (N0 $slow) + ' 件で、全体の ' + (Pc $SP.SlowRatio) + ' です。') }
    # ---- スパイク・周期・時刻
    if ($nEv -eq 0) {
        $kv.Add(@('スパイク', 'なし（遅いリクエストが 1 秒間に集中した時間はありません）', $false))
        if ($slow -gt 0) { $notes.Add('スパイク（遅いリクエストが 1 秒間に集中した時間）はありませんでした。遅いリクエストの時刻はばらばらで、全体がまとめて遅くなる現象は見られません。') }
    } else {
        $share = '遅いリクエストの ' + (Pc $SP.SpikeShare 1) + ' がスパイク中に集中'
        $size = '平均 ' + (Ms $SP.SpikeSlowAvg) + '、最大 ' + (Ms $SP.SpikeMax)
        $kv.Add(@('スパイク', ((N0 $nEv) + ' 回、合計 ' + (N0 $SP.SpikeSeconds) + ' 秒（' + $share + '。' + $size + '）'), ($nEv -ge 3)))
        $txt = 'スパイク（遅いリクエストが 1 秒間に集中した時間）を ' + (N0 $nEv) + ' 回検出しました（合計 ' + (N0 $SP.SpikeSeconds) + ' 秒）。' + $share + 'し、その応答時間は' + $size + ' です。'
        $median = '間隔の中央値は ' + (N1 $SP.IntervalMedian) + ' 秒'
        if ($null -ne $SP.Period) { $txt += 'スパイクは' + (Get-SpikePeriodText $SP) + 'の周期で起きています（間隔 ' + (N0 ($nEv - 1)) + ' 回のうち ' + (N0 $SP.PeriodMatched) + ' 回が、周期の 1～4 倍に一致）。' }
        elseif ($nEv -ge 4) { $txt += 'スパイクの間隔に、はっきりした周期はありません（' + $median + '）。' }
        elseif ($nEv -eq 3) { $txt += 'スパイクが 4 回未満のため、周期があるかどうかは判断していません（' + $median + '）。' }
        if ($nEv -ge 3 -and $SP.PhaseShare -ge 0.6) {
            $at = '毎分 ' + (Sec2 $SP.PhaseSec) + ' 秒前後'
            $txt += '時刻は' + $at + 'に集中しており（' + (N0 $nEv) + ' 回中 ' + (N0 $SP.PhaseCount) + ' 回）、時刻に同期した定期処理の可能性があります。' + $at + 'に動くサーバ側の処理と突き合わせてください。'
        }
        $notes.Add($txt)
    }
    if ($null -ne $SP.Period) {
        $kv.Add(@('スパイクの周期', ((Get-SpikePeriodText $SP) + '（間隔 ' + (N0 ($nEv - 1)) + ' 回のうち ' + (N0 $SP.PeriodMatched) + ' 回が、周期の 1～4 倍に一致。' + $median + '）'), $true))
    } elseif ($nEv -ge 4) {
        $txt = 'はっきりした周期はありません（' + $median
        if ($null -ne $SP.PeriodShare) { $txt += '。最もよく当てはまる周期でも、一致する間隔は ' + (Pc $SP.PeriodShare 0) }
        $kv.Add(@('スパイクの周期', ($txt + '）'), $false))
    } else {
        $txt = '－（スパイクが 4 回未満のため、判断していません'
        if ($nEv -eq 3) { $txt += '。' + $median }
        $kv.Add(@('スパイクの周期', ($txt + '）'), $false))
    }
    if ($nEv -lt 3) { $kv.Add(@('スパイクの時刻（毎分の何秒目か）', '－（スパイクが 3 回未満のため、判断していません）', $false)) }
    elseif ($SP.PhaseShare -ge 0.6) { $kv.Add(@('スパイクの時刻（毎分の何秒目か）', ('毎分 ' + (Sec2 $SP.PhaseSec) + ' 秒前後（±1 秒）に集中（' + (N0 $nEv) + ' 回中 ' + (N0 $SP.PhaseCount) + ' 回）'), $true)) }
    else { $kv.Add(@('スパイクの時刻（毎分の何秒目か）', ('特定の秒には集中していません（最も多い ' + (Sec2 $SP.PhaseSec) + ' 秒前後でも、' + (N0 $nEv) + ' 回中 ' + (N0 $SP.PhaseCount) + ' 回）'), $false)) }
    # ---- 遅れの内訳（遅いリクエストと、同じリクエストの通常のときの、平均の差）
    if ($null -eq $SP.Inc) {
        $kv.Add(@('遅れの主な内訳', '－（遅いリクエスト、または比べる通常のリクエストがありません）', $false))
    } elseif (-not $SP.HasLatency) {
        $kv.Add(@('遅れの主な内訳', ('計測不可（JTL に Latency 列がありません。通常との差は ' + (Ms $SP.Inc) + '）'), $false))
        $notes.Add('遅いリクエストは、同じリクエストの通常の応答時間より平均 ' + (Ms $SP.Inc) + ' 長くかかっています。JTL に Latency 列がないため、内訳（接続・応答待ち・受信）は計測できません。')
    } else {
        $inc = [Math]::Max(0.0, [double]$(if ($SP.HasConnect) { $SP.IncCn } else { 0 })), [Math]::Max(0.0, [double]$SP.IncWait), [Math]::Max(0.0, [double]$SP.IncRecv)
        $total = $inc[0] + $inc[1] + $inc[2]
        $main = switch ($SP.Cause) { 'connect' { $inc[0] } 'wait' { $inc[1] } 'recv' { $inc[2] } default { 0.0 } }
        $parts = [System.Collections.Generic.List[string]]::new()
        if ($SP.HasConnect) { $parts.Add('接続 ' + (Get-DiffText $SP.IncCn)) }
        $parts.Add('応答待ち ' + (Get-DiffText $SP.IncWait)); $parts.Add('受信 ' + (Get-DiffText $SP.IncRecv))
        $txt = (Get-SpikeCauseName $SP)
        if ($total -gt 0) { $txt += 'が、通常との差の ' + (Pc ($main / $total) 0) + ' を占めます' }
        $kv.Add(@('遅れの主な内訳', ($txt + '（通常との差 ' + (Ms $SP.Inc) + ' = ' + ($parts -join ' ＋ ') + '）'), $false))
        # 内訳が拮抗している場合（最大でも 60% 未満）は「大半」と書かない
        $mostly = ($total -gt 0 -and $main / $total -ge 0.6)
        $lead = if ($mostly) { '差の大半は、' } else { '最も大きいのは、' }
        $txt = '遅いリクエストは、同じリクエストの通常の応答時間より平均 ' + (Ms $SP.Inc) + ' 長くかかっています。差の内訳は、' + ($parts -join '、') + ' です。'
        switch ($SP.Cause) {
            'wait' {
                $txt += $lead + 'サーバの応答待ち（送信してから最初の 1 バイトを受け取るまで）です。'
                if ($mostly -and $SP.HasConnect) { $txt += '接続の確立や、応答の受信による遅れではありません。' }
                $txt += 'AP サーバ・DB などの処理が、一時的に止まっているか、待たされている可能性があります。'
            }
            'connect' { $txt += $lead + '接続の確立（TCP・TLS のハンドシェイク・名前解決）です。' }
            'recv' { $txt += $lead + '応答の受信（最初の 1 バイトより後）です。応答の大きさ・帯域と、サーバが送信の途中で止まっていないかを確認してください。' }
        }
        if (-not $SP.HasConnect) { $txt += 'JTL に Connect 列がないため、応答待ちには接続の時間も含まれています。' }
        $notes.Add($txt)
    }
    # ---- 新規接続・再接続の間隔（JMeter の httpclient4.time_to_live）
    # ほぼすべてのリクエストが新規接続（KeepAlive が効いていない）なら、遅いリクエストとの関係は比べられない
    $allNew = ($SP.HasConnect -and $null -ne $SP.NewAll -and $SP.NewAll -ge 0.95)
    if (-not $SP.HasConnect) {
        $kv.Add(@('新規接続との関係', '計測不可（JTL に Connect 列がありません）', $false))
    } elseif ($slow -eq 0) {
        $kv.Add(@('新規接続との関係', ('－（遅いリクエストがありません。新規接続は、リクエスト全体の ' + (Pc $SP.NewAll 1) + '）'), $false))
    } else {
        $txt = '遅いリクエストの ' + (Pc $SP.NewSlow 1) + ' が新規接続（リクエスト全体では ' + (Pc $SP.NewAll 1) + '）'
        if ($SP.ConnSlow) { $txt += '。新規接続のリクエストが遅くなりやすい状態です' } elseif ($allNew) { $txt += '。接続が再利用されていないため、関係は判断できません' } else { $txt += '。新規接続には偏っていません' }
        $kv.Add(@('新規接続との関係', $txt, [bool]$SP.ConnSlow))
    }
    $ttlText = $(if ($opt.Ttl -gt 0) { 'httpclient4.time_to_live（' + (N0 $opt.Ttl) + ' ms・' + $opt.TtlSrc + '）' } else { 'httpclient4.time_to_live は 0（無期限）です' })
    if (-not $SP.HasThreads) {
        $kv.Add(@('スレッドごとの再接続の間隔', '計測不可（JTL にスレッド名列がありません）', $false))
    } elseif ($SP.IvNew.N -eq 0) {
        $kv.Add(@('スレッドごとの再接続の間隔', '－（再接続はありません。新規接続は、スレッドごとに 1 回以下です）', $false))
    } else {
        $txt = (Get-IntervalText $SP.IvNew) + '。' + $ttlText
        if ($opt.Ttl -gt 0) { $txt += $(if ($SP.TtlMatch) { 'と一致します' } else { 'とは一致しません' }) }
        $kv.Add(@('スレッドごとの再接続の間隔', $txt, $false))
    }
    if ($SP.HasConnect -and $slow -gt 0) {
        $txt = '遅いリクエストのうち、新規接続（接続を新しく確立したリクエスト。Connect > 0）は ' + (Pc $SP.NewSlow 1) + ' です（リクエスト全体では ' + (Pc $SP.NewAll 1) + '）。'
        if ($SP.ConnSlow) { $txt += '新規接続のリクエストが遅くなりやすい状態です。' }
        elseif ($allNew) { $txt += '接続が再利用されていないため、新規接続と遅さの関係は判断できません。設定 keep_alive と、サーバ・ロードバランサの KeepAlive を確認してください。' }
        else { $txt += '新規接続には偏っていません。' }
        if ($SP.HasThreads -and $SP.IvNew.N -ge 10 -and $opt.Ttl -gt 0) {
            $txt += 'スレッドごとの再接続の間隔は、中央値で ' + (N1 ($SP.IvNew.P50 / 1000.0)) + ' 秒です。httpclient4.time_to_live（' + (N0 $opt.Ttl) + ' ms）' + $(if ($SP.TtlMatch) { 'による接続の作り直しと一致します。' } else { 'とは一致しません。' })
            if ($SP.ConnSlow -and $SP.TtlMatch) {
                $txt += '各スレッドが約 ' + (N0 ($opt.Ttl / 1000.0)) + ' 秒ごとに接続を作り直しており、その接続の確立に時間がかかっている可能性があります。-Jhttpclient4.time_to_live で値を変えると、遅れる間隔も変わるかを確認してください。'
            } elseif (-not $SP.ConnSlow -and (Test-SpikeNearTtl $SP)) {
                $txt += 'スパイクの周期（' + (Get-SpikePeriodText $SP) + '）は time_to_live に近い値ですが、JMeter の再接続はスパイクの原因ではありません。遅いリクエストは新規接続に偏っておらず、再接続の時刻もスレッドごとに異なるためです。'
            }
        }
        $notes.Add($txt)
    }
    # ---- JMeter（負荷をかける側）の一時停止の兆候（リクエストの開始の空白）
    $gap = '開始の空白の最大は、スパイク中が ' + (N0 $SP.GapSpike) + ' ms、通常の 1 秒間が ' + (N0 $SP.GapBase) + ' ms。いずれも中央値'
    if ($nEv -eq 0) {
        $kv.Add(@('JMeter 側の一時停止の兆候', '－（スパイクがないため、判断していません）', $false))
    } elseif ($null -ne $SP.Util -and $SP.Util -gt 0.5) {
        $kv.Add(@('JMeter 側の一時停止の兆候', ('判断できません（スレッドが応答を待っていた時間の割合が ' + (Pc $SP.Util 0) + ' と高く、サーバが遅いだけでもリクエストの開始が途切れるため）'), $false))
        $notes.Add('JMeter 側の一時停止があったかどうかは、判断できません。スレッドが応答を待っていた時間の割合が ' + (Pc $SP.Util 0) + ' と高く、サーバが遅いだけでもリクエストの開始が途切れるためです。')
    } elseif ($SP.StallSuspect) {
        $kv.Add(@('JMeter 側の一時停止の兆候', ('あり（スパイク ' + (N0 $nEv) + ' 回のうち ' + (N0 $SP.StallEvents) + ' 回で、リクエストの開始が途切れています。' + $gap + '）'), $true))
        $notes.Add('スパイク ' + (N0 $nEv) + ' 回のうち ' + (N0 $SP.StallEvents) + ' 回で、リクエストの開始が途切れています（' + $gap + '）。JMeter（負荷をかける側）が一時停止していた可能性があります（GC による一時停止（STW）・CPU 不足・仮想マシンの一時停止）。JMeter の GC ログ（環境変数 JVM_ARGS に -Xlog:gc*:file=gc.log:time,uptime を指定）と、負荷をかけるマシンの CPU を確認してください。')
    } else {
        $some = if ($SP.StallEvents -gt 0) { 'リクエストの開始が途切れたスパイクは ' + (N0 $nEv) + ' 回のうち ' + (N0 $SP.StallEvents) + ' 回だけ' } else { 'スパイク中も、リクエストの開始は途切れていません' }
        $kv.Add(@('JMeter 側の一時停止の兆候', ('なし（' + $some + '。' + $gap + '）'), $false))
        $notes.Add($some + $(if ($SP.StallEvents -gt 0) { 'です' } else { '' }) + '（' + $gap + '）。JMeter（負荷をかける側）の GC などによる一時停止の兆候はありません。')
    }
    # ---- スパイクで遅くなったリクエスト
    $slowed = @($SP.Labels | Where-Object { $_.Part -eq $true })
    if ($nEv -gt 0 -and $slowed.Count -gt 0) {
        $txt = 'スパイクで遅くなったリクエストは、' + ((@($slowed | Select-Object -First 5 | ForEach-Object { $D.Labels[$_.Ix].Name + '（スパイク中の ' + (Pc $_.SpRate 0) + ' が遅い）' })) -join '、')
        if ($slowed.Count -gt 5) { $txt += '、ほか ' + ($slowed.Count - 5) + ' 種類' }
        $txt += 'です。'
        $others = @($SP.Labels | Where-Object { $_.Part -eq $false })
        if ($others.Count -gt 0) {
            $txt += 'スパイク中も遅くなっていないのは、' + ((@($others | Select-Object -First 5 | ForEach-Object { $D.Labels[$_.Ix].Name })) -join '、')
            if ($others.Count -gt 5) { $txt += '、ほか ' + ($others.Count - 5) + ' 種類' }
            $txt += 'です。遅くなったリクエストに共通する接続先・処理を確認してください。'
        }
        $notes.Add($txt)
    }
    # ---- 集計の間隔による見え方（summariser・HTML レポート・1 分ごとの監視）
    if ($nEv -ge 3) {
        $txt = ''
        if ($null -ne $SP.SummSlotShare -and $SP.SummSlotShare -ge 0.8) {
            $from = $SP.SummSlot * $opt.SummInt
            $txt = 'summariser（' + $opt.SummInt + ' 秒ごとの集計）では、スパイクを含む毎分 ' + (Sec2 $from) + '～' + (Sec2 ($from + $opt.SummInt)) + ' 秒の行だけ平均(ms)・最大(ms) が大きくなり、一定の間隔で遅くなっているように見えます。summariser は集計を表示するだけで、遅れの原因ではありません。'
        }
        $notes.Add($txt + 'JMeter の HTML レポートの時系列グラフ（jmeter.reportgenerator.overall_granularity は ' + (N0 $opt.Gran) + ' ms・' + $opt.GranSrc + '）や、監視の 1 分ごとの集計では、短いスパイクは平均にならされて見えにくくなります。このシートは、1 秒単位で集計しています。')
    }
    return @{ Kv = $kv; Notes = $notes }
}
function Build-SpikeSheet($book, $Rep) {
    $U = 'リクエスト'
    $sh = New-Sheet $book '周期・スパイク分析'
    $A = $Rep.A; $D = $Rep.D; $SP = $A.Spike; $opt = $Rep.Opt
    $last = 18
    $desc = '遅いリクエストが短い時間に集中する「スパイク」を、1 秒単位で調べます。スパイクの周期と時刻（毎分の何秒目か）、遅れの内訳（接続・応答待ち・受信）、新規接続との関係、JMeter（負荷をかける側）の一時停止の兆候から、原因を切り分ける手掛かりが得られます。'
    if (-not $A.Empty) {
        # 時系列シートも 1 秒ごとの場合は、平均に埋もれる例に挙げない
        $desc += $(if ($Rep.SeriesSec -gt 1) { '時系列シート（' + $Rep.SeriesSec + ' 秒ごと）・' } else { '' }) + 'JMeter の HTML レポート・監視の 1 分ごとの集計では平均に埋もれる、短い遅れの繰り返しも確認できます。'
    }
    $r = Sheet-Header $sh '周期・スパイク分析（遅いリクエストの集中・周期・原因の手掛かり）' $Rep.TitleLine $desc $last
    SetWs $sh 2 @(10, 26, 9.5, 9.5, 9.5, 9.5, 9.5, 9.5, 9.5, 9.5, 9.5, 9.5, 9.5, 9.5, 9.5, 10, 30)
    if ($A.Empty) { [void](Note $sh $r 'リクエストの記録がないため、データはありません。' $last); Add-Toc $sh 'リクエストの記録がないため、データはありません'; return }
    if (-not $SP.Available) {
        [void](Note $sh $r '最初と最後のリクエストの間が 7 日を超えるため、1 秒単位の分析は行っていません。' $last)
        Add-Toc $sh '1 秒単位の分析なし（期間が 7 日を超えるため）'
        return
    }
    $SUM = Get-SpikeSummary $Rep
    $nEv = $SP.Events.Count
    $lat = [bool]$D.Has.Latency; $con = [bool]$D.Has.Connect
    $isMulti = ((FromEpoch $A.Total.First).Date -ne (FromEpoch $A.MaxStart).Date)
    # ---- 判定のまとめ
    $r = H2 $sh $r '判定のまとめ' $last
    Add-Toc $sh '判定のまとめと所見（スパイクの回数・周期・時刻、遅れの内訳、新規接続との関係、JMeter 側の一時停止の兆候）'
    foreach ($kv in $SUM.Kv) {
        $vst = 'kvv'
        if ($kv[2]) { $vst = 'kvv.w' }
        KV $sh $r 2 5 6 $last $kv[0] $kv[1] $vst
        $r++
    }
    $r++
    # ---- 所見
    $r = H2 $sh $r '所見（この結果から読み取れること）' $last
    Add-Item $sh '文章' '所見（番号付きの文）' '' $r 2
    $k = 1
    foreach ($t0 in $SUM.Notes) { SetM $sh $r 2 $r $last ([string]$k + '. ' + $t0) 'n.wrap.top'; $r++; $k++ }
    $r++
    # ---- ラベル別
    $r = H2 $sh $r '遅いリクエストの内訳（リクエスト別）' $last '遅いリクエストの内訳'
    Add-Toc $sh '遅いリクエストの内訳（リクエスト別）'
    $byIx = @{}
    foreach ($row in $SP.Labels) { $byIx[[int]$row.Ix] = $row }
    $rows = [System.Collections.Generic.List[object]]::new()
    $no = 1
    foreach ($s in $A.ByName) {
        if (-not $byIx.ContainsKey([int]$s.Ix)) { continue }
        $row = $byIx[[int]$s.Ix]
        $rate = $row.SlowRate
        if ($row.Slow -gt 0 -and $row.SlowRate -ge 0.01) { $rate = Cv $row.SlowRate 'w' }
        $spr = $row.SpRate
        if ($row.Part -eq $true) { $spr = Cv $row.SpRate 'wb' }
        $incCn = '-'; $incW = '-'; $incR = '-'; $newS = '-'; $newA = '-'
        if ($con) { $incCn = $row.IncCn; $newS = $row.NewSlow; $newA = $row.NewAll }
        if ($lat) { $incW = $row.IncWait; $incR = $row.IncRecv }
        $rows.Add(@($no, $s.Label, $row.N, $row.Limit, $row.Slow, $rate, $spr, $row.OutRate, $row.SlowAvg, $row.NormAvg, $row.Inc, $incCn, $incW, $incR, $newS, $newA))
        $no++
    }
    $tb = Write-Table $sh $r 2 @((Col 'No' 'int' 'c'), (Col ($U + '（ラベル）') '' '' 1 $true), (Col '件数' 'int'), (Col '遅いとみなす基準(ms)' 'int'), (Col '遅いリクエスト数' 'int'), (Col '遅いリクエストの割合' 'pct'),
        (Col '遅い割合（スパイク中）' 'pct'), (Col '遅い割合（スパイク以外）' 'pct'), (Col '遅いときの平均(ms)' 'd1'), (Col '通常の平均(ms)' 'd1'), (Col '通常との差(ms)' 'd1'),
        (Col '差の内訳: 接続(ms)' 'd1'), (Col '差の内訳: 応答待ち(ms)' 'd1'), (Col '差の内訳: 受信(ms)' 'd1'), (Col '新規接続の割合（遅いとき）' 'pct1'),
        (Col '新規接続の割合（全体）' 'pct1')) $rows
    $r = $tb.NextRow
    $nt = '「通常」は、遅いリクエストを除いた同じリクエストの値です。差の内訳の接続は Connect、応答待ちは Latency − Connect（送信してから最初の 1 バイトを受け取るまで）、受信は応答時間 − Latency の差です。遅い割合（スパイク中）が 10% 以上、かつスパイク以外の 3 倍以上のリクエスト（太字の警告色）は、スパイクで遅くなったリクエストです。'
    $r = Note $sh ($r - 1) $nt $last
    $r++
    # ---- スパイクの一覧
    if ($nEv -gt 0) {
        $maxEv = 200
        $ttl = 'すべて'
        if ($nEv -gt $maxEv) { $ttl = '先頭の ' + $maxEv + ' 回' }
        $r = H2 $sh $r ('スパイクの一覧（発生順。' + $ttl + '）') $last 'スパイクの一覧'
        Add-Toc $sh 'スパイクの一覧'
        $rows = [System.Collections.Generic.List[object]]::new()
        $no = 1
        foreach ($ev in $SP.Events) {
            if ($no -gt $maxEv) { break }
            $vals = [System.Collections.Generic.List[object]]::new()
            $vals.Add($no); $vals.Add((FromEpoch $ev.PeakMs)); $vals.Add($ev.Dur); $vals.Add($ev.Gap); $vals.Add($ev.Som)
            $rt = $null
            if ($ev.N -gt 0) { $rt = $ev.Slow / [double]$ev.N }
            $vals.Add($ev.N); $vals.Add($ev.Slow); $vals.Add($rt); $vals.Add($ev.SlowAvg); $vals.Add($ev.Max)
            if ($con) { $vals.Add($ev.SlowCn) } else { $vals.Add('-') }
            if ($lat) { $vals.Add($ev.SlowWait) } else { $vals.Add('-') }
            if ($con) { $vals.Add($ev.NewShare) } else { $vals.Add('-') }
            $vals.Add($ev.StartGap)
            if ($ev.Stall) { $vals.Add((Cv '●' 'wb')) } else { $vals.Add('') }
            $tops = @($ev.Top(3) | ForEach-Object { $D.Labels[$_.Key].Name + '（' + (N0 $_.Value) + '）' })
            $tx = $tops -join '、'
            if ($ev.SlowLabels -gt $tops.Count) { $tx += '、ほか ' + ($ev.SlowLabels - $tops.Count) + ' 種類' }
            $vals.Add($tx)
            $rows.Add($vals.ToArray())
            $no++
        }
        $cols = [System.Collections.Generic.List[object]]::new()
        foreach ($x in @((Col 'No' 'int' 'c'), (Col '発生時刻' 'dt' 'c'), (Col '長さ(秒)' 'int'), (Col '前回からの間隔(秒)' 'int'), (Col '毎分の何秒目か' 'int' 'c'))) { $cols.Add($x) }
        foreach ($x in @((Col '件数' 'int'), (Col '遅いリクエスト数' 'int'), (Col '遅いリクエストの割合' 'pct'), (Col '遅いときの平均(ms)' 'd1'), (Col '最大(ms)' 'int'), (Col '接続の平均(ms)' 'd1'),
                (Col '応答待ちの平均(ms)' 'd1'), (Col '新規接続の割合' 'pct1'), (Col '開始の空白(ms)' 'int'), (Col '開始の途切れ' '' 'c'))) { $cols.Add($x) }
        $cols.Add((Col '遅かったリクエスト（件数）' '' '' 2 $true))
        $tb = Write-Table $sh $r 2 $cols $rows
        $r = $tb.NextRow
        $r = Note $sh ($r - 1) ('発生時刻は、スパイクのピーク（遅いリクエストが最も多い 1 秒）の開始時刻です。件数・遅いリクエスト数・割合・最大は、スパイクの間に開始したリクエストの値、遅いときの平均・接続・応答待ち・新規接続の割合は、そのうち遅いリクエストの値です。' +
                '開始の空白は、スパイクとその前後 1 秒の中で、続けて開始した 2 つのリクエストの間隔の最大値です。300 ms 以上、かつ通常の秒の 4 倍以上なら「開始の途切れ」に ● を付けます（JMeter 側の一時停止の兆候）。') $last
        $r++
    }
    # ---- 毎分の何秒目か
    $r = H2 $sh $r '毎分の何秒目か（時刻の秒ごとの集計）' $last '毎分の何秒目か'
    Add-Toc $sh '毎分の何秒目か（グラフと表）'
    $r = Note $sh $r '試験全体のリクエストを、開始時刻の秒（毎分 0～59 秒）ごとにまとめました。特定の秒だけ遅いリクエストの割合が高い場合は、時刻に同期した定期処理（監視の収集・バッチ・DB のイベント・cron など）や、一定の間隔で動く処理（GC・コネクションプールの検査など）が疑われます。' $last
    $chartTop = $r
    $r = $chartTop + 17
    $rows = [System.Collections.Generic.List[object]]::new()
    $cats = [System.Collections.Generic.List[string]]::new()
    $vr = [System.Collections.Generic.List[object]]::new()
    for ($q = 0; $q -lt 60; $q++) {
        $nq = [long]$SP.SomN[$q]; $sq0 = [long]$SP.SomSlow[$q]
        $rq = $null
        if ($nq -gt 0) { $rq = $sq0 / [double]$nq }
        $ev0 = [int]$SP.SomEv[$q]
        $evV = $ev0
        if ($ev0 -gt 0 -and $nEv -ge 3 -and $ev0 -ge 0.3 * $nEv) { $evV = Cv $ev0 'wb' }
        $nm = (Sec2 $q) + ' 秒'
        $cats.Add($nm); $vr.Add($rq)
        $rows.Add(@($nm, $nq, $sq0, $rq, $evV))
    }
    $tb = Write-Table $sh $r 2 @((Col '秒（毎分）' '' 'c'), (Col '件数' 'int'), (Col '遅いリクエスト数' 'int'), (Col '遅いリクエストの割合' 'pct'), (Col 'スパイクの回数' 'int')) $rows
    Add-Chart $sh 2 $chartTop 12 ($chartTop + 16) @{ Type = 'col'; Title = '時刻の秒ごとの、遅いリクエストの割合'; CatRef = (ARef $sh $tb.FirstRow 2 $tb.LastRow 2); Cats = $cats.ToArray(); YFmt = '0%'
        Series = @(@{ Name = '遅いリクエストの割合'; Ref = (ARef $sh $tb.FirstRow 5 $tb.LastRow 5); Values = $vr.ToArray(); Color = $script:CWarn }) }
    $r = $tb.NextRow
    # ---- スパイクの間隔
    if ($SP.Intervals.Count -gt 0) {
        $r = H2 $sh $r 'スパイクの間隔（ピークからピークまで。回数の多い順に 10 種類）' $last 'スパイクの間隔'
        Add-Toc $sh 'スパイクの間隔'
        $rows = [System.Collections.Generic.List[object]]::new()
        foreach ($it in $SP.Intervals) { $rows.Add(@($it.Seconds, $it.Count, $it.Share)) }
        $tb = Write-Table $sh $r 2 @((Col '間隔(秒)' 'int' 'c'), (Col '回数' 'int'), (Col '割合' 'pct')) $rows
        $r = $tb.NextRow
    }
    # ---- スレッドごとの間隔（再接続を、JMeter の httpclient4.time_to_live と比べる）
    $r = H2 $sh $r 'スレッドごとの間隔（再接続・遅いリクエスト）' $last 'スレッドごとの間隔'
    Add-Toc $sh 'スレッドごとの間隔（再接続・遅いリクエスト）'
    if (-not $SP.HasThreads) {
        $r = Note $sh $r 'JTL にスレッド名（threadName）列がないため、スレッドごとの間隔は計測できません。' $last
    } else {
        $cnPos = ($D.Labels | Measure-Object -Property Connections -Sum).Sum
        $nv = '-'
        if ($con) { $nv = (N0 $cnPos) + ' 件（全体の ' + (Pc $SP.NewAll 1) + '）' }
        KV $sh $r 2 5 6 $last '新規接続の件数' $nv; $r++
        KV $sh $r 2 5 6 $last '再接続の間隔（スレッドごと）' $(if ($SP.IvNew.N -gt 0) { Get-IntervalText $SP.IvNew } else { '－（再接続はありません）' }); $r++
        KV $sh $r 2 5 6 $last 'httpclient4.time_to_live' $(if ($opt.Ttl -gt 0) { (N0 $opt.Ttl) + ' ms（' + $opt.TtlSrc + '）' } else { '0（無期限。' + $opt.TtlSrc + '）' }); $r++
        KV $sh $r 2 5 6 $last 'time_to_live と一致する間隔の割合' $(if ($null -ne $SP.TtlShare) { (Pc $SP.TtlShare 0) + '（' + (N1 ($SP.TtlLo / 1000.0)) + '～' + (N1 ($SP.TtlHi / 1000.0)) + ' 秒の間隔）' } else { '－' }); $r++
        KV $sh $r 2 5 6 $last '遅いリクエストの間隔（スレッドごと）' $(if ($SP.IvSlow.N -gt 0) { Get-IntervalText $SP.IvSlow } else { '－（同じスレッドで 2 回以上遅くなったことはありません）' }); $r++
        $r = Note $sh $r 'JMeter（HttpClient4）は、作ってから httpclient4.time_to_live（JMeter 5.6.3 の既定は 60,000 ms）を過ぎた接続を使わず、新しく作り直します（作り直したリクエストは新規接続 = Connect > 0 になります）。この時間は接続ごとに数えるため、スレッドの開始時刻がずれていれば（Ramp-Up）、全体が同時に遅くなることはなく、各スレッドのリクエストの一部だけが新規接続になります。新規接続のリクエストだけが遅い場合は、接続の確立（TCP・TLS・名前解決・ロードバランサ）を確認し、-Jhttpclient4.time_to_live で値を変えると間隔も変わるかを確かめてください。' $last
    }
    $r++
    # ---- 1 秒ごとの推移（スパイクが最も多い 10 分間）
    if ($SP.Window) {
        $w0 = [int]$SP.Window[0]; $w1 = [int]$SP.Window[1]
        $fmt = 'HH:mm:ss'
        if ($isMulti) { $fmt = 'MM/dd HH:mm:ss' }
        $winFrom = (FromEpoch ($SP.Base + [long]$w0 * 1000)).ToString($fmt, $script:Inv)
        $winTo = (FromEpoch ($SP.Base + [long]$w1 * 1000)).ToString($fmt, $script:Inv)
        $r = H2 $sh $r ('1 秒ごとの推移（' + $winFrom + ' ～ ' + $winTo + '。スパイクが最も多い 10 分間）') $last '1 秒ごとの推移'
        Add-Toc $sh '1 秒ごとの推移（スパイクが最も多い 10 分間のグラフと表）'
        $chartTop = $r
        $r = $chartTop + 17
        $rows = [System.Collections.Generic.List[object]]::new()
        $cats = [System.Collections.Generic.List[string]]::new()
        $vAvg = [System.Collections.Generic.List[object]]::new(); $vMax = [System.Collections.Generic.List[object]]::new(); $vSlow = [System.Collections.Generic.List[object]]::new()
        for ($q = $w0; $q -le $w1; $q++) {
            $tm = (FromEpoch ($SP.Base + [long]$q * 1000)).ToString($fmt, $script:Inv)
            $z = $SP.Seconds[$q]
            $nq = $z.N
            $avg = $null; $mx = $null
            if ($nq -gt 0) { $avg = $z.Sum / $nq; $mx = $z.Max }
            $sp0 = ''
            if ($SP.IsSpike[$q]) { $sp0 = Cv '●' 'wb' }
            $slq = $z.Slow
            $cats.Add($tm); $vAvg.Add($avg); $vMax.Add($mx); $vSlow.Add($slq)
            $nw = '-'
            if ($con) { $nw = $z.New }
            $rows.Add(@($tm, $nq, $avg, $mx, $slq, $nw, $sp0))
        }
        $tb = Write-Table $sh $r 2 @((Col '時刻' '' 'c'), (Col '件数' 'int'), (Col '平均(ms)' 'd1'), (Col '最大(ms)' 'int'), (Col '遅いリクエスト数' 'int'), (Col '新規接続' 'int'), (Col 'スパイク' '' 'c')) $rows
        $fr = $tb.FirstRow; $lr = $tb.LastRow
        $catRef = ARef $sh $fr 2 $lr 2
        Add-Chart $sh 2 $chartTop 10 ($chartTop + 16) @{ Type = 'line'; Title = '応答時間（1 秒ごと・ms）'; CatRef = $catRef; Cats = $cats.ToArray(); YFmt = '#,##0'
            Series = @(@{ Name = '平均'; Ref = (ARef $sh $fr 4 $lr 4); Values = $vAvg.ToArray(); Color = $script:CAccent; Width = 15875 },
                @{ Name = '最大'; Ref = (ARef $sh $fr 5 $lr 5); Values = $vMax.ToArray(); Color = $script:CWarn; Width = 12700 }) }
        Add-Chart $sh 10 $chartTop 18 ($chartTop + 16) @{ Type = 'col'; Title = '遅いリクエスト数（1 秒ごと）'; CatRef = $catRef; Cats = $cats.ToArray(); YFmt = '#,##0'
            Series = @(@{ Name = '遅いリクエスト数'; Ref = (ARef $sh $fr 6 $lr 6); Values = $vSlow.ToArray(); Color = $script:CWarn }) }
        $r = $tb.NextRow
    }
}

# ============================================================================= レポート: 応答時間分布
function Build-Distribution($book, $Rep) {
    $U = [string]$Rep.Unit
    $sh = New-Sheet $book '応答時間分布'
    $A = $Rep.A; $D = $Rep.D; $lim = [double]$Rep.Opt.RtLimit
    $last = 15
    $r = Sheet-Header $sh '応答時間の分布（パーセンタイル・度数分布・Apdex）' $Rep.TitleLine ($U + 'の応答時間のばらつきを示します。パーセンタイルと度数分布は、成功と失敗の両方を含みます。基準（' + (Format-Limit $lim) + ' ms）以内に成功した件数は、2 番目の表で確認できます。「90%tile」は第 90 パーセンタイル（全体の 90% がこの値以下になる応答時間）です。') $last
    SetWs $sh 2 @(5, 34, 9, 8.5, 8.5, 8.5, 8.5, 8.5, 8.5, 8.5, 8.5, 9.5, 10, 9, 9)
    if ($A.Empty) { [void](Note $sh $r 'リクエストの記録がないため、データはありません。' $last); Add-Toc $sh 'リクエストの記録がないため、データはありません'; return }
    Add-Toc $sh ($U + '別のパーセンタイル')
    Add-Toc $sh '成否と応答時間の内訳（基準内で成功した件数・割合）'
    Add-Toc $sh '度数分布（グラフと表）'
    Add-Toc $sh 'Apdex の内訳'
    $labels = $A.ByName
    # ---- パーセンタイル
    $r = H2 $sh $r ('パーセンタイル（' + $U + '別）') $last
    $rows = [System.Collections.Generic.List[object]]::new()
    $no = 1
    foreach ($s in $labels) {
        if ($s.N -le 0) { continue }
        $tail = $s.Tail
        if ($null -ne $s.Tail -and $s.Tail -ge 5 -and $s.N -ge 30) { $tail = Cv $s.Tail 'w' }
        $within = $s.Within
        if ($null -ne $s.Within -and $s.Within -lt ($Rep.Opt.Pct / 100.0)) { $within = Cv $s.Within 'w' }
        $rows.Add(@($no, $s.Label, $s.N, $s.Min, $s.Med, $s.P75, $s.P90, $s.P95, $s.P99, $s.P999, $s.Max, $tail, $within))
        $no++
    }
    $T = $A.Total
    $rows.Add(@{ Style = 'tot'; Values = @('', '全体', $T.N, $T.Min, $T.Med, $T.P75, $T.P90, $T.P95, $T.P99, $T.P999, $T.Max, $T.Tail, $T.Within) })
    $tb = Write-Table $sh $r 2 @((Col 'No' 'int' 'c'), (Col ($U + '（ラベル）') '' '' 1 $true), (Col '件数' 'int'), (Col '最小(ms)' 'int'), (Col '中央値(ms)' 'd1'), (Col '75%tile(ms)' 'd1'),
        (Col '90%tile(ms)' 'd1'), (Col '95%tile(ms)' 'd1'), (Col '99%tile(ms)' 'd1'), (Col '99.9%tile(ms)' 'd1'), (Col '最大(ms)' 'int'), (Col 'ばらつき(99%tile÷中央値)' 'x2'), (Col '基準以内の割合（失敗を含む）' 'pct' '' 2)) $rows
    $r = $tb.NextRow
    # 失敗した応答が速い場合も、利用者が時間内に完了できた割合を区別できるようにする。
    $r = H2 $sh $r ('成否と応答時間の内訳（基準 ' + (Format-Limit $lim) + ' ms 以下）') $last '成否と応答時間の内訳'
    $rows = [System.Collections.Generic.List[object]]::new()
    foreach ($s in $labels) {
        if ($s.N -le 0) { continue }
        $rows.Add(@($s.Label, $s.N, $s.OnTime, ($s.N - $s.Err - $s.OnTime), $s.Err, ($s.OnTime / [double]$s.N)))
    }
    $rows.Add(@{ Style = 'tot'; Values = @('全体', $T.N, $T.OnTime, ($T.N - $T.Err - $T.OnTime), $T.Err, ($T.OnTime / [double]$T.N)) })
    $tb = Write-Table $sh $r 2 @((Col ($U + '（ラベル）') '' '' 3 $true), (Col '件数' 'int' '' 2), (Col '基準内で成功' 'int' '' 2),
        (Col '基準超過で成功' 'int' '' 2), (Col '失敗' 'int' '' 2), (Col '基準内で成功した割合' 'pct' '' 3)) $rows
    $r = Note $sh ($tb.NextRow - 1) '失敗は、応答時間にかかわらず「失敗」にだけ数えます。割合は、失敗も含む全件に対する値です。参考値のため、合否の判定には使いません。' $last
    $r++
    # ---- 度数分布（全体）
    $r = H2 $sh $r '度数分布（全体）' $last
    $names = Get-DistLabels
    $rows = [System.Collections.Generic.List[object]]::new()
    $cum = 0L
    for ($k = 0; $k -lt $names.Length; $k++) {
        $c = $T.Dist[$k]
        $cum += $c
        $rows.Add(@($names[$k], $c, ($c / [double]$T.N), ($cum / [double]$T.N)))
    }
    $tb = Write-Table $sh $r 2 @((Col '応答時間の範囲' '' 'c' 2), (Col '件数' 'int'), (Col '割合' 'pct'), (Col '累積の割合' 'pct')) $rows
    $vals = [System.Collections.Generic.List[object]]::new()
    foreach ($x in $T.Dist) { $vals.Add($x) }
    Add-Chart $sh 8 ($tb.HeaderRow) 16 ($tb.HeaderRow + 15) @{ Type = 'col'; Title = '応答時間の度数分布（件数）'; CatRef = (ARef $sh $tb.FirstRow 2 $tb.LastRow 2); Cats = $names; YFmt = '#,##0'
        Series = @(@{ Name = '件数'; Ref = (ARef $sh $tb.FirstRow 4 $tb.LastRow 4); Values = $vals.ToArray(); Color = $script:CAccent }) }
    $r = [Math]::Max($tb.NextRow, $tb.HeaderRow + 17)
    # ---- 度数分布（ラベル別・割合）
    $r = H2 $sh $r ('度数分布（' + $U + '別。それぞれの件数に対する割合）') $last
    $cols = [System.Collections.Generic.List[object]]::new()
    $cols.Add((Col ($U + '（ラベル）') '' '' 2 $true))
    foreach ($nm in $names) { $cols.Add((Col $nm 'pct1' '' 1 $false '応答時間の範囲ごとの列')) }
    $cols.Add((Col '件数' 'int'))
    $rows = [System.Collections.Generic.List[object]]::new()
    foreach ($s in $labels) {
        if ($s.N -le 0) { continue }
        $vals = [System.Collections.Generic.List[object]]::new()
        $vals.Add($s.Label)
        foreach ($x in $s.Dist) { $vals.Add(($x / [double]$s.N)) }
        $vals.Add($s.N)
        $rows.Add($vals.ToArray())
    }
    $tb = Write-Table $sh $r 2 $cols $rows
    $r = $tb.NextRow
    # ---- Apdex
    $r = H2 $sh $r ('Apdex（' + $U + '別。満足: ' + (Format-Limit $D.ApdexT) + ' ms 以下、許容: ' + (Format-Limit $D.ApdexF) + ' ms 以下、不満: それより遅い、または失敗）') $last ('Apdex（' + $U + '別）')
    $rows = [System.Collections.Generic.List[object]]::new()
    foreach ($s in $labels) {
        if ($s.N -le 0) { continue }
        $sat = $s.Satisfied; $tol = $s.Tolerated; $fru = $s.N - $sat - $tol
        $ap = $s.Apdex
        if ($s.Apdex -lt 0.85) { $ap = Cv $s.Apdex 'w' }
        $rows.Add(@($s.Label, $s.N, $sat, $tol, $fru, ($sat / [double]$s.N), $ap, (Get-ApdexRating $s.Apdex)))
    }
    $tb = Write-Table $sh $r 2 @((Col ($U + '（ラベル）') '' '' 2 $true), (Col '件数' 'int'), (Col '満足' 'int'), (Col '許容' 'int'), (Col '不満' 'int'), (Col '満足の割合' 'pct'), (Col 'Apdex' 'd3'), (Col '評価' '' 'c')) $rows
    $r = $tb.NextRow
    [void](Note $sh ($r - 1) 'Apdex は、利用者の満足度を 0～1 で表す指標です（1 に近いほど良い）。（満足の件数 + 許容の件数 ÷ 2）÷ 件数 で求めます。評価は、0.94 以上が「非常に良い」、0.85 以上が「良い」、0.70 以上が「普通」、0.50 以上が「悪い」、0.50 未満が「許容できない」です。' $last)
}

# ============================================================================= レポート: エラー分析
function Build-Errors($book, $Rep) {
    $U = [string]$Rep.Unit
    # error_detail.xml には、失敗した画面操作（Transaction Controller）の行も記録される。リクエストと応答の内容を持たない行のため、詳細の表から除く
    if ($Rep.ErrDetails -and $Rep.DAll) {
        $keep = [System.Collections.Generic.List[object]]::new()
        foreach ($it in $Rep.ErrDetails.Items) {
            $lix = $Rep.DAll.FindLabel($it.Label)
            if ($lix -ge 0 -and $Rep.DAll.Labels[$lix].Tx) { continue }
            $keep.Add($it)
        }
        $Rep = $Rep.Clone()
        $Rep.ErrDetails = @{ Source = $Rep.ErrDetails.Source; Items = $keep }
    }
    $sh = New-Sheet $book 'エラー分析'
    $A = $Rep.A; $D = $Rep.D; $T = $A.Total
    $present = [System.Collections.Generic.List[string]]::new()
    $byClass = $null
    if (-not $A.Empty -and $T.Err -gt 0) {
        $byClass = $D.ErrorsByClass()
        foreach ($cls in $script:ErrClasses.Keys) { foreach ($counts in $byClass.Values) { if ($counts.ContainsKey($cls)) { $present.Add($cls); break } } }
    }
    $last = [Math]::Max(18, 8 + $present.Count)
    # 説明文は、このシートに出力する内容に合わせる（エラーがない場合は、種類別の表・エラーの例・問題点の参照先を案内しない）
    $desc = '失敗した' + $U + '（エラー）を、種類・' + $U + '・応答コード別に集計し、エラーの例を示します。対応のしかたは、サマリーの「問題点・リスクと推奨対応」と、説明書の「よくある問題と対策」を参照してください。'
    if ($A.Empty) { $desc = '失敗した' + $U + '（エラー）を分析するシートです。' }
    elseif ($T.Err -eq 0) { $desc = '失敗した' + $U + '（エラー）の有無と、応答コード（HTTP ステータス）の内訳です。' }
    $r = Sheet-Header $sh 'エラー分析' $Rep.TitleLine $desc $last
    for ($c = 2; $c -le $last; $c++) { SetW $sh $c 9 }
    if ($A.Empty) { [void](Note $sh $r ($U + 'の記録がないため、データはありません。') $last); Add-Toc $sh ($U + 'の記録がないため、データはありません'); return }
    if ($T.Err -eq 0) {
        $r = Note $sh $r ('エラーはありません（' + $U + ' ' + (N0 $T.N) + ' 件がすべて成功）。') $last 'n.nvb'
        $r++
        Add-Toc $sh 'エラーの有無（0 件）'
    } else {
        $r = Note $sh $r ($U + ' ' + (N0 $T.N) + ' 件のうち ' + (N0 $T.Err) + ' 件が失敗しました（エラー率 ' + (Pc $T.ErrRate) + '）。エラーは ' + $D.Errors.Count + ' 種類です。') $last 'n.wb'
        $r++
        Add-Toc $sh ('エラーの種類別・' + $U + '別の件数')
        # ---- 種類別
        $maxKinds = 100
        $top = if ($D.Errors.Count -gt $maxKinds) { '・上位 ' + $maxKinds + ' 種類' } else { '' }
        $r = H2 $sh $r ('エラーの種類別（件数の多い順' + $top + '）') $last 'エラーの種類別（件数の多い順）'
        $groups = $D.ErrorsByCount()
        $rows = [System.Collections.Generic.List[object]]::new()
        $no = 1
        foreach ($g in ($groups | Select-Object -First $maxKinds)) {
            $by = [System.Collections.Generic.List[string]]::new()
            foreach ($kv in $g.TopLabels(3)) { $by.Add($D.Labels[$kv.Key].Name + '（' + (N0 $kv.Value) + '）') }
            if ($g.ByLabel.Count -gt 3) { $by.Add('ほか ' + ($g.ByLabel.Count - 3) + ' 種類の' + $U) }
            $cm = $g.Code
            if ($g.Msg -and $g.Msg -ne $g.Code) { $cm = ($g.Code + ' ' + $g.Msg).Trim() }
            $rows.Add(@($no, $script:ErrClasses[$g.Cls], $cm, $g.Fm, (Cv $g.Count 'w'), ($g.Count / [double]$T.Err), ($by -join "`n"), (FromEpoch $g.First), (FromEpoch $g.Last)))
            $no++
        }
        $tb = Write-Table $sh $r 2 @((Col 'No' 'int' 'c'), (Col '分類' '' '' 2 $true), (Col '応答コード・メッセージ' '' '' 2 $true), (Col '検証メッセージ・詳細' '' '' 4 $true), (Col '件数' 'int'),
            (Col 'エラー中の割合' 'pct'), (Col ('発生した' + $U + '（件数）') '' '' 2 $true '発生したリクエスト（件数）'), (Col '最初の発生' 'dt' 'c' 2), (Col '最後の発生' 'dt' 'c' 2)) $rows
        $r = $tb.NextRow
        # ---- ラベル別・分類別
        $r = H2 $sh $r ($U + '別のエラー件数（分類別）') $last 'リクエスト別のエラー件数（分類別）'
        $cols = [System.Collections.Generic.List[object]]::new()
        $cols.Add((Col ($U + '（ラベル）') '' '' 4 $true)); $cols.Add((Col '件数' 'int')); $cols.Add((Col 'エラー' 'int')); $cols.Add((Col 'エラー率' 'pct'))
        foreach ($cls in $present) { $cols.Add((Col $script:ErrClasses[$cls] 'int' '' 1 $true '分類ごとの列')) }
        $rows = [System.Collections.Generic.List[object]]::new()
        foreach ($s in $A.ByName) {
            if ($s.Err -le 0) { continue }
            $vals = [System.Collections.Generic.List[object]]::new()
            $vals.Add($s.Label); $vals.Add($s.N); $vals.Add((Cv $s.Err 'w')); $vals.Add((Cv $s.ErrRate 'w'))
            foreach ($cls in $present) {
                $c = 0L
                if ($byClass[$s.Ix].TryGetValue($cls, [ref]$c)) { $vals.Add($c) } else { $vals.Add($null) }
            }
            $rows.Add($vals.ToArray())
        }
        $tb = Write-Table $sh $r 2 $cols $rows
        $r = $tb.NextRow
    }
    # ---- 応答コードの内訳
    $r = H2 $sh $r ('応答コード（HTTP ステータス）の内訳（' + $U + '別）') $last
    Add-Toc $sh '応答コードの内訳'
    $codes = $D.TopCodes(10)
    $cols = [System.Collections.Generic.List[object]]::new()
    $cols.Add((Col ($U + '（ラベル）') '' '' 4 $true))
    foreach ($cd in $codes) {
        $nm = $cd
        if ($nm.Length -gt 40) { $nm = $nm.Substring(0, 40) + '…' }
        if (-not $nm) { $nm = '（なし）' }
        $cols.Add((Col $nm 'int' '' 1 $true '応答コードごとの列'))
    }
    $cols.Add((Col 'その他' 'int')); $cols.Add((Col '件数' 'int'))
    $rows = [System.Collections.Generic.List[object]]::new()
    foreach ($s in $A.ByName) {
        $vals = [System.Collections.Generic.List[object]]::new()
        $vals.Add($s.Label)
        $other = $s.N
        foreach ($cd in $codes) {
            $x = 0L
            if ($s.Info.Codes.TryGetValue($cd, [ref]$x)) {
                $other -= $x
                if ($cd -notmatch '^[23][0-9][0-9]$') { $vals.Add((Cv $x 'w')) } else { $vals.Add($x) }
            } else { $vals.Add($null) }
        }
        if ($other -gt 0) { $vals.Add($other) } else { $vals.Add($null) }
        $vals.Add($s.N)
        $rows.Add($vals.ToArray())
    }
    $tb = Write-Table $sh $r 2 $cols $rows
    $r = $tb.NextRow
    if ($T.Err -eq 0) { return }
    $sourceLabel = if ($D.UsedResultLog) { '結果ログ' } else { 'JTL' }
    $r = H2 $sh $r ('エラーの例（' + $sourceLabel + '・開始時刻順に ' + [Math]::Min(100, $D.ErrorSamples.Count) + ' 件）') $last 'エラーの例'
    Add-Toc $sh 'エラーの例'
    $rows = [System.Collections.Generic.List[object]]::new()
    foreach ($e in $D.FirstErrorSamples(100)) {
        $msg = $e.Msg
        if ($e.Fm) { $msg = ($e.Msg + "`n" + $e.Fm).Trim() }
        $rows.Add(@((FromEpoch $e.Ts), $D.Labels[$e.Li].Name, $script:ErrClasses[$e.Cls], $e.Code, $msg, $e.El, $e.Url))
    }
    $tb = Write-Table $sh $r 2 @((Col '発生日時' 'dt' 'c' 2), (Col ($U + '（ラベル）') '' '' 3 $true), (Col '分類' '' '' 2 $true), (Col '応答コード' '' 'c' 1 $true),
        (Col '応答メッセージ・検証メッセージ' '' '' 5 $true), (Col '応答時間(ms)' 'int'), (Col 'URL' '' '' 3 $true)) $rows
    $r = $tb.NextRow
    # ---- エラーの詳細（error_detail.xml / scrn_result.log）
    $det = $Rep.ErrDetails
    if ($det -and $det.Items.Count -gt 0) {
        $r = H2 $sh $r ('エラーの詳細（' + $det.Source + '・記録順に ' + $det.Items.Count + ' 件。リクエストと応答の内容）') $last 'エラーの詳細（リクエストと応答の内容）'
        Add-Toc $sh 'エラーの詳細（リクエストと応答の内容）'
        $rows = [System.Collections.Generic.List[object]]::new()
        foreach ($e in $det.Items) {
            $req = (($e.Method + ' ' + $e.Url).Trim())
            if ($e.Request) { $req = $e.Request }
            $body = $e.Query
            if (-not $body) { $body = $e.Sampler }
            $tsVal = if ($e.Ts -ge 0) { FromEpoch $e.Ts } else { '-' }
            $rows.Add(@($tsVal, $e.Label, $e.Code, $req, $body, $e.Response, $e.Assertions))
        }
        $tb = Write-Table $sh $r 2 @((Col '発生日時' 'dt' 'c' 2), (Col ($U + '（ラベル）') '' '' 2 $true), (Col '応答コード' '' 'c'), (Col 'リクエスト' '' '' 3 $true), (Col '送信した内容（先頭）' '' '' 3 $true),
            (Col '応答本文（先頭）' '' '' 3 $true), (Col '検証の結果' '' '' 3 $true)) $rows
        $r = $tb.NextRow
        [void](Note $sh ($r - 1) ('本文は先頭の部分だけを表示しています。全体は ' + $det.Source + ' で確認してください（本文を記録するかどうかと、その長さは、記録時の設定によって異なります）。') $last)
    }
}

# ============================================================================= レポート: ログ分析
function Build-LogSheet($book, $Rep) {
    $sh = New-Sheet $book 'ログ分析'
    $log = $Rep.Log
    $last = 18
    # 説明文・目次には、このログから実際に抜き出した内容だけを挙げる（summariser は、ログにある場合だけ）
    $hasSumm = [bool]($log -and $log.Summ.Count -gt 0)
    $desc = 'JMeter の実行ログ（jmeter.log）を分析するシートです。'
    if ($log) {
        $desc = 'JMeter の実行ログから、実行環境、ログレベル別の件数、警告とエラー' + $(if ($hasSumm) { '、定期集計（summariser）' } else { '' }) + 'を抜き出したものです。' +
            '警告とエラーは、数字だけが違うメッセージを同じ種類としてまとめ、件数・最初と最後の時刻・意味と影響を示します。'
    }
    $r = Sheet-Header $sh 'JMeter ログの分析（jmeter.log）' $Rep.TitleLine $desc $last
    for ($c = 2; $c -le $last; $c++) { SetW $sh $c 9 }
    if (-not $log) { [void](Note $sh $r 'jmeter.log が見つからないため、ログの分析は行っていません。' $last); Add-Toc $sh 'jmeter.log がないため、分析していません'; return }
    Add-Toc $sh '実行環境、ログレベル別の件数、WARN / ERROR の内容と影響'
    $r = H2 $sh $r '実行環境' $last
    $mem = ''
    if ($log.MaxMem) {
        $mem = (N0 ($log.MaxMem / 1048576)) + ' MB'
    }
    $period = ''
    if ($log.First) { $period = $log.First.ToString('yyyy/MM/dd HH:mm:ss', $script:Inv) + ' ～ ' + $log.Last.ToString('yyyy/MM/dd HH:mm:ss', $script:Inv) }
    $st = ''
    if ($log.Started) { $st = $log.Started.ToString('yyyy/MM/dd HH:mm:ss', $script:Inv) }
    $en = ''
    if ($log.EndOfTest) { $en = $log.EndOfTest.ToString('yyyy/MM/dd HH:mm:ss', $script:Inv) }
    foreach ($it in @(@('ログのファイル', $log.Path), @('JMeter のバージョン', $log.Version), @('Java のバージョン', $log.Java), @('OS', $log.Os), @('実行ホスト', $log.Host),
            @('CPU 数（Available Processors）', $log.Cpu), @('最大ヒープ（Max memory）', $mem), @('ログの文字コード（file.encoding）', $log.Encoding), @('JMX（Loading file）', $log.Jmx),
            @('ログの期間', $period), @('全スレッドグループの起動', $st), @('テスト終了の通知', $en))) {
        KV $sh $r 2 5 6 $last $it[0] ([string]$it[1])
        $r++
    }
    $r++
    $r = H2 $sh $r 'ログレベル別の件数' $last
    $desc = @{ 'FATAL' = '致命的なエラーです。試験の継続や結果に重大な影響があるため、必ず内容を確認してください。'; 'ERROR' = 'エラーです。結果に影響している可能性があるため、下の表で内容を確認してください。'; 'WARN' = '警告です。結果に影響しないものも多いため、下の表の「説明・影響」で見分けてください。'
        'INFO' = '通常の情報です（スレッドの起動・終了、summariser など）。'; 'DEBUG' = 'デバッグ用の詳細です（通常は出力されません）。' }
    $lvList = [System.Collections.Generic.List[string]]::new()
    if ($log.Levels.Contains('FATAL') -and [int]$log.Levels['FATAL'] -gt 0) { $lvList.Add('FATAL') }
    foreach ($lv0 in @('ERROR', 'WARN', 'INFO', 'DEBUG')) { $lvList.Add($lv0) }
    $rows = [System.Collections.Generic.List[object]]::new()
    foreach ($lv in $lvList) {
        $n = 0
        if ($log.Levels.Contains($lv)) { $n = [int]$log.Levels[$lv] }
        $nv = $n
        if (($lv -eq 'FATAL' -or $lv -eq 'ERROR') -and $n -gt 0) { $nv = Cv $n 'wb' }
        $rows.Add(@($lv, $nv, $desc[$lv]))
    }
    $tb = Write-Table $sh $r 2 @((Col 'レベル' '' 'c' 2), (Col '件数' 'int' '' 2), (Col '説明' '' '' 13 $true)) $rows
    $r = $tb.NextRow
    $maxKinds = 200
    $top = if ($log.Groups.Count -gt $maxKinds) { '・先頭の ' + $maxKinds + ' 種類' } else { '' }
    $r = H2 $sh $r ('WARN / ERROR のメッセージ（種類別・件数の多い順' + $top + '）') $last 'WARN / ERROR のメッセージ'
    $rows = [System.Collections.Generic.List[object]]::new()
    $no = 1
    foreach ($g in ($log.Groups | Select-Object -First $maxKinds)) {
        $msg = $g.Msg
        if ($g.Detail) { $msg += "`n" + $g.Detail }
        $sev = JudgeCv $g.Sev
        if ($g.Sev -eq '情報') { $sev = Cv $g.Sev '' }
        $rows.Add(@($no, $g.Level, $sev, $g.Logger, $msg, $g.Count, $g.First, $g.Last, $g.Advice))
        $no++
    }
    $tb = Write-Table $sh $r 2 @((Col 'No' 'int' 'c'), (Col 'レベル' '' 'c'), (Col '重要度' '' 'c'), (Col 'ロガー' '' '' 2 $true), (Col 'メッセージ（例）' '' '' 5 $true), (Col '件数' 'int'),
        (Col '最初' 'tm' 'c'), (Col '最後' 'tm' 'c'), (Col '説明・影響' '' '' 4 $true)) $rows
    $r = $tb.NextRow
    if ($hasSumm) {
        $r = H2 $sh $r 'summariser（JMeter が一定間隔で出力する集計）' $last
        Add-Toc $sh 'summariser（定期集計）'
        $rows = [System.Collections.Generic.List[object]]::new()
        foreach ($x in $log.Summ) {
            $er = $x.Err
            if ($x.Err -gt 0) { $er = Cv $x.Err 'w' }
            $rows.Add(@($x.Time, $x.N, $x.Sec, $x.Tps, $x.Avg, $x.Min, $x.Max, $er, ($x.ErrPct / 100.0), $x.Active, $x.Started, $x.Finished))
        }
        if ($log.SummTotal) {
            $x = $log.SummTotal
            $rows.Add(@{ Style = 'tot'; Values = @('合計', $x.N, $x.Sec, $x.Tps, $x.Avg, $x.Min, $x.Max, $x.Err, ($x.ErrPct / 100.0), $null, $null, $null) })
        }
        $tb = Write-Table $sh $r 2 @((Col '時刻' 'tm' 'c'), (Col '件数' 'int'), (Col '区間(秒)' 'int'), (Col '件/秒' 'd1'), (Col '平均(ms)' 'int'), (Col '最小(ms)' 'int'), (Col '最大(ms)' 'int'),
            (Col 'エラー' 'int'), (Col 'エラー率' 'pct'), (Col '動作中' 'int'), (Col '開始済み' 'int'), (Col '終了済み' 'int')) $rows
        $r = $tb.NextRow
        [void](Note $sh ($r - 1) ('JTL とは別に、JMeter が区間ごとに数えた参考値です（応答時間は整数に丸められています）。動作中はその時点で動いていたスレッド数、開始済み・終了済みは、起動・終了したスレッドの累計です。' +
                'summariser は時刻の区切り（summariser.interval の秒ごと。既定の 30 秒なら、毎分 0 秒と 30 秒）で出力します。そのため、毎分同じ秒に起きる短い遅れがあると、1 行おきに平均(ms)・最大(ms) が大きくなります（summariser が遅れの原因ではありません。1 秒単位の分析は周期・スパイク分析シートにあります）。') $last)
        $r++
    }
    if ($log.TestEnd) { $r = H2 $sh $r 'テスト終了のログ（JMX の「テスト終了処理」）' $last; [void](Note $sh $r $log.TestEnd $last 'n'); Add-Toc $sh 'テスト終了のログ'; Add-Item $sh '文章' 'テスト終了のログの行' '' $r 2 }
}


# ============================================================================= レポート: 試験情報
function Build-InfoSheet($book, $Rep) {
    $U = [string]$Rep.Unit
    $sh = New-Sheet $book '試験情報'
    $last = 17
    # 見出し・説明文・目次には、この結果フォルダにあって実際に出力する内容だけを挙げる
    # （実行情報は run_info.txt がある場合、実行時のプロパティは jmeter.log がある場合だけ）
    $ri = $Rep.RunInfo
    $hasRun = [bool]($ri -and $ri.Count -gt 0)
    $hasProps = [bool]($Rep.Log -and $Rep.Log.Props.Count -gt 0)
    $hasPropFiles = [bool]($Rep.Log -and $Rep.Log.PropFiles.Count -gt 0)
    $title = '試験情報（'
    $tparts = [System.Collections.Generic.List[string]]::new()
    if ($hasRun) { $tparts.Add('実行情報') }
    $tparts.Add('入力ファイル'); $tparts.Add('データの照合'); $tparts.Add('判定基準')
    if ($hasProps -or $hasPropFiles) { $tparts.Add('実行時のプロパティ') }
    $title += ($tparts -join '・') + '）'
    $parts = [System.Collections.Generic.List[string]]::new()
    if ($hasRun) { $parts.Add('実行情報（テスト開始処理・終了処理が記録した run_info.txt）') }
    $parts.Add('入力ファイル'); $parts.Add('ファイル間の件数の照合結果'); $parts.Add('このレポートの判定基準')
    if ($hasProps) { $parts.Add('実行時のプロパティ') } elseif ($hasPropFiles) { $parts.Add('読み込んだプロパティファイル') }
    $r = Sheet-Header $sh $title $Rep.TitleLine (($parts -join '、') + 'をまとめています。') $last
    for ($c = 2; $c -le $last; $c++) { SetW $sh $c 9.5 }
    if ($hasRun) {
        $r = H2 $sh $r '実行情報（開始したときの設定と、終了したときの件数。run_info.txt）' $last '実行情報'
        Add-Toc $sh '実行情報（実行方法・スレッド数・ログイン方式・接続先・終了時の件数など）'
        $items = @(
            @('mode', '実行方法', { param($v) if ($v -eq 'GUI') { 'GUI（JMeter の画面の開始ボタンで実行）' } elseif ($v -eq 'CLI') { 'CLI（jmeter -n で実行）' } else { $v } }),
            @('jmx', 'JMX', $null), @('jmx_dir', 'JMX のフォルダ', $null), @('run_id', 'RUN ID', $null),
            @('start', '開始', $null), @('end', '終了（テスト終了処理）', $null), @('elapsed_sec', '経過時間（秒）', $null),
            @('threads', 'スレッド数（THREADS）', $null), @('ramp_up', 'ランプアップ（RAMP_UP・秒）', $null),
            @('loops', 'ループ回数（LOOPS）', { param($v) if ($v -eq '-1') { '-1（無限。停止ボタンで停止）' } else { $v } }),
            @('duration', '実行時間（DURATION・秒）', { param($v) if (-not $v) { '（指定なし）' } else { $v } }),
            @('think_time_rate', '思考時間の倍率（THINK_TIME_RATE・%）', $null),
            @('login_mode', 'ログイン方式', { param($v) if ($v -eq 'each') { 'each（毎回ログイン）' } elseif ($v -eq 'once') { 'once（初回のみログイン）' } elseif ($v -eq 'none') { 'none（ログインの画面なし）' } else { $v } }),
            @('hosts', '接続先', $null),
            @('tx_total', '画面操作の件数（失敗）', $null), @('req_total', 'リクエストの件数（失敗）', $null),
            @('session_expired', 'セッション切れの検出', $null), @('login_ok', 'ログイン成功', $null), @('login_ng', 'ログイン失敗', $null),
            @('jmeter_version', 'JMeter', $null), @('java_version', 'Java', $null), @('os', 'OS', $null), @('client_host', '実行ホスト', $null))
        $rows = [System.Collections.Generic.List[object]]::new()
        foreach ($it in $items) {
            if (-not $ri.Contains($it[0])) { continue }
            $v = [string]$ri[$it[0]]
            if ($it[2]) { $v = [string](& $it[2] $v) }
            if ($it[0] -eq 'tx_total' -or $it[0] -eq 'req_total') {
                $ngKey = $it[0].Replace('_total', '_ng')
                if ($Rep.Uncounted) { $v = '－（結果ログの出力が無効のため、数えていません）' } elseif ($ri.Contains($ngKey)) { $v += '（' + [string]$ri[$ngKey] + '）' }
            }
            $warn = ($it[0] -eq 'login_ng' -or $it[0] -eq 'session_expired') -and $v -ne '0'
            if ($warn) { $v = Cv $v 'w' }
            $rows.Add(@($it[1], $v))
        }
        $tb = Write-Table $sh $r 2 @((Col '項目' '' '' 4 $true), (Col '値' '' '' 12 $true)) $rows
        $r = $tb.NextRow
        if (-not $ri.Contains('end')) { $r = Note $sh ($r - 1) ('終了の記録がありません。テスト終了処理の前に、JMeter が終了した（または強制終了された）可能性があります。このレポートの件数は、' + $Rep.D.Source + ' から集計しています。') $last 'note.w'; $r++ }
    }
    $r = H2 $sh $r '入力ファイル' $last
    Add-Toc $sh '入力ファイル'; Add-Toc $sh 'データの照合'; Add-Toc $sh 'このレポートの判定基準'
    $rows = [System.Collections.Generic.List[object]]::new()
    foreach ($f in $Rep.Inp.Files) {
        $use = $f.Use
        if ($use -notlike '使用*' -and $use -notlike '参考*') { $use = Cv $use '' }
        $rows.Add(@($f.Kind, $f.Name, ($f.Size / 1024.0), $f.Time, $use, $f.Rows))
    }
    $tb = Write-Table $sh $r 2 @((Col '種類' '' '' 3 $true), (Col 'ファイル' '' '' 4 $true), (Col 'サイズ(KB)' 'd1'), (Col '更新日時' 'dt' 'c' 2), (Col '使い方' '' '' 4 $true), (Col '件数・行数' '' 'r' 2)) $rows
    $r = $tb.NextRow
    $r = Note $sh ($r - 1) ('結果フォルダ: ' + $Rep.Inp.Dir) $last
    $r++
    $r = H2 $sh $r 'データの照合（総件数と失敗件数）' $last
    $sourceLabel = if ($Rep.D.UsedResultLog) { '結果ログ' } else { 'JTL' }
    $rows = [System.Collections.Generic.List[object]]::new()
    foreach ($c in $Rep.Checks) { $rows.Add(@($c.Item, $c.A, $c.B, (JudgeCv $c.Result), $c.Note)) }
    if ($rows.Count -eq 0) {
        $rows.Add(@('照合できるファイルがありません', '-', '-', '－', '結果ログ（scrn_result.log）・実行情報（run_info.txt）・HTML レポートの statistics.json のどれかがあると、件数を照合します。'))
    }
    $tb = Write-Table $sh $r 2 @((Col '確認項目' '' '' 4 $true), (Col $sourceLabel '' 'r' 2 $false '集計元'), (Col '比較先' '' 'r' 2), (Col '結果' '' 'c'), (Col '説明' '' '' 7 $true)) $rows
    $r = $tb.NextRow
    $r = H2 $sh $r 'このレポートの判定基準' $last
    $o = $Rep.Opt
    $rows = [System.Collections.Generic.List[object]]::new()
    $rows.Add(@('エラー率の基準', ([string]$o.ErrLimit + '% 以下（全体と、' + $U + 'の種類ごとの両方）。超えると不合格、基準内でもエラーがあれば警告です。'), '-ErrorRateLimit（既定 1.0）'))
    $rows.Add(@('判定に使うパーセンタイル', ('第 ' + $o.Pct + ' パーセンタイル（' + $o.Pct + '%tile）'), '-Percentile（50 / 90 / 95 / 99。既定 90）'))
    $rows.Add(@('応答時間の基準', ((Format-Limit $o.RtLimit) + ' ms 以下（' + $U + 'の種類ごと）。超えると不合格、基準の 80% を超えると注意です。'), '-ResponseTimeLimit（ms。既定 3000）'))
    $rows.Add(@('Apdex のしきい値', ('満足 ' + (Format-Limit $Rep.D.ApdexT) + ' ms 以下・許容 ' + (Format-Limit $Rep.D.ApdexF) + ' ms 以下（' + $Rep.ApdexSource + '）'), '-ApdexSatisfied / -ApdexTolerated（ms）'))
    $sec = [string]$Rep.A.BucketSec + ' 秒'
    if ($Rep.A.Empty) { $sec = '－' }
    elseif ($o.Interval -le 0) { $sec += '（自動）' }
    elseif ($o.Interval -eq $Rep.A.BucketSec) { $sec += '（指定）' }
    else { $sec += '（指定の ' + $o.Interval + ' 秒では区間の数が多すぎるため、広げています）' }
    $rows.Add(@('時系列の集計の間隔', $sec, '-Interval（秒。既定 0 = 自動）'))
    $rows.Add(@('応答時間の安定性', '定常状態（スレッド数が最大の 90% 以上の時間）の最初の 1/3 と最後の 1/3 を比べ、平均応答時間が 20% 以上、かつ 30 ms 以上増加していれば警告です。', '（固定）'))
    $rows.Add(@('ばらつき・突出', ('30 件以上の' + $U + 'が対象で、当てはまれば注意です。ばらつき: 第 99 パーセンタイルが 500 ms 以上、かつ中央値の 5 倍以上。突出: ばらつきには当たらないが、最大が 3,000 ms 以上、かつ第 90 パーセンタイルの 10 倍以上。'), '（固定）'))
    $slowRule = '応答時間が、同じリクエストの中央値の 2 倍以上、かつ中央値より 200 ms 以上長いもの（自動）'
    if ([int]$o.SlowMs -gt 0) { $slowRule = '応答時間が ' + (N0 $o.SlowMs) + ' ms 以上のもの（指定）' }
    $rows.Add(@('遅いリクエスト（周期・スパイク分析）', $slowRule, '-SlowThreshold（ms。既定 0 = 自動）'))
    $rows.Add(@('スパイク（周期・スパイク分析）', '遅いリクエストが 1 秒間に 3 件以上、かつその秒に開始したリクエストの 10% 以上あり、偶然では起きにくい件数（λ + 4√λ + 1 件以上。λ は、スパイク以外の時間の遅いリクエストの割合 × その秒の件数）に達した時間。間が 1 秒までの空きなら、1 回のスパイクとして数えます。3 回以上あれば注意です。', '（固定）'))
    $rows.Add(@('パーセンタイルの求め方', '全件を短い順に並べ、位置 = p ×（件数 + 1）÷ 100 の前後の値から直線補間で求めます（JMeter の HTML レポートと同じ方法）。', '（固定）'))
    $tb = Write-Table $sh $r 2 @((Col '項目' '' '' 4 $true), (Col '値' '' '' 8 $true), (Col '変更方法' '' '' 4 $true)) $rows
    $r = $tb.NextRow
    if ($hasProps) {
        $r = H2 $sh $r '実行時のプロパティ（jmeter の -J で指定した値）' $last
        Add-Toc $sh '実行時のプロパティ'
        $rows = [System.Collections.Generic.List[object]]::new()
        foreach ($k in $Rep.Log.Props.Keys) { $rows.Add(@($k, [string]$Rep.Log.Props[$k])) }
        $tb = Write-Table $sh $r 2 @((Col '名前' '' '' 4 $true), (Col '値' '' '' 12 $true)) $rows
        $r = $tb.NextRow
    }
    if ($hasPropFiles) {
        $r = H2 $sh $r '読み込んだプロパティファイル（jmeter の -q で指定したファイル）' $last
        Add-Toc $sh '読み込んだプロパティファイル'
        Add-Item $sh '文章' 'プロパティファイルのパス' '' $r 2
        foreach ($p in $Rep.Log.PropFiles) { SetM $sh $r 2 $r $last $p 'td.wrap'; $r++ }
        $r++
    }
}

# ============================================================================= レポートの作成（メイン）
function Test-XmlFile([string]$path) {
    $sr = [System.IO.StreamReader]::new($path)
    try {
        do { $h0 = $sr.ReadLine() } while ($null -ne $h0 -and $h0.Trim().Length -eq 0)
    } finally { $sr.Dispose() }
    return [bool]($h0 -and $h0.TrimStart([char]0xFEFF).TrimStart().StartsWith('<'))
}
# プロパティファイル（名前=値）を読む（# ! で始まる行は読み飛ばす）
function Read-PropFile([string]$path) {
    $h = @{}
    try {
        foreach ($line in (Read-AllText $path).Split([char]10)) {
            $t2 = $line.Trim()
            if ($t2.Length -eq 0 -or $t2.StartsWith('#') -or $t2.StartsWith('!')) { continue }
            $p = $t2.IndexOf('=')
            if ($p -gt 0) { $h[$t2.Substring(0, $p).Trim()] = $t2.Substring($p + 1).Trim() }
        }
    } catch { }
    return $h
}
# レポート作成の本体: 入力の判別 → 読み込み → 画面操作 / リクエスト / サブリクエストへの分割 → 分析 → 各シートの作成 → xlsx（と Base64）の出力
function Invoke-Report([string]$TargetInput = $InputPath, [string]$TargetOut = $OutFile) {
    $sw = [System.Diagnostics.Stopwatch]::StartNew()
    $inp = Find-Inputs $TargetInput
    $readWarnings = [ordered]@{}
    Write-Info ('結果フォルダ: ' + $inp.Dir)
    # ---- jmeter.log（Apdex のしきい値などを先に読む）
    $log = $null
    if ($inp.Log) {
        try { $log = Read-JMeterLog $inp.Log; Write-Info ('JMeter ログ: ' + [System.IO.Path]::GetFileName($inp.Log) + '（' + (N0 $log.Lines) + ' 行）') }
        catch { $readWarnings['jmeter.log'] = 'ファイルを読み込めなかったため、その内容を反映していません。'; Write-Warn ('jmeter.log を読み込めません: ' + $_.Exception.Message) }
    }
    $props = @{}
    if ($log) {
        foreach ($pf in $log.PropFiles) {
            $cands = @($pf, (Join-Path $inp.Dir ([System.IO.Path]::GetFileName($pf.Replace('/', '\')))))
            foreach ($cf in $cands) { if (Test-Path -LiteralPath $cf -PathType Leaf) { $h = Read-PropFile $cf; foreach ($k in $h.Keys) { $props[$k] = $h[$k] }; break } }
        }
        foreach ($k in $log.Props.Keys) { $props[[string]$k] = [string]$log.Props[$k] }
    }
    # ---- 実行情報（run_info.txt。jmeter_scrn_tool の JMX のテスト開始処理・終了処理が出力）
    $runInfo = $null
    if ($inp.RunInfo) {
        try { $runInfo = Read-RunInfo $inp.RunInfo; Write-Info ('実行情報: run_info.txt（' + (Get-HashValue $runInfo 'mode' '-') + ' で実行）') }
        catch { $readWarnings['run_info.txt'] = 'ファイルを読み込めなかったため、その内容を反映していません。'; Write-Warn ('run_info.txt を読み込めません: ' + $_.Exception.Message) }
    }
    # ---- JTL（無い場合は結果ログ）
    $D = [ScrnArr+SampleSet]::new()
    $apiLog = $null
    $errXml = $null
    $t1 = [System.Diagnostics.Stopwatch]::StartNew()
    if ($inp.Jtl) {
        $D.Source = [System.IO.Path]::GetFileName($inp.Jtl)
        Write-Info ('JTL を読み込みます: ' + $inp.Jtl + '（' + (N1 ((Get-Item -LiteralPath $inp.Jtl).Length / 1048576)) + ' MB）')
        if (Test-XmlFile $inp.Jtl) { [void](Read-SampleXml $inp.Jtl $D 0) } else { Read-JtlCsv $inp.Jtl $D }
    } elseif ($inp.ApiLog) {
        Write-Warn 'JTL が見つからないため、結果ログ（scrn_result.log）から集計します（Latency・Connect・スレッド数・埋め込みリソースはありません）。'
        $D.Source = 'scrn_result.log'
        $apiLog = Read-ScrnResultLog $inp.ApiLog $D 50
    } else {
        throw (New-ToolError ('JTL（*.jtl）が見つかりません: ' + $inp.Dir + '（jmeter_scrn_tool の JMX を GUI で実行した結果フォルダ results\JMX名_日時\、または JTL ファイルを -i で指定してください）'))
    }
    foreach ($f in $inp.Files) { if ($f.Path -eq $inp.Jtl) { $f.Rows = (N0 $D.N) + ' 件' } }
    if ($D.Bad -gt 0) { Write-Warn ('読み込めない行が ' + $D.Bad + ' 行ありました（集計から除外）') }
    # ---- 画面操作 / リクエスト / サブリクエストに分ける
    $D.Complete()
    $DTx, $DReq, $DSub = $D.Split()
    $D.ReleaseRows()
    $screen = ($DTx.N -gt 0)
    $DMain = $DReq
    $apSrc = Set-ApdexThresholds $DReq $props $false
    $DSub.ApdexT = $DReq.ApdexT; $DSub.ApdexF = $DReq.ApdexF
    if ($screen) {
        $DMain = $DTx
        $apSrc = Set-ApdexThresholds $DTx $props $true
    }
    Write-Info ([string]::Format($script:Inv, '集計対象: 画面操作 {0:N0} 件（{1} 種類）・リクエスト {2:N0} 件（{3} 種類）・サブリクエスト {4:N0} 件（読み込み {5:N1} 秒）',
            $DTx.N, $DTx.Labels.Count, $DReq.N, $DReq.Labels.Count, $DSub.N, $t1.Elapsed.TotalSeconds))
    if (-not $screen -and $DReq.N -gt 0) { Write-Info '画面操作（Transaction Controller）の行がないため、リクエストを主な集計の単位にします' }
    # ---- エラーの詳細（error_detail.xml → なければ結果ログ）
    $errDetails = $null
    if ($inp.ErrXml) {
        try {
            $errXml = Read-SampleXml $inp.ErrXml $null 50
            if ($errXml.Truncated) { $readWarnings['error_detail.xml'] = 'XML を最後まで読み取れませんでした。エラー詳細には読み取れた分だけを表示します。' }
            $errDetails = @{ Source = 'error_detail.xml'; Items = $errXml.Details }
            foreach ($f in $inp.Files) { if ($f.Path -eq $inp.ErrXml) { $f.Rows = (N0 $errXml.Count) + ' 件' } }
        } catch { $readWarnings['error_detail.xml'] = 'ファイルを読み込めなかったため、その内容を反映していません。'; Write-Warn ('error_detail.xml を読み込めません: ' + $_.Exception.Message) }
    }
    if ($inp.ApiLog -and -not $apiLog) {
        try { $apiLog = Read-ScrnResultLog $inp.ApiLog $null 50 } catch { $readWarnings['scrn_result.log'] = 'ファイルを読み込めなかったため、その内容を反映していません。'; Write-Warn ('scrn_result.log を読み込めません: ' + $_.Exception.Message) }
    }
    if ($apiLog) {
        if (-not $D.UsedResultLog -and $apiLog.BadLines -gt 0) {
            $readWarnings['scrn_result.log'] = '読み込めない行が ' + (N0 $apiLog.BadLines) + ' 行あり、件数の照合から除外しました。'
        }
        foreach ($f in $inp.Files) {
            if ($f.Path -eq $inp.ApiLog) { $f.Rows = (N0 ($apiLog.Total + $apiLog.TxTotal)) + ' 件（画面操作 ' + (N0 $apiLog.TxTotal) + ' 件、リクエスト ' + (N0 $apiLog.Total) + ' 件）' }
        }
        if ((-not $errDetails -or $errDetails.Items.Count -eq 0) -and $apiLog.Details.Count -gt 0) { $errDetails = @{ Source = 'scrn_result.log'; Items = $apiLog.Details } }
    }
    $stats = $null
    if ($inp.Stats) { try { $stats = Read-Statistics $inp.Stats } catch { $readWarnings['statistics.json'] = 'ファイルを読み込めなかったため、その内容を反映していません。'; Write-Warn ('statistics.json を読み込めません: ' + $_.Exception.Message) } }
    return (Complete-ReportBook @{
        Inp = $inp; D = $DMain; DAll = $D; DReq = $DReq; DSub = $DSub; Screen = $screen; RunInfo = $runInfo; Log = $log; Props = $props; ApdexSource = $apSrc
        ErrDetails = $errDetails; ApiLog = $apiLog; Stats = $stats; ReadWarnings = $readWarnings
        TargetOut = $TargetOut; Stopwatch = $sw; DefaultOutDir = $inp.Dir; DefaultOutBase = ''
    })
}
function Get-SummariserInterval($props) {
    $seconds = 0
    if ([int]::TryParse([string]$props['summariser.interval'], [ref]$seconds) -and $seconds -gt 0) { return $seconds }
    return 30
}
# 辞書（Hashtable / OrderedDictionary）の値（なければ $default）
function Get-HashValue($h, [string]$key, [string]$default = '') {
    if ($null -ne $h -and $h.Contains($key)) { return [string]$h[$key] }
    return $default
}

# 「総件数 / 失敗件数」の順で、比較した値だけを左右に表示する。旧形式で片方の項目しかない場合も扱う。
function Add-CountCheck($checks, [string]$other, [string]$unit, $actual, $expected, $expectedErr, [string]$note) {
    if ($null -eq $expected -and $null -eq $expectedErr) { return }
    $left = @(); $right = @(); $fields = @()
    $result = '一致'
    foreach ($pair in @(@('総件数', $actual.N, $expected), @('失敗件数', $actual.Err, $expectedErr))) {
        if ($null -eq $pair[2]) { continue }
        $fields += $pair[0]
        $left += N0 $pair[1]
        $value = 0L
        if ([long]::TryParse([string]$pair[2], [ref]$value) -and $value -ge 0) {
            $right += N0 $value
            if ($value -ne $pair[1]) { $result = '差あり' }
        } else {
            $right += '不正な値'
            $result = '差あり'
        }
    }
    $checks.Add(@{ Item = $other + 'の' + $unit + '（' + ($fields -join ' / ') + '）'; Other = $other
        A = ($left -join ' / '); B = ($right -join ' / '); Result = $result; Note = $note })
}

# レポート分析・照合・シート作成・出力の本体
function Complete-ReportBook($ctx) {
    $sw = $ctx.Stopwatch
    $inp = $ctx.Inp; $D = $ctx.D; $log = $ctx.Log; $props = $ctx.Props; $apSrc = $ctx.ApdexSource
    $errDetails = $ctx.ErrDetails; $apiLog = $ctx.ApiLog; $stats = $ctx.Stats
    $screen = [bool]$ctx.Screen
    $runInfo = $ctx.RunInfo
    $t1 = [System.Diagnostics.Stopwatch]::StartNew()
    # ---- 分析
    # JMeter 側の設定（周期・スパイク分析で、遅延の間隔・時刻と比べる）: 接続の最大再利用時間・summariser の間隔・HTML レポートの時系列の粒度。
    # -q のプロパティファイル・-J の値。なければ JMeter 5.6.3 の既定値
    $ttl = 60000.0; $ttlSrc = 'JMeter の既定値'
    if ($props.ContainsKey('httpclient4.time_to_live')) { $pv0 = ParseD $props['httpclient4.time_to_live']; if ($null -ne $pv0) { $ttl = $pv0; $ttlSrc = 'プロパティの値' } }
    $summInt = Get-SummariserInterval $props
    $gran = 60000.0; $granSrc = 'JMeter の既定値'
    if ($props.ContainsKey('jmeter.reportgenerator.overall_granularity')) { $pv0 = ParseD $props['jmeter.reportgenerator.overall_granularity']; if ($null -ne $pv0 -and $pv0 -gt 0) { $gran = $pv0; $granSrc = 'プロパティの値' } }
    $opt = @{ Pct = $Percentile; RtLimit = $ResponseTimeLimit; ErrLimit = $ErrorRateLimit; Interval = $Interval
        SlowMs = $SlowThreshold; Ttl = $ttl; TtlSrc = $ttlSrc; SummInt = $summInt; Gran = $gran; GranSrc = $granSrc }
    # 時系列は主な集計の単位（画面操作。なければリクエスト）、周期・スパイク分析はリクエストで行う
    $A = Get-Analysis $D $opt $true (-not $screen)
    $AReq = $A
    if ($screen) { $AReq = Get-Analysis $ctx.DReq $opt $false $true }
    $ASub = $null
    if ($ctx.DSub.N -gt 0) { $ASub = Get-Analysis $ctx.DSub $opt $false $false }
    Write-Info ([string]::Format($script:Inv, '集計しました（{0:N1} 秒）', $t1.Elapsed.TotalSeconds))
    # ---- データの照合
    $checks = [System.Collections.Generic.List[object]]::new()
    $uncounted = $false
    $DAll = $ctx.DAll
    $tx = if ($screen) { $A.Total } else { [ScrnArr+Stat]::new() }
    $req = $AReq.Total
    if ($stats -and $stats.ContainsKey('Total') -and -not $D.UsedResultLog) {
        # JMeter 5.6.3 の statistics.json は画面操作を個別に掲載するが、Total には含めない。
        $htmlRows = @{ N = $req.N; Err = $req.Err }
        if ($ASub) { $htmlRows.N += $ASub.Total.N; $htmlRows.Err += $ASub.Total.Err }
        $st = $stats['Total']
        Add-CountCheck $checks 'HTML レポート（statistics.json）' 'Total' $htmlRows $st.N $st.Err 'リクエストとサブリクエストを合わせた件数です（statistics.json の Total は画面操作を含みません）。HTML レポートに抽出条件があると、差が出ます。'
    }
    if ($apiLog -and -not $D.UsedResultLog) {
        Add-CountCheck $checks '結果ログ' 'リクエスト' $req $apiLog.Total $apiLog.Ng 'scrn_result.log のリクエストの行数との比較です（サブリクエストは含みません）。'
        if ($screen -or $apiLog.TxTotal -gt 0) {
            Add-CountCheck $checks '結果ログ' '画面操作' $tx $apiLog.TxTotal $apiLog.TxNg 'scrn_result.log の画面操作の行数との比較です。'
        }
    }
    if ($runInfo) {
        # 結果ログ出力が無効な JMX も終了処理で 0 を書く。未計測をゼロ件の一致・不一致とみなさない。
        $uncounted = (-not $apiLog -and $runInfo['req_total'] -eq '0' -and $runInfo['tx_total'] -eq '0' -and $runInfo['req_ng'] -eq '0' -and $runInfo['tx_ng'] -eq '0')
        if ($uncounted) {
            $checks.Add(@{ Item = '実行情報の件数'; A = '-'; B = '-'; Result = '参考'; Other = '実行情報'
                Note = '結果ログの出力が無効のため、テスト終了処理は件数を数えていません（run_info.txt の件数はすべて 0）。' })
        } else {
            Add-CountCheck $checks '実行情報' 'リクエスト' $req $runInfo['req_total'] $runInfo['req_ng'] 'run_info.txt の req_total・req_ng との比較です。'
            $riTxTotal = 0L; $riTxNg = 0L
            [void][long]::TryParse((Get-HashValue $runInfo 'tx_total' '0'), [ref]$riTxTotal)
            [void][long]::TryParse((Get-HashValue $runInfo 'tx_ng' '0'), [ref]$riTxNg)
            if ($screen -or $riTxTotal -gt 0 -or $riTxNg -gt 0) {
                $txNg = $runInfo['tx_ng']
                $txNote = 'run_info.txt の tx_total・tx_ng との比較です。'
                # 以前の版の JMX は、JMeter が成功と記録した途中終了の画面操作を tx_ng に数えていない
                if ($DAll.Restored -gt 0 -and [string]$txNg -match '^[0-9]{1,15}$' -and [long]$txNg + $DAll.Restored -eq $tx.Err) {
                    $txNg = [string]$tx.Err
                    $txNote += 'tx_ng（' + $runInfo['tx_ng'] + ' 件）には、途中で終わったのに JMeter が成功と記録した画面操作 ' + (N0 $DAll.Restored) + ' 件を加えています。'
                }
                Add-CountCheck $checks '実行情報' '画面操作' $tx $runInfo['tx_total'] $txNg $txNote
            }
        }
    }
    # ---- 問題点・総合判定
    $fctx = @{ Opt = $opt; RunId = $inp.RunId; Log = $log; Checks = $checks
        Screen = $screen; AReq = $AReq; DReq = $ctx.DReq; ASub = $ASub; RunInfo = $runInfo; ReadWarnings = $ctx.ReadWarnings }
    Get-Findings $A $D $fctx
    $verdict = Get-Verdict $A
    # ---- テストプラン名・概要
    $jmxInfo = $null
    if ($log) { $jmxInfo = Read-JmxInfo $log.Jmx $inp.Dir }
    $planName = ''
    if ($Title) { $planName = $Title }
    elseif ($jmxInfo) { $planName = $jmxInfo.Name }
    elseif ($runInfo -and $runInfo.Contains('jmx')) { $planName = [string]$runInfo['jmx'] }
    elseif ($log -and $log.Jmx) { $planName = Get-OriginalJmxFileName $log.Jmx }
    else { $planName = $inp.RunId }
    $mode = Get-HashValue $runInfo 'mode' ''
    $struct = '画面テスト'
    if ($mode) { $struct += '（JMeter ' + $mode + ' で実行）' }
    if (-not $screen) { $struct += '・画面操作の計測なし' }
    $period = ''
    if (-not $A.Empty) {
        $startDate = FromEpoch $A.Total.First
        $endDate = FromEpoch $A.Total.LastEnd
        $endFormat = if ($startDate.Date -eq $endDate.Date) { 'HH:mm:ss' } else { 'yyyy/MM/dd HH:mm:ss' }
        $period = (DtText $A.Total.First) + ' ～ ' + $endDate.ToString($endFormat, $script:Inv)
    }
    $now = (Get-Date).ToString('yyyy/MM/dd HH:mm', $script:Inv)
    $titleLine = 'テストプラン: ' + $planName + ' ／ ' + $struct + ' ／ RUN ID: ' + $inp.RunId
    if ($period) { $titleLine += ' ／ 実行: ' + $period }
    $titleLine += ' ／ 作成: ' + $now + '（' + $script:ToolName + ' ' + $script:Version + '）'
    # 負荷の条件: run_info.txt（開始ボタンを押したときの共通変数の値）→ -J の値 → スレッドグループの起動数
    $load = '-'
    $parts = [System.Collections.Generic.List[string]]::new()
    if ($runInfo) {
        foreach ($pp in @(@('threads', 'スレッド ', ''), @('ramp_up', 'ランプアップ ', ' 秒'), @('loops', 'ループ ', ' 回'), @('duration', '実行時間 ', ' 秒'), @('think_time_rate', '思考時間 ', '%'))) {
            $v0 = Get-HashValue $runInfo $pp[0] ''
            if ($v0) {
                if ($pp[0] -eq 'loops' -and $v0 -eq '-1') { $parts.Add('ループ 無限（停止ボタンで停止）') } else { $parts.Add($pp[1] + $v0 + $pp[2]) }
            }
        }
    }
    if ($parts.Count -eq 0 -and $log) {
        foreach ($pp in @(@('THREADS', 'スレッド ', ''), @('RAMP_UP', 'ランプアップ ', ' 秒'), @('LOOPS', 'ループ ', ' 回'), @('DURATION', '実行時間 ', ' 秒'))) {
            if ($log.Props.Contains($pp[0])) { $parts.Add($pp[1] + [string]$log.Props[$pp[0]] + $pp[2]) }
        }
    }
    if ($parts.Count -gt 0) { $load = ($parts -join '・') } elseif ($log -and $log.ThreadGroups.Count -gt 0) { $load = 'スレッド ' + (($log.ThreadGroups | ForEach-Object { $_.Threads }) -join ' / ') }
    # 接続先: run_info.txt の hosts → -J の値・-q のプロパティファイルの *HOST
    $target = Get-HashValue $runInfo 'hosts' ''
    if (-not $target) {
        $target = '-'
        $hosts = [System.Collections.Generic.List[string]]::new()
        $hk = [System.Collections.Generic.List[string]]::new()
        foreach ($k in $props.Keys) { if ([string]$k -match 'HOST$') { $hk.Add([string]$k) } }
        $hk.Sort([System.StringComparer]::Ordinal)
        foreach ($k in $hk) { $hosts.Add($k + '=' + [string]$props[$k]) }
        if ($hosts.Count -gt 0) { $target = ($hosts | Select-Object -First 4) -join ' ／ ' }
    }
    $ov = [System.Collections.Generic.List[object]]::new()
    $ov.Add(@('テストプラン', $planName)); $ov.Add(@('構成', $struct))
    $ov.Add(@('RUN ID', $inp.RunId)); $ov.Add(@('負荷の条件', $load))
    $lm = Get-HashValue $runInfo 'login_mode' ''
    if ($lm) {
        $lmText = $lm
        if ($lm -eq 'each') { $lmText = '毎回ログイン（each）' } elseif ($lm -eq 'once') { $lmText = '初回のみログイン（once）' } elseif ($lm -eq 'none') { $lmText = 'ログインの画面なし' }
        $ov.Add(@('ログイン方式', $lmText))
    }
    if (-not $A.Empty) {
        $ov.Add(@('開始日時', (DtText $A.Total.First))); $ov.Add(@('終了日時', (DtText $A.Total.LastEnd)))
        $ov.Add(@('実行時間', ((DurJa $A.Total.DurSec) + '（' + (Hms $A.Total.DurSec) + '）')))
        $threadsText = '-'
        if ($D.Has.Threads) { $threadsText = N0 $A.MaxThreads }
        $ov.Add(@('同時に動いた最大スレッド数', $threadsText))
        if ($screen) {
            $ov.Add(@('画面操作の件数', ((N0 $A.Total.N) + ' 件（' + $A.L + ' 種類）')))
            $ov.Add(@('リクエストの件数', ((N0 $AReq.Total.N) + ' 件（' + $AReq.L + ' 種類）')))
        } else {
            $ov.Add(@('リクエストの件数', ((N0 $A.Total.N) + ' 件（' + $A.L + ' 種類）')))
        }
        if ($ASub) { $ov.Add(@('サブリクエストの件数', ((N0 $ASub.Total.N) + ' 件（リダイレクト・埋め込みリソース）'))) }
    }
    # JMeter / Java・実行ホスト: jmeter.log の起動時の行 → run_info.txt（ログの写しに起動時の行がない場合）
    $jv = ''; $jav = ''; $hst = ''; $os0 = ''
    if ($log) { $jv = [string]$log.Version; $jav = [string]$log.Java; $hst = [string]$log.Host; $os0 = [string]$log.Os }
    if ($runInfo) {
        if (-not $jv) { $jv = Get-HashValue $runInfo 'jmeter_version' '' }
        if (-not $jav) { $jav = Get-HashValue $runInfo 'java_version' '' }
        if (-not $hst) { $hst = Get-HashValue $runInfo 'client_host' '' }
        if (-not $os0) { $os0 = Get-HashValue $runInfo 'os' '' }
    }
    if ($jv -or $jav) { $ov.Add(@('JMeter / Java', ($(if ($jv) { $jv } else { '-' }) + ' / ' + $(if ($jav) { $jav } else { '-' })))) }
    if ($hst -or $os0) { $ov.Add(@('実行ホスト', ($(if ($hst) { $hst } else { '-' }) + $(if ($os0) { '（' + $os0 + '）' } else { '' })))) }
    $ov.Add(@('接続先', $target)); $ov.Add(@('集計データ', ($D.Source + '（' + $D.Format + '）')))
    $ov.Add(@('結果フォルダ', $inp.Dir))
    $Rep = @{ A = $A; D = $D; AReq = $AReq; DReq = $ctx.DReq; ASub = $ASub; DSub = $ctx.DSub; DAll = $DAll; Screen = $screen; RunInfo = $runInfo
        Opt = $opt; Log = $log; Inp = $inp; Verdict = $verdict;
        Checks = $checks; RunId = $inp.RunId; TitleLine = $titleLine; Overview = $ov; ErrDetails = $errDetails
        ApdexSource = $apSrc; Toc = [System.Collections.Generic.List[object]]::new()
        Unit = $(if ($screen) { '画面操作' } else { 'リクエスト' }); SeriesSec = $A.BucketSec; Uncounted = $uncounted }
    $Rep.Criteria = Get-Criteria $Rep
    $Rep.Points = Get-Points $Rep
    # リクエスト・サブリクエストの単位で作るシート用（同じ Rep の A / D をリクエストに差し替えたもの）
    $RepReq = $Rep.Clone()
    $RepReq.A = $AReq
    $RepReq.D = $ctx.DReq
    $RepReq.Unit = 'リクエスト'
    # ---- 出力先（レポートと、同じフォルダの出力項目一覧 <レポート名>_Items.xlsx）
    $out = $ctx.TargetOut
    $defaultBase = if ($ctx.DefaultOutBase) { $ctx.DefaultOutBase } else { 'JMeter_Scrn_Report_' + ([regex]::Replace($inp.RunId, '[\\/:*?"<>|\s]', '_')) }
    $defaultDir = if ($ctx.DefaultOutDir) { $ctx.DefaultOutDir } else { $inp.Dir }
    if (-not $out) {
        $out = Join-Path $defaultDir ($defaultBase + '.xlsx')
    } else {
        $outRaw = $out.Trim()
        $hadTrailingQuote = $outRaw.EndsWith('"')
        $outTrim = $outRaw.TrimEnd('"')
        $isDirOut = $hadTrailingQuote -or $outTrim.EndsWith('\') -or $outTrim.EndsWith('/') -or (Test-Path -LiteralPath (FullPath $outTrim) -PathType Container)
        if ($isDirOut) {
            $outDirClean = $outTrim.TrimEnd('\', '/')
            if (-not $outDirClean -or $outDirClean -match '^[A-Za-z]:$') { $outDirClean = $outTrim }
            $out = Join-Path $outDirClean ($defaultBase + '.xlsx')
        } else {
            $out = $outTrim
        }
    }
    if ([System.IO.Path]::GetExtension($out) -ne '.xlsx') { $out += '.xlsx' }
    $itemsOut = Join-Path ([System.IO.Path]::GetDirectoryName((FullPath $out))) ([System.IO.Path]::GetFileNameWithoutExtension($out) + '_Items.xlsx')
    $Rep.ItemsName = [System.IO.Path]::GetFileName($itemsOut)
    $RepReq.ItemsName = $Rep.ItemsName
    # ---- ブックの作成
    $book = New-Book ('JMeter 画面テスト結果レポート ' + $planName)
    if ($screen) { Build-ScreenSheet $book $Rep }
    Build-ApiSheet $book $RepReq
    Build-ResourceSheet $book $Rep
    Build-TimeSeries $book $Rep
    Build-SpikeSheet $book $RepReq
    Build-Distribution $book $Rep
    $RepErr = if ($AReq.Empty -and -not $A.Empty) { $Rep } else { $RepReq }
    Build-Errors $book $RepErr
    Build-LogSheet $book $Rep
    Build-InfoSheet $book $Rep
    # サマリーの「シートの構成」は、各シートが実際に出力した内容（Add-Toc の記録）から作る。
    # 出力していない内容を目次に載せないため、サマリーはほかのシートの後に作り、ブックの先頭へ移す
    foreach ($s2 in $book.Sheets) { $Rep.Toc.Add(@($s2.Name, ($s2.Toc -join '、'))) }
    Build-Summary $book $Rep
    $sumSheet = $book.Sheets[$book.Sheets.Count - 1]
    $book.Sheets.RemoveAt($book.Sheets.Count - 1)
    $book.Sheets.Insert(0, $sumSheet)
    # ---- 出力項目一覧を先に組み立ててから、本体と項目一覧を順に保存する（片方の失敗時に状態を明示）
    $items = Build-ItemBook $book $Rep ([System.IO.Path]::GetFileName($out))
    $bytes = Save-Book $book $out
    try {
        $itemBytes = Save-Book $items.Book $itemsOut
    } catch {
        throw (New-ToolError ('出力項目一覧（_Items.xlsx）の保存に失敗しました（レポート本体は保存済みです: ' + (FullPath $out) + ' / 保存失敗: ' + (FullPath $itemsOut) + '）: ' + $_.Exception.Message))
    }
    if ($items.Missing.Count -gt 0) { Write-Warn ('出力項目一覧に説明が未登録の項目があります（' + $items.Missing.Count + ' 件）: ' + (($items.Missing | Select-Object -First 10) -join '、')) }
    Write-Host ''
    $color = 'Green'
    if ($verdict.Level -eq '要確認') { $color = 'Yellow' } elseif ($verdict.Level -eq '不合格') { $color = 'Red' }
    Write-Host ('==== 総合判定: ' + $verdict.Level + '（重大 ' + $verdict.Crit + '・警告 ' + $verdict.Warn + '・注意 ' + $verdict.Caut + '）====') -ForegroundColor $color
    if (-not $A.Empty) {
        $unitName = $(if ($screen) { '画面操作' } else { 'リクエスト' })
        $speed = Format-Throughput $A.Total.Tps $screen
        Write-Host ('  ' + $unitName + ' ' + (N0 $A.Total.N) + ' 件 / エラー率 ' + (Pc $A.Total.ErrRate) + ' / 第 ' + $Percentile + ' パーセンタイル ' + (Ms $A.Total.Pct) + ' / スループット ' + $speed)
        Write-Host ('  ' + (Get-OutcomeText $Rep))
        if ($screen -and -not $AReq.Empty) { Write-Host ('  リクエスト ' + (N0 $AReq.Total.N) + ' 件 / エラー率 ' + (Pc $AReq.Total.ErrRate) + ' / 第 ' + $Percentile + ' パーセンタイル ' + (Ms $AReq.Total.Pct)) }
    }
    if ($log -and [int]$log.Levels['WARN'] -gt 0) {
        Write-Host ('  ' + (Get-WarnSummary $log))
    }
    foreach ($f in @($A.Findings | Where-Object { $_.Sev -eq '重大' -or $_.Sev -eq '警告' } | Select-Object -First 5)) {
        Write-Host ('  [' + $f.Sev + '] ' + $f.Target + ' ' + (OneLine $f.Text 110))
    }
    $diffCount = @($checks | Where-Object { $_.Result -eq '差あり' }).Count
    if ($diffCount -gt 0) { Write-Warn ('件数の照合で ' + $diffCount + ' 項目に差があります。「試験情報」シートを確認してください。') }
    Write-Host ('レポート : ' + (FullPath $out))
    Write-Host ('項目一覧 : ' + (FullPath $itemsOut) + '（' + $items.Count + ' 項目）')
    if ($Base64) {
        Write-Host ('Base64   : ' + (Write-Base64File $out $bytes))
        Write-Host ('Base64   : ' + (Write-Base64File $itemsOut $itemBytes))
    }
    Write-Host ([string]::Format($script:Inv, '（作成 {0:N1} 秒）', $sw.Elapsed.TotalSeconds))
    return @{ Dir = $inp.Dir; RunId = $inp.RunId; OutPath = (FullPath $out); ItemsPath = (FullPath $itemsOut); Verdict = $verdict; ItemCount = $items.Count }
}


# ============================================================================= 出力項目一覧（レポートに実際に出力した項目の一覧と説明）
# レポートの作成時に、各シートが書き込んだ項目（Write-Table の列・KV の項目名・主要指標・グラフ・判定項目など。Add-Item の記録）
# から作る。この結果にない表・列（エラーがない場合の表など）は一覧に載らない。
# 項目の説明: @(シート, 表, 項目名（配列で複数可）, 単位, 説明（意味・算出方法）, 見方・目安, 注意点)
#   表は、出力項目一覧での表の名前（Set-Sec の $key。省略時は見出し）の先頭と一致するもの。* はすべての表
#   探す順: シート・表 → シート・* → *・表 → *・*。{P} などは、このレポートの作成に使った値に置き換える（Get-ItemVars）
$script:ItemDescs = @(
    # ---- 共通（どのシートでも同じ意味の列）
    @('*', '*', 'No', '－', '表の行の番号です。', '', ''),
    @('*', '*', '画面操作（ラベル）', '－', '画面操作の名前（S01_画面ID_画面名_操作）です。JMeter の Transaction Controller の名前で、JTL の label 列に記録されます。', '名前の順（S01・S02… = 画面一覧の順）に並べています。', ''),
    @('*', '*', 'リクエスト（ラベル）', '－', 'リクエストの名前（S01-1_リクエスト名）です。JMeter の HTTP リクエストなどの名前で、JTL の label 列に記録されます。', '名前の順（S01-1・S01-2… の順）に並べています。', '同じ名前のリクエストが複数あると、1 つにまとめて集計します。'),
    @('*', '*', '件数', '件', 'その行に当てはまる{UNIT}の件数です。', '30 件未満の場合、統計値（特にパーセンタイル）は参考値として扱います。', ''),
    @('*', '*', 'エラー', '件', '失敗した{UNIT}の件数です。HTTP エラー・検証（アサーション）の失敗・タイムアウト・接続エラーを含みます。', '1 件以上の値は警告色で表示します。種類と原因はエラー分析シートで確認します。', '画面操作は、その中のリクエストが 1 つでも失敗するとエラーになります。'),
    @('*', '*', 'エラー率', '%', 'エラーの件数 ÷ 件数です。', '基準は {ERR}% 以下です。超えると不合格、基準内でもエラーが 1 件でもあれば要確認です。', '件数が少ないと、1 件のエラーでも率が大きくなります。'),
    @('*', '*', '平均(ms)', 'ms', '応答時間（送り始めてから、応答を最後まで受け取るまでの時間。接続の確立を含む）の平均です。', '平均は一部の遅い値に引っ張られるため、合否の判定にはパーセンタイルを使います。', 'タイマー（待機）・前処理・後処理（JSR223）の時間は含みません。'),
    @('*', '*', '最小(ms)', 'ms', '応答時間の最小値です。', '', ''),
    @('*', '*', '最大(ms)', 'ms', '応答時間の最大値です。', '3,000 ms 以上で、かつ 90%tile の 10 倍以上の場合は、「突出」として問題点（注意）に挙げます。', 'GC や初回の接続などで 1 件だけ遅くなった場合にも大きくなるため、単独では合否の判定に使いません。'),
    @('*', '*', '中央値(ms)', 'ms', '応答時間を短い順に並べたときの真ん中の値（第 50 パーセンタイル）です。典型的な応答時間を表します。', '平均が中央値より大きく離れている場合は、一部に遅いものがあります。', ''),
    @('*', '*', '標準偏差(ms)', 'ms', '応答時間のばらつきの大きさです（母標準偏差 = √（応答時間の 2 乗の平均 − 平均の 2 乗））。', '平均と同じ程度以上なら、ばらつきが大きい状態です。', '一部の極端に遅い値の影響を強く受けるため、応答時間分布シートの「ばらつき(99%tile÷中央値)」と合わせて判断します。'),
    @('*', '*', 'スループット(件/秒)', '件/秒', '1 秒あたりに処理した件数です。件数を、最初の開始から最後の終了までの秒数で割ります（JMeter の HTML レポートと同じ計算です）。', '目標の処理量と比べます。', 'ランプアップと終了の前後を含むため、定常状態のスループットより小さくなります。'),
    @('*', '*', '受信(KB/秒)', 'KB/秒', '1 秒あたりに受信した量（ヘッダと本文）です。JTL の bytes 列の合計 ÷ 1,024 ÷ 秒数で求めます。', '回線・ロードバランサの帯域に近い場合は、ネットワークが制約になっている可能性があります。', ''),
    @('*', '*', '送信(KB/秒)', 'KB/秒', '1 秒あたりに送信した量です。JTL の sentBytes 列の合計 ÷ 1,024 ÷ 秒数で求めます。', '', 'JTL に sentBytes 列がない場合は「-」です。'),
    @('*', '*', '平均受信サイズ(バイト)', 'バイト', '1 回の応答の大きさ（受信したバイト数の合計 ÷ 件数）です。', 'エラー画面やログイン画面が返ったときは大きさが変わるため、異常の手掛かりになります。', ''),
    @('*', '*', '平均Latency(ms)', 'ms', '送り始めてから、応答の最初の 1 バイトを受け取るまでの時間（接続の確立を含む）の平均です。', '応答時間の大半を占める場合は、サーバ側の処理（AP・DB・外部連携）が主な要因です。', 'JTL に Latency 列がない場合は「-」です。'),
    @('*', '*', '平均Connect(ms)', 'ms', '接続の確立（TCP。https では TLS のハンドシェイクも含む）にかかった時間の平均です。接続を再利用（KeepAlive）したリクエストは 0 です。', '50 ms 以上で、かつ応答時間の 20% 以上の場合は、問題点（注意）に挙げます。KeepAlive・TLS・ロードバランサを確認します。', 'JTL に Connect 列がない場合は「-」です。'),
    @('*', '*', 'Apdex', '0～1', '利用者の満足度を 0～1 で表す指標です。（満足の件数 + 許容の件数 ÷ 2）÷ 件数で求めます。満足は {T} ms 以下で成功、許容は {F} ms 以下で成功、不満はそれより遅いものと失敗です。', '0.94 以上が「非常に良い」、0.85 以上が「良い」、0.70 以上が「普通」、0.50 以上が「悪い」、0.50 未満が「許容できない」です。0.85 未満は警告色で表示します。', 'しきい値は -ApdexSatisfied / -ApdexTolerated で変更できます。'),
    @('*', '*', '判定', 'OK / 注意 / NG', 'NG は、エラー率が基準（{ERR}%）を超えたか、{P}%tile が基準（{RT} ms）を超えた場合です。注意は、エラーがある、{P}%tile が基準の 80%（{RT80} ms）を超えた、ばらつきが大きい、最大が突出している、Apdex が 0.85 未満、のどれかに当てはまる場合です。', '理由は、画面別統計・リクエスト別統計シートの「コメント」で確認します。', ''),
    @('*', '*', '区分', '－', 'HTTP リクエストは「HTTP」、JSR223 サンプラー・Debug Sampler など URL のない処理は「HTTP 以外」です。', '', ''),
    @('*', '*', 'スレッドグループ', '－', 'リクエストを送ったスレッドグループの名前です（JTL のスレッド名から、末尾の番号「1-1」などを除いたもの）。', '', ''),
    @('*', '*', '時刻', '時刻', 'その行の時刻です。', '', ''),
    @('*', '*', '発生日時', '日時', 'エラーになったリクエストの開始日時です。', '', ''),
    @('*', '*', '応答コード', '－', 'HTTP ステータスコードです。応答を受け取る前に失敗した場合は「Non HTTP response code: 例外名」と表示します。', '', ''),
    @('*', '*', '説明', '－', 'その行の補足です。', '', ''),
    @('*', '*', '実行ホスト', '－', 'JMeter を実行したマシンの名前と OS です。', '', ''),
    @('*', '*', @('画面操作ごとの列', 'リクエストごとの列'), '－', '画面操作・リクエストごとの値の列です（列名はラベル）。', '', ''),
    @('*', '*', @('全体', '全体（合計）'), '－', 'この表のすべての{UNIT}をまとめた値です。', '', ''),
    # ---- サマリー
    @('サマリー', '*', '総合判定', '合格 / 要確認 / 不合格', '試験結果の結論です。問題点に「重大」が 1 件でもあれば不合格、「重大」がなく「警告」があれば要確認、どちらもなければ合格です。', '不合格・要確認の場合は、「判定基準と結果」の NG と、「問題点・リスクと推奨対応」の重大・警告を確認します。', '「注意」の問題点は、総合判定に影響しません。'),
    @('サマリー', '*', '判定の理由', '－', '総合判定の理由です。基準を満たしていない項目、指摘事項の件数、主な数値（件数・エラー率・第 {P} パーセンタイル・スループット）を示します。', '', ''),
    @('サマリー', '*', 'テストプラン', '－', 'テストプランの名前です。-Title の指定、JMX の TestPlan の名前、JMX のファイル名、RUN ID の順に、最初に見つかったものを使います。', '', ''),
    @('サマリー', '*', '構成', '－', '試験の種類と実行方法（GUI / CLI）です。', '', '「画面操作の計測なし」は、画面操作（Transaction Controller）の記録がない結果です。リクエストの単位で集計・判定します。'),
    @('サマリー', '*', 'RUN ID', '－', '結果フォルダの名前（JMX名_日時）です。レポートのファイル名にも使います。', '', ''),
    @('サマリー', '*', '負荷の条件', '－', '開始したときのスレッド数・ランプアップ・ループ回数・実行時間・思考時間の倍率です（実行情報 run_info.txt の値。なければ -J で指定した値、それもなければスレッドグループの起動数）。', '', '「ループ 無限」は、停止ボタンを押すまで繰り返す設定です。どのファイルからも分からない場合は「-」です。'),
    @('サマリー', '*', '開始日時', '日時', '最初の{UNIT}の開始時刻です。', '', ''),
    @('サマリー', '*', '終了日時', '日時', '最後の{UNIT}の終了時刻です。', '', ''),
    @('サマリー', '*', '実行時間', '時間', '終了日時 − 開始日時です。', '', ''),
    @('サマリー', '*', '同時に動いた最大スレッド数', 'スレッド', '同時に動いていたスレッド数の最大値です（JTL の allThreads 列）。', '計画したスレッド数（THREADS）に達しているかを確認します。', 'JTL に allThreads 列がない場合は「-」です。'),
    @('サマリー', '*', '画面操作の総数', '件', '集計した画面操作の件数です。成功とエラーの内訳も示します。', '', '途中で次の反復へ移った画面操作は、JTL の success 列が true でもエラーとして数えます（JMeter は、最後に送ったリクエストの成否だけを success 列に記録するため）。'),
    @('サマリー', '*', '総リクエスト数', '件', '集計したリクエストの件数です。成功とエラーの内訳も示します。', '', ''),
    @('サマリー', '*', '画面操作の件数', '件', '画面操作（S01_～）の件数と種類の数です。', '', '画面操作の応答時間は、その中のリクエストの応答時間の合計です（思考時間は含みません）。'),
    @('サマリー', '*', 'リクエストの件数', '件', 'リクエスト（S01-1_～）の件数と種類の数です。リダイレクト・埋め込みリソースは含みません。', '', ''),
    @('サマリー', '*', 'サブリクエストの件数', '件', 'リクエストの中で送ったリダイレクトの各段・埋め込みリソース（S01-1_～-0・-1 …）の件数です。', '', '親のリクエストの応答時間に含まれるため、ほかの件数・応答時間には数えていません。内訳は埋め込みリソースシートにあります。'),
    @('サマリー', '*', 'ログイン方式', '－', '設定 login_mode の値です。毎回ログインは、1 回の反復ごとにログインから始めます。初回のみログインは、スレッドごとに最初の 1 回だけログインし、以降は業務の画面を繰り返します。', '', ''),
    @('サマリー', '*', 'JMeter / Java', '－', 'JMeter と Java のバージョンです。', '', ''),
    @('サマリー', '*', '接続先', '－', '試験の対象のサーバです（実行情報 run_info.txt の値。なければ、名前が HOST で終わるプロパティの値を 4 つまで）。', '', '接続先が分からない場合は「-」です。'),
    @('サマリー', '*', '集計データ', '－', '集計に使ったファイルの名前と形式です。', '', 'JTL がなく結果ログ（scrn_result.log）から集計した場合は、Latency・Connect・スレッド数・サブリクエストの値がありません。'),
    @('サマリー', '*', '結果フォルダ', '－', '読み込んだ結果フォルダのパスです。', '', ''),
    @('サマリー', '*', 'スループット（平均）', '件/分・件/秒', '件数を、最初の開始から最後の終了までの時間で割った値です。画面操作は 1 分あたり、画面操作の記録がない場合のリクエストは 1 秒あたりで示します。', '', 'ランプアップと終了の前後を含む平均です。定常状態の値は時系列シートで確認します。'),
    @('サマリー', '*', '平均応答時間', 'ms', 'すべての{UNIT}の応答時間の平均です。', '', ''),
    @('サマリー', '*', '判定のパーセンタイル応答時間', 'ms', 'すべての{UNIT}をまとめた {P}%tile（全体の {P}% がこの値以下になる応答時間）です。', '基準（{RT} ms）を超えると、太字の警告色で表示します。', '合否は、この値ではなく、{UNIT}の種類ごとの {P}%tile で判定します。'),
    @('サマリー', '*', '比較のパーセンタイル応答時間', 'ms', 'すべての{UNIT}をまとめた {P2}%tile です。', '遅い側の傾向をつかむための参考値です。', ''),
    @('サマリー', '*', '最大応答時間', 'ms', 'すべての{UNIT}の応答時間の最大値です。', '', '1 件だけ遅い場合にも大きくなります。'),
    @('サマリー', '判定基準と結果', '判定項目', '－', '判定する項目です。', '', ''),
    @('サマリー', '判定基準と結果', '基準', '－', 'その項目の基準です（レポート作成時のオプションの値）。', '', ''),
    @('サマリー', '判定基準と結果', '実績', '－', 'この試験の値です。', '', ''),
    @('サマリー', '判定基準と結果', '判定', 'OK / 注意 / 警告 / NG / －', 'OK は基準を満たす、NG は満たさない、警告は総合判定が「要確認」になる、注意は確認をお勧めする、という意味です。「－」は、データが足りないなどの理由で判定していません。', 'NG・警告・注意の項目は、「補足」と「問題点・リスクと推奨対応」で内容を確認します。', ''),
    @('サマリー', '判定基準と結果', '補足', '－', '判定の根拠（最も遅い{UNIT}の名前など）や、判定のしかたです。', '', ''),
    @('サマリー', '判定基準と結果', 'リクエストの記録', '件', '集計できるリクエストの記録があるかどうかです（1 件もない場合だけ表示します）。', '', 'テストが実行されていないか、JTL が出力されていません。'),
    @('サマリー', '判定基準と結果', 'エラー率（全体）', '%', 'すべての{UNIT}のエラー率です。基準は {ERR}% 以下です。', '基準を超えると NG、基準内でもエラーが 1 件以上あれば警告です。', ''),
    @('サマリー', '判定基準と結果', 'エラー率（種類別）', '種類', 'エラー率が {ERR}% を超えた{UNIT}の種類数です。', '1 種類でも超えると NG、すべて基準内でもエラーがあれば警告です。', ''),
    @('サマリー', '判定基準と結果', @('応答時間のパーセンタイル（画面操作別の最大）', '応答時間のパーセンタイル（リクエスト別の最大）'), 'ms', '{UNIT}の種類ごとに求めた {P}%tile のうち、最も長い値です。基準は {RT} ms 以下です。', '基準を超えると NG、基準の 80%（{RT80} ms）を超えると注意です。', ''),
    @('サマリー', '判定基準と結果', @('応答時間の基準を超えた画面操作', '応答時間の基準を超えたリクエスト'), '種類', '{P}%tile が {RT} ms を超えた{UNIT}の種類数です。', '1 種類でもあれば NG です。', ''),
    @('サマリー', '判定基準と結果', 'JMeter ログのエラー', '件', 'jmeter.log の FATAL・ERROR・WARN の件数です。', 'メモリ不足・FATAL など、結果に影響する重大なエラーがあれば NG、それ以外の ERROR があれば警告です。', ''),
    @('サマリー', '判定基準と結果', '応答時間の安定性', '%', '定常状態（スレッド数が最大の 90% 以上の時間）を 3 等分し、最初の 1/3 と最後の 1/3 の平均応答時間を比べた変化率です。', '20% 以上、かつ 30 ms 以上延びていると警告です。', '定常状態が 60 秒未満の場合は判定しません（－）。'),
    @('サマリー', '判定基準と結果', 'Apdex（全体）', '0～1', 'すべての{UNIT}の Apdex（満足 {T} ms 以下・許容 {F} ms 以下）です。', '0.70 未満は警告、0.70 以上 0.85 未満は注意です。', ''),
    @('サマリー', '*', 'ポイント（番号付きの文）', '－', '数値から読み取れることを文章にしたものです。件数・エラー・応答時間の要約、最も遅い{UNIT}、応答時間の内訳、時間による変化、スパイク、Apdex、データの照合のうち、この試験に当てはまるものを示します。', '試験結果の要約として、報告書に転記できます。', ''),
    @('サマリー', '*', '重要度', '重大 / 警告 / 注意', '重大は基準を満たしていない問題（不合格の原因）、警告は結果の妥当性や品質に影響する可能性がある問題（要確認の原因）、注意は確認をお勧めする傾向です。', '重大、警告の順に対応します。', ''),
    @('サマリー', '*', '観点', '－', '問題点の分野です（エラー・セッション・ログイン・応答時間・ばらつき・安定性・スパイク・周期・実行環境など）。', '', ''),
    @('サマリー', '*', '対象', '－', '問題点のある画面操作・リクエスト・ファイルなどです。全体に関わる場合は「全体」です。', '', '同じ種類の問題が多い場合は、上位の 15 種類を示し、残りは「ほか N 種類」にまとめます。'),
    @('サマリー', '*', '内容（根拠の数値）', '－', '見つかった問題点と、その根拠の数値です。', '', ''),
    @('サマリー', '*', '推奨される対応', '－', '原因の調べ方と対策です。', '', ''),
    @('サマリー', '*', '判定のパーセンタイル(ms)', 'ms', '{UNIT}の種類ごとの {P}%tile（全体の {P}% がこの値以下になる応答時間）です。合否の判定に使います。', '基準（{RT} ms）を超えた値は、太字の警告色で表示します。', ''),
    @('サマリー', '*', '件/分', '件/分', '1 分あたりに完了した件数です。計算のしかたは画面別統計シートの「スループット(件/分)」と同じです。', '', ''),
    @('サマリー', '*', '件/秒', '件/秒', '1 秒あたりに完了した件数です。計算のしかたはリクエスト別統計シートの「スループット(件/秒)」と同じです。', '', ''),
    @('サマリー', 'シートの構成', 'シート', '－', 'レポートのシート名です。クリックすると、そのシートへ移動します。', '', ''),
    @('サマリー', 'シートの構成', '内容', '－', 'そのシートに出力した表・グラフです。', '', ''),
    # ---- リクエスト別統計
    @('リクエスト別統計', '*', 'コメント', '－', '「判定」の理由と、件数が 30 件未満（参考値）・HTTP 以外の処理などの補足です。', '判定が OK 以外の行は、警告色で表示します。', ''),
    @('リクエスト別統計', '*', '接続(ms)', 'ms', '接続の確立（TCP・TLS）にかかった時間の平均（Connect）です。', '長い場合は、KeepAlive・TLS・ロードバランサを確認します。', ''),
    @('リクエスト別統計', '*', '応答待ち(ms)', 'ms', '送信してから、応答の最初の 1 バイトを受け取るまでの時間の平均（Latency − Connect）です。', '長い場合は、サーバ側の処理（AP・DB・外部連携）を確認します。', ''),
    @('リクエスト別統計', '*', '受信(ms)', 'ms', '応答の最初の 1 バイトから、最後まで受け取るまでの時間の平均（応答時間 − Latency）です。', '長い場合は、応答のサイズ・帯域を確認します。', 'リダイレクト・埋め込みリソースの取得の時間は、ここに含まれます。'),
    @('リクエスト別統計', '*', '平均応答時間(ms)', 'ms', '平均応答時間（接続 + 応答待ち + 受信）です。', '', ''),
    @('リクエスト別統計', '*', @('接続の割合', '応答待ちの割合', '受信の割合'), '%', 'それぞれの時間 ÷ 平均応答時間です。', '', ''),
    @('リクエスト別統計', '*', '新規接続の割合', '%', '接続を新しく確立したリクエスト（Connect > 0）の割合です。', 'KeepAlive で接続を再利用していれば、小さい値になります。大きい場合は、接続が再利用されていません。', ''),
    @('リクエスト別統計', '*', '応答時間の内訳（平均・ms）', 'ms', '接続・応答待ち・受信の時間を積み上げた横棒グラフ（先頭の 30 種類）です。', '遅い原因が、接続・サーバの処理・受信のどれにあるかを見分けます。', ''),
    @('リクエスト別統計', '*', '起動したスレッド数（ログ）', 'スレッド', 'jmeter.log に記録された、起動したスレッドの数です。', '', 'jmeter.log がない場合は「-」です。'),
    @('リクエスト別統計', '*', 'Ramp-Up(秒)', '秒', 'jmeter.log に記録された、ランプアップの秒数です。', '', 'jmeter.log がない場合は「-」です。'),
    @('リクエスト別統計', '*', '同時に動いた最大スレッド数', 'スレッド', 'そのスレッドグループで同時に動いていたスレッド数の最大値です（JTL の grpThreads 列）。', '起動したスレッド数に達しているかを確認します。', 'JTL に grpThreads 列がない場合は「-」です。'),
    @('リクエスト別統計', 'スレッドグループ', '件数', '件', 'そのスレッドグループが送ったリクエストの件数です。', '', ''),
    # ---- 画面別統計（画面テスト）
    @('画面別統計', '*', 'リクエスト数', '個', 'その画面操作で送るリクエスト（S01-1_・S01-2_ …）の種類の数です。', '', ''),
    @('画面別統計', '*', '平均(ms)', 'ms', '画面操作の応答時間の平均です。画面操作の応答時間は、その中で送ったリクエストの応答時間の合計です。', '平均は一部の遅い値に引っ張られるため、合否の判定にはパーセンタイルを使います。', '思考時間と、タイマー・前処理・後処理（JSR223）の時間は含みません。'),
    @('画面別統計', '*', 'スループット(件/分)', '件/分', '1 分あたりに完了した画面操作の件数です。件数を、その画面操作の最初の開始から最後の終了までの秒数で割り、60 を掛けます。全体の行は、試験全体の件数と時間で計算します。', '目標の業務量（1 時間あたりの操作の件数など）と比べます。', 'ランプアップと終了の前後を含むため、定常状態のスループットより小さくなります。'),
    @('画面別統計', '*', 'コメント', '－', '「判定」の理由と、件数が 30 件未満（参考値）などの補足です。', '判定が OK 以外の行は、警告色で表示します。', ''),
    @('画面別統計', '*', '画面操作の応答時間（グラフ）', 'ms', '画面操作ごとの平均と {P}%tile の横棒グラフ（先頭の 30 種類）です。', '遅い画面操作がひと目で分かります。', ''),
    @('画面別統計', '画面操作の内訳', '画面操作', '－', '画面操作の名前（ラベル）です。', '', ''),
    @('画面別統計', '画面操作の内訳', '件数', '件', 'その画面操作で送ったリクエストの件数です。', '', ''),
    @('画面別統計', '画面操作の内訳', '平均(ms)', 'ms', 'リクエストの応答時間の平均です。', '', ''),
    @('画面別統計', '画面操作の内訳', '判定のパーセンタイル(ms)', 'ms', 'リクエストの {P}%tile です。', '', ''),
    @('画面別統計', '画面操作の内訳', '画面操作に占める割合', '%', '画面操作の応答時間のうち、そのリクエストが占める割合です（リクエストの平均 × 件数 ÷ 画面操作の件数 ÷ 画面操作の平均）。', '割合の大きいリクエストほど、画面の応答時間に大きく影響しています。', '途中で失敗した画面操作があると、合計が 100% にならないことがあります。'),
    # ---- 埋め込みリソース（画面テスト）
    @('埋め込みリソース', '*', '種類', '－', 'URL の拡張子で見分けたリソースの種類（画像・CSS・JavaScript・フォント・その他）です。', '', '「その他」には、HTML とリダイレクトの各段（302 など）を含みます。'),
    @('埋め込みリソース', '*', '親のリクエスト', '－', 'そのサブリクエストを送ったリクエスト（S01-1_～）です。', '', ''),
    @('埋め込みリソース', '*', 'URL', '－', '取得した URL です。同じラベルに複数の URL がある場合は、最初に記録されたものを示します。', '', ''),
    @('埋め込みリソース', 'サブリクエスト別の集計', '判定のパーセンタイル(ms)', 'ms', 'サブリクエストの {P}%tile です。', '', ''),
    @('埋め込みリソース', '*', '応答時間の合計(秒)', '秒', 'そのリソースの取得にかかった時間の合計（平均 × 件数）です。', '合計の長いもの（大きな画像・JavaScript など）から、軽量化・圧縮・キャッシュの設定（Cache-Control）を検討します。', ''),
    # ---- 時系列
    @('時系列', '*', 'スループット（グラフ）', '件/分・件/秒', 'スループットの推移の折れ線グラフです。', '立ち上がり・定常・終了の様子と、スループットが下がった時刻を確認します。', ''),
    @('時系列', '*', '応答時間（ms）', 'ms', '平均と 90%tile の推移の折れ線グラフです。', '応答時間が延びた時刻を、同じ時刻のサーバ側のログ・リソースの監視結果と突き合わせます。', ''),
    @('時系列', '*', 'エラー件数', '件', '区間ごとのエラーの件数の縦棒グラフです。', 'エラーが特定の時刻に集中していないかを確認します。', ''),
    @('時系列', '*', '同時に動いているスレッド数', 'スレッド', '同時に動いていたスレッド数の推移の折れ線グラフです。', '計画どおりにスレッド数が増減しているか（ランプアップ・終了）を確認します。', ''),
    @('時系列', '*', '受信量（KB/秒）', 'KB/秒', '受信した量の推移の折れ線グラフです。', '', 'JTL にスレッド数の列がないため、スレッド数のグラフの代わりに表示しています。'),
    @('時系列', '*', '時刻', '時刻', '区間の開始時刻です。', '', '日をまたぐ試験では、日付も表示します。'),
    @('時系列', '*', '経過', '時:分:秒', '最初の{UNIT}の開始からの経過時間です。', '', ''),
    @('時系列', '*', '件数', '件', '区間の中で開始した{UNIT}の件数です。', '', ''),
    @('時系列', '*', @('スループット(件/秒)', 'スループット(件/分)'), '件/分・件/秒', '区間の件数 ÷ 区間の長さ（{SEC} 秒）です。画面操作は 1 分あたり、画面操作の記録がない場合のリクエストは 1 秒あたりで示します。', '', '最初と最後の区間は、実際に動いていた時間で割ります。'),
    @('時系列', '*', '平均(ms)', 'ms', '区間の中で開始した{UNIT}の応答時間の平均です。', '', ''),
    @('時系列', '*', @('90%tile(ms)', '95%tile(ms)'), 'ms', '区間の中で開始した{UNIT}の、第 90・第 95 パーセンタイルです。', '', '件数の少ない区間では、値が大きく振れます。'),
    @('時系列', '*', '最大(ms)', 'ms', '区間の中で開始した{UNIT}の応答時間の最大値です。', '', ''),
    @('時系列', '*', 'スレッド数', 'スレッド', '区間の中で同時に動いていたスレッド数の最大値です（JTL の allThreads 列）。', '', ''),
    @('時系列', '*', '受信(KB/秒)', 'KB/秒', '区間の受信バイト数 ÷ 1,024 ÷ 区間の秒数です。', '', ''),
    @('時系列', '*', '送信(KB/秒)', 'KB/秒', '区間の送信バイト数 ÷ 1,024 ÷ 区間の秒数です。', '', ''),
    @('時系列', '*', '平均Connect(ms)', 'ms', '接続の確立にかかった時間の、区間ごとの平均です。', '', ''),
    @('時系列', '*', @('画面操作ごとの列', 'リクエストごとの列'), 'ms', '区間ごとの、{UNIT}の種類別の平均応答時間です（名前の順に先頭の 20 種類）。', 'どれが、いつ遅くなったかを確認します。', '先頭の 20 種類を表示します。空欄は、その区間に該当する{UNIT}がないことを示します。'),
    # ---- 応答時間分布
    @('応答時間分布', '*', 'ばらつき(99%tile÷中央値)', '倍', '第 99 パーセンタイルが、中央値の何倍かを示します。遅いほうの 1% が、典型的な値からどれだけ離れているかの目安です。', '30 件以上で 5 倍以上の値は、警告色で表示します。さらに 99%tile が 500 ms 以上の場合は、「ばらつき」として問題点（注意）に挙げます。', 'GC による一時停止（STW）・ロック待ち・遅いクエリなど、一部だけが遅くなる要因があると大きくなります。'),
    @('応答時間分布', '*', '基準以内の割合（失敗を含む）', '%', '応答時間が {RT} ms 以下だった割合です。成否は問いません。', '{P}% 未満の値は警告色で表示します。', 'パーセンタイルは前後の値から補間して求めるため、この割合だけでは合否は決まりません。'),
    @('応答時間分布', '*', '基準内で成功', '件', '{RT} ms 以内に成功した件数です。', '', ''),
    @('応答時間分布', '*', '基準超過で成功', '件', '成功したものの、{RT} ms を超えた件数です。', '遅いが成功している{UNIT}が多いものを確認します。', ''),
    @('応答時間分布', '*', '失敗', '件', '失敗した件数です（応答時間は問いません）。', '原因はエラー分析シートで確認します。', ''),
    @('応答時間分布', '*', '基準内で成功した割合', '%', '{RT} ms 以内に成功した件数を、失敗も含む全件で割った割合です。', '成功と速さの両方を満たした割合です。', '参考値のため、合否の判定には使いません。'),
    @('応答時間分布', '*', '応答時間の範囲', 'ms', '応答時間の区分です（10 区分）。各区分は上限の値を含みます（例: 100 ms ちょうどは「0 ～ 100 ms」に入ります）。', '', ''),
    @('応答時間分布', '度数分布（全体）', '件数', '件', '応答時間がその範囲に入る{UNIT}の件数です。', '', ''),
    @('応答時間分布', '*', '割合', '%', 'その範囲の件数 ÷ 全体の件数です。', '', ''),
    @('応答時間分布', '*', '累積の割合', '%', 'その範囲の上限以下に収まった割合です（上から順に足し上げた値）。', '目標とする応答時間までに、何 % が収まったかが分かります。', ''),
    @('応答時間分布', '*', '応答時間の度数分布（件数）', '件', '範囲ごとの件数の縦棒グラフです。', '山が 2 つある場合は、速い処理と遅い処理（キャッシュの有無・処理の分岐など）が混ざっています。', ''),
    @('応答時間分布', '*', '応答時間の範囲ごとの列', '%', 'その範囲に入る割合です（行ごとの件数に対する割合）。', '', ''),
    @('応答時間分布', '*', '満足', '件', '{T} ms 以内に成功した件数です。', '', ''),
    @('応答時間分布', '*', '許容', '件', '{T} ms を超え、{F} ms 以内に成功した件数です。', '', ''),
    @('応答時間分布', '*', '不満', '件', '{F} ms を超えたか、失敗した件数です。', '', ''),
    @('応答時間分布', '*', '満足の割合', '%', '満足の件数 ÷ 件数です。', '', ''),
    @('応答時間分布', '*', '評価', '－', 'Apdex の評価です。0.94 以上が「非常に良い」、0.85 以上が「良い」、0.70 以上が「普通」、0.50 以上が「悪い」、0.50 未満が「許容できない」です。', '', ''),
    # ---- エラー分析
    @('エラー分析', '*', '分類', '－', 'エラーの原因の種類です。応答コード・応答メッセージ・検証のメッセージから見分けます（セッション切れ・HTTP 5xx / 4xx / 3xx・エラー画面の検出・画面検証エラー・応答時間超過・タイムアウト・接続エラー・名前解決・TLS エラー・その他）。', '5xx はサーバのログとリソース、4xx は認証・URL・送信データ、検証のエラーは期待する文字列と試験データ、タイムアウト・接続エラーはサーバの負荷とネットワークを確認します。', ''),
    @('エラー分析', '*', '応答コード・メッセージ', '－', '応答コードと応答メッセージです。', '', '数字だけが違うメッセージは、同じ種類としてまとめます。'),
    @('エラー分析', '*', '検証メッセージ・詳細', '－', '失敗した検証（アサーション）のメッセージです。', '', ''),
    @('エラー分析', 'エラーの種類別', '件数', '件', 'その種類のエラーの件数です。', '', ''),
    @('エラー分析', '*', 'エラー中の割合', '%', 'その種類の件数 ÷ すべてのエラーの件数です。', '', ''),
    @('エラー分析', '*', '発生したリクエスト（件数）', '－', 'その種類のエラーが多いリクエスト（上位 3 つ）と件数です。', '', ''),
    @('エラー分析', '*', '最初の発生', '日時', 'その種類のエラーが最初に起きた日時です。', '', ''),
    @('エラー分析', '*', '最後の発生', '日時', 'その種類のエラーが最後に起きた日時です。', '最初と最後が近い場合は、特定の時刻に集中して起きています。', ''),
    @('エラー分析', 'リクエスト別のエラー件数', '件数', '件', 'そのリクエストの件数です（成功も含みます）。', '', ''),
    @('エラー分析', '*', '分類ごとの列', '件', 'リクエストごとの、エラーの分類別の件数です。', '', 'この試験で起きた分類だけを列にしています。'),
    @('エラー分析', '*', '応答コードごとの列', '件', 'リクエストごとの、応答コード（HTTP ステータス）別の件数です（件数の多い 10 種類）。', '2xx・3xx 以外の件数は、警告色で表示します。', ''),
    @('エラー分析', '*', 'その他', '件', '列にした 10 種類以外の応答コードの件数です。', '', ''),
    @('エラー分析', 'エラーの例', '発生日時', '日時', 'エラーになったリクエストの開始日時です。', '', '開始時刻の順に、最大 100 件を表示します。'),
    @('エラー分析', '*', '応答メッセージ・検証メッセージ', '－', '応答メッセージと、失敗した検証のメッセージです。', '', ''),
    @('エラー分析', '*', '応答時間(ms)', 'ms', 'そのリクエストの応答時間です。', 'タイムアウトのエラーは、タイムアウトの設定値に近い値になります。', ''),
    @('エラー分析', '*', 'URL', '－', 'そのリクエストの URL です。', '', ''),
    @('エラー分析', 'エラーの詳細', '発生日時', '日時', 'エラーになったリクエストの開始日時です。', '', '記録された順に、最大 50 件を表示します。'),
    @('エラー分析', '*', 'リクエスト', '－', '送信先のメソッドと URL です。', '', ''),
    @('エラー分析', '*', '送信した内容（先頭）', '－', '送信した本文・クエリの先頭の部分です。', '', ''),
    @('エラー分析', '*', '応答本文（先頭）', '－', '応答の本文の先頭の部分です。', '実際に返ってきた画面やエラーメッセージから、原因を調べます。', '本文を記録するかどうかと、その長さは、記録時の設定によって異なります。'),
    @('エラー分析', '*', '検証の結果', '－', '失敗した検証（アサーション）の名前とメッセージです。', '', ''),
    # ---- ログ分析
    @('ログ分析', '*', 'ログのファイル', '－', '読み込んだ JMeter のログのパスです。', '', '結果フォルダの jmeter.log は、テスト終了処理が作った、その回の分だけの写しです。GUI の起動から終了までのログは results\jmeter_gui.log にあります。'),
    @('ログ分析', '*', 'JMeter のバージョン', '－', 'JMeter のバージョンです。', '', ''),
    @('ログ分析', '*', 'Java のバージョン', '－', 'JMeter を動かした Java のバージョンです。', '', ''),
    @('ログ分析', '*', 'OS', '－', 'JMeter を実行した OS です。', '', ''),
    @('ログ分析', '*', 'CPU 数（Available Processors）', '個', 'JMeter を実行したマシンの CPU（論理プロセッサ）の数です。', '', ''),
    @('ログ分析', '*', '最大ヒープ（Max memory）', 'MB', 'JMeter（Java）が使えるメモリの上限です。', '', 'スレッド数が多い場合や応答が大きい場合に不足すると、OutOfMemoryError が起き、結果が不正確になります。'),
    @('ログ分析', '*', 'ログの文字コード（file.encoding）', '－', 'JMeter の既定の文字コードです（日本語の Windows では MS932）。', '', ''),
    @('ログ分析', '*', 'JMX（Loading file）', '－', '実行した JMX のパスです。', '', ''),
    @('ログ分析', '*', 'ログの期間', '日時', 'ログの最初の行と最後の行の時刻です。', '', ''),
    @('ログ分析', '*', '全スレッドグループの起動', '日時', 'すべてのスレッドグループの起動が終わった時刻です。', '', ''),
    @('ログ分析', '*', 'テスト終了の通知', '日時', 'テストの終了がログに記録された時刻です。', '', '結果フォルダの jmeter.log は終了の直前に写しを取るため、空欄になることがあります。'),
    @('ログ分析', '*', 'レベル', '－', 'ログのレベルです（FATAL は、1 件以上ある場合だけ表示します）。', '', ''),
    @('ログ分析', 'ログレベル別', '件数', '行', 'そのレベルのログの行数です。', 'FATAL・ERROR が 1 件以上あれば、太字の警告色で表示します。', 'スタックトレースなど、続きの行は数えません。'),
    @('ログ分析', '*', '重要度', '重大 / 警告 / 注意 / 情報', '結果への影響の大きさです。メッセージの内容から判断しています。', '「重大」「警告」のメッセージから確認します。「情報」は結果に影響しません。', ''),
    @('ログ分析', '*', 'ロガー', '－', 'ログを出力した JMeter のクラス（o.a.j.～ など）です。', '', ''),
    @('ログ分析', '*', 'メッセージ（例）', '－', '同じ種類のメッセージのうち、最初の 1 件です。', '', '数字だけが違うメッセージは、同じ種類としてまとめます。'),
    @('ログ分析', 'WARN', '件数', '件', 'その種類のメッセージの件数です。', '', ''),
    @('ログ分析', '*', '最初', '時刻', 'その種類のメッセージが最初に出た時刻です。', '', ''),
    @('ログ分析', '*', '最後', '時刻', 'その種類のメッセージが最後に出た時刻です。', '', ''),
    @('ログ分析', '*', '説明・影響', '－', 'メッセージの意味と、結果への影響・対処です。', '', ''),
    @('ログ分析', 'summariser', '時刻', '時刻', '集計が出力された時刻です。', '', ''),
    @('ログ分析', 'summariser', '件数', '件', 'その区間に完了した件数です。', '', '画面操作・リクエスト・サブリクエストをまとめた件数です。'),
    @('ログ分析', '*', '区間(秒)', '秒', '集計した区間の長さです（既定は 30 秒）。', '', ''),
    @('ログ分析', '*', '件/秒', '件/秒', '1 秒あたりの件数です。', '', ''),
    @('ログ分析', '*', @('平均(ms)', '最小(ms)', '最大(ms)'), 'ms', 'その区間の応答時間の平均・最小・最大です（JMeter が整数に丸めた値）。', '', ''),
    @('ログ分析', '*', '動作中', 'スレッド', 'その時点で動いていたスレッドの数です。', '', ''),
    @('ログ分析', '*', '開始済み', 'スレッド', '起動したスレッドの累計です。', '', ''),
    @('ログ分析', '*', '終了済み', 'スレッド', '終了したスレッドの累計です。', '', ''),
    @('ログ分析', '*', '合計', '－', '試験全体の合計です。', '', ''),
    @('ログ分析', '*', 'テスト終了のログの行', '－', 'テスト終了処理がログに出力した行です。画面操作・リクエストの件数と失敗の件数、セッション切れの検出回数、ログインの成否、経過秒が分かります。', '', ''),
    # ---- 試験情報
    @('試験情報', '実行情報', '項目', '－', '実行方法・スレッド数・ログイン方式・接続先・終了したときの件数など、実行情報（run_info.txt）の項目です。', '', ''),
    @('試験情報', '実行情報', '値', '－', 'その項目の値です。', 'セッション切れの検出・ログイン失敗が 1 回以上の場合は、警告色で表示します。', ''),
    @('試験情報', '*', '種類', '－', 'ファイルの種類です。', '', ''),
    @('試験情報', '*', 'ファイル', '－', 'ファイルの名前です。', '', ''),
    @('試験情報', '*', 'サイズ(KB)', 'KB', 'ファイルの大きさです。', '', ''),
    @('試験情報', '*', '更新日時', '日時', 'ファイルの更新日時です。', '', ''),
    @('試験情報', '*', '使い方', '－', 'このレポートで使ったかどうかと、使わなかった場合の理由です。', '', ''),
    @('試験情報', '*', '件数・行数', '－', '読み込んだ件数です。', '', ''),
    @('試験情報', '*', '確認項目', '－', '件数を比べた相手のファイルと、比べた値です。', '', ''),
    @('試験情報', '*', '集計元', '件', '集計に使ったファイルの件数です。', '', ''),
    @('試験情報', '*', '比較先', '件', '比べたファイルの件数です。', '', ''),
    @('試験情報', '*', '結果', '一致 / 差あり / 参考', '照合の結果です。', '差ありの場合は、同じ実行の結果か、ファイルが途中で切れていないかを確認します。', ''),
    @('試験情報', '*', '項目', '－', '判定の基準・求め方の項目です。', '', ''),
    @('試験情報', 'このレポートの判定基準', '値', '－', 'このレポートで使った値です。', '', ''),
    @('試験情報', '*', '変更方法', '－', '値を変えるときに指定する、jmeter_report.bat のオプションです。', '', '「（固定）」の値は変更できません。'),
    @('試験情報', '*', '名前', '－', 'プロパティの名前です。', '', ''),
    @('試験情報', '実行時のプロパティ', '値', '－', 'プロパティの値です。', '', ''),
    @('試験情報', '*', 'プロパティファイルのパス', '－', 'jmeter の -q で読み込んだプロパティファイルのパスです。', '', ''),
    # ---- 周期・スパイク分析
    @('周期・スパイク分析', '判定のまとめ', '遅いリクエストの基準', '－', '「遅いリクエスト」とみなす応答時間の基準です。', '自動の場合、基準の値はリクエストごとに異なります（「遅いリクエストの内訳」の表の「遅いとみなす基準(ms)」）。', 'スパイクと周期を調べるための基準で、合否の判定には使いません。'),
    @('周期・スパイク分析', '判定のまとめ', '遅いリクエスト', '件', '遅いリクエストの件数・割合・平均応答時間です。', '', ''),
    @('周期・スパイク分析', '判定のまとめ', 'スパイク', '回', '遅いリクエストが 1 秒間に集中した時間（スパイク）の回数と長さ、スパイク中に集中した割合、応答時間です。1 秒間に 3 件以上、かつその秒の 10% 以上が遅く、偶然では起きにくい件数に達した時間を数えます。', '遅いリクエストの大半がスパイク中なら、ばらばらに遅いのではなく、ある時刻にまとめて遅くなっています。3 回以上で問題点（注意）に挙げます。', '間が 1 秒までの空きなら、1 回のスパイクとして数えます。'),
    @('周期・スパイク分析', '判定のまとめ', 'スパイクの周期', '秒', 'スパイクが一定の間隔で起きている場合の、その間隔です。間隔の 6 割以上が、周期の 1～4 倍（±5%）に当てはまる場合に周期とします。', '一定の周期は、定期的に動く処理（GC・コネクションプールの検査・監視の収集・バッチ・cron など）や、一定の時間で作り直す接続の手掛かりです。', 'スパイクが 4 回未満の場合は判断しません。検出できなかったスパイクがあると間隔が 2 倍・3 倍になるため、4 倍までを一致とみなします。'),
    @('周期・スパイク分析', '判定のまとめ', 'スパイクの時刻（毎分の何秒目か）', '秒', 'スパイクが起きた時刻の「秒」（毎分 0～59 秒）が、特定の秒（前後 1 秒を含む）に集まっているかを調べた結果です。6 割以上が集まる場合に「集中」とします。', '毎分同じ秒に起きている場合は、時刻に同期した定期処理が疑われます。同じ時刻のサーバ側のログ・メトリクスと突き合わせます。', '時刻は、JMeter を実行したマシンの時計です。サーバの時計とずれている場合は、補正して比べます。'),
    @('周期・スパイク分析', '判定のまとめ', '遅れの主な内訳', 'ms・%', '遅いリクエストが、同じリクエストの通常のときより何 ms 長くかかったかと、その差の内訳（接続・応答待ち・受信）です。', '応答待ちが大半ならサーバ側（AP・DB）の処理、接続が大半なら接続の確立（TCP・TLS・名前解決・ロードバランサ）、受信が大半なら応答の大きさ・帯域が要因です。', 'JTL に Latency 列がない場合は、内訳は計測できません。Connect 列がない場合は、応答待ちに接続の時間を含みます。'),
    @('周期・スパイク分析', '判定のまとめ', '新規接続との関係', '%', '遅いリクエストのうち、接続を新しく確立したリクエスト（Connect > 0）の割合と、リクエスト全体での割合です。', '50% 以上、かつ全体の 2 倍以上に偏っている場合は、接続の確立が遅さの原因です（問題点（注意））。', '接続がほとんど再利用されていない場合（新規接続が 95% 以上）は、判断できません。'),
    @('周期・スパイク分析', '*', 'スレッドごとの再接続の間隔', '秒', '同じスレッドで新規接続が起きた間隔と、JMeter の設定 httpclient4.time_to_live（接続を再利用できる最大の時間）との比較です。', '「一致します」の場合、JMeter は time_to_live を過ぎた接続を作り直しています。', 'time_to_live は、-J または -q のファイルで指定した値です（指定がなければ JMeter 5.6.3 の既定値 60,000 ms）。'),
    @('周期・スパイク分析', '判定のまとめ', 'JMeter 側の一時停止の兆候', '－', 'スパイクの前後で、リクエストの開始が途切れていないかを調べた結果です。開始の空白が 300 ms 以上、かつ通常の 4 倍以上のスパイクが、2 回以上かつ半数以上あれば「あり」とします。', '「あり」の場合、応答時間の遅れは JMeter（負荷をかける側）の一時停止（GC による一時停止（STW）・CPU 不足・仮想マシンの一時停止）によるものかもしれません。JMeter の GC ログ（環境変数 JVM_ARGS に -Xlog:gc*:file=gc.log:time,uptime を指定）と CPU を確認します。', 'スレッドが応答を待っていた時間の割合が 50% を超える場合は、サーバが遅いだけでも開始が途切れるため、判断しません。'),
    @('周期・スパイク分析', '*', '所見（番号付きの文）', '－', '「判定のまとめ」の数値から読み取れることを文章にしたものです。', '原因は、JMeter 側の一時停止、接続の確立（新規接続）、サーバの応答待ちの順に切り分けます。', 'JMeter の結果だけから分かる範囲の手掛かりです。原因を特定するには、同じ時刻のサーバ側のログ・メトリクスが必要です。'),
    @('周期・スパイク分析', '*', '遅いリクエスト数', '件', '遅いリクエストの件数です。', '', ''),
    @('周期・スパイク分析', '*', '遅いリクエストの割合', '%', '遅いリクエスト数 ÷ 件数です。', '「遅いリクエストの内訳」の表では、1% 以上の値を警告色で表示します。', ''),
    @('周期・スパイク分析', '*', '遅いとみなす基準(ms)', 'ms', 'この値以上のリクエストを、遅いリクエストとして数えます（自動の場合は、中央値の 2 倍と、中央値 + 200 ms の大きいほう）。', '', ''),
    @('周期・スパイク分析', '*', '遅い割合（スパイク中）', '%', 'スパイクの間に開始したリクエストのうち、遅いリクエストの割合です。', '10% 以上、かつスパイク以外の 3 倍以上の値（太字の警告色）は、スパイクで遅くなったリクエストです。', ''),
    @('周期・スパイク分析', '*', '遅い割合（スパイク以外）', '%', 'スパイク以外の時間に開始したリクエストのうち、遅いリクエストの割合です。', '', ''),
    @('周期・スパイク分析', '*', '遅いときの平均(ms)', 'ms', '遅いリクエストの平均応答時間です。', '', ''),
    @('周期・スパイク分析', '*', '通常の平均(ms)', 'ms', '遅いリクエストを除いた、平均応答時間です。', '', ''),
    @('周期・スパイク分析', '*', '通常との差(ms)', 'ms', '遅いときの平均 − 通常の平均です。', '', ''),
    @('周期・スパイク分析', '*', '差の内訳: 接続(ms)', 'ms', '接続の確立にかかった時間（Connect）の差です。', '差の大半を占める場合は、接続の確立が遅さの原因です。', 'JTL に Connect 列がない場合は「-」です。'),
    @('周期・スパイク分析', '*', '差の内訳: 応答待ち(ms)', 'ms', '送信してから最初の 1 バイトを受け取るまでの時間（Latency − Connect）の差です。', '差の大半を占める場合は、サーバ側の処理の停止・待ちが遅さの原因です。', 'JTL に Latency 列がない場合は「-」です。'),
    @('周期・スパイク分析', '*', '差の内訳: 受信(ms)', 'ms', '応答の残りを受け取る時間（応答時間 − Latency）の差です。', '差の大半を占める場合は、応答の受信（大きさ・帯域・送信の途中の停止）が遅さの原因です。', 'JTL に Latency 列がない場合は「-」です。'),
    @('周期・スパイク分析', '*', '新規接続の割合（遅いとき）', '%', '遅いリクエストのうち、新規接続（Connect > 0）の割合です。', '「新規接続の割合（全体）」より大きく偏っている場合は、接続の確立が遅さの原因です。', 'JTL に Connect 列がない場合は「-」です。'),
    @('周期・スパイク分析', '*', '新規接続の割合（全体）', '%', 'そのリクエストの全件のうち、新規接続（Connect > 0）の割合です。', '', 'JTL に Connect 列がない場合は「-」です。'),
    @('周期・スパイク分析', 'スパイクの一覧', 'No', '－', 'スパイクの番号（発生順）です。', '', '先頭の 200 回までを表示します。'),
    @('周期・スパイク分析', '*', '発生時刻', '日時', 'スパイクのピーク（遅いリクエストが最も多い 1 秒）の開始時刻です。', '同じ時刻のサーバ側のログ・メトリクスと突き合わせます。', ''),
    @('周期・スパイク分析', '*', '長さ(秒)', '秒', 'スパイクが続いた秒数です。', '', ''),
    @('周期・スパイク分析', '*', '前回からの間隔(秒)', '秒', '前のスパイクのピークからの秒数です。', '同じ値が続く場合は、周期的に起きています。', ''),
    @('周期・スパイク分析', '*', '毎分の何秒目か', '秒', '発生時刻の「秒」（0～59）です。', '', ''),
    @('周期・スパイク分析', 'スパイクの一覧', '件数', '件', 'スパイクの間に開始したリクエストの件数です。', '', ''),
    @('周期・スパイク分析', 'スパイクの一覧', '最大(ms)', 'ms', 'スパイクの間に開始したリクエストの、応答時間の最大値です。', '', ''),
    @('周期・スパイク分析', '*', '接続の平均(ms)', 'ms', '遅いリクエストの、接続の確立にかかった時間（Connect）の平均です。', '', 'JTL に Connect 列がない場合は「-」です。'),
    @('周期・スパイク分析', '*', '応答待ちの平均(ms)', 'ms', '遅いリクエストの、送信してから最初の 1 バイトを受け取るまでの時間（Latency − Connect）の平均です。', '', 'JTL に Latency 列がない場合は「-」です。'),
    @('周期・スパイク分析', 'スパイクの一覧', '新規接続の割合', '%', '遅いリクエストのうち、新規接続（Connect > 0）の割合です。', '', 'JTL に Connect 列がない場合は「-」です。'),
    @('周期・スパイク分析', '*', '開始の空白(ms)', 'ms', '続けて開始した 2 つのリクエストの、開始時刻の間隔の最大です（スパイクとその前後 1 秒の範囲）。', '300 ms 以上で、通常の秒より大きい場合は、JMeter 側の一時停止が疑われます。', ''),
    @('周期・スパイク分析', '*', '開始の途切れ', '●', '開始の空白が 300 ms 以上、かつ通常の秒の 4 倍以上のスパイクに ● を付けます。', '', ''),
    @('周期・スパイク分析', '*', '遅かったリクエスト（件数）', '－', 'そのスパイクで遅かったリクエスト（多い順に 3 つ）と件数です。', '', ''),
    @('周期・スパイク分析', '*', '時刻の秒ごとの、遅いリクエストの割合', '%', '時刻の秒（毎分 0～59 秒）ごとの、遅いリクエストの割合の縦棒グラフです。', '特定の秒だけ高い場合は、時刻に同期した定期処理が疑われます。', ''),
    @('周期・スパイク分析', '*', '秒（毎分）', '秒', '開始時刻の「秒」（毎分 0～59 秒）です。', '', ''),
    @('周期・スパイク分析', '毎分の何秒目か', '件数', '件', '試験全体で、その秒に開始したリクエストの件数です。', '', ''),
    @('周期・スパイク分析', '*', 'スパイクの回数', '回', 'その秒がピークになったスパイクの回数です。', 'スパイクの 3 割以上が集まる秒は、太字の警告色で表示します。', ''),
    @('周期・スパイク分析', '*', '間隔(秒)', '秒', 'スパイクのピークから、次のピークまでの秒数です。', '', ''),
    @('周期・スパイク分析', '*', '回数', '回', 'その間隔が現れた回数です。', '', ''),
    @('周期・スパイク分析', 'スパイクの間隔', '割合', '%', 'その間隔の回数 ÷ 間隔の総数です。', '', ''),
    @('周期・スパイク分析', '*', '新規接続の件数', '件', '接続を新しく確立したリクエスト（Connect > 0）の件数と、全体に対する割合です。', '', 'JTL に Connect 列がない場合は「-」です。'),
    @('周期・スパイク分析', '*', '再接続の間隔（スレッドごと）', '秒', '同じスレッドで新規接続が起きた間隔の、中央値・第 10～90 パーセンタイル・回数です。', '', ''),
    @('周期・スパイク分析', '*', 'httpclient4.time_to_live', 'ms', 'JMeter が接続を再利用できる最大の時間です。これを過ぎた接続は、次のリクエストの前に作り直します。', '', '-J または -q のファイルで指定した値です（指定がなければ JMeter 5.6.3 の既定値 60,000 ms）。'),
    @('周期・スパイク分析', '*', 'time_to_live と一致する間隔の割合', '%', '再接続の間隔のうち、time_to_live に近いもの（0.95 倍～1.25 倍 + 5 秒）の割合です。', '高い場合、新規接続のほとんどは time_to_live による作り直しです。', ''),
    @('周期・スパイク分析', '*', '遅いリクエストの間隔（スレッドごと）', '秒', '同じスレッドで遅いリクエストが起きた間隔の、中央値・第 10～90 パーセンタイル・回数です。', '再接続の間隔と同じ程度なら、各スレッドの再接続のたびに遅くなっている可能性があります。', ''),
    @('周期・スパイク分析', '*', '応答時間（1 秒ごと・ms）', 'ms', '1 秒ごとの平均と最大の応答時間の折れ線グラフです（スパイクが最も多い 10 分間）。', '最大の線が一定の間隔で跳ね上がる場合は、周期的なスパイクです。', ''),
    @('周期・スパイク分析', '*', '遅いリクエスト数（1 秒ごと）', '件', '1 秒ごとの、遅いリクエストの件数の縦棒グラフです。', '', ''),
    @('周期・スパイク分析', '1 秒ごとの推移', '時刻', '時刻', 'その 1 秒の開始時刻です。', '', ''),
    @('周期・スパイク分析', '1 秒ごとの推移', '件数', '件', 'その 1 秒に開始したリクエストの件数です。', '', ''),
    @('周期・スパイク分析', '1 秒ごとの推移', '平均(ms)', 'ms', 'その 1 秒に開始したリクエストの平均応答時間です。', '', ''),
    @('周期・スパイク分析', '1 秒ごとの推移', '最大(ms)', 'ms', 'その 1 秒に開始したリクエストの、応答時間の最大値です。', '', ''),
    @('周期・スパイク分析', '*', '新規接続', '件', 'その 1 秒に開始したリクエストのうち、新規接続（Connect > 0）の件数です。', '', 'JTL に Connect 列がない場合は「-」です。'),
    @('周期・スパイク分析', '1 秒ごとの推移', 'スパイク', '●', 'スパイクの秒に ● を付けます。', '', '')
)
# パーセンタイルの列（列名の数字ごとに説明を作る）
foreach ($x in @('75', '90', '95', '99', '99.9')) {
    $script:ItemDescs += , @('*', '*', ($x + '%tile(ms)'), 'ms', ('全体の ' + $x + '% がこの値以下になる応答時間（第 ' + $x + ' パーセンタイル）です。全件を短い順に並べ、位置 = ' + $x + ' ×（件数 + 1）÷ 100 の前後の値から、直線補間で求めます（JMeter の HTML レポートと同じ方法）。'),
        '', 'JMeter の HTML レポートは、ラベルごとに直近の 20,000 件だけで計算します。件数が 20,000 件を超えると、値が異なります。')
}
# 説明の中の {P} などを、このレポートの作成に使った値に置き換えるための表
function Get-ItemVars($Rep) {
    $o = $Rep.Opt
    return @{ '{P}' = [string]$o.Pct; '{P2}' = $(if ($o.Pct -eq 99) { '95' } else { '99' }); '{RT}' = (Format-Limit $o.RtLimit); '{RT80}' = (Format-Limit ($o.RtLimit * 0.8))
        '{ERR}' = $o.ErrLimit.ToString($script:Inv); '{SEC}' = [string]$Rep.A.BucketSec }
}
# レポートの各シートの記録 → 出力項目一覧の行（シートの順・シートの上から順。同じ表の同じ項目は 1 行にまとめる）
function Get-ItemRows($book, $Rep) {
    $vars = Get-ItemVars $Rep
    $descs = [ScrnArr+ItemDescriptions]::new($script:ItemDescs)
    $P = [int]$Rep.Opt.Pct
    $rows = [System.Collections.Generic.List[object]]::new()
    foreach ($sh in $book.Sheets) {
        # 集計の単位はシートで違う（画面操作 / リクエスト / サブリクエスト）。Apdex のしきい値も単位で違う
        $vars['{UNIT}'] = $(if (@('リクエスト別統計', '周期・スパイク分析', 'エラー分析') -contains $sh.Name) { 'リクエスト' } elseif ($sh.Name -eq '埋め込みリソース') { 'サブリクエスト' } else { $Rep.Unit })
        $unitData = if ($vars['{UNIT}'] -eq '画面操作') { $Rep.D } else { $Rep.DReq }
        $vars['{T}'] = Format-Limit $unitData.ApdexT
        $vars['{F}'] = Format-Limit $unitData.ApdexF
        $groups = $sh.Items.Groups()
        $first = $true
        foreach ($g in $groups) {
            # 表の名前: 見出しが 1 つならその見出し（レポートの表記）、同じ形の表が複数なら一覧での名前
            $sec = $g.SectionKey
            if ($g.Sections.Count -eq 1 -and $g.Sections[0]) { $sec = $g.Sections[0] }
            # 項目名: レポートの表記。列名がラベル・応答コードなどで変わる列は、一覧での名前と実際の列名（先頭の 6 つ）
            $name = $g.Labels[0]
            if ($g.Labels.Count -gt 1 -or $g.Key.EndsWith('の列', $script:Ord)) {
                $count = [Math]::Min(6, $g.Labels.Count)
                $more = ''
                if ($g.Labels.Count -gt $count) { $more = ' ほか ' + ($g.Labels.Count - $count) + ' 列' }
                $name = $g.Key + "`n（" + ($g.Labels.GetRange(0, $count) -join '・') + $more + '）'
            }
            $e = $descs.Find($sh.Name, $g.SectionKey, $g.Key, $vars)
            $missing = ($null -eq $e)
            $unit = '－'; $desc = '（説明が未登録です）'; $point = ''; $caut = ''
            if (-not $missing) { $unit, $desc, $point, $caut = $e }
            # 判定に使うパーセンタイルの列（リクエスト別統計・応答時間分布）は、そのことを見方に加える
            if (($sh.Name -eq '画面別統計' -or $sh.Name -eq 'リクエスト別統計' -or $sh.Name -eq '応答時間分布') -and ($g.Key.StartsWith($P.ToString() + '%tile', $script:Ord) -or ($P -eq 50 -and $g.Key -eq '中央値(ms)'))) {
                $point = '合否の判定に使う値です。基準（' + $vars['{RT}'] + ' ms 以下）を超えた値は、太字の警告色で表示します。' + $point
            }
            $rows.Add(@{ Sheet = $sh.Name; First = $first; Sec = $sec; Name = $name; Kind = $g.Kind; Unit = $unit; Desc = $desc; Point = $point; Caution = $caut; Ref = $g.Position; Missing = $missing; Key = $g.Key })
            $first = $false
        }
        if ($groups.Count -eq 0) {
            # 項目を出力していないシート（jmeter.log がないなど）は、その理由（目次の内容）を 1 行で示す
            $rows.Add(@{ Sheet = $sh.Name; First = $true; Sec = '－'; Name = '（項目なし）'; Kind = '－'; Unit = '－'; Desc = ($sh.Toc -join '、'); Point = ''; Caution = ''; Ref = ''; Missing = $false; Key = '' })
        }
    }
    return , $rows
}
# 出力項目一覧のブック（概要・項目一覧）を作る
function Build-ItemBook($book, $Rep, [string]$reportName) {
    $rows = Get-ItemRows $book $Rep
    $ib = New-Book ('JMeter 画面テスト結果レポート 出力項目一覧 ' + $reportName)
    $sub = $Rep.TitleLine
    # ---------------------------------------------------------------- 概要
    $sh = New-Sheet $ib '概要'
    $sh.TabColor = $script:CAccent
    $sh.Landscape = $false
    SetW $sh 1 1.6
    SetWs $sh 2 @(18, 12, 10, 14, 58)
    $last = 6
    SetC $sh 1 2 'JMeter 画面テスト結果レポート　出力項目一覧' 'cover'
    SetH $sh 1 36
    SetM $sh 2 2 2 $last $sub 'n.s9.wrap'
    $r = 4
    $r = H2 $sh $r 'この資料について' $last
    foreach ($t0 in @(
            ('レポート「' + $reportName + '」に出力した表・グラフ・項目の一覧です。それぞれの意味・求め方・見方をまとめています。'),
            'レポートに書き込んだ内容から作っているため、この結果にない表・列（画面操作の記録がない場合の画面別統計、エラーがない場合の表、JTL にない列など）は載りません。',
            '説明の中の数値（判定の基準・パーセンタイル・Apdex のしきい値など）は、このレポートで使った値です。',
            ('問題点の判定条件・用語・よくある問題と対策は、説明書「' + $script:GuideName + '.xlsx」（jmeter_report.bat -Guide で出力）を参照してください。'))) {
        SetM $sh $r 2 $r $last $t0 'n.wrap.top'
        $r++
    }
    $r++
    $r = H2 $sh $r '対象のレポート' $last
    $kvs = [System.Collections.Generic.List[object]]::new()
    $kvs.Add(@('レポートのファイル', $reportName))
    foreach ($ov in $Rep.Overview) { if ($ov[0] -eq 'テストプラン' -or $ov[0] -eq '構成' -or $ov[0] -eq 'RUN ID') { $kvs.Add(@($ov[0], [string]$ov[1])) } }
    $kvs.Add(@('作成日時', (Get-Date).ToString('yyyy/MM/dd HH:mm', $script:Inv)))
    $kvs.Add(@('判定の基準', ('エラー率 ' + ([double]$Rep.Opt.ErrLimit).ToString($script:Inv) + '% 以下・' + $Rep.Opt.Pct + '%tile ' + (Format-Limit $Rep.Opt.RtLimit) + ' ms 以下・Apdex 満足 ' + (Format-Limit $Rep.D.ApdexT) + ' ms / 許容 ' + (Format-Limit $Rep.D.ApdexF) + ' ms')))
    foreach ($kv in $kvs) { KV $sh $r 2 3 4 $last $kv[0] $kv[1]; $r++ }
    $vst = 'kvv.wb'
    if ($Rep.Verdict.Level -eq '合格') { $vst = 'kvv.nvb' }
    KV $sh $r 2 3 4 $last '総合判定' $Rep.Verdict.Level $vst
    $r += 2
    # シート別の件数（項目一覧の各シートの先頭の行へのリンク）
    $r = H2 $sh $r 'シート別の出力項目' $last
    $sum = [System.Collections.Generic.List[object]]::new()
    $no = 1
    foreach ($sh2 in $book.Sheets) {
        $sr = @($rows | Where-Object { $_.Sheet -eq $sh2.Name })
        $secs = @($sr | Where-Object { $_.Kind -ne '－' } | ForEach-Object { $_.Sec } | Select-Object -Unique)
        $cnt = @($sr | Where-Object { $_.Kind -ne '－' }).Count
        # 出力した内容: シートの目次の記録（サマリーは目次を持たないため、出力した表の見出し）
        $what = $sh2.Toc -join '、'
        if (-not $what) { $what = $secs -join '、' }
        $sum.Add(@($sh2.Name, $secs.Count, $cnt, $(if ($sr.Count -le 1) { 'No.' + $no } else { 'No.' + $no + ' ～ ' + ($no + $sr.Count - 1) }), $what))
        $no += $sr.Count
    }
    $tb = Write-Table $sh $r 2 @((Col 'シート'), (Col '表・グラフ' 'int' 'c'), (Col '項目' 'int' 'c'), (Col '項目一覧の行' '' 'c'), (Col '出力した内容' '' '' 1 $true)) $sum
    $sumTop = $tb.FirstRow
    $r = $tb.NextRow
    $r = Note $sh ($r - 1) 'シート名をクリックすると、項目一覧の、そのシートの先頭の行へ移動します。同じ表に繰り返し出てくる項目は、1 項目として数えています。' $last
    $r++
    $r = H2 $sh $r '項目一覧の列' $last
    $tb = Write-Table $sh $r 2 @((Col '列' '' '' 2), (Col '内容' '' '' 3 $true)) @(
        @('シート', 'レポートのシート名（シートの並び順）。'),
        @('表・グラフ', 'その項目がある表・グラフの見出し。同じ形の表が複数ある場合は、まとめた名前。'),
        @('項目（レポートの表記）', '表の列の見出し・指標の名前・グラフのタイトルなど、レポートに表示されている文字。列名が画面操作や応答コードになっている列は、まとめた名前と、実際の列名（先頭の 6 つ）。'),
        @('種類', '列（表の列）、項目（項目名と値の行）、指標（主要指標のタイル）、グラフ、判定項目（判定基準と結果の行）、行（合計の行）、判定（総合判定）、文章。'),
        @('単位', '値の単位（ms はミリ秒、KB は 1,024 バイト）。文字の項目は「－」。'),
        @('説明（意味・求め方）', '項目の意味と、値の求め方。'),
        @('見方・目安', '値の読み方、判定の基準、確認すること。'),
        @((Cv '注意点' 'wb'), (Cv '読み間違えやすい点、値がない場合の表示、表示する件数の上限など（バーガンディの文字）。' 'w')),
        @('位置', 'その項目が最初に出てくるセル（列の見出し・項目名・グラフの左上）。'))
    $r = $tb.NextRow
    $r = H2 $sh $r '文字の色・表記' $last
    $tb = Write-Table $sh $r 2 @((Col '表記' '' '' 2 $true), (Col '意味' '' '' 3 $true)) @(
        @('濃いグレーの文字', '通常の値・説明。'),
        @((Cv 'ミッドナイトネイビーの文字・見出し' 'nv'), '見出し・アクセント・リンク。各シートの先頭の行のシート名もこの色です。'),
        @((Cv 'バーガンディの文字' 'wb'), '注意点・警告（説明が未登録の項目も太字のこの色）。'))
    $r = $tb.NextRow
    # ---------------------------------------------------------------- 項目一覧
    $sh2 = New-Sheet $ib '項目一覧'
    $last2 = 11
    $r2 = Sheet-Header $sh2 'レポートの出力項目一覧' $sub ('レポート「' + $reportName + '」に出力した項目を、シートの上から順に並べています。同じ表に繰り返し出てくる項目は、1 行にまとめています。説明の中の数値は、このレポートで使った値です。') $last2
    SetWs $sh2 2 @(5, 11, 24, 24, 7.5, 12, 50, 40, 32, 7)
    $data = [System.Collections.Generic.List[object]]::new()
    $no = 1
    $firstRow = @{}
    foreach ($x in $rows) {
        $shName = $x.Sheet
        if ($x.First) { $shName = Cv $x.Sheet 'nv' }
        $desc = $x.Desc
        if ($x.Missing) { $desc = Cv $x.Desc 'wb' }
        $caut = $x.Caution
        if ($caut) { $caut = Cv $caut 'w' }
        $data.Add(@($no, $shName, $x.Sec, $x.Name, $x.Kind, $x.Unit, $desc, $x.Point, $caut, $x.Ref))
        if ($x.First) { $firstRow[$x.Sheet] = $no }
        $no++
    }
    $tb = Write-Table $sh2 $r2 2 @((Col 'No' 'int' 'c'), (Col 'シート' '' '' 1 $true), (Col '表・グラフ' '' '' 1 $true), (Col '項目（レポートの表記）' '' '' 1 $true), (Col '種類' '' 'c'), (Col '単位' '' 'c' 1 $true),
        (Col '説明（意味・求め方）' '' '' 1 $true), (Col '見方・目安' '' '' 1 $true), (Col '注意点' '' '' 1 $true), (Col '位置' '' 'c')) $data
    $sh2.FreezeRows = $tb.HeaderRow
    $sh2.PrintRows = '$' + $tb.HeaderRow + ':$' + $tb.HeaderRow
    if ($data.Count -gt 0) { $sh2.Filter = (CRef $tb.HeaderRow 2) + ':' + (CRef $tb.LastRow $last2) }
    # 概要のシート名 → 項目一覧のそのシートの先頭の行
    $rr = $sumTop
    $ri = 0
    foreach ($s0 in $book.Sheets) {
        $lst = if (($ri % 2) -eq 1) { 'td.link.z' } else { 'td.link' }
        SetC $sh $rr 2 $s0.Name $lst
        if ($firstRow.ContainsKey($s0.Name)) { $sh.Links.Add(@((CRef $rr 2), '項目一覧', (CRef ($tb.HeaderRow + $firstRow[$s0.Name]) 2), $s0.Name)) }
        $rr++
        $ri++
    }
    $missing = @($rows | Where-Object { $_.Missing } | ForEach-Object { $_.Sheet + ' / ' + $_.Key })
    return @{ Book = $ib; Count = $rows.Count; Missing = $missing }
}

# ============================================================================= 説明書（レポートの各数値項目の説明）
function Guide-Table($sh, [int]$r, $cols, $data) {
    $rows = [System.Collections.Generic.List[object]]::new()
    foreach ($d0 in $data) { $rows.Add($d0) }
    $tb = Write-Table $sh $r 2 $cols $rows
    return $tb
}
# 説明書（レポートの各数値項目の意味・算出方法・見方）のブックを作る
function Build-Guide {
    $book = New-Book 'JMeter 画面テスト結果レポート 指標の説明書'
    $sub = 'jmeter_report.ps1 v' + $script:Version + ' が出力する Excel レポート（画面テスト）の説明書'
    # ---------------------------------------------------------------- 表紙
    $sh = New-Sheet $book '表紙'
    $sh.TabColor = $script:CAccent
    SetW $sh 1 1.6
    SetWs $sh 2 @(6, 24, 26, 26, 26, 26)
    $last = 7
    SetC $sh 2 2 'JMeter 画面テスト結果レポート　指標の説明書' 'cover'
    SetH $sh 2 36
    SetM $sh 3 2 3 $last $sub 'n.s11'
    $r = 5
    $r = H2 $sh $r 'この説明書について' $last
    foreach ($t0 in @(
            'jmeter_scrn_tool で生成した画面テストの JMX を JMeter の GUI で実行した結果（JTL・ログ・実行情報）から、jmeter_report.ps1 で作成した「JMeter 画面テスト結果レポート」の、各シート・各数値項目の意味、算出方法、判定の基準と見方をまとめたものです。',
            '結果は「画面操作」（画面一覧の画面ID・画面名・操作が同じ行のまとまり = JMeter の Transaction Controller。ラベル S01_画面ID_画面名_操作）、「リクエスト」（画面一覧の 1 行 = 1 つの HTTP リクエスト。ラベル S01-1_リクエスト名）、「サブリクエスト」（リクエストの中で取得したリダイレクト先・埋め込みリソース。ラベル S01-1_リクエスト名-0 …）の 3 つに分けて集計し、同じ時間を二重に数えません。',
            'サマリーの判定（エラー率・応答時間・Apdex）は画面操作の単位で行います。画面操作の行がない JTL（Transaction Controller を外した JMX の結果など）は、リクエストの単位で判定します。',
            'Excel・追加モジュールは不要です（Windows 11 の Windows PowerShell 5.1 / PowerShell 7 で動作）。')) {
        SetM $sh $r 2 $r $last $t0 'n.wrap.top'
        $r++
    }
    $r++
    $r = H2 $sh $r 'レポートの作り方' $last
    $tb = Guide-Table $sh $r @((Col '実行するコマンド（Windows 11）' '' '' 3 $true), (Col '内容' '' '' 3 $true)) @(
        @('.\jmeter_report.bat', '引数なしで起動すると選択ダイアログを開きます。output フォルダの配下から結果フォルダ（results\JMX名_日時）を自動で認識し、選んだ結果のレポートを reports フォルダに出力します（-Select -i <フォルダ> で探す場所を指定できます）。'),
        @('.\jmeter_report.bat -i output\results\scrn_test_20261218_100000', '結果フォルダからレポートを作成します。レポートは結果フォルダに JMeter_Scrn_Report_<RUN ID>.xlsx（と出力項目一覧 _Items.xlsx）として出力します。'),
        @('.\jmeter_report.bat -i output\results', '結果ファイルのないフォルダを指定すると、その中の最も新しい結果フォルダ（直前の試験）を使います。'),
        @('.\jmeter_report.bat -i output\results\...\result.jtl -o C:\work\report.xlsx', 'JTL ファイルを直接指定し、出力先を指定します（ほかのファイルは JTL と同じフォルダから探します）。'),
        @('.\jmeter_report.bat -i <結果フォルダ> -Percentile 95 -ResponseTimeLimit 2000 -ErrorRateLimit 0.5', '判定の基準を変更します（既定: 画面操作の 90%tile 3,000 ms 以下・エラー率 1% 以下）。-ApdexSatisfied / -ApdexTolerated（Apdex のしきい値）、-Interval（時系列の間隔の秒）、-Title（テストプラン名）も指定できます。'),
        @('.\jmeter_report.bat -i <結果フォルダ> -Base64', 'レポート・出力項目一覧と一緒に、それぞれの Base64 文字列（<ファイル名>_base64.txt）も出力します。'),
        @('.\jmeter_report.bat -i <結果フォルダ> -SlowThreshold 800', '周期・スパイク分析で「遅いリクエスト」とみなす応答時間を ms で指定します（既定: 同じリクエストの中央値の 2 倍以上、かつ中央値より 200 ms 以上長いもの）。'),
        @('.\jmeter_report.bat -Guide', ('この説明書（docs\' + $script:GuideName + '.xlsx）と、その Base64 文字列（docs\' + $script:GuideName + '_base64.txt）を出力します（-o で出力先を変更）。')))
    $r = $tb.NextRow
    $r = H2 $sh $r '読み方の要点' $last
    $k = 1
    foreach ($t0 in @(
            'まず「サマリー」シートの総合判定（合格 / 要確認 / 不合格）と「判定基準と結果」を確認します。総合判定は、問題点の重要度（重大 → 不合格、警告 → 要確認）から決まります。',
            '不合格・要確認の場合は「問題点・リスクと推奨対応」で、根拠の数値・対象の画面操作・推奨される対応を確認します。',
            '「画面別統計」で、画面操作ごとの応答時間（利用者が 1 回の操作で待つ時間）を確認します。遅い画面操作は「画面操作の内訳（リクエスト）」で、どのリクエスト（画面本体・Ajax）が時間を使っているかを、さらに「埋め込みリソース」シートで画像・CSS・JavaScript・リダイレクトの時間を確認します。',
            '画面テストのエラーは HTTP 200 のまま起きることが多いため、「エラー分析」シートの分類（セッション切れ・エラー画面の検出・画面検証エラー）を確認します。セッション切れ・ログインの失敗はサマリーの問題点にも表示します。',
            '応答時間は平均だけでなく、パーセンタイル（90%tile など）で判断します。平均は一部の遅い操作に引っ張られ、多くの利用者の体感とずれるためです。',
            '「時系列」シートで、問題が起きた時刻（応答時間の増加・エラーの集中・スループットの低下）を特定し、同じ時刻のサーバ側のログ・リソースの監視結果と突き合わせます。GUI の「停止」で終了した試験は、停止した時刻に中断のエラーが出ることがあります。',
            '件数が少ない画面操作（30 件未満）の統計値、特にパーセンタイルは参考値です。',
            '応答時間が一定の間隔（約 1 分ごとなど）で悪化して見える場合は、「周期・スパイク分析」シート（リクエストの単位）で、スパイクの周期・時刻（毎分の何秒目か）、遅れの内訳（接続・応答待ち・受信）、新規接続と JMeter の再接続の関係、JMeter 側の一時停止の兆候を確認します。')) {
        SetM $sh $r 2 $r $last ([string]$k + '. ' + $t0) 'n.wrap.top'
        $r++
        $k++
    }
    $r++
    $r = H2 $sh $r '文字の色・表記' $last
    $tb = Guide-Table $sh $r @((Col '表記' '' '' 2 $true), (Col '意味' '' '' 4 $true)) @(
        @('濃いグレーの文字', '通常の値・説明。'),
        @((Cv 'ミッドナイトネイビーの文字・見出し' 'nv'), '見出し・アクセント。判定の「OK」「合格」もこの色です。'),
        @((Cv 'バーガンディの文字' 'wb'), '警告・注意。基準を超えた値、判定の「NG」「注意」「要確認」「不合格」、重要度の「重大」「警告」「注意」。'),
        @('S01_… / S01-1_… / S01-1_…-0', '画面操作（S + 画面操作の番号_画面ID_画面名_操作）/ リクエスト（画面操作の番号-リクエストの番号_リクエスト名）/ サブリクエスト（リクエストのラベル-番号。リダイレクトの各段・埋め込みリソース）のラベル。'),
        @('ms / 件/秒 / 件/分 / KB/秒', '応答時間はミリ秒（1,000 ms = 1 秒）、スループットは 1 秒あたりの件数（画面操作は 1 分あたりの件数）、通信量は 1 秒あたりのキロバイト（1 KB = 1,024 バイト）。'),
        @('X%tile（パーセンタイル）', '全体の X% の画面操作（リクエスト）がこの値以下だったことを示す応答時間（例: 90%tile = 3,000 ms なら、90% の操作が 3 秒以内）。'))
    $r = $tb.NextRow
    $r = H2 $sh $r 'シートの一覧（この説明書）' $last
    $toc = @(
        @('レポートの構成', 'レポートの各シートの内容・出力する条件・入力・見るポイント'),
        @('基本指標', '件数・エラー率・応答時間・パーセンタイル・スループット・Latency・Connect・Apdex など、すべてのシートで使う指標の算出方法と見方'),
        @('画面テストの指標', '画面操作・リクエスト・サブリクエストの分け方、画面操作の応答時間、埋め込みリソース、セッション切れ・ログイン、エラーの分類、実行情報'),
        @('判定ロジック', '総合判定・画面操作ごとの判定・問題点（重大 / 警告 / 注意）の判定条件と既定値、変更方法、推奨される対応'),
        @('シート別の項目', 'レポートの各シート・各表の列ごとの説明'),
        @('入力ファイル', 'レポートが読み込むファイル（JTL・ログ・実行情報・HTML レポート）と、その出力元・形式・使い方'),
        @('よくある問題と対策', '数値の傾向から考えられる原因と、確認すること・対策'),
        @('用語集', '画面テスト・JMeter の用語'))
    $tb = Guide-Table $sh $r @((Col 'シート' '' '' 2), (Col '内容' '' '' 4 $true)) $toc
    $rr = $tb.FirstRow
    $ri = 0
    foreach ($e in $toc) { $lst = if (($ri % 2) -eq 1) { 'td.link.z' } else { 'td.link' }; SetM $sh $rr 2 $rr 3 $e[0] $lst; $sh.Links.Add(@((CRef $rr 2), $e[0])); $rr++; $ri++ }
    $r = $tb.NextRow
    $r = H2 $sh $r 'Base64 文字列からの復元' $last
    $r = Note $sh $r ('この説明書は、GitHub のコピーボタン（Copy raw file）でコピーした文字列から復元できるよう、同じフォルダに ' + $script:GuideName + '_base64.txt（Base64・改行なしの 1 行）も出力しています。貼り付けた文字列から xlsx に戻すには、次のいずれかを実行します。') $last 'n.wrap'
    $tb = Guide-Table $sh $r @((Col '方法' '' '' 2 $true), (Col 'コマンド' '' '' 4 $true)) @(
        @('同梱のデコードスクリプト', ('.\jmeter_base64_decode.bat docs\' + $script:GuideName + '_base64.txt（Windows PowerShell 5.1。-Clipboard でクリップボードから復元）')),
        @('PowerShell（クリップボードから）', ('[IO.File]::WriteAllBytes("$PWD\' + $script:GuideName + '.xlsx", [Convert]::FromBase64String((Get-Clipboard -Raw).Trim()))')),
        @('PowerShell（貼り付けたファイルから）', ('[IO.File]::WriteAllBytes("$PWD\' + $script:GuideName + '.xlsx", [Convert]::FromBase64String((Get-Content .\' + $script:GuideName + '_base64.txt -Raw).Trim()))')),
        @('コマンドプロンプト', ('certutil -decode ' + $script:GuideName + '_base64.txt ' + $script:GuideName + '.xlsx')))
    $r = $tb.NextRow
    # ---------------------------------------------------------------- レポートの構成
    $sh = New-Sheet $book 'レポートの構成'
    $last = 7
    $r = Sheet-Header $sh 'レポートの構成（シートごとの内容）' $sub 'レポートのシートは次の順に並びます。各シートの表・グラフは、その結果にある内容だけを出力します（例: 画面別統計は画面操作の行がある場合、埋め込みリソースはサブリクエストがある場合、応答時間の内訳は JTL に Latency 列がある場合、エラーの種類別・エラーの例はエラーがある場合、ログ分析は jmeter.log がある場合）。サマリーの「シートの構成」と各シートの説明文には、実際に出力した内容だけを表示します。' $last
    SetWs $sh 2 @(14, 14, 40, 30, 44, 8)
    $tb = Guide-Table $sh $r @((Col 'シート' '' '' 1 $true), (Col '出力する条件' '' 'c' 1 $true), (Col '内容' '' '' 1 $true), (Col '主な入力ファイル' '' '' 1 $true), (Col '見るポイント' '' '' 2 $true)) @(
        @('サマリー', '常に', '総合判定（合格 / 要確認 / 不合格）と判定の理由、試験の概要（テストプラン・実行方法・負荷の条件・ログイン方式・画面操作 / リクエスト / サブリクエストの件数）、主要指標（8 つのタイル）、判定基準と結果、ポイント（数値から読み取れること）、問題点・リスクと推奨対応、画面操作別の結果（概要）、シートの構成（リンク）。', 'すべて', '総合判定 → 判定基準と結果の NG → 問題点の「重大」「警告」の順に確認します。ポイントは試験の要約として報告書に転記できます。'),
        @('画面別統計', '画面操作の行がある場合', '画面操作（Transaction Controller）ごとの件数・エラー・応答時間（平均・最小・中央値・90/95/99%tile・最大・標準偏差）・スループット（件/分）・Apdex・判定とグラフ、画面操作の内訳（画面操作を構成するリクエストの平均応答時間と割合）。', 'result.jtl', '判定が NG・注意の画面操作と、その内訳で割合の大きいリクエスト。利用者の待ち時間に直結する値です。'),
        @('リクエスト別統計', '常に', 'リクエスト（ラベル）ごとの件数・エラー・応答時間・スループット・通信量・Latency・Connect・Apdex・判定、応答時間の内訳（接続・応答待ち・受信）のグラフ、スレッドグループ（起動数・ランプアップ・最大スレッド数）。', 'result.jtl・jmeter.log', 'エラーの多いリクエスト、遅いリクエスト。内訳の応答待ちが大きければサーバ側の処理が要因です。'),
        @('埋め込みリソース', 'サブリクエストがある場合', '埋め込みリソース（画像・CSS・JavaScript・フォント）とリダイレクトの各段の、種類別の集計とサブリクエスト別の集計（応答時間の合計が長い順・上位 50 件）。', 'result.jtl（サブ結果の行）', '404 などのエラーのリソース、時間の合計が大きいリソース（キャッシュ・圧縮・画像の最適化の候補）、外部サイトのリソース。'),
        @('時系列', '常に', '一定間隔（自動: 300 区間以内になる 1 秒～1 時間）ごとの件数・スループット（画面操作は件/分）・エラー・応答時間（平均・90/95%tile・最大）・スレッド数・通信量とグラフ、画面操作別の平均応答時間の推移。', 'result.jtl', '応答時間の増加・エラーの集中・スループットの低下が起きた時刻。ランプアップ中と定常状態の違い。'),
        @('周期・スパイク分析', '常に（リクエストの単位）', '遅いリクエストが 1 秒間に集中した時間（スパイク）の検出と、その周期・時刻（毎分の何秒目か）、遅れの内訳、新規接続との関係、スレッドごとの再接続の間隔、JMeter 側の一時停止の兆候、リクエスト別の内訳、スパイクの一覧とグラフ。', 'result.jtl・jmeter.log', '応答時間が一定の間隔で悪化して見える場合の原因の切り分け（サーバ側の定期処理・接続の作り直し・JMeter 側の停止）。'),
        @('応答時間分布', '常に', '画面操作別のパーセンタイル（中央値～99.9%tile）・ばらつき（99%tile ÷ 中央値）・基準以内の割合、基準内で成功した割合と成否の内訳、全体と画面操作別の度数分布（10 区分）とグラフ、Apdex（満足・許容・不満の件数）。', 'result.jtl', '分布の偏り（一部だけ遅い）と、基準を満たす操作の割合。'),
        @('エラー分析', '常に', 'エラーの種類別（分類・応答コード・メッセージ・件数・発生したリクエスト・最初と最後の時刻）、リクエスト別・分類別のエラー件数、応答コードの内訳、エラーの例、エラーの詳細（リクエスト・応答本文・検証の結果）。', 'result.jtl・error_detail.xml・scrn_result.log', 'エラーの分類から原因を切り分けます（セッション切れ・エラー画面・画面検証エラー・HTTP 4xx / 5xx・タイムアウト）。エラーの詳細の応答本文で、実際に返った画面を確認します。'),
        @('ログ分析', 'jmeter.log がある場合', 'jmeter.log の実行環境、ログレベル別の件数、WARN / ERROR の種類別の件数と説明・影響、定期サマリー（summariser）の推移、テスト終了のログ。', 'jmeter.log（結果フォルダの写し）', 'ERROR・FATAL の有無、[セッション切れ検出]・[ログイン失敗]・[変数加算] の警告、スクリプトのエラー。'),
        @('試験情報', '常に', '実行情報（run_info.txt: 実行方法・開始と終了・スレッド数・ループ回数・ログイン方式・接続先・件数・セッション切れ・ログインの成否）、入力ファイルの一覧、データの照合、このレポートの判定基準、実行時のプロパティ。', 'run_info.txt・各ファイル', 'レポートが正しいファイルから作られているか（データの照合が「一致」か）と、試験の条件。'))
    # ---------------------------------------------------------------- 基本指標
    $sh = New-Sheet $book '基本指標'
    $last = 9
    $r = Sheet-Header $sh '基本指標（すべてのシートで使う数値項目）' $sub '各指標は JTL（全件の結果）から計算した値です（JMeter の HTML レポートは直近 20,000 件で計算するため、件数が多いとパーセンタイルが異なることがあります）。画面操作・リクエスト・サブリクエストは、それぞれ別に計算します（画面テストの指標シート）。' $last
    SetWs $sh 2 @(5, 18, 18, 8, 40, 36, 36, 36)
    $sh.FreezeRows = 5
    $tb = Guide-Table $sh $r @((Col 'No' 'int' 'c'), (Col '項目（レポートの表記）' '' '' 1 $true), (Col 'JMeter での表記' '' '' 1 $true), (Col '単位' '' 'c' 1 $true), (Col '算出方法' '' '' 1 $true),
        (Col '意味・見方' '' '' 1 $true), (Col '目安・判断のポイント' '' '' 1 $true), (Col '注意点' '' '' 1 $true)) @(
        @(1, '件数', 'Samples / sampleCount / # Samples', '件', 'JTL の行数（1 行 = 1 回の画面操作・リクエスト・サブリクエストの結果）。XML 形式の JTL は最上位の sample / httpSample 要素の数。画面操作・リクエスト・サブリクエストは別に数えます。', '試験で実行した操作・送ったリクエストの数。スループット・統計値の信頼性の基礎です。', '画面操作ごとに 30 件以上（できれば数百件以上）あると、パーセンタイルが安定します。30 件未満は参考値として扱います。', 'setUp / tearDown の処理で記録しないもの（SampleResult.setIgnore()）は含みません。サブリクエストは親のリクエストの件数に含めず、埋め込みリソースシートで数えます。'),
        @(2, '成功 / エラー（件数）', 'success 列（true / false）・errorCount', '件', 'success 列が true の件数 / false の件数。', 'エラー = 失敗した画面操作・リクエスト。HTTP エラー（4xx・5xx）、検証の失敗（期待ステータス・画面検証文字列・エラー検出文字列・セッション切れ・応答時間上限）、タイムアウト・接続エラーを含みます。画面操作は、その中のリクエストが 1 つでも失敗するとエラーです。', 'エラーの分類（エラー分析シート）で、サーバ側の問題か、試験データ・検証条件の問題かを切り分けます。', 'エラーも応答時間の統計に含まれます（JMeter の HTML レポートと同じ）。タイムアウトのエラーは応答時間を大きくします。'),
        @(3, 'エラー率', 'Error % / errorPct', '%', 'エラー件数 ÷ 件数。', '画面操作（リクエスト）が失敗した割合。', '既定の基準は 1% 以下（-ErrorRateLimit）。超えると不合格、0 件でなければ要確認です。', '件数が少ないと 1 件のエラーでも率が大きくなります。'),
        @(4, '平均（平均応答時間）', 'Average / meanResTime / elapsed の平均', 'ms', 'elapsed（応答時間）の合計 ÷ 件数。リクエストの elapsed = 送り始めてから応答を最後まで受け取るまで（接続の確立・リダイレクト・埋め込みリソースの取得を含む）。画面操作の elapsed = その中のリクエストの応答時間の合計。', '全体の傾向をつかむ値。', '平均は一部の遅い操作に引っ張られるため、基準の判定はパーセンタイルで行います。', 'JMeter の待機（思考時間・タイマー）・前処理 / 後処理（JSR223）の時間は含みません。'),
        @(5, '最小 / 最大', 'Min / Max', 'ms', 'elapsed の最小値・最大値。', '最も速い・最も遅い操作（リクエスト）の応答時間。', '最大が 90%tile の 10 倍以上（かつ 3,000 ms 以上・件数 30 件以上）なら「突出」として注意。', '最大は 1 件だけの突出（GC・初回の接続・キャッシュがない初回の表示など）でも大きくなるため、単独では判定に使いません。'),
        @(6, '中央値', 'Median / medianResTime（50%tile）', 'ms', '応答時間を小さい順に並べたときの真ん中の値（50%tile。算出は No.7 と同じ）。', '典型的な（半数の操作が経験する）応答時間。', '平均が中央値より大きく離れている場合は、遅い操作が一部にある（分布の偏り）。', ''),
        @(7, '90%tile / 95%tile / 99%tile / 99.9%tile（パーセンタイル）', '90th / 95th / 99th pct・pct1ResTime（90）/ pct2ResTime（95）/ pct3ResTime（99）', 'ms', '全件を小さい順に並べ、位置 = X ×（件数 + 1）÷ 100 の前後の値を直線で補間した値（JMeter の HTML レポートと同じ算出方法）。位置が 1 未満なら最小、件数以上なら最大。', '全体の X% の操作がこの値以下になる応答時間。「ほとんどの利用者が経験する遅い側の応答時間」で、画面の性能要件は 90%tile や 95%tile で決めることが多い指標です。', '既定の判定の基準は、画面操作の 90%tile が 3,000 ms 以下です（-Percentile 50 / 90 / 95 / 99、-ResponseTimeLimit で変更）。基準の 80% を超えたら「余裕が少ない」として注意。', 'JMeter の HTML レポートは、ラベルごとに直近の 20,000 件だけで計算します（jmeter.reportgenerator.statistic_window の既定値）。件数が 20,000 件を超えるラベルは、全件で計算する本レポートと値が異なります。'),
        @(8, '75%tile', '-', 'ms', 'No.7 と同じ方法（X = 75）。', '分布の形をつかむ補助。中央値～90%tile の間の広がり。', '', ''),
        @(9, '標準偏差', 'Std. Dev.', 'ms', '√（応答時間の 2 乗の平均 − 平均の 2 乗）（母標準偏差）。', '応答時間のばらつきの大きさ。', '平均と同じ程度以上なら、ばらつきが大きい状態です。', '外れ値の影響を強く受けるため、ばらつきは No.10 と合わせて判断します。'),
        @(10, 'ばらつき（99%tile ÷ 中央値）', '-', '倍', '99%tile ÷ 中央値。', '遅い側の操作が典型的な値の何倍か（分布の裾の重さ）。', '5 倍以上（かつ 99%tile 500 ms 以上・件数 30 件以上）で「ばらつき大」として注意。', 'GC による一時停止（STW）・ロック待ち・DB の遅いクエリ・外部連携の遅延・キャッシュの有無など、一部だけが遅くなる要因で大きくなります。'),
        @(11, '基準以内の割合（失敗を含む）', '-', '%', '応答時間が基準（-ResponseTimeLimit）以下の件数 ÷ 件数。失敗も含みます。', '応答時間だけを見た割合です。', '種類別の割合が -Percentile の指定値（%）未満なら警告色です。', 'パーセンタイルは補間するため、割合だけでは合否は決まりません。'),
        @(12, 'スループット', 'Throughput', '件/秒・件/分', '件数 ÷（最後の終了時刻 − 最初の開始時刻）。ラベルごとは、そのラベルの最初と最後の時刻で計算（HTML レポートと同じ）。画面操作は件/分で、合計行は全件数 ÷ 試験全体の秒数 × 60 です。時系列は区間内の件数 ÷ 区間の秒数（最初と最後の区間は実行していた秒数）で、画面操作は件/分、リクエストは件/秒です。', 'システムが単位時間あたりに処理した件数。', '目標の業務量（1 時間あたりの操作件数など）と比べます。画面テストのスループットは、主にスレッド数と思考時間で決まります（1 スレッドの 1 回の操作 ≒ 応答時間 + 思考時間）。', 'ランプアップ・停止の前後を含むため、定常状態のスループットより小さくなります。定常状態の値は時系列シートで確認します。'),
        @(13, '受信 / 送信（KB/秒）', 'Received / Sent KB/sec（bytes / sentBytes 列）', 'KB/秒', 'bytes（受信）・sentBytes（送信）の合計 ÷ 1,024 ÷ 秒（No.12 と同じ秒数）。', 'ネットワークの使用量。', '回線・LB の帯域に近い場合は、ネットワークが制約になっている可能性があります。', '受信はヘッダと本文の合計です。リクエストの受信は、埋め込みリソースの受信を含みます。'),
        @(14, '平均受信サイズ', 'Avg. Bytes', 'バイト', 'bytes の合計 ÷ 件数。', '1 回の応答の大きさ。', 'エラーの応答（エラー画面・ログイン画面に戻された応答）では大きさが変わるなど、異常の手掛かりになります。', ''),
        @(15, '平均 Latency', 'Latency 列', 'ms', '送信を始めてから応答の最初の 1 バイトを受け取るまで（接続の確立を含む）の時間の平均。', 'サーバが処理して返し始めるまでの時間。', '応答時間の大半が Latency なら、サーバ側の処理（AP・DB・外部連携）が主な要因です。', ''),
        @(16, '平均 Connect', 'Connect 列', 'ms', 'TCP の接続（https は TLS のハンドシェイクを含む）の確立にかかった時間の平均。接続を再利用（KeepAlive）したリクエストは 0。', '接続を作るコスト。', '平均 50 ms 以上かつ応答時間の 20% 以上で注意（KeepAlive・TLS・ロードバランサを確認）。', ''),
        @(17, '応答時間の内訳（接続・応答待ち・受信）', '-', 'ms・%', '接続 = Connect、応答待ち = Latency − Connect（送信してから最初の 1 バイトを受け取るまで）、受信 = elapsed − Latency（それぞれ平均）。割合は平均応答時間に対する比率。', 'どこで時間がかかっているか。', '応答待ちが大きい → サーバ、接続が大きい → 接続の確立、受信が大きい → 応答サイズ・帯域・埋め込みリソースの取得。', 'Latency 列がない JTL（結果ログから集計した場合など）は表示しません。Connect 列がない場合、接続は「-」となり応答待ちに接続を含みます。'),
        @(18, '新規接続の割合', '-', '%', 'Connect > 0 のリクエストの件数 ÷ 件数。', '接続を新しく作ったリクエストの割合。', 'KeepAlive で接続を再利用する場合は小さいのが普通です。大きい場合は接続が再利用されていません。', 'Connect 列がない JTL では「-」です。'),
        @(19, 'スレッド数（同時に動いているスレッド数）', 'allThreads / grpThreads 列', 'スレッド', 'そのリクエストの時点で動いていた全スレッドの数（allThreads）。時系列は区間内の最大値、スレッドグループ別は grpThreads の最大値。', '同時に操作していた仮想ユーザーの数。', '計画どおりのスレッド数（THREADS）に達しているか（リクエスト別統計の「スレッドグループ」・時系列）を確認します。', '該当列がない JTL では「-」です。'),
        @(20, 'Apdex', 'Apdex', '0～1', '（満足の件数 + 許容の件数 ÷ 2）÷ 件数。満足 = 成功かつ T 以下、許容 = 成功かつ T を超え F 以下、不満 = F を超える、またはエラー。画面操作では T は応答時間基準の 1/3（切り捨て）、F は基準値です。リクエストでは既定 500 / 1,500 ms に jmeter.log や -q のプロパティを優先します。', '利用者の満足度を 1 つの数値にしたもの（1.00 が最高）。', '0.94 以上 = 非常に良い / 0.85 以上 = 良い / 0.70 以上 = 普通 / 0.50 以上 = 悪い / 0.50 未満 = 許容できない。0.85 未満で注意、0.70 未満で警告。', 'T・F は -ApdexSatisfied / -ApdexTolerated で変更できます。画面操作の応答時間（複数のリクエストの合計）で評価する場合は、画面の性能要件に合わせて T・F を決めます。'),
        @(21, '時間による変化率（応答時間の安定性）', '-', '%', '定常状態（スレッド数が最大の 90% 以上の区間）を時間で 3 等分し、最初の 1/3 と最後の 1/3 の平均応答時間（件数で重み付け）・スループットを比べた変化率。', '時間とともに悪化していないか（劣化の兆候）。全体に加えて画面操作ごとにも比べ、遅くなった画面操作を特定します（サマリーのポイント・問題点）。', '平均応答時間が 20% 以上（かつ 30 ms 以上）増えたら警告。スループットが 20% 以上下がったら注意。', '全体の区間数が 8 未満、または定常状態が 60 秒未満（区間数 6 未満）の場合は評価しません。'),
        @(22, 'エラーの集中', '-', '件', '時系列の区間で、全体の 10% の時間（連続する区間）に入るエラーの件数の最大値。', '特定の時刻だけに起きた障害の検出。', 'エラーが 10 件以上あり、その 50% 以上が 10% の時間に集まっている場合に注意（時刻を表示）。', 'GUI の「停止」で中断したリクエストのエラーは、停止した時刻に集まります。'),
        @(23, '総合判定', '-', '-', '問題点の重要度から決定: 重大が 1 件以上 → 不合格、警告が 1 件以上 → 要確認、それ以外 → 合格。', '試験結果の結論。', '判定ロジックシートの各条件を参照。', '注意・情報は総合判定に影響しません。'),
        @(24, '判定（画面操作・リクエスト別）', '-', 'OK / 注意 / NG', 'NG: エラー率が基準超過、またはパーセンタイルが基準超過。注意: エラーあり・基準の 80% 超・ばらつき大・最大の突出・Apdex 0.85 未満。OK: それ以外。', 'ラベルごとの結論。コメント列に理由を表示します。', '', '件数 30 件未満のラベルはコメントに「参考値」と表示します。'),
        @(25, '遅いリクエスト', '-', '件・%', '応答時間が、同じリクエストの中央値の 2 倍以上、かつ中央値より 200 ms 以上長いもの（-SlowThreshold で ms を指定すると、すべてのリクエストに同じ値を使います）。', '周期・スパイク分析で、集中・周期・内訳を調べる対象のリクエスト。', '判定（合格 / 不合格）には使いません。', '基準はリクエストごとの中央値から決めるため、もともと遅いリクエストと速いリクエストを同じように扱えます。'),
        @(26, 'スパイク', '-', '回・秒', '1 秒ごとに、その秒に開始したリクエストのうち遅いリクエストが 3 件以上・10% 以上で、偶然では起きにくい件数（λ + 4√λ + 1 件以上。λ = スパイク以外の時間の遅いリクエストの割合 × その秒の件数）の秒をスパイクの秒とし、間の 1 秒の空きまでをつないだもの。ピーク = スパイクの中で遅いリクエストが最も多い 1 秒。', '短い時間に、全体（または一部のリクエスト）がまとめて遅くなった時間。', '3 回以上で注意（判定ロジック R26）。遅いリクエストの大半がスパイク中なら、ばらばらに遅いのではなく、ある時刻にまとめて遅くなっています。', '1 秒単位で数えるため、時系列シートの間隔・HTML レポートの 1 分ごとの集計では見えない短い遅れも検出します。思考時間が長くリクエストの少ない試験では、検出されにくくなります。'),
        @(27, 'スパイクの周期・時刻（毎分の何秒目か）', '-', '秒', '周期 = スパイクのピークの間隔が、候補の周期の 1～4 倍 ± 5%（最小 1 秒）に入る数が最も多い候補（スパイク 4 回以上、間隔の 6 割以上が当てはまる場合）。時刻 = ピークの時刻の秒（毎分 0～59 秒）が最も集まる 3 秒（スパイク 3 回以上、6 割以上で集中）。', '定期的に動く処理（GC・コネクションプールの検査・監視の収集・バッチ・cron・DB のイベント）や、一定の時間で作り直す接続の手掛かり。', '同じ周期・時刻のサーバ側の処理を、ログ・メトリクスで探します。', '時刻は JMeter を実行したマシンの時計です。サーバの時計とずれている場合は補正して比べます。'),
        @(28, '遅れの内訳（通常との差）', '-', 'ms', '遅いリクエストと、同じリクエストの通常の結果の平均の差を、接続（Connect）・応答待ち（Latency − Connect）・受信（elapsed − Latency）に分けたもの（リクエストごとの差を、遅いリクエストの件数で重み付けして平均）。', '遅れがどこで起きたか。応答待ち → サーバ側、接続 → 接続の確立、受信 → 応答・埋め込みリソースの受信。', '新規接続（Connect > 0）が遅いリクエストに偏っている場合は、接続の確立が原因です（判定ロジック R27）。', 'Latency 列がない JTL では内訳は計測できません。Connect 列がない場合、応答待ちは接続を含みます。'),
        @(29, 'リクエストの開始の空白', '-', 'ms', '連続して開始した 2 つのリクエストの間隔の最大。スパイクの 1 秒前～1 秒後と、通常の秒（最大 200 秒）の中央値を比べる。', 'JMeter（負荷をかける側）が一時停止すると、すべてのスレッドが新しいリクエストを開始できず、開始の空白が大きくなります。', '300 ms 以上かつ通常の 4 倍以上がスパイクの半数以上（2 回以上）で、JMeter 側の一時停止の兆候（判定ロジック R28）。', 'スレッドの使用率が 50% を超える（多くのスレッドが応答待ち）場合は、サーバが遅いだけでも開始が止まるため判断しません。思考時間の間はリクエストを開始しないため、スレッド数が少ないと空白は大きくなります。'))
    $sh.PrintRows = '$5:$5'
    # ---------------------------------------------------------------- 画面テストの指標
    $sh = New-Sheet $book '画面テストの指標'
    $last = 7
    $r = Sheet-Header $sh '画面テストの指標（画面操作・埋め込みリソース・セッション）' $sub 'jmeter_scrn_tool の JMX は、画面一覧の画面ID・画面名・操作が同じ行を 1 つの画面操作（Transaction Controller）にまとめ、リクエストの中で埋め込みリソースを取得し、セッション切れ・ログインの成否を記録します。それらの結果の分け方と、画面テストに固有の項目の意味です。' $last
    SetWs $sh 2 @(22, 26, 9, 50, 50, 8)
    $sh.FreezeRows = 5
    $tb = Guide-Table $sh $r @((Col '項目' '' '' 1 $true), (Col 'レポートの表記・ラベル' '' '' 1 $true), (Col '単位' '' 'c' 1 $true), (Col '意味・算出方法' '' '' 1 $true), (Col '見方・注意点' '' '' 2 $true)) @(
        @('画面操作', 'S01_画面ID_画面名_操作（画面操作（ラベル））', '-', '利用者の 1 回の操作（画面の表示・ボタンの押下）。JMX の Transaction Controller（親サンプルを作らない設定）が、その中のリクエストが終わったときに 1 行を JTL に書きます。JTL の responseMessage が「Number of samples in transaction : N, number of failing samples : M」の行です。M が 1 以上なら、success が true でもエラーとして数えます（ログインの失敗などで途中から次の反復へ移ると、JMeter は最後のリクエストの成否だけを success に書くため）。', 'サマリーの判定・画面別統計・応答時間分布の単位です。番号（S01・S02 …）は画面一覧の順番です。'),
        @('画面操作の応答時間', '画面別統計の「平均」「パーセンタイル」', 'ms', 'その画面操作の中のリクエストの応答時間の合計（リダイレクト・埋め込みリソースの取得・Ajax を含む）。思考時間（Flow Control Action の一時停止）とタイマー・前処理 / 後処理の時間は含みません（Transaction Controller の「タイマーを含める」をオフにしています）。', '利用者が操作してから画面が表示し終わるまでの待ち時間の目安です。JMeter はリクエスト・埋め込みリソースを順番に（埋め込みリソースは設定 embedded_parallel の本数で並列に）取得するため、ブラウザの表示時間と完全には一致しません。JavaScript の実行・描画の時間は含みません。'),
        @('画面操作のエラー', '画面別統計の「エラー」「エラー率」', '件・%', 'その画面操作のリクエスト（とサブリクエスト）のうち 1 つでも失敗した場合に、画面操作をエラーとします（JTL の success = false）。', 'エラーの原因はリクエストの単位で調べます（エラー分析シートはリクエストの単位）。'),
        @('リクエスト', 'S01-1_リクエスト名（リクエスト（ラベル））', '-', '画面一覧の 1 行の HTTP リクエスト（画面本体の HTML・フォームの送信・Ajax）。番号は「画面操作の番号-その中の順番」です。', 'リクエスト別統計・エラー分析・周期・スパイク分析の単位です。リクエストの応答時間は、そのリクエストのリダイレクトと埋め込みリソースの取得を含みます。'),
        @('リクエスト数', '画面別統計の「リクエスト数」', '件', 'その画面操作に含まれるリクエストのラベルの種類の数。', '画面一覧の行の数と一致しない場合は、有効でない行・条件で実行しなかった行があります。'),
        @('画面操作に占める割合', '画面操作の内訳の「画面操作に占める割合」', '%', 'リクエストの平均応答時間 × リクエストの件数 ÷ 画面操作の件数 ÷ 画面操作の平均応答時間。', '割合の大きいリクエストが、その画面操作の待ち時間の主な要因です。合計が 100% にならない場合は、失敗・中断で一部のリクエストを実行しなかった操作があります。'),
        @('サブリクエスト', 'S01-1_リクエスト名-0、-1 …（埋め込みリソースシート）', '-', 'リクエストの中で取得したリダイレクト先（302 / 303 の各段）と埋め込みリソース。JTL のサブ結果（jmeter.save.saveservice.subresults=true）の行で、ラベルは親のリクエストのラベル + 「-番号」です。', '親のリクエストの応答時間・件数に含まれるため、リクエスト別統計とは別に集計します（二重に数えない）。'),
        @('埋め込みリソースの種類', '埋め込みリソースの「種類」', '-', 'URL の拡張子から判定: 画像（png・jpg・gif・svg・webp・ico など）/ CSS / JavaScript（js・mjs）/ フォント（woff・woff2・ttf など）/ その他（HTML・リダイレクトの各段など）。', '種類ごとの件数・エラー・平均応答時間・平均受信サイズで、どの種類のリソースが重いかを確認します。'),
        @('応答時間の合計', '埋め込みリソースの「応答時間の合計(秒)」', '秒', 'その URL のサブリクエストの応答時間の合計。', '合計が大きい URL ほど、画面の表示時間への影響が大きいリソースです（件数 × 平均）。キャッシュ（cache_manager）・圧縮・画像の最適化の候補です。'),
        @('セッション切れの検出', 'run_info.txt の session_expired・エラーの分類「セッション切れ」', '回・件', '差し込み要素 session_check が、ログイン画面の URL に戻された応答（設定 session_login_url）や、タイムアウトの文言（設定 session_expired_texts）を検出した回数。検出したリクエストは「セッション切れ: …」のメッセージで失敗になり、設定 session_expired_action（既定: 次の反復へ進む）のとおりに動きます。', 'セッションのタイムアウト・クッキーの不備・同じユーザーの同時ログインなどで、以降の画面が正しく動いていない可能性があります（問題点「セッション」）。'),
        @('ログイン成功 / ログイン失敗', 'run_info.txt の login_ok・login_ng', '回', '処理区分が「ログイン」の行（ログインの画面操作）の成否を数えた回数（差し込み要素 login_control）。ログインに失敗すると、設定 login_failure_action（既定: 次の反復へ進む）のとおりに動きます。', 'ログインの失敗が 1 回以上あると問題点「ログイン」（警告）です。ログイン方式が once（初回のみログイン）の場合は、セッション切れの後の再ログインも数えます。'),
        @('画面操作の件数・リクエストの件数（失敗）', 'run_info.txt の tx_total・tx_ng・req_total・req_ng', '件', 'JMX の結果ログ出力（差し込み要素 result_log）が数えた件数と失敗の件数。テスト終了処理が run_info.txt に書きます。', 'JTL の件数と比べ、レポートが同じ実行の結果から作られているかを確認します（試験情報シートのデータの照合）。'),
        @('エラーの分類（画面テスト）', 'エラー分析の「分類」', '-', 'セッション切れ（ログイン画面に戻された）= 失敗のメッセージが「セッション切れ」。エラー画面・エラー文字列の検出 = HTTP 4xx・5xx 以外で、「含まない」の検証（エラー検出文字列・設定 error_texts）が失敗。画面検証エラー = 「含む」の検証（画面検証文字列）が失敗（期待した画面でない）。ほかに HTTP 5xx / 4xx / 3xx・応答時間超過・タイムアウト・接続エラー・名前解決・TLS エラー・その他。', '画面テストのエラーは HTTP 200 のまま起きることが多い（エラー画面・ログイン画面が 200 で返る）ため、分類で原因の方向を判断します。'),
        @('実行方法', 'run_info.txt の mode（GUI / CLI）', '-', 'JMeter を GUI で実行したか、CLI（jmeter -n）で実行したか。テスト開始処理が記録します。', 'GUI での実行は、GUI のリスナー（結果ツリー・統計）がメモリと CPU を使います。長時間・多スレッドの試験は CLI での実行も検討します。'),
        @('ログイン方式', 'run_info.txt の login_mode（each / once / none）', '-', 'each = 反復（ループ）ごとにログインからやり直す。once = 各スレッドで最初だけログインし、以降は業務の画面だけを繰り返す（セッション切れのときは再ログイン）。none = ログインの行がない。', 'once は 1 回のログインで長くセッションを使うため、セッションのタイムアウト・同時ログインの制限の影響を受けやすくなります。'),
        @('ループ回数（無限）', 'run_info.txt の loops = -1', '回', 'スレッドグループのループ回数。-1 は無限で、JMeter の GUI の停止ボタンで停止するまで繰り返します。', '停止は「停止」（実行中のリクエストを中断）と「シャットダウン」（実行中のリクエストの完了を待ってから止める）があります。「停止」で中断したリクエストはエラーとして記録されることがあります。'),
        @('思考時間', '（レポートには出力しません）', 'ms', '画面一覧の「思考時間(ms)」と設定 think_time_ms・think_time_random_ms・共通変数 THINK_TIME_RATE で決まる、操作の間の待ち時間。', '応答時間には含みませんが、スループット（件/分）と同時に処理中の操作の数に影響します。'))
    # ---------------------------------------------------------------- 判定ロジック
    $sh = New-Sheet $book '判定ロジック'
    $last = 8
    $r = Sheet-Header $sh '判定ロジック（総合判定・問題点の判定条件）' $sub 'レポートは数値から問題点を自動で判定し、重要度（重大 / 警告 / 注意 / 情報）を付けます。総合判定は重要度で決まります。既定値はパラメータで変更できる項目があります。「画面操作」は、画面操作の行がない結果ではリクエストと読み替えます。同じ種類の問題（R03・R06～R09）が多い場合は、上位の 15 種類を示し、残りは「ほか N 種類」にまとめます。' $last
    SetWs $sh 2 @(6, 14, 46, 9, 22, 46, 8)
    $r = H2 $sh $r '総合判定' $last
    $tb = Guide-Table $sh $r @((Col '総合判定' '' 'c' 2), (Col '条件' '' '' 1 $true), (Col '意味' '' '' 3 $true)) @(
        @((Cv '合格' 'nv'), '重大・警告の問題点が 0 件', 'すべての判定項目が基準を満たしています。'),
        @((Cv '要確認' 'w'), '重大が 0 件で、警告が 1 件以上', '基準は満たしていますが、結果の妥当性や品質に影響する可能性がある事項（エラーの発生・セッション切れ・ログインの失敗・応答時間の劣化・ログのエラーなど）があります。内容を確認して、問題がないことを説明できれば合格として扱えます。'),
        @((Cv '不合格' 'wb'), '重大が 1 件以上', '基準を満たしていない項目（エラー率・応答時間など）があります。原因を取り除いて再試験します。'))
    $r = $tb.NextRow
    $r = H2 $sh $r '問題点の判定条件' $last
    $sh.PrintRows = '$' + $r + ':$' + $r
    $tb = Guide-Table $sh $r @((Col 'ID' '' 'c'), (Col '観点' '' 'c' 1 $true), (Col '判定の内容（条件・既定値）' '' '' 1 $true), (Col '重要度' '' 'c' 1 $true), (Col '変更方法' '' '' 1 $true), (Col '推奨される対応' '' '' 2 $true)) @(
        @('R01', 'エラー', '全体のエラー率（画面操作の単位）が基準を超える（既定 1%）', (Cv '重大' 'wb'), '-ErrorRateLimit', 'エラー分析シートで、エラーの種類・発生したリクエスト・時間帯を確認し、原因を取り除いてから再試験します。'),
        @('R02', 'エラー', 'エラーが 1 件以上あるが、エラー率は基準以内', (Cv '警告' 'w'), '-ErrorRateLimit', 'エラーの原因が試験データ・試験環境・停止の操作によるものか、システムの問題かを切り分けます。'),
        @('R03', 'エラー', '画面操作ごとのエラー率が基準を超える', (Cv '重大' 'wb'), '-ErrorRateLimit', '主なエラーの種類に応じた対応（R04）を行います。'),
        @('R04', 'エラー', 'エラーの種類（分類）ごとの件数。HTTP 5xx・タイムアウト・接続エラー・セッション切れは警告、それ以外の分類は注意', (Cv '警告 / 注意' 'w'), '-', '分類ごとの対応: 5xx = サーバのログ・リソース、4xx = URL・送信データ・CSRF トークン・権限、セッション切れ = セッションのタイムアウト・クッキー・同時ログイン、エラー画面の検出 = 応答の画面の内容・テストデータ、画面検証エラー = 画面検証文字列・前の画面から引き継ぐ値、応答時間超過 = 遅い原因、タイムアウト = サーバの処理・タイムアウト値、接続エラー = サーバ・LB の状態・接続数。'),
        @('R05', 'エラー', 'エラー 10 件以上のうち 50% 以上が、全体の 10% の時間に集中', (Cv '注意' 'w'), '-', '同じ時刻のサーバ側の事象（再起動・GC・バッチ・スケールイン・ネットワークの切断）を確認します。停止の操作の時刻であれば、停止による中断です。'),
        @('R06', '応答時間', '画面操作の X%tile が基準を超える（既定の基準: 90%tile 3,000 ms 以下）', (Cv '重大' 'wb'), '-Percentile / -ResponseTimeLimit', '画面別統計の「画面操作の内訳」で割合の大きいリクエストを特定し、内訳（応答待ち = サーバ、接続、受信）と埋め込みリソース（件数・サイズ）・リダイレクトの回数を確認します。'),
        @('R07', '応答時間', '画面操作の X%tile が基準の 80% を超える（基準以内）', (Cv '注意' 'w'), '-Percentile / -ResponseTimeLimit', '負荷を増やすと基準を超える可能性があります。スレッド数を段階的に増やした試験で余裕を確認します。'),
        @('R08', 'ばらつき', '99%tile が中央値の 5 倍以上（99%tile 500 ms 以上・件数 30 件以上）', (Cv '注意' 'w'), '（固定）', '一部だけ遅くなる要因（GC・ロック・遅いクエリ・コネクションプールの待ち・外部連携・キャッシュの有無）を確認します。'),
        @('R09', '突出', '最大が 90%tile の 10 倍以上（最大 3,000 ms 以上・件数 30 件以上。R08 に該当しない場合）', (Cv '注意' 'w'), '（固定）', '突出した時刻（時系列シート）のサーバのログ・リソースを確認します。'),
        @('R10', '安定性', '全体と画面操作ごとに、定常状態の最後の 1/3 の平均応答時間が、最初の 1/3 の 1.2 倍以上（差 30 ms 以上。画面操作ごとは、どちらも 10 件以上ある場合に、悪化の大きい順に最大 5 種類）', (Cv '警告' 'w'), '（固定）', 'メモリリーク・コネクションプールの枯渇・セッション情報やデータの肥大化など、時間とともに悪化する要因を確認し、長時間の試験で再確認します。'),
        @('R11', '安定性', '定常状態の最後の 1/3 のスループットが、最初の 1/3 の 80% 未満', (Cv '注意' 'w'), '（固定）', '同じスレッド数でスループットが下がる場合は、応答時間の増加（サーバ側）か、JMeter 側の上限を確認します。'),
        @('R12', '接続', '平均 Connect が 50 ms 以上、かつ平均応答時間の 20% 以上', (Cv '注意' 'w'), '（固定）', 'KeepAlive の設定（設定 keep_alive）、TLS のハンドシェイク、ロードバランサ・プロキシを確認します。'),
        @('R13', 'Apdex', '全体の Apdex が 0.70 未満なら警告、0.70 以上 0.85 未満なら注意', (Cv '警告 / 注意' 'w'), '-ApdexSatisfied / -ApdexTolerated', 'Apdex の低い画面操作から改善します。'),
        @('R14', 'データ量', '件数 30 件未満の画面操作がある', '情報', '-', '判定に使う場合は実行時間を延ばして件数を増やします。'),
        @('R15', 'セッション', 'セッション切れの検出（run_info.txt の session_expired）が 1 回以上', (Cv '警告' 'w'), '設定 session_login_url・session_expired_texts（検出の条件）', 'セッションのタイムアウト時間と思考時間・ループの間隔、クッキー管理（cookie_manager）、同じユーザーの同時ログイン（テストデータのユーザー数とスレッド数）、ロードバランサの振り分け（スティッキーセッション）を確認します。'),
        @('R16', 'ログイン', 'ログインの失敗（run_info.txt の login_ng）が 1 回以上', (Cv '警告' 'w'), '-', 'テストデータ（ユーザー・パスワード）・ログインの行の画面検証文字列・CSRF トークンの引継ぎ（token_carry）・同じユーザーの同時ログインの制限（csv_share_mode）を確認します。失敗の詳細は jmeter.log の「[ログイン失敗]」の行（ログ分析シート）にあります。'),
        @('R17', 'ログイン', 'ログインがすべて成功', '情報', '-', '-'),
        @('R18', '埋め込みリソース', '埋め込みリソース・リダイレクトの取得のエラーが 1 件以上', (Cv '注意' 'w'), '設定 embedded_include / embedded_exclude', '埋め込みリソースシートで URL を確認し、存在しない画像・CSS・JavaScript（404）や、外部サイトのリソースを取得していないか確認します。'),
        @('R19', '実行環境', 'jmeter.log に FATAL ログ、または重大なエラー（OutOfMemoryError・Uncaught exception・BindException / Address already in use / Too many open files）', (Cv '重大' 'wb'), '-', '結果が欠けている可能性があります。原因を取り除いてから再実行します。'),
        @('R20', '実行環境', 'jmeter.log に ERROR がある', (Cv '警告' 'w'), '-', 'ログ分析シートでメッセージと説明を確認します。'),
        @('R21', '実行環境', 'jmeter.log の WARN のうち、影響があり得る種類（スクリプトエラー・ファイルなし・セッション切れの検出・ログインの失敗など）', (Cv '注意' 'w'), '-', 'ログ分析シートの「説明・影響」を確認します。'),
        @('R22', '実行', '停止操作・停止条件による終了（GUI の停止・シャットダウン、stoptest / shutdown のコマンドなど）。ループ回数が無限（-1）なら情報、それ以外は注意', '情報 / 注意', '-', '無限ループで GUI から停止した場合は予定どおりの終了です。「停止」は実行中のリクエストを中断するため、停止した時刻のエラーは停止によるものか確認します。有限のループ回数で途中で止めた場合は、停止後の結果を判定に使いません。'),
        @('R23', 'データ', '集計元と比較先の総件数・失敗件数が一致しない、または画面操作で失敗がないのにリクエストで失敗がある', (Cv '警告' 'w'), '-', '同じ実行か、抽出条件や中断の影響がないかを確認します。'),
        @('R24', 'データ', '集計元や照合用の結果ログに不正な行がある、XML や補助ファイルを読み切れない、または成否を応答コードから推定した', (Cv '警告' 'w'), '-', '書き込みの完了と成否の記録（CSV の success 列、XML の s 属性）を確認します。'),
        @('R25', 'データ', 'リクエストの記録が 0 件', (Cv '重大' 'wb'), '-', 'テストが実行されていないか、開始前に停止しています。ログ分析シートを確認します。'),
        @('R26', 'スパイク・周期', 'スパイク（遅いリクエストが 1 秒間に集中した時間。基本指標 No.26）が 3 回以上ある（周期・毎分の何秒目か・遅れの主な内訳を表示）', (Cv '注意' 'w'), '-SlowThreshold', 'JMeter 側の一時停止の兆候がある → JMeter の GC・CPU を先に確認。内訳が接続 → JMeter の接続の作り直し（httpclient4.time_to_live）・TLS・名前解決・ロードバランサ。内訳が応答待ち → 同じ時刻のサーバ側の定期処理（AP サーバの GC・コネクションプールの検査や取得待ち・DB のイベントやロック待ち・オートスケール・監視の収集）。'),
        @('R27', '接続', '遅いリクエストの 50% 以上が新規接続（Connect > 0）で、全体の新規接続の割合の 2 倍以上（遅いリクエスト 20 件以上）', (Cv '注意' 'w'), '-SlowThreshold', '接続の確立が遅い原因（TLS・名前解決・ロードバランサ・送信元のポート）を確認します。スレッドごとの再接続の間隔が httpclient4.time_to_live と一致する場合は、JMeter の設定による定期的な作り直しです。'),
        @('R28', '実行環境', 'スパイクの半数以上（2 回以上）で、リクエストの開始の空白（基本指標 No.29）が 300 ms 以上かつ通常の秒の 4 倍以上（スレッドの使用率 50% 以下の場合）', (Cv '注意' 'w'), '（固定）', 'JMeter（負荷をかける側）の一時停止（GC による一時停止（STW）・CPU 不足・仮想マシンの一時停止）を確認します。GUI で実行している場合は、結果ツリーなどのリスナーの負荷も確認します。'))
    # ---------------------------------------------------------------- シート別の項目
    $sh = New-Sheet $book 'シート別の項目'
    $last = 6
    $r = Sheet-Header $sh 'シート別の項目（列ごとの説明）' $sub 'レポートの各シート・各表の列の意味です。基本指標と同じ項目は「基本指標 No.X」で参照しています。レポートと同じフォルダの出力項目一覧（_Items.xlsx）には、そのレポートに実際に出力した項目だけの説明があります。' $last
    SetWs $sh 2 @(14, 30, 26, 80, 8)
    $sh.FreezeRows = 5
    $sh.PrintRows = '$5:$5'
    $tb = Guide-Table $sh $r @((Col 'シート' '' '' 1 $true), (Col '表' '' '' 1 $true), (Col '項目（列）' '' '' 1 $true), (Col '説明' '' '' 2 $true)) @(
        @('サマリー', '総合判定', '総合判定・判定の理由', '合格 / 要確認 / 不合格（判定ロジックシート）。理由には、NG の判定項目・問題点の件数（重大・警告・注意）・主要な数値を表示します。'),
        @('サマリー', '試験の概要', 'テストプラン・構成・RUN ID・負荷の条件・ログイン方式', 'テストプラン名は JMX の TestPlan の名前（jmeter.log の Loading file のパス、または結果フォルダの 1～2 つ上の JMX から取得。-Title で指定可）。構成は画面テストと実行方法（GUI / CLI）。負荷の条件・ログイン方式は実行情報（run_info.txt）の THREADS・RAMP_UP・LOOPS・DURATION・THINK_TIME_RATE・login_mode。'),
        @('サマリー', '試験の概要', '開始日時・終了日時・実行時間', '最初の画面操作（リクエスト）の開始時刻・最後の終了時刻と、その差。'),
        @('サマリー', '試験の概要', '同時に動いた最大スレッド数・画面操作 / リクエスト / サブリクエストの件数', '基本指標 No.19・No.1（allThreads 列がない場合は「-」）。種類はラベルの種類の数。'),
        @('サマリー', '試験の概要', 'JMeter / Java・実行ホスト・接続先・集計データ・結果フォルダ', 'jmeter.log（なければ run_info.txt）の JMeter のバージョン・java.version・ホスト・OS、接続先（run_info.txt の hosts）、集計に使用したファイルと形式、結果フォルダ。'),
        @('サマリー', '主要指標', '8 つのタイル', '画面操作の総数・エラー率・スループット（件/分）・Apdex・平均応答時間・判定のパーセンタイル・99%tile（判定が 99%tile の場合は 95%tile）・最大応答時間（いずれも画面操作の単位）。基準を超えた値はバーガンディで表示します。'),
        @('サマリー', '判定基準と結果', '判定項目・基準・実績・判定・補足', 'エラー率（全体・種類別）、応答時間のパーセンタイル（画面操作別の最大値）、基準を超えた画面操作の数、JMeter ログのエラー、応答時間の安定性、Apdex。判定は OK / 注意 / 警告 / NG / －（評価なし）。'),
        @('サマリー', 'ポイント', '番号付きの文', '実行の概要（画面操作・リクエストの件数）、エラーの有無と主な種類（失敗したリクエストの件数と、最も多いエラー）、応答時間の要約、応答時間が最も長い画面操作・最も短い画面操作、基準を超えた画面操作、応答時間の内訳、時間による変化、スパイク・周期（3 回以上）、Apdex、データの照合の結果を、数値とともに文章にしたもの。'),
        @('サマリー', '問題点・リスクと推奨対応', '重要度・観点・対象・内容・推奨される対応', '判定ロジックの条件に該当した問題点（重大・警告・注意。「情報」はポイント等に記載し、この表には表示しません）。内容に根拠の数値を、推奨される対応に確認すべきこと・対策を示します。'),
        @('サマリー', '画面操作別の結果（概要）', '画面操作・件数・エラー率・平均・パーセンタイル・最大・件/分・Apdex・判定', '画面別統計シートの要約（先頭の 40 件）。'),
        @('サマリー', 'リクエスト別の結果（概要）', 'リクエスト・件数・エラー率・平均・パーセンタイル・最大・件/秒・Apdex・判定', '画面操作がない場合はリクエスト別統計の先頭の 40 件を表示します。'),
        @('サマリー', 'シートの構成', 'シート・内容', 'このレポートに実際に出力したシートへのリンクと内容。'),
        @('画面別統計', '画面別の統計', 'No・画面操作（ラベル）', 'Transaction Controller の名前（S01_画面ID_画面名_操作）。ラベルの順（画面操作の番号順）に並べています。'),
        @('画面別統計', '画面別の統計', 'リクエスト数', 'その画面操作に含まれるリクエストのラベルの種類の数（画面テストの指標シート）。'),
        @('画面別統計', '画面別の統計', '件数・エラー・エラー率', '基本指標 No.1～3。画面操作のエラーは、その中のリクエストが 1 つでも失敗した場合です。'),
        @('画面別統計', '画面別の統計', '平均・最小・中央値・90/95/99%tile・最大・標準偏差', '基本指標 No.4～7・9（単位 ms）。画面操作の応答時間（画面テストの指標シート）。判定に使うパーセンタイルとエラー率の列にはデータバーを表示します。'),
        @('画面別統計', '画面別の統計', 'スループット(件/分)・Apdex・判定・コメント', '基本指標 No.12・20・24。コメントは判定の理由（エラーあり・基準超過・ばらつき大・最大の突出・件数が少ないなど）。'),
        @('画面別統計', '画面操作ごとの応答時間（グラフ）', '平均・判定のパーセンタイル', '画面操作ごとの横棒グラフ（先頭の 30 件）。'),
        @('画面別統計', '画面操作の内訳（リクエスト）', '画面操作・リクエスト（ラベル）・件数・エラー率・平均・判定のパーセンタイル・最大・画面操作に占める割合', '画面操作ごとの、リクエスト（S01-1_～）の統計と、画面操作の平均応答時間に占める割合（画面テストの指標シート）。'),
        @('リクエスト別統計', 'リクエスト別の統計', 'No・リクエスト（ラベル）', 'JTL の label（HTTP リクエストの名前 = S01-1_リクエスト名）。ラベルの名前順に並べています。'),
        @('リクエスト別統計', 'リクエスト別の統計', '区分', 'HTTP（URL がある = HTTP リクエスト）/ HTTP 以外（URL がないサンプル = JSR223 サンプラー・Debug Sampler など）。'),
        @('リクエスト別統計', 'リクエスト別の統計', 'スレッドグループ', 'スレッド名からスレッド番号を除いた名前。'),
        @('リクエスト別統計', 'リクエスト別の統計', '件数・エラー・エラー率', '基本指標 No.1～3。'),
        @('リクエスト別統計', 'リクエスト別の統計', '平均・最小・中央値・90/95/99%tile・最大・標準偏差', '基本指標 No.4～7・9（単位 ms）。リダイレクト・埋め込みリソースの取得の時間を含みます。'),
        @('リクエスト別統計', 'リクエスト別の統計', 'スループット・受信・送信・平均受信サイズ', '基本指標 No.12～14。'),
        @('リクエスト別統計', 'リクエスト別の統計', '平均 Latency・平均 Connect', '基本指標 No.15・16。列がない JTL は「-」。'),
        @('リクエスト別統計', 'リクエスト別の統計', 'Apdex・判定・コメント', '基本指標 No.20・24。'),
        @('リクエスト別統計', 'リクエスト別の統計', '全体（合計）', 'リクエストのみを集計します。HTML レポートの Total との照合時には、サブリクエストも加えます。'),
        @('リクエスト別統計', '応答時間の内訳（平均）', '接続・応答待ち・受信・平均応答時間・各割合・新規接続の割合', '基本指標 No.17・18。横棒グラフは先頭の 30 件。'),
        @('リクエスト別統計', 'スレッドグループ', '起動したスレッド数・Ramp-Up・同時に動いた最大スレッド数・件数', 'jmeter.log の「Starting N threads for group」と JTL の grpThreads の最大値。'),
        @('埋め込みリソース', '種類別の集計', '種類・件数・エラー・エラー率・平均・最大・平均受信サイズ', '埋め込みリソースの種類（画面テストの指標シート）ごとの集計。'),
        @('埋め込みリソース', 'サブリクエスト別の集計', 'No・親のリクエスト・URL・種類・件数・エラー率・平均・判定のパーセンタイル・最大・平均受信サイズ・応答時間の合計', 'ラベル別に集計し、応答時間の合計が長い上位 50 件を表示します。同じラベルでは最初に記録された URL で種類を判別します。受信サイズの「-」は未記録を示します。'),
        @('時系列', '集計表', '時刻・経過', '区間の開始時刻（時刻の区切りに合わせる）と、最初の結果からの経過時間。間隔は 300 区間以内になるよう自動で決定（-Interval で指定可）。'),
        @('時系列', '集計表', '件数・スループット・エラー・エラー率', '区間内に開始した画面操作の件数・スループット（件/分。リクエストの場合は件/秒）・エラー（基本指標 No.12）。'),
        @('時系列', '集計表', '平均・90%tile・95%tile・最大', '区間内の画面操作の応答時間。'),
        @('時系列', '集計表', 'スレッド数・受信・送信・平均 Connect', '区間内の allThreads の最大値、通信量（KB/秒）、Connect の平均（画面操作の場合は各操作内の接続時間の合計）。'),
        @('時系列', 'グラフ', 'スループット・応答時間・エラー件数・スレッド数', '集計表の値のグラフ。スレッド数の列がない場合は受信量のグラフ。'),
        @('時系列', '画面操作別の平均応答時間', '画面操作ごとの列', '区間ごとの画面操作別の平均応答時間（先頭の 20 件）。空欄はその区間に結果がないこと。'),
        @('周期・スパイク分析', '判定のまとめ', '遅いリクエストの基準～JMeter 側の一時停止の兆候', '遅いリクエスト（基本指標 No.25）・スパイク（No.26）・周期と時刻（No.27）・遅れの主な内訳（No.28）・新規接続との関係・スレッドごとの再接続の間隔・JMeter 側の一時停止の兆候（No.29）の結果（リクエストの単位）。'),
        @('周期・スパイク分析', '所見', '番号付きの文', 'スパイクの有無・周期・時刻、遅れの内訳、新規接続と JMeter の再接続、JMeter 側の一時停止の兆候、遅くなったリクエスト、summariser・HTML レポートでの見え方を文章にしたもの。'),
        @('周期・スパイク分析', '遅いリクエストの内訳', '遅いとみなす基準・遅いリクエスト数と割合・遅い割合（スパイク中 / スパイク以外）・遅いときと通常の平均・通常との差とその内訳・新規接続の割合', 'リクエストごとの値。スパイク中の割合が 10% 以上で、スパイク以外の 3 倍以上のリクエスト（太字の警告色）は、スパイクで遅くなったリクエスト。'),
        @('周期・スパイク分析', 'スパイクの一覧', '発生時刻・長さ・前回からの間隔・毎分の何秒目か・件数・遅いリクエスト数と割合・遅いときの平均・最大・接続の平均・応答待ちの平均・新規接続の割合・開始の空白・開始の途切れ・遅かったリクエスト', 'スパイクごとの結果（先頭の 200 回）。発生時刻はスパイクのピークの時刻。'),
        @('周期・スパイク分析', '毎分の何秒目か', '秒（毎分）・件数・遅いリクエスト数・遅いリクエストの割合・スパイクの回数', '試験全体を時刻の秒ごとにまとめた結果と、遅いリクエストの割合の縦棒グラフ。特定の秒だけ高い場合は、時刻に同期した定期処理を疑います。'),
        @('周期・スパイク分析', 'スパイクの間隔', '間隔・回数・割合', 'スパイクのピークの間隔（多い順に 10 種類）。'),
        @('周期・スパイク分析', 'スレッドごとの間隔', '新規接続の件数・再接続の間隔・httpclient4.time_to_live・一致する割合・遅いリクエストの間隔', 'スレッドごとの新規接続（Connect > 0）・遅いリクエストの間隔と、JMeter の接続の最大再利用時間との比較。'),
        @('周期・スパイク分析', '1 秒ごとの推移', '時刻・件数・平均・最大・遅いリクエスト数・新規接続・スパイク', 'スパイクが最も多い 10 分間の 1 秒ごとの値と、応答時間・遅いリクエスト数のグラフ。'),
        @('応答時間分布', 'パーセンタイル', '最小・中央値・75/90/95/99/99.9%tile・最大', '基本指標 No.5～8（画面操作の単位）。'),
        @('応答時間分布', 'パーセンタイル', 'ばらつき・基準以内の割合（失敗を含む）', '基本指標 No.10・11。'),
        @('応答時間分布', '成否と応答時間の内訳', '件数と成功の割合', '「基準内で成功」「基準超過で成功」「失敗」の件数を種類別と全体で示します。「基準内で成功した割合」は基準内で成功した件数を失敗も含む全件で割った参考値です。合否には使いません。'),
        @('応答時間分布', '度数分布（全体・画面操作別）', '応答時間の範囲・件数・割合・累積の割合', '0～100・101～200・201～300・301～500・501～1,000・1,001～2,000・2,001～3,000・3,001～5,000・5,001～10,000・10,000 ms 超の 10 区分（応答時間は 1 ms 単位。各区分は上限の値を含み、次の区分は上限 + 1 ms から）。'),
        @('応答時間分布', 'Apdex', '満足・許容・不満・満足の割合・Apdex・評価', '基本指標 No.20。'),
        @('エラー分析', 'エラーの種類別', '分類', 'セッション切れ（ログイン画面に戻された）・HTTP 5xx（サーバエラー）・HTTP 4xx（リクエストエラー）・HTTP 3xx（リダイレクト）・エラー画面・エラー文字列の検出・画面検証エラー（期待した画面・文字列でない）・応答時間超過（検証）・タイムアウト・接続エラー・名前解決・TLS エラー・その他。応答コードとメッセージ・検証のメッセージから判定します（画面テストの指標シート）。'),
        @('エラー分析', 'エラーの種類別', '応答コード・応答メッセージ・検証メッセージ', 'JTL の responseCode・responseMessage・failureMessage（失敗した最初の検証のメッセージ）。数字だけが違うメッセージは同じ種類にまとめます。'),
        @('エラー分析', 'エラーの種類別', '件数・エラー中の割合・発生したリクエスト・最初 / 最後の発生', 'その種類のエラーの件数、全エラーに対する割合、件数の多いリクエスト（上位 3 つ）、最初と最後の発生時刻。'),
        @('エラー分析', 'リクエスト別のエラー件数', '分類ごとの列', 'リクエストごと・分類ごとのエラーの件数。'),
        @('エラー分析', '応答コードの内訳', '応答コードごとの列', 'リクエストごとの応答コード（HTTP ステータス）の件数（多い順に 10 種類 + その他）。2xx・3xx 以外は警告色。'),
        @('エラー分析', 'エラーの例・エラーの詳細', '発生日時・リクエスト・応答コード・送信した内容・応答本文・検証の結果', '集計元のエラー例を最大 100 件、error_detail.xml または scrn_result.log の詳細を最大 50 件表示します。本文は記録のある場合に先頭 600 文字まで表示します。'),
        @('ログ分析', '実行環境', 'JMeter・Java・OS・ホスト・CPU 数・最大ヒープ・文字コード・JMX・ログの期間', 'jmeter.log の起動時の情報。'),
        @('ログ分析', 'ログレベル別の件数', 'FATAL・ERROR・WARN・INFO・DEBUG', 'レベルごとの行数（FATAL は 1 件以上ある場合に表示。スタックトレースなどの続きの行は数えません）。'),
        @('ログ分析', 'WARN / ERROR', 'レベル・重要度・ロガー・メッセージ・件数・最初・最後・説明・影響', ('同種のメッセージをまとめ、影響の小さい WARN は「情報」とします。[セッション切れ検出]・[ログイン失敗]・[変数加算] は JMX のスクリプトの警告です。CookieManager の警告について、' + $script:CookieManagerNote)),
        @('ログ分析', 'summariser', '時刻・件数・区間・件/秒・平均・最小・最大・エラー・エラー率・動作中・開始済み・終了済み', 'JMX の定期サマリー（差し込み要素 summariser）が一定間隔（既定 30 秒）でログに出力する集計（+）と合計（=）。画面操作・リクエスト・サブリクエストをまとめた件数です。'),
        @('ログ分析', 'テスト終了のログ', '-', 'JMX のテスト終了処理がログに出力した行（画面操作・リクエストの件数と失敗、セッション切れの検出、ログインの成否、経過秒）。'),
        @('試験情報', '実行情報（run_info.txt）', '項目・値', 'テスト開始処理・終了処理（差し込み要素 setup_teardown）が記録した、実行方法・JMX・RUN ID・開始と終了・スレッド数・ランプアップ・ループ回数・実行時間・思考時間の倍率・ログイン方式・接続先・件数・セッション切れ・ログインの成否・JMeter / Java / OS・実行ホスト。'),
        @('試験情報', '入力ファイル', '種類・ファイル・サイズ・更新日時・使い方・件数', '結果フォルダのファイルと、レポートでの使い方（使用 / 未使用の理由）。'),
        @('試験情報', 'データの照合', '集計元・比較先・結果・説明', '結果ログ・実行情報とは画面操作とリクエストを別々に照合します。HTML レポートの Total とはリクエストとサブリクエストの合計を比較します。総件数と失敗件数のうち、記録のある項目を照合します（R23）。'),
        @('試験情報', 'このレポートの判定基準', '項目・値・変更方法', 'このレポートで使った基準の値と、変更するパラメータ。'),
        @('試験情報', '実行時のプロパティ・プロパティファイル', '名前・値', 'jmeter.log の「Setting JMeter property」（-J で指定した値）と「Loading additional properties from」（-q のファイル）。'))
    # ---------------------------------------------------------------- 入力ファイル
    $sh = New-Sheet $book '入力ファイル'
    $last = 7
    $r = Sheet-Header $sh '入力ファイル（レポートが読み込むファイル）' $sub '結果フォルダ（-i）のファイルを名前から自動で判別します。jmeter_scrn_tool の JMX は、JMX のフォルダの results\JMX名_日時\ に結果をまとめて出力します。文字コードは自動で判別します（BOM → UTF-8 → Shift_JIS（CP932）の順）。' $last
    SetWs $sh 2 @(26, 30, 22, 40, 48, 8)
    $tb = Guide-Table $sh $r @((Col 'ファイル' '' '' 1 $true), (Col '出力する要素' '' '' 1 $true), (Col '形式・文字コード' '' '' 1 $true), (Col 'このレポートでの使い方' '' '' 1 $true), (Col '主な内容' '' '' 2 $true)) @(
        @('result.jtl', '[必須] JTL出力（差し込み要素 jtl_writer）', 'CSV（UTF-8。1 行目は列名。サブ結果の行を含む）', '集計の元データ（画面操作・リクエスト・サブリクエスト）。最優先で使います。', 'timeStamp, elapsed, label, responseCode, responseMessage, threadName, dataType, success, failureMessage, bytes, sentBytes, grpThreads, allThreads, URL, Latency, IdleTime, Connect。'),
        @('error_detail.xml', '[任意] エラー詳細出力（差し込み要素 error_writer）', 'XML（UTF-8）', 'エラーの詳細（リクエスト・レスポンス・検証の結果）。強制終了で閉じタグがない場合も、読めたところまで使います。', 'httpSample 要素（失敗したサンプルだけ）と、assertionResult・requestHeader・responseHeader・responseData など。'),
        @('scrn_result.log', '[任意] 結果ログ出力（差し込み要素 result_log）', 'タブ区切り（UTF-8）', '件数・失敗件数の照合、エラーのリクエスト・レスポンスの内容（error_detail.xml がない場合）、JTL がない場合の元データ（Latency・Connect・スレッド数なし）。', '日時・種別（画面操作 / リクエスト）・結果（OK / NG）・ステータス・応答時間ms・受信バイト・ラベル・リクエスト・スレッド・メッセージ（失敗した行は、続く行にリクエストとレスポンスの先頭）。'),
        @('run_info.txt', '[任意] 開始・終了処理（差し込み要素 setup_teardown）', 'テキスト（キー=値。UTF-8）', '試験の概要（実行方法・負荷の条件・ログイン方式・接続先）、試験情報シートの実行情報、セッション切れ・ログインの成否の問題点、件数の照合。', 'run_id, jmx, start, mode（GUI / CLI）, threads, ramp_up, loops, duration, think_time_rate, login_mode, hosts, jmeter_version, java_version, os, client_host（開始時）と end, elapsed_sec, tx_total, tx_ng, req_total, req_ng, session_expired, login_ok, login_ng（終了時）。'),
        @('jmeter.log', 'テスト終了処理が作る写し（その回の分だけ。UTF-8）', 'テキスト', '実行環境・実行時のプロパティ・WARN / ERROR・summariser・スレッドグループの起動・停止の操作。Apdex のしきい値、周期・スパイク分析で比べる httpclient4.time_to_live。', 'JMeter のログ（-j で指定したログ。GUI 起動用の bat は results\jmeter_gui.log）から、テストの開始の少し前以降の行を写したもの。'),
        @('report\statistics.json', 'jmeter -g result.jtl -o report で作った HTML レポート', 'JSON', '件数・エラー件数の照合。', 'ラベルごとの sampleCount, errorCount, meanResTime, medianResTime, pct1ResTime（90）, pct2ResTime（95）, pct3ResTime（99）など。'),
        @('*.jtl（XML 形式）・*.csv（JTL 形式）', 'jmeter.save.saveservice.output_format=xml にした場合・別の名前で保存した JTL', 'XML / CSV', '集計の元データとして読み込みます（result.jtl がない場合）。', 'XML: httpSample / sample 要素の属性（t, lt, ct, ts, s, lb, rc, rm, tn, by, sby, ng, na）。'),
        @('JMX', 'jmeter_scrn_tool の generate', 'XML', 'テストプラン名（TestPlan の testname）。', 'jmeter.log の Loading file のパス、または結果フォルダ・その 1～2 つ上のフォルダの同じ名前の JMX。'))
    # ---------------------------------------------------------------- よくある問題と対策
    $sh = New-Sheet $book 'よくある問題と対策'
    $last = 7
    $r = Sheet-Header $sh 'よくある問題と対策（数値の傾向から考えられる原因）' $sub 'レポートの数値の傾向ごとに、考えられる原因と、確認すること・対策をまとめたものです。サマリーの「問題点・リスクと推奨対応」と合わせて使います。設定・差し込み要素の名前は scrn_definition.xlsx の「設定」「差し込み要素」シートの名前です。' $last
    SetWs $sh 2 @(5, 34, 16, 44, 52, 8)
    $sh.FreezeRows = 5
    $tb = Guide-Table $sh $r @((Col 'No' 'int' 'c'), (Col '症状（数値の傾向）' '' '' 1 $true), (Col '主なシート' '' '' 1 $true), (Col '考えられる原因' '' '' 1 $true), (Col '確認すること・対策' '' '' 2 $true)) @(
        @(1, 'セッション切れ（ログイン画面に戻された）が多い', 'エラー分析・サマリー・ログ分析', 'セッションのタイムアウトが思考時間・ループの間隔より短い、クッキーが送られていない（cookie_manager が無効・ドメインの不一致）、同じユーザーで同時にログインして前のセッションが無効になった、ロードバランサの振り分け（スティッキーセッションの無効）。', 'セッションのタイムアウト時間と思考時間（think_time_ms × THINK_TIME_RATE）を比べます。テストデータのユーザー数をスレッド数以上にします（csv_share_mode）。GUI の結果ツリーで Set-Cookie と Cookie のヘッダを確認します。ログイン方式 once で起きる場合は each で再現するか確認します。'),
        @(2, 'ログインに失敗する', 'サマリー・エラー分析・ログ分析', 'ユーザー・パスワードの誤り、CSRF トークンが送られていない、ログインの行の画面検証文字列がログイン後の画面と合わない、アカウントのロック・同時ログインの制限。', 'テストデータ（data\users.csv）、ログインの行の画面検証文字列、差し込み要素 token_carry、jmeter.log の「[ログイン失敗]」の行を確認します。1 スレッド・1 ループで GUI 実行し、結果ツリーで応答の画面を確認します。'),
        @(3, 'フォームの送信（POST）だけ 403 / 419 / 400 が多い', 'エラー分析', 'CSRF トークン（hidden の _csrf など）が送られていない・古い。トークンの名前が設定 token_names にない。', '直前の画面の応答（結果ツリー）でトークンの名前を確認し、token_names に追加します。トークンをヘッダで送る画面は token_header_name を設定します。'),
        @(4, 'HTTP は 200 だが、エラー画面の検出・画面検証エラーが多い', 'エラー分析', '業務エラー（入力エラー・データの重複・在庫なし）、テストデータの不足、画面検証文字列の誤り（画面の文言の変更）、前の画面の値（ID など）の抽出の失敗。', 'エラーの詳細の応答本文を見ます。抽出（正規表現抽出・CSS抽出・JSON抽出）の変数が空でないか、Debug Sampler（差し込み要素 debug_sampler）で確認します。'),
        @(5, 'エラー率が高く、HTTP 5xx（500・502・503・504）が多い', 'エラー分析・時系列', 'サーバ内部の例外、処理の過負荷、コネクションプール・スレッドの枯渇、依存先（DB・外部連携）の障害、ゲートウェイのタイムアウト（504）。', '同時刻のアプリケーション・AP サーバ・DB のログ、CPU・メモリ・接続数を確認します。スレッド数を下げて再現するかを確認し、負荷に依存するかを切り分けます。'),
        @(6, '埋め込みリソースで 404 が多い', '埋め込みリソース', '存在しない画像・CSS・JavaScript、外部サイトのリソース（広告・解析）の取得。', '設定 embedded_exclude で除外するか、embedded_include を空欄（同じホストだけ）にします。画面の不具合であれば開発者に連絡します。'),
        @(7, '画面操作の応答時間が長いが、画面本体のリクエストは速い', '画面別統計・埋め込みリソース', '埋め込みリソースの件数・サイズが大きい、キャッシュが効いていない（cache_manager が OFF・反復ごとにキャッシュを消去）、リダイレクトが多い、Ajax の呼び出しが多い。', '画面操作の内訳と、埋め込みリソースシートのサブリクエスト別の集計で、時間の合計が大きいものを特定します。実際のブラウザはリソースを並列に取得しキャッシュも使うため、embedded_parallel・cache_manager の設定を実際の利用に合わせます。'),
        @(8, 'タイムアウト（SocketTimeoutException・Read timed out）', 'エラー分析・時系列', 'サーバの処理の遅延・停止、または設定 response_timeout / connect_timeout が短すぎる。', 'サーバの処理状況（スレッドダンプ・遅いクエリ）とタイムアウトの設定値を確認します。'),
        @(9, '接続エラー（Connection refused・reset・NoHttpResponse）', 'エラー分析・時系列', 'サーバ・ロードバランサの停止や再起動、接続数の上限、KeepAlive のタイムアウトの不一致（サーバが先に切断）。', 'サーバの起動状態・最大接続数を確認します。'),
        @(10, '応答時間が時間とともに増える（応答時間の安定性が警告）', '時系列・サマリー', 'メモリリーク（GC の増加）、コネクションプール・スレッドの枯渇、セッション情報・キャッシュ・DB のデータの肥大化、ログ・一時ファイルの増加。', '長時間の試験で再確認し、GC ログ・ヒープの推移・セッション数・DB の実行計画・テーブルの件数を確認します。'),
        @(11, '99%tile だけが大きい（ばらつき大）・最大が突出', '応答時間分布・時系列', 'GC による一時停止（STW）、ロック待ち、一部のデータだけ遅い処理、外部連携の遅延、ウォームアップ（初回の接続・JIT・キャッシュがない初回の表示）。', '遅い操作の時刻・データを特定し（エラー分析・時系列）、同じ時刻のサーバの状況を確認します。初回だけの場合はランプアップを長くし、最初の数分を評価から外して考えます。'),
        @(12, 'Connect（接続）が大きい・新規接続の割合が大きい', 'リクエスト別統計', 'KeepAlive が無効、TLS のハンドシェイクのコスト、ロードバランサ・プロキシの接続処理、名前解決の遅延。', '設定 keep_alive、サーバ・LB の KeepAlive、TLS のセッション再利用を確認します。'),
        @(13, 'スループット（件/分）が想定と違う', '時系列・画面別統計', '思考時間（画面一覧の思考時間・設定 think_time_ms・think_time_random_ms・THINK_TIME_RATE）、スループットの制御（throughput_timer）、応答時間の増加。', '1 スレッドの 1 回の操作 ≒ 応答時間 + 思考時間です。目標の業務量に合わせて THREADS・THINK_TIME_RATE を調整します（THINK_TIME_RATE=0 で思考時間なし）。'),
        @(14, 'スレッドを増やしても画面操作のスループットが伸びない', '時系列・リクエスト別統計', 'サーバの処理能力の上限（応答時間が増えて相殺）、または JMeter 側の上限（GUI のリスナー・CPU）。', '応答時間の推移と JMeter の CPU を確認します。GUI での実行が上限の場合は、結果ツリーを「エラーのみ」にするか、CLI での実行を検討します。'),
        @(15, 'GUI で停止した後、最後の時刻にエラーが出ている', 'エラー分析・時系列', '「停止」は実行中のリクエストを中断するため、中断したリクエストがエラーになる（ログには Interrupting の WARN）。', '停止の時刻のエラーは判定から除いて考えます。「シャットダウン」を使うと、実行中のリクエストの完了を待ってから停止します。'),
        @(16, 'run_info.txt・jmeter.log の写しがない・件数が 0', '試験情報', 'テスト終了処理が動く前に JMeter を閉じた・強制終了した、差し込み要素 setup_teardown・result_log を OFF にした。', '停止の後、GUI の右上の動作中のスレッド数が 0 になってから JMeter を閉じます。'),
        @(17, 'JTL と HTML レポートで件数が違う', '試験情報', '別の実行の JTL で作ったレポート、レポートのフィルタ（sample_filter・期間）。', '結果フォルダ・ファイルの更新日時を確認し、同じ実行のファイルでレポートを作ります。'),
        @(18, 'HTML レポートとパーセンタイルの値が違う', '試験情報', 'HTML レポートはラベルごとに直近 20,000 件だけで計算します（本レポートは全件）。', '件数が 20,000 件を超えるラベルは、本レポート（全件）の値を使って判断します。'),
        @(19, 'jmeter.log に OutOfMemoryError', 'ログ分析', 'JMeter（負荷をかける側）のヒープ不足（スレッド数・応答サイズ・GUI のリスナー）。', '設定 heap（GUI 起動用の bat の HEAP）を増やし、結果ツリーを「エラーのみ」（設定 view_tree_errors_only）にします。結果が欠けているため再試験します。'),
        @(20, '件数が少なく統計値が参考値になる', '画面別統計', '実行時間が短い、思考時間が長い、画面操作の頻度が低い。', '実行時間を延ばして、画面操作ごとに 30 件以上（できれば数百件以上）にします。'),
        @(21, '応答時間が一定の間隔（約 1 分ごとなど）で悪化する・summariser の行が 1 行おきに悪化する', '周期・スパイク分析・時系列・ログ分析', '時刻に同期した定期処理（監視の収集・バッチ・DB のイベント）、一定の間隔で動く処理（AP サーバの GC による一時停止（STW）・コネクションプールの検査・接続の取得待ち）、JMeter の接続の作り直し（httpclient4.time_to_live）、JMeter 自身の一時停止。', '周期・スパイク分析シートの周期・時刻・遅れの内訳・新規接続の割合・開始の空白から、サーバ側・接続・JMeter 側のどれかを切り分けます。'))
    # ---------------------------------------------------------------- 用語集
    $sh = New-Sheet $book '用語集'
    $last = 5
    $r = Sheet-Header $sh '用語集' $sub '画面テストと JMeter の用語です。' $last
    SetWs $sh 2 @(24, 26, 90, 8)
    $tb = Guide-Table $sh $r @((Col '用語' '' '' 1 $true), (Col '英語・JMeter での表記' '' '' 1 $true), (Col '説明' '' '' 2 $true)) @(
        @('画面操作（トランザクション）', 'Transaction / Transaction Controller', '利用者の 1 回の操作（画面の表示・ボタンの押下）。jmeter_scrn_tool の JMX では、画面一覧の画面ID・画面名・操作が同じ行を 1 つの Transaction Controller にまとめ、その中のリクエストの応答時間の合計を画面操作の応答時間として記録します。'),
        @('リクエスト / サブリクエスト', 'Sample / Sub-result', 'リクエスト = 画面一覧の 1 行の HTTP リクエスト。サブリクエスト = リクエストの中で取得したリダイレクト先・埋め込みリソース（JTL ではラベルの末尾に -0・-1 …）。'),
        @('埋め込みリソース', 'Embedded Resources', '画面（HTML）が参照する画像・CSS・JavaScript・フォント。JMeter は HTML を解析して取得します（差し込み要素 embedded_resources）。'),
        @('応答時間', 'Response Time / elapsed', 'リクエストを送り始めてから応答を最後まで受け取るまでの時間（ms）。接続の確立を含み、思考時間（待機）は含みません。'),
        @('思考時間', 'Think Time', '利用者が画面を見て次の操作をするまでの時間。JMX では画面操作の後に一時停止（Flow Control Action とランダムタイマー）として入れます。応答時間には含みません。'),
        @('セッション', 'Session（JSESSIONID など）', 'サーバがログインの状態などを覚えるしくみ。クッキーでセッション ID を送り合います。一定時間操作しないとタイムアウトで無効になります。'),
        @('クッキー', 'Cookie（HTTP Cookie Manager）', 'サーバが Set-Cookie ヘッダで渡し、ブラウザ（JMeter）が以降のリクエストで送り返す値。JMX ではクッキー管理（cookie_manager）がスレッドごとに保持します。'),
        @('CSRF トークン', 'CSRF Token', '画面の hidden 項目・meta タグで渡され、フォームの送信のときに送り返す値。送らないと 403 などのエラーになります（差し込み要素 token_carry が自動で引き継ぎます）。'),
        @('リダイレクト', 'Redirect（301 / 302 / 303）', 'サーバが別の URL へ移動させる応答。ログインの後のメニューへの移動など。JMeter はリダイレクトを追い、各段をサブリクエストとして記録します。'),
        @('キャッシュ', 'Cache（HTTP Cache Manager）', '一度取得した埋め込みリソースを再取得しないしくみ。実際のブラウザに近い通信量にするために使います（差し込み要素 cache_manager）。'),
        @('スループット', 'Throughput', '単位時間あたりに処理した件数（件/秒・件/分）。'),
        @('Latency（レイテンシ）', 'Latency', '送信を始めてから応答の最初の 1 バイトを受け取るまでの時間。サーバの処理時間の目安です。'),
        @('Connect', 'Connect Time', 'TCP（と TLS）の接続を確立するまでの時間。接続を再利用した場合は 0 です。'),
        @('パーセンタイル', 'Percentile（X%tile）', 'データを小さい順に並べたとき、全体の X% がその値以下になる値。90%tile は「10 回の操作のうち 9 回はこの時間以内」を表します。'),
        @('中央値', 'Median', '50%tile。データのちょうど真ん中の値で、外れ値の影響を受けにくい代表値です。'),
        @('Apdex', 'Application Performance Index', '応答時間の満足度を 0～1 の 1 つの数値で表す業界標準の指標。満足（T 以下）・許容（T～F）・不満（F 超・エラー）の件数から計算します。'),
        @('スレッド（仮想ユーザー）', 'Thread / Virtual User', 'JMeter が同時に動かす利用者の数。1 スレッドが 1 人の利用者として、画面一覧の順に操作します。'),
        @('Ramp-Up（ランプアップ）', 'Ramp-Up Period', 'すべてのスレッドを起動し終わるまでの時間。負荷を急に上げず、徐々に増やすために使います。'),
        @('定常状態', 'Steady State', '負荷（スレッド数）が一定になっている区間。性能の評価はこの区間で行います。'),
        @('停止 / シャットダウン', 'Stop / Shutdown', 'JMeter の GUI の停止の操作。停止は実行中のリクエストを中断してすぐに止め、シャットダウンは実行中のリクエスト（サンプラー）の完了を待ってから止めます。'),
        @('JTL', 'JMeter Test Log', 'JMeter の結果ファイル。1 行 = 1 回の画面操作・リクエスト・サブリクエストの結果（CSV または XML）。'),
        @('サンプル / ラベル', 'Sample / Label', 'JMeter が記録する 1 回の結果がサンプル、その名前（画面操作・HTTP リクエストの名前）がラベルです。本レポートはラベルごとに集計します。'),
        @('アサーション（検証）', 'Assertion', '応答が期待どおりか（ステータス・画面の文字列・エラーの文字列・応答時間）を確認する JMeter の要素。失敗するとエラーとして記録されます。'),
        @('結果ツリー', 'View Results Tree', 'GUI で各リクエストの送信内容・応答の画面・ヘッダを確認するリスナー。メモリを多く使うため、負荷をかけるときは「エラーのみ」にします。'),
        @('集計レポート / 統計レポート', 'Summary Report / Aggregate Report', 'GUI でラベルごとの件数・応答時間・エラー率を表示するリスナー。試験中の監視に使います。'),
        @('KeepAlive', 'HTTP Keep-Alive / Persistent Connection', '同じ接続を複数のリクエストで使い回すこと。接続の確立の時間（Connect）を省けます。'),
        @('SLA・性能要件', 'Service Level Agreement', '満たすべき性能の約束（例: 画面の 90%tile 3 秒以内・エラー率 1% 以下）。本レポートの判定基準はパラメータで要件に合わせます。'),
        @('ボトルネック', 'Bottleneck', '全体の性能を制限している部分（CPU・メモリ・DB・ネットワーク・外部連携など）。'),
        @('summariser（定期サマリー）', 'Summariser', 'JMeter が一定間隔（既定 30 秒）でログ・コンソールに出力する集計（+ / =）。'),
        @('HTML レポート（ダッシュボード）', 'Dashboard Report', 'JMeter が -g（または -e -o）で JTL から作る HTML のレポート。statistics.json に統計値を出力します。'),
        @('スパイク', 'Spike', '短い時間に、全体（または一部のリクエスト）の応答時間がまとめて遅くなること。本レポートでは、遅いリクエストが 1 秒間に集中した時間（周期・スパイク分析シート）。'),
        @('遅いリクエスト', 'Slow Sample', '本レポートで、応答時間が同じリクエストの中央値の 2 倍以上、かつ中央値より 200 ms 以上長いリクエスト（基準は -SlowThreshold で指定可）。'),
        @('新規接続・接続の最大再利用時間', 'Connection Time To Live（httpclient4.time_to_live）', 'JMeter（HttpClient4）は接続を再利用し（KeepAlive）、作ってから time_to_live（JMeter 5.6.3 の既定 60,000 ms）を過ぎた接続は作り直します。作り直したリクエストは Connect > 0（新規接続）になります。'),
        @('GC による一時停止（STW）', 'Stop-The-World Pause', 'Java の GC（ガベージコレクション）で、すべてのスレッドが一時停止すること。サーバで起きると応答待ちが、JMeter で起きると応答時間とリクエストの開始の空白が大きくなります。'))
    return $book
}
# -Guide: 説明書（docs\JMeter_Report_Metrics_Guide.xlsx）と Base64 文字列を出力する
function Invoke-Guide {
    $out = $OutFile
    if (-not $out) {
        $out = Join-Path (Join-Path $script:ScriptDir 'docs') ($script:GuideName + '.xlsx')
    } else {
        $outRaw = $out.Trim()
        $hadTrailingQuote = $outRaw.EndsWith('"')
        $outTrim = $outRaw.TrimEnd('"')
        $isDirOut = $hadTrailingQuote -or $outTrim.EndsWith('\') -or $outTrim.EndsWith('/') -or (Test-Path -LiteralPath (FullPath $outTrim) -PathType Container)
        if ($isDirOut) {
            $outDirClean = $outTrim.TrimEnd('\', '/')
            if (-not $outDirClean -or $outDirClean -match '^[A-Za-z]:$') { $outDirClean = $outTrim.TrimEnd('\', '/') + '\' }
            $out = Join-Path $outDirClean ($script:GuideName + '.xlsx')
        } else {
            $out = $outTrim
        }
    }
    if ([System.IO.Path]::GetExtension($out) -ne '.xlsx') { $out += '.xlsx' }
    $book = Build-Guide
    $bytes = Save-Book $book $out
    $b64 = Write-Base64File $out $bytes
    Write-Host ('説明書 : ' + (FullPath $out))
    Write-Host ('Base64 : ' + $b64)
}

# ============================================================================= 入力フォルダ自動認識・選択ダイアログ
# 結果フォルダを探す既定の場所（jmeter_report.ps1 と同じ階層の output）。jmeter_scrn_tool の JMX の結果は、
# JMX のフォルダ（既定 output）の results\JMX名_日時\ にできる
function Get-DefaultInputDir { return (Join-Path $script:ScriptDir 'output') }
# レポートの既定の出力先（jmeter_report.ps1 と同じ階層の reports）
function Get-DefaultOutputDir { return (Join-Path $script:ScriptDir 'reports') }
# バイト数 → 見やすい単位（B / KB / MB / GB）
function Format-ByteSize([long]$bytes) {
    if ($bytes -ge 1073741824) { return (([double]$bytes / 1073741824.0).ToString('0.00', $script:Inv) + ' GB') }
    if ($bytes -ge 1048576) { return (([double]$bytes / 1048576.0).ToString('0.0', $script:Inv) + ' MB') }
    if ($bytes -ge 1024) { return (([double]$bytes / 1024.0).ToString('0.0', $script:Inv) + ' KB') }
    return ([string]$bytes + ' B')
}
# フォルダ名・RUN ID に含まれる日時（例: 20261108_170251）を解析する（なければ $null）
function Try-ParseRunTimestamp([string]$text) {
    if ([string]::IsNullOrWhiteSpace($text)) { return $null }
    $m = [regex]::Match($text, '(?<!\d)(20\d{2})[-_/]?(\d{2})[-_/]?(\d{2})[-_ T]?(\d{2})[:_-]?(\d{2})[:_-]?(\d{2})(?!\d)')
    if ($m.Success) {
        try {
            return ([DateTime]::new([int]$m.Groups[1].Value, [int]$m.Groups[2].Value, [int]$m.Groups[3].Value,
                    [int]$m.Groups[4].Value, [int]$m.Groups[5].Value, [int]$m.Groups[6].Value))
        } catch { }
    }
    $m2 = [regex]::Match($text, '(?<!\d)(20\d{2})[-_/]?(\d{2})[-_/]?(\d{2})(?!\d)')
    if ($m2.Success) {
        try { return ([DateTime]::new([int]$m2.Groups[1].Value, [int]$m2.Groups[2].Value, [int]$m2.Groups[3].Value)) } catch { }
    }
    return $null
}
# JTL ファイルの先頭数行だけを高速に確認する（形式・先頭サンプルの時刻）
function Peek-JtlInfo([string]$path) {
    $info = @{ IsXml = $false; StartTime = $null }
    if (-not $path) { return $info }
    try {
        $sr = [System.IO.StreamReader]::new($path, [System.Text.UTF8Encoding]::new($false), $true)
        try {
            $firstLine = $null
            while ($null -ne ($ln = $sr.ReadLine())) {
                $t = $ln.TrimStart([char]0xFEFF)
                if ($t.Trim().Length -gt 0) { $firstLine = $t; break }
            }
            if ($null -eq $firstLine) { return $info }
            if ($firstLine.TrimStart().StartsWith('<')) {
                $info.IsXml = $true
                $checkLine = $firstLine
                for ($k = 0; $k -lt 25 -and $null -ne $checkLine; $k++) {
                    $xm = [regex]::Match($checkLine, '\bts="(\d{10,16})"')
                    if ($xm.Success) {
                        $ms = 0L
                        if ([long]::TryParse($xm.Groups[1].Value, [ref]$ms)) { $info.StartTime = FromEpoch $ms }
                        break
                    }
                    $checkLine = $sr.ReadLine()
                }
                return $info
            }
            $dlm = Get-JtlDelimiter $firstLine
            $cols = [ScrnArr]::SplitCsvQuoted($firstLine, $dlm)
            if ($null -eq $cols) { $cols = $firstLine.Split($dlm) }
            $ix = @{}
            for ($k = 0; $k -lt $cols.Length; $k++) {
                $nm = $cols[$k].Trim().Trim('"')
                if (-not $ix.ContainsKey($nm)) { $ix[$nm] = $k }
            }
            $dataLine = $null
            $tsIdx = 0
            if ($ix.ContainsKey('timeStamp') -and $ix.ContainsKey('elapsed')) {
                $tsIdx = [int]$ix['timeStamp']
                while ($null -ne ($ln = $sr.ReadLine())) {
                    if ($ln.Trim().Length -gt 0) { $dataLine = $ln; break }
                }
            } else {
                $dataLine = $firstLine
                $tsIdx = 0
            }
            if ($dataLine) {
                $f = [ScrnArr]::SplitCsvQuoted($dataLine, $dlm)
                if ($null -eq $f) { $f = $dataLine.Split($dlm) }
                if ($tsIdx -ge 0 -and $tsIdx -lt $f.Length) {
                    $tsRaw = $f[$tsIdx].Trim()
                    $ms = 0L
                    if ([long]::TryParse($tsRaw, [ref]$ms) -and $ms -ge 946684800000L) {
                        $info.StartTime = FromEpoch $ms
                    } elseif ($tsRaw.Length -gt 0) {
                        try { $info.StartTime = FromEpoch (ParseJtlTime $tsRaw) } catch { }
                    }
                }
            }
        } finally {
            $sr.Dispose()
        }
    } catch { }
    return $info
}
# jmeter.log の先頭部分（最大 120 行）だけを高速に読み、開始時刻・JMX・接続先・スレッド設定を取り出す
function Peek-JMeterLogHead([string]$path) {
    $info = @{ StartTime = $null; JmxPath = ''; Host = ''; Threads = ''; Version = '' }
    if (-not $path) { return $info }
    try {
        $enc = Get-TextEncoding $path 65536
        $sr = [System.IO.StreamReader]::new($path, $enc, $true)
        try {
            $rxTime = [regex]'^(\d{4}-\d{2}-\d{2} \d{2}:\d{2}:\d{2})'
            for ($n = 0; $n -lt 120 -and $null -ne ($line = $sr.ReadLine()); $n++) {
                if ($n -eq 0 -and $line.Length -gt 0 -and $line[0] -eq [char]0xFEFF) { $line = $line.Substring(1) }
                if ($null -eq $info.StartTime) {
                    $tm = $rxTime.Match($line)
                    if ($tm.Success) {
                        $dt = [datetime]::MinValue
                        if ([datetime]::TryParseExact($tm.Groups[1].Value, 'yyyy-MM-dd HH:mm:ss', $script:Inv, [System.Globalization.DateTimeStyles]::None, [ref]$dt)) {
                            $info.StartTime = $dt
                        }
                    }
                }
                if (-not $info.JmxPath -and $line -match 'Loading file:\s*(.+)$') { $info.JmxPath = $Matches[1].Trim() }
                if (-not $info.Host -and $line -match 'Setting (?:JMeter|Global) property:\s*([^=]*HOST)=(.+)$') { $info.Host = $Matches[1].Trim() + '=' + $Matches[2].Trim() }
                if (-not $info.Threads -and $line -match 'Setting (?:JMeter|Global) property:\s*THREADS=(.+)$') { $info.Threads = $Matches[1].Trim() }
                if (-not $info.Version -and $line -match 'o\.a\.j\.JMeter:\s*Version (\S+)') { $info.Version = $Matches[1].Trim() }
            }
        } finally {
            $sr.Dispose()
        }
    } catch { }
    return $info
}
# スキャン時に UNC パスでネットワーク待機しないようにしつつ JMX の TestPlan 名を取得する
function Read-JmxInfoSafe([string]$jmxPath, [string]$resultDir) {
    if (-not $jmxPath) { return $null }
    $norm = $jmxPath.Replace('/', '\')
    if ($norm.StartsWith('\\')) {
        $nm = Get-OriginalJmxFileName $norm
        foreach ($up in @('.', '..', '..\..')) {
            $cand = Join-Path (Join-Path $resultDir $up) $nm
            if (Test-Path -LiteralPath $cand -PathType Leaf) { return (Read-JmxInfo $cand $resultDir) }
        }
        return $null
    }
    return (Read-JmxInfo $jmxPath $resultDir)
}
# 1 つのディレクトリがレポート出力可能かを判定し、出力可能な場合は選択ダイアログ用の情報を返す（不可なら $null）
function Inspect-CandidateDir([string]$dir, [string]$rootDir) {
    $files = @(Get-ChildItem -LiteralPath $dir -File -ErrorAction SilentlyContinue | Sort-Object $script:NewestFirst)
    if ($files.Count -eq 0) { return $null }
    $dirNorm = $dir.TrimEnd('\', '/')
    if (-not $dirNorm -or $dirNorm -match '^[A-Za-z]:$') { $dirNorm = $dir }
    $leafName = [System.IO.Path]::GetFileName($dirNorm)
    $inp = @{ Dir = $dirNorm; RunId = '' }
    Select-ResultFiles $files $inp
    if (-not $inp.Jtl -and -not $inp.ApiLog) { return $null }
    $fileByPath = @{}
    foreach ($fi0 in $files) { $fileByPath[$fi0.FullName] = $fi0 }
    $primaryJtl = if ($inp.Jtl) { $fileByPath[$inp.Jtl] } else { $null }
    $apiLog = if ($inp.ApiLog) { $fileByPath[$inp.ApiLog] } else { $null }
    $primarySource = if ($primaryJtl) { $primaryJtl } else { $apiLog }
    $runId = $inp.RunId
    $runInfoPath = $inp.RunInfo
    $logPath = $inp.Log; $errXml = $inp.ErrXml
    $statsPath = $null
    foreach ($dn in @('report', 'report_all')) {
        $sp = Join-Path (Join-Path $dirNorm $dn) 'statistics.json'
        if (-not $statsPath -and (Test-Path -LiteralPath $sp -PathType Leaf)) { $statsPath = $sp }
    }
    if (-not $statsPath) {
        foreach ($sd in @(Get-ChildItem -LiteralPath $dirNorm -Directory -ErrorAction SilentlyContinue)) {
            if ($sd.Name -like 'report_S*') { continue }
            $sp = Join-Path $sd.FullName 'statistics.json'
            if (Test-Path -LiteralPath $sp -PathType Leaf) { $statsPath = $sp; break }
        }
    }

    # 高速メタデータ読み取り（巨大 JTL / ログは先頭のみ読む）
    $jtlInfo = if ($primaryJtl) { Peek-JtlInfo $primaryJtl.FullName } else { $null }
    $runInfo = $null
    if ($runInfoPath) { try { $runInfo = Read-RunInfo $runInfoPath } catch { } }
    $logInfo = if ($logPath) { Peek-JMeterLogHead $logPath } else { $null }
    $jmxInfo = if ($logInfo -and $logInfo.JmxPath) { Read-JmxInfoSafe $logInfo.JmxPath $dirNorm } else { $null }
    $statsInfo = $null
    if ($statsPath) { try { $statsInfo = Read-Statistics $statsPath } catch { } }

    $planName = ''
    if ($jmxInfo -and $jmxInfo.Name) { $planName = $jmxInfo.Name.Trim() }
    elseif ($logInfo -and $logInfo.JmxPath) { $planName = [System.IO.Path]::GetFileNameWithoutExtension((Get-OriginalJmxFileName $logInfo.JmxPath)) }

    # 実行日時の推定（JTL 先頭 → jmeter.log → RUN ID/フォルダ名 → ファイル更新日時）
    $execTime = $null
    if ($jtlInfo -and $jtlInfo.StartTime) { $execTime = $jtlInfo.StartTime }
    if ($null -eq $execTime -and $logInfo -and $logInfo.StartTime) { $execTime = $logInfo.StartTime }
    if ($null -eq $execTime) { $execTime = Try-ParseRunTimestamp $runId }
    if ($null -eq $execTime) { $execTime = Try-ParseRunTimestamp $leafName }
    if ($null -eq $execTime) { $execTime = $primarySource.LastWriteTime }

    # ルートからの相対パスと親コンテキスト
    $rootNorm = $rootDir.TrimEnd('\', '/')
    if (-not $rootNorm -or $rootNorm -match '^[A-Za-z]:$') { $rootNorm = $rootDir }
    $rootLabel = [System.IO.Path]::GetFileName($rootNorm)
    if (-not $rootLabel) { $rootLabel = $rootNorm }
    $relPath = ''
    $relDisplay = '(' + $rootLabel + ' 直下)'
    $parentCtx = ''
    if (-not $dirNorm.Equals($rootNorm, [System.StringComparison]::OrdinalIgnoreCase)) {
        if ($dirNorm.StartsWith($rootNorm + '\', [System.StringComparison]::OrdinalIgnoreCase)) {
            $relPath = $dirNorm.Substring($rootNorm.Length + 1)
        } else {
            $relPath = $leafName
        }
        $relDisplay = $relPath
        $segs = $relPath.Split('\')
        if ($segs.Length -ge 2) {
            $meaningful = [System.Collections.Generic.List[string]]::new()
            for ($k = 0; $k -lt $segs.Length - 1; $k++) {
                $sg = $segs[$k]
                if ($sg -ieq 'results' -or $sg -ieq 'result') { continue }
                $meaningful.Add($sg)
            }
            if ($meaningful.Count -gt 0) { $parentCtx = ($meaningful -join ' / ') }
        }
    }

    # わかりやすい選択名の組み立て
    $structTag = '[画面テスト]'
    if ($runInfo -and $runInfo.Contains('mode')) { $structTag = '[画面テスト・' + [string]$runInfo['mode'] + ']' }
    $nameParts = [System.Collections.Generic.List[string]]::new()
    if (-not $relPath) {
        $nameParts.Add($relDisplay)
    } elseif ($parentCtx) {
        $nameParts.Add($parentCtx)
    }
    $testPart = ''
    if ($planName -and -not $runId.Equals($planName, [System.StringComparison]::OrdinalIgnoreCase) -and -not $runId.StartsWith($planName, [System.StringComparison]::OrdinalIgnoreCase)) {
        $testPart = $planName + ' [' + $runId + ']'
    } else {
        $testPart = $runId
    }
    if (-not $primaryJtl -and $apiLog) { $testPart += ' (scrn_result.log のみ)' }
    if ($testPart) { $nameParts.Add($testPart) }
    $displayName = $structTag + ' ' + ($nameParts -join ' / ')

    # データ概要・検出ファイル一覧
    $sampleCount = $null
    $errorCount = $null
    $sizeText = Format-ByteSize ([long]$primarySource.Length)
    if ($statsInfo -and $statsInfo.ContainsKey('Total')) {
        $sampleCount = [long]$statsInfo['Total'].N
        $errorCount = [long]$statsInfo['Total'].Err
        $dataSummary = $sizeText + ' (' + (N0 $sampleCount) + ' 件 / エラー ' + (N0 $errorCount) + ')'
    } elseif (-not $primaryJtl) {
        $dataSummary = $sizeText + ' (結果ログのみ)'
    } else {
        $dataSummary = $sizeText + ' (JTL)'
    }
    $detected = [System.Collections.Generic.List[string]]::new()
    if ($primaryJtl) { $detected.Add('JTL: ' + $primaryJtl.Name + ' (' + $sizeText + ')') }
    if ($apiLog) { $detected.Add('結果ログ: scrn_result.log') }
    if ($runInfoPath) { $detected.Add('実行情報: run_info.txt') }
    if ($logPath) { $detected.Add('JMeterログ: ' + [System.IO.Path]::GetFileName($logPath)) }
    if ($statsPath) { $detected.Add('HTML統計: ' + [System.IO.Path]::GetFileName([System.IO.Path]::GetDirectoryName($statsPath)) + '\statistics.json') }
    if ($errXml) { $detected.Add('エラー詳細: error_detail.xml') }

    return @{
        Dir               = $dirNorm
        RelPath           = $relPath
        RelDisplay        = $relDisplay
        RunId             = $runId
        StructLabel       = '画面テスト'
        StructDetail      = $(if ($runInfo -and $runInfo.Contains('mode')) { '画面テスト（JMeter ' + [string]$runInfo['mode'] + ' で実行。スレッド ' + [string]$runInfo['threads'] + '・ループ ' + [string]$runInfo['loops'] + '）' } else { '画面テスト' })
        PlanName          = $planName
        Host              = $(if ($runInfo -and $runInfo.Contains('hosts') -and [string]$runInfo['hosts']) { [string]$runInfo['hosts'] } elseif ($logInfo) { $logInfo.Host } else { '' })
        SourcePath        = $primarySource.FullName
        SourceName        = $primarySource.Name
        SourceSize        = [long]$primarySource.Length
        IsApiLogOnly      = (-not [bool]$primaryJtl)
        SampleCount       = $sampleCount
        ErrorCount        = $errorCount
        ExecTime          = $execTime
        ExecTimeText      = $execTime.ToString('yyyy/MM/dd HH:mm:ss', $script:Inv)
        DataSummary       = $dataSummary
        DetectedFiles     = ($detected -join ' / ')
        DisplayName       = $displayName
        SuggestedBaseName = ''
    }
}
# 指定フォルダ配下を再帰的に走査し、レポート出力可能なディレクトリの一覧を返す（新しい順）
function Get-ReportCandidates([string]$rootDir) {
    $list = [System.Collections.Generic.List[object]]::new()
    if ([string]::IsNullOrWhiteSpace($rootDir)) { return , $list }
    $trimmed = $rootDir.Trim().TrimEnd('"')
    $fullRoot = FullPath $trimmed
    if (-not (Test-Path -LiteralPath $fullRoot -PathType Container)) { return , $list }
    $fullRoot = $fullRoot.TrimEnd('\', '/')
    if (-not $fullRoot -or $fullRoot -match '^[A-Za-z]:$') { $fullRoot = (FullPath $trimmed) }

    $queue = [System.Collections.Generic.Queue[object]]::new()
    $visited = [System.Collections.Generic.HashSet[string]]::new([System.StringComparer]::OrdinalIgnoreCase)
    [void]$visited.Add($fullRoot)
    $queue.Enqueue(@($fullRoot, 0))
    while ($queue.Count -gt 0) {
        $cur = $queue.Dequeue()
        $d = [string]$cur[0]
        $depth = [int]$cur[1]
        $cand = Inspect-CandidateDir $d $fullRoot
        if ($null -ne $cand) { $list.Add($cand) }
        if ($depth -ge 25) { continue }
        # JMeter の HTML ダッシュボードフォルダ内の静的アセット（content / sbadmin2*）は走査を省く
        $isHtmlReportDir = (Test-Path -LiteralPath (Join-Path $d 'statistics.json') -PathType Leaf) -and
                           (Test-Path -LiteralPath (Join-Path $d 'index.html') -PathType Leaf)
        $subDirs = @()
        try { $subDirs = [System.IO.Directory]::GetDirectories($d) } catch { continue }
        [Array]::Sort($subDirs, [System.StringComparer]::OrdinalIgnoreCase)
        foreach ($sd in $subDirs) {
            $name = [System.IO.Path]::GetFileName($sd)
            if ($name -ieq '.git') { continue }
            if ($isHtmlReportDir -and ($name -ieq 'content' -or $name -like 'sbadmin2*')) { continue }
            $sdNorm = $sd.TrimEnd('\', '/')
            if ($visited.Add($sdNorm)) { $queue.Enqueue(@($sdNorm, ($depth + 1))) }
        }
    }

    # 新しい実行日時を先頭に並べる（同時刻は相対パス昇順）
    $sorted = @($list | Sort-Object @{ Expression = { $_.ExecTime }; Descending = $true }, @{ Expression = { $_.RelPath }; Descending = $false })
    $out = [System.Collections.Generic.List[object]]::new()
    foreach ($item in $sorted) { $out.Add($item) }

    # 選択名の重複があれば相対パスを添えて一意にする
    $dispCounts = [System.Collections.Generic.Dictionary[string,int]]::new([System.StringComparer]::OrdinalIgnoreCase)
    foreach ($c in $out) {
        if ($dispCounts.ContainsKey($c.DisplayName)) { $dispCounts[$c.DisplayName]++ } else { $dispCounts[$c.DisplayName] = 1 }
    }
    foreach ($c in $out) {
        if ($dispCounts[$c.DisplayName] -gt 1) {
            $c.DisplayName = $c.DisplayName + ' (' + $c.RelDisplay + ')'
        }
    }

    # 出力先（output\）での衝突を防ぐため、候補全体で一意な既定ファイル名（拡張子なし）を決める
    $simpleNames = [System.Collections.Generic.List[string]]::new()
    $simpleCounts = [System.Collections.Generic.Dictionary[string,int]]::new([System.StringComparer]::OrdinalIgnoreCase)
    foreach ($c in $out) {
        $safeRun = [regex]::Replace([string]$c.RunId, '[\\/:*?"<>|\s]+', '_').Trim('_')
        if (-not $safeRun) { $safeRun = 'report' }
        $sn = 'JMeter_Scrn_Report_' + $safeRun
        $simpleNames.Add($sn)
        if ($simpleCounts.ContainsKey($sn)) { $simpleCounts[$sn]++ } else { $simpleCounts[$sn] = 1 }
    }
    $usedNames = [System.Collections.Generic.HashSet[string]]::new([System.StringComparer]::OrdinalIgnoreCase)
    for ($i = 0; $i -lt $out.Count; $i++) {
        $c = $out[$i]
        $base = $simpleNames[$i]
        if ($simpleCounts[$base] -gt 1) {
            $safeRun = [regex]::Replace([string]$c.RunId, '[\\/:*?"<>|\s]+', '_').Trim('_')
            if (-not $safeRun) { $safeRun = 'report' }
            if (-not $c.RelPath) {
                $base = 'JMeter_Scrn_Report_root_' + $safeRun
            } else {
                $safeRel = [regex]::Replace($c.RelPath, '[\\/:*?"<>|\s]+', '_').Trim('_')
                if ($safeRel.Equals($safeRun, [System.StringComparison]::OrdinalIgnoreCase) -or $safeRel.EndsWith('_' + $safeRun, [System.StringComparison]::OrdinalIgnoreCase)) {
                    $base = 'JMeter_Scrn_Report_' + $safeRel
                } else {
                    $base = 'JMeter_Scrn_Report_' + $safeRel + '_' + $safeRun
                }
            }
        }
        if ($base.Length -gt 120) { $base = $base.Substring(0, 120).TrimEnd('_') }
        $final = $base
        $seq = 2
        while (-not $usedNames.Add($final)) {
            $suffix = '_' + $seq
            $head = $base
            if ($head.Length + $suffix.Length -gt 120) { $head = $head.Substring(0, 120 - $suffix.Length).TrimEnd('_') }
            $final = $head + $suffix
            $seq++
        }
        $c.SuggestedBaseName = $final
    }
    return , $out
}
# 選択された候補と出力先（フォルダまたは .xlsx ファイル）から、各レポートの出力先パスを決定する
function Resolve-BatchOutputPaths($selectedCandidates, [string]$outputTarget) {
    $plan = [System.Collections.Generic.List[object]]::new()
    $rawTarget = if ($outputTarget) { $outputTarget.Trim() } else { '' }
    $hadTrailingQuote = $rawTarget.EndsWith('"')
    $target = $rawTarget.TrimEnd('"')
    if (-not $target) { $target = Get-DefaultOutputDir }
    $fullTarget = FullPath $target
    $isExistingDir = Test-Path -LiteralPath $fullTarget -PathType Container
    $isExplicitXlsx = (-not $hadTrailingQuote) -and (-not $isExistingDir) -and (-not $target.EndsWith('\')) -and (-not $target.EndsWith('/')) -and
                      ([System.IO.Path]::GetExtension($target).Equals('.xlsx', [System.StringComparison]::OrdinalIgnoreCase))

    $used = [System.Collections.Generic.HashSet[string]]::new([System.StringComparer]::OrdinalIgnoreCase)
    $items = [System.Collections.Generic.List[object]]::new()
    if ($null -ne $selectedCandidates) {
        if ($selectedCandidates -is [System.Collections.IDictionary]) {
            $items.Add($selectedCandidates)
        } else {
            foreach ($sc in $selectedCandidates) { if ($null -ne $sc) { $items.Add($sc) } }
        }
    }
    for ($i = 0; $i -lt $items.Count; $i++) {
        $c = $items[$i]
        $base = if ($c.SuggestedBaseName) { $c.SuggestedBaseName } else { 'JMeter_Scrn_Report_' + ([regex]::Replace([string]$c.RunId, '[\\/:*?"<>|\s]+', '_').Trim('_')) }
        if ($isExplicitXlsx) {
            if ($items.Count -eq 1) {
                $outPath = $fullTarget
            } else {
                $parent = [System.IO.Path]::GetDirectoryName($fullTarget)
                $stem = [System.IO.Path]::GetFileNameWithoutExtension($fullTarget)
                $part = $base -replace '^JMeter_Scrn_Report_', ''
                if (-not $part) { $part = [string]($i + 1) }
                $outPath = Join-Path $parent ($stem + '_' + $part + '.xlsx')
            }
        } else {
            $outDir = $fullTarget.TrimEnd('\', '/')
            if (-not $outDir -or $outDir -match '^[A-Za-z]:$') { $outDir = $fullTarget }
            $outPath = Join-Path $outDir ($base + '.xlsx')
        }
        $dirName = [System.IO.Path]::GetDirectoryName($outPath)
        $fileStem = [System.IO.Path]::GetFileNameWithoutExtension($outPath)
        $uniquePath = $outPath
        $seq = 2
        # レポートと出力項目一覧（_Items.xlsx）のどちらも、ほかの結果のファイルと同じ名前にしない
        $itemsPath = Join-Path $dirName ($fileStem + '_Items.xlsx')
        while ($used.Contains($uniquePath) -or $used.Contains($itemsPath)) {
            $uniquePath = Join-Path $dirName ($fileStem + '_' + $seq + '.xlsx')
            $itemsPath = Join-Path $dirName ($fileStem + '_' + $seq + '_Items.xlsx')
            $seq++
        }
        [void]$used.Add($uniquePath); [void]$used.Add($itemsPath)
        $plan.Add(@{ Candidate = $c; OutPath = $uniquePath; ItemsPath = $itemsPath })
    }
    return , $plan
}
# WinForms を遅延読み込みする（GUI 不要な CLI / -Guide / -Help では読み込まない）
function Initialize-WinForms {
    Add-Type -AssemblyName System.Windows.Forms
    Add-Type -AssemblyName System.Drawing
    try { [System.Windows.Forms.Application]::EnableVisualStyles() } catch { }
}
# ダイアログ用の配色（レポートと同じ Meiryo UI・モノトーン基調）
function Get-DialogColors {
    return @{
        Text       = [System.Drawing.Color]::FromArgb(0x33, 0x33, 0x33)
        Muted      = [System.Drawing.Color]::FromArgb(0x66, 0x66, 0x66)
        Accent     = [System.Drawing.Color]::FromArgb(0x1A, 0x2B, 0x4C)
        AccentSoft = [System.Drawing.Color]::FromArgb(0xE6, 0xEC, 0xF5)
        Warn       = [System.Drawing.Color]::FromArgb(0x80, 0x00, 0x20)
        White      = [System.Drawing.Color]::White
        Panel      = [System.Drawing.Color]::FromArgb(0xF4, 0xF4, 0xF4)
        AltRow     = [System.Drawing.Color]::FromArgb(0xF8, 0xF8, 0xF8)
        Border     = [System.Drawing.Color]::FromArgb(0xD0, 0xD0, 0xD0)
        Disabled   = [System.Drawing.Color]::FromArgb(0xB8, 0xB8, 0xB8)
    }
}
# フォーカス中の候補の詳細プレビュー文字列を作る
function Format-CandidateDetail($cand, [string]$outputTarget) {
    if ($null -eq $cand) {
        return '一覧から結果フォルダを選択すると、見つかったファイルとレポートの出力先を表示します。'
    }
    $lines = New-Object System.Collections.Generic.List[string]
    $lines.Add('結果の名前   : ' + $cand.DisplayName)
    $lines.Add('対象フォルダ : ' + $cand.Dir)
    $meta = New-Object System.Collections.Generic.List[string]
    $meta.Add($cand.StructDetail)
    if ($cand.Host) { $meta.Add('接続先: ' + $cand.Host) }
    $lines.Add('構成・内容   : ' + ($meta -join ' ／ '))
    $lines.Add('検出ファイル : ' + $cand.DetectedFiles)
    $outPreview = ''
    try {
        $resolved = Resolve-BatchOutputPaths @($cand) $outputTarget
        if ($resolved.Count -gt 0) { $outPreview = $resolved[0].OutPath + '（＋ ' + [System.IO.Path]::GetFileName($resolved[0].ItemsPath) + '）' }
    } catch { $outPreview = '(出力先パスを確認してください)' }
    $lines.Add('出力予定     : ' + $outPreview)
    return ($lines -join "`r`n")
}
# 詳細パネルを現在のフォーカス行・出力先に合わせて更新する
function Update-CandidateDetail($st) {
    $grid = $st.Controls.Grid
    $cand = $null
    if ($null -ne $grid.CurrentRow -and $null -ne $grid.CurrentRow.Tag) {
        $cand = $grid.CurrentRow.Tag
    } elseif ($grid.Rows.Count -gt 0 -and $null -ne $grid.Rows[0].Tag) {
        $cand = $grid.Rows[0].Tag
    }
    $outTarget = if ($st.FixedOutFile) { $st.FixedOutFile } else { $st.Controls.OutputBox.Text.Trim() }
    $st.Controls.DetailBox.Text = Format-CandidateDetail $cand $outTarget
}
# 選択件数・ボタン有効状態の更新
function Update-SelectionSummary($st) {
    $total = $st.Candidates.Count
    $visible = $st.Controls.Grid.Rows.Count
    $checked = $st.CheckedDirs.Count
    $txt = '選択中: ' + $checked + ' 件 ／ 検出: ' + $total + ' 件'
    if ($visible -ne $total) { $txt += '（表示: ' + $visible + ' 件）' }
    $st.Controls.CountLabel.Text = $txt
    $st.Controls.BadgeLabel.Text = '検出: ' + $total + ' 件'
    $btnOk = $st.Controls.BtnOk
    $canRun = ($checked -gt 0)
    $btnOk.Enabled = $canRun
    $btnOk.BackColor = if ($canRun) { $st.Colors.Accent } else { $st.Colors.Disabled }
    $hasVisible = ($visible -gt 0)
    $st.Controls.BtnSelectAll.Enabled = $hasVisible
    $st.Controls.BtnClearAll.Enabled = ($checked -gt 0)
}
# 絞り込み条件でグリッドを再描画する（チェック状態は $st.CheckedDirs で保持）
function Update-CandidateGrid($st) {
    $st.Updating = $true
    try {
        $grid = $st.Controls.Grid
        $grid.Rows.Clear()
        $kw = $st.Controls.FilterBox.Text.Trim()
        foreach ($c in $st.Candidates) {
            if ($kw.Length -gt 0) {
                $hay = $c.DisplayName + ' ' + $c.RelDisplay + ' ' + $c.RunId + ' ' + $c.StructLabel + ' ' + $c.PlanName + ' ' + $c.ExecTimeText
                if ($hay.IndexOf($kw, [System.StringComparison]::OrdinalIgnoreCase) -lt 0) { continue }
            }
            $isChecked = $st.CheckedDirs.Contains($c.Dir)
            $idx = $grid.Rows.Add(@([bool]$isChecked, [string]$c.DisplayName, [string]$c.StructLabel, [string]$c.ExecTimeText, [string]$c.DataSummary, [string]$c.RelDisplay))
            $grid.Rows[$idx].Tag = $c
        }
        $emptyLbl = $st.Controls.EmptyLabel
        if ($grid.Rows.Count -eq 0) {
            $inDir = $st.InputDir
            if ($st.Candidates.Count -eq 0) {
                if (-not (Test-Path -LiteralPath $inDir -PathType Container)) {
                    $emptyLbl.Text = "フォルダが見つかりません:`r`n" + $inDir + "`r`n`r`nテストを実行して結果フォルダができてから「再読込」を押すか、「参照...」で結果フォルダのある場所を選択してください。"
                } else {
                    $emptyLbl.Text = "レポートを作成できる結果フォルダが見つかりません。`r`n探した場所: " + $inDir + "`r`n`r`n（*.jtl、JTL 形式の *.csv、scrn_result.log のどれかがあるフォルダを探します）`r`nテストを実行してから「再読込」を押すか、「参照...」で別の場所を選択してください。"
                }
            } else {
                $emptyLbl.Text = '絞り込みの条件に一致する結果フォルダがありません。'
            }
            $emptyLbl.Visible = $true
            $emptyLbl.BringToFront()
        } else {
            $emptyLbl.Visible = $false
            $grid.Rows[0].Selected = $true
            $grid.CurrentCell = $grid.Rows[0].Cells[1]
        }
    } finally {
        $st.Updating = $false
    }
    Update-SelectionSummary $st
    Update-CandidateDetail $st
}
# 入力フォルダを再スキャンして候補一覧を更新する
function Reload-CandidateDialog($st, [bool]$resetSelection = $false) {
    $rawInput = $st.Controls.InputBox.Text.Trim().TrimEnd('"')
    if (-not $rawInput) { $rawInput = Get-DefaultInputDir }
    try {
        $resolvedInput = FullPath $rawInput
    } catch {
        $st.InputDir = $rawInput
        $st.Candidates = New-Object System.Collections.Generic.List[object]
        $st.CheckedDirs.Clear()
        Update-CandidateGrid $st
        return
    }
    $dirChanged = (-not $resolvedInput.Equals([string]$st.InputDir, [System.StringComparison]::OrdinalIgnoreCase))
    $st.InputDir = $resolvedInput
    $st.Controls.InputBox.Text = $resolvedInput
    $rootDisp = [System.IO.Path]::GetFileName($resolvedInput.TrimEnd('\', '/'))
    if (-not $rootDisp) { $rootDisp = $resolvedInput }
    $st.Controls.Grid.Columns['ColRel'].HeaderText = 'フォルダ（' + $rootDisp + ' 配下）'
    $st.Candidates = Get-ReportCandidates $resolvedInput

    $validDirs = New-Object 'System.Collections.Generic.HashSet[string]' ([System.StringComparer]::OrdinalIgnoreCase)
    foreach ($c in $st.Candidates) { [void]$validDirs.Add($c.Dir) }
    if ($resetSelection -or $dirChanged) {
        $st.CheckedDirs.Clear()
    } else {
        $keep = New-Object System.Collections.Generic.List[string]
        foreach ($d in $st.CheckedDirs) { if ($validDirs.Contains($d)) { $keep.Add($d) } }
        $st.CheckedDirs.Clear()
        foreach ($d in $keep) { [void]$st.CheckedDirs.Add($d) }
    }
    # 初期状態では最も新しい 1 件を自動選択しておく（すぐ Enter / 出力できる）
    if ($st.CheckedDirs.Count -eq 0 -and $st.Candidates.Count -gt 0) {
        [void]$st.CheckedDirs.Add($st.Candidates[0].Dir)
    }
    Update-CandidateGrid $st
}
# 表示中の行を一括で選択 / 解除する
function Set-AllVisibleChecked($st, [bool]$checked) {
    $grid = $st.Controls.Grid
    $st.Updating = $true
    try {
        if ($grid.IsCurrentCellInEditMode) { [void]$grid.EndEdit() }
        foreach ($row in $grid.Rows) {
            $c = $row.Tag
            if ($null -eq $c) { continue }
            $row.Cells[0].Value = $checked
            if ($checked) { [void]$st.CheckedDirs.Add($c.Dir) } else { [void]$st.CheckedDirs.Remove($c.Dir) }
        }
    } finally {
        $st.Updating = $false
    }
    Update-SelectionSummary $st
}
# 指定行のチェック状態を反転する
function Toggle-GridRowCheck($st, [int]$rowIndex) {
    $grid = $st.Controls.Grid
    if ($rowIndex -lt 0 -or $rowIndex -ge $grid.Rows.Count) { return }
    $row = $grid.Rows[$rowIndex]
    $c = $row.Tag
    if ($null -eq $c) { return }
    $st.Updating = $true
    try {
        if ($grid.IsCurrentCellInEditMode) { [void]$grid.EndEdit() }
        $next = -not ([bool]$row.Cells[0].Value)
        $row.Cells[0].Value = $next
        if ($next) { [void]$st.CheckedDirs.Add($c.Dir) } else { [void]$st.CheckedDirs.Remove($c.Dir) }
    } finally {
        $st.Updating = $false
    }
    Update-SelectionSummary $st
}
# WinForms のフォルダ選択ダイアログを開く（STA 以外でも安全に例外処理）
function Show-FolderPicker($ownerForm, [string]$description, [string]$initialPath, [bool]$allowNew = $false) {
    $dlg = New-Object System.Windows.Forms.FolderBrowserDialog
    try {
        $dlg.Description = $description
        $dlg.ShowNewFolderButton = $allowNew
        if ($initialPath -and (Test-Path -LiteralPath $initialPath -PathType Container)) {
            $dlg.SelectedPath = $initialPath
        } elseif (Test-Path -LiteralPath $script:ScriptDir -PathType Container) {
            $dlg.SelectedPath = $script:ScriptDir
        }
        if ($dlg.ShowDialog($ownerForm) -eq [System.Windows.Forms.DialogResult]::OK) {
            return $dlg.SelectedPath
        }
        return $null
    } catch {
        [void][System.Windows.Forms.MessageBox]::Show($ownerForm, ('フォルダ選択ダイアログを開けませんでした: ' + $_.Exception.Message), 'JMeter レポート', [System.Windows.Forms.MessageBoxButtons]::OK, [System.Windows.Forms.MessageBoxIcon]::Warning)
        return $null
    } finally {
        $dlg.Dispose()
    }
}
# 選択ダイアログを構築する（純粋な PowerShell + WinForms。テストからも検証可能）
function New-CandidateDialog([string]$initialInputDir, [string]$initialOutputDir, [string]$fixedOutFile = '') {
    Initialize-WinForms
    $C = Get-DialogColors
    $fonts = @{
        Base   = New-Object System.Drawing.Font($script:FontName, 9.0)
        Bold   = New-Object System.Drawing.Font($script:FontName, 9.0, [System.Drawing.FontStyle]::Bold)
        Title  = New-Object System.Drawing.Font($script:FontName, 12.5, [System.Drawing.FontStyle]::Bold)
        Small  = New-Object System.Drawing.Font($script:FontName, 8.5)
        Empty  = New-Object System.Drawing.Font($script:FontName, 9.5)
    }

    $form = New-Object System.Windows.Forms.Form
    $form.Text = 'JMeter レポート出力対象の選択'
    $form.Size = New-Object System.Drawing.Size(1060, 710)
    $form.MinimumSize = New-Object System.Drawing.Size(820, 560)
    $form.StartPosition = [System.Windows.Forms.FormStartPosition]::CenterScreen
    $form.AutoScaleMode = [System.Windows.Forms.AutoScaleMode]::Font
    $form.Font = $fonts.Base
    $form.BackColor = $C.White
    $form.ForeColor = $C.Text

    # ---- ヘッダパネル
    $hdrPanel = New-Object System.Windows.Forms.Panel
    $hdrPanel.Dock = [System.Windows.Forms.DockStyle]::Top
    $hdrPanel.Height = 64
    $hdrPanel.BackColor = $C.Accent
    $hdrPanel.Padding = New-Object System.Windows.Forms.Padding(16, 10, 16, 8)

    $lblTitle = New-Object System.Windows.Forms.Label
    $lblTitle.Text = 'JMeter 画面テストレポート 出力対象の選択'
    $lblTitle.Font = $fonts.Title
    $lblTitle.ForeColor = $C.White
    $lblTitle.AutoSize = $true
    $lblTitle.Location = New-Object System.Drawing.Point(16, 10)
    [void]$hdrPanel.Controls.Add($lblTitle)

    $lblSub = New-Object System.Windows.Forms.Label
    $lblSub.Text = '指定したフォルダ（既定: output）の配下から、画面テストの結果フォルダを自動認識しました。出力する対象にチェックを入れて「レポート出力」を押してください。'
    $lblSub.Font = $fonts.Small
    $lblSub.ForeColor = [System.Drawing.Color]::FromArgb(0xDC, 0xE3, 0xEE)
    $lblSub.AutoSize = $true
    $lblSub.Location = New-Object System.Drawing.Point(18, 38)
    [void]$hdrPanel.Controls.Add($lblSub)

    # ---- パス・絞り込みパネル
    $cfgPanel = New-Object System.Windows.Forms.TableLayoutPanel
    $cfgPanel.Dock = [System.Windows.Forms.DockStyle]::Top
    $cfgPanel.Height = 108
    $cfgPanel.BackColor = $C.Panel
    $cfgPanel.Padding = New-Object System.Windows.Forms.Padding(12, 8, 12, 8)
    $cfgPanel.ColumnCount = 4
    $cfgPanel.RowCount = 3
    [void]$cfgPanel.ColumnStyles.Add((New-Object System.Windows.Forms.ColumnStyle([System.Windows.Forms.SizeType]::Absolute, 112)))
    [void]$cfgPanel.ColumnStyles.Add((New-Object System.Windows.Forms.ColumnStyle([System.Windows.Forms.SizeType]::Percent, 100)))
    [void]$cfgPanel.ColumnStyles.Add((New-Object System.Windows.Forms.ColumnStyle([System.Windows.Forms.SizeType]::Absolute, 86)))
    [void]$cfgPanel.ColumnStyles.Add((New-Object System.Windows.Forms.ColumnStyle([System.Windows.Forms.SizeType]::Absolute, 96)))
    for ($r = 0; $r -lt 3; $r++) { [void]$cfgPanel.RowStyles.Add((New-Object System.Windows.Forms.RowStyle([System.Windows.Forms.SizeType]::Absolute, 30))) }

    $lblIn = New-Object System.Windows.Forms.Label
    $lblIn.Text = '入力フォルダ:'
    $lblIn.Font = $fonts.Bold
    $lblIn.TextAlign = [System.Drawing.ContentAlignment]::MiddleLeft
    $lblIn.Dock = [System.Windows.Forms.DockStyle]::Fill
    [void]$cfgPanel.Controls.Add($lblIn, 0, 0)

    $txtIn = New-Object System.Windows.Forms.TextBox
    $txtIn.Dock = [System.Windows.Forms.DockStyle]::Fill
    $txtIn.Text = $initialInputDir
    $txtIn.Margin = New-Object System.Windows.Forms.Padding(2, 3, 4, 2)
    [void]$cfgPanel.Controls.Add($txtIn, 1, 0)

    $btnInBrowse = New-Object System.Windows.Forms.Button
    $btnInBrowse.Text = '参照...'
    $btnInBrowse.Dock = [System.Windows.Forms.DockStyle]::Fill
    $btnInBrowse.Margin = New-Object System.Windows.Forms.Padding(2, 2, 2, 2)
    $btnInBrowse.BackColor = $C.White
    $btnInBrowse.FlatStyle = [System.Windows.Forms.FlatStyle]::System
    [void]$cfgPanel.Controls.Add($btnInBrowse, 2, 0)

    $btnReload = New-Object System.Windows.Forms.Button
    $btnReload.Text = '再読込'
    $btnReload.Dock = [System.Windows.Forms.DockStyle]::Fill
    $btnReload.Margin = New-Object System.Windows.Forms.Padding(2, 2, 2, 2)
    $btnReload.BackColor = $C.White
    $btnReload.FlatStyle = [System.Windows.Forms.FlatStyle]::System
    [void]$cfgPanel.Controls.Add($btnReload, 3, 0)

    $lblOut = New-Object System.Windows.Forms.Label
    $lblOut.Text = if ($fixedOutFile) { '出力先ファイル:' } else { '出力フォルダ:' }
    $lblOut.Font = $fonts.Bold
    $lblOut.TextAlign = [System.Drawing.ContentAlignment]::MiddleLeft
    $lblOut.Dock = [System.Windows.Forms.DockStyle]::Fill
    [void]$cfgPanel.Controls.Add($lblOut, 0, 1)

    $txtOut = New-Object System.Windows.Forms.TextBox
    $txtOut.Dock = [System.Windows.Forms.DockStyle]::Fill
    $txtOut.Text = if ($fixedOutFile) { $fixedOutFile } else { $initialOutputDir }
    $txtOut.ReadOnly = [bool]$fixedOutFile
    $txtOut.Margin = New-Object System.Windows.Forms.Padding(2, 3, 4, 2)
    [void]$cfgPanel.Controls.Add($txtOut, 1, 1)

    $btnOutBrowse = New-Object System.Windows.Forms.Button
    $btnOutBrowse.Text = '参照...'
    $btnOutBrowse.Dock = [System.Windows.Forms.DockStyle]::Fill
    $btnOutBrowse.Margin = New-Object System.Windows.Forms.Padding(2, 2, 2, 2)
    $btnOutBrowse.Enabled = (-not [bool]$fixedOutFile)
    $btnOutBrowse.FlatStyle = [System.Windows.Forms.FlatStyle]::System
    [void]$cfgPanel.Controls.Add($btnOutBrowse, 2, 1)

    $lblBadge = New-Object System.Windows.Forms.Label
    $lblBadge.Text = '検出: 0 件'
    $lblBadge.Font = $fonts.Bold
    $lblBadge.ForeColor = $C.Accent
    $lblBadge.TextAlign = [System.Drawing.ContentAlignment]::MiddleCenter
    $lblBadge.Dock = [System.Windows.Forms.DockStyle]::Fill
    [void]$cfgPanel.Controls.Add($lblBadge, 3, 1)

    $lblFilter = New-Object System.Windows.Forms.Label
    $lblFilter.Text = '絞り込み:'
    $lblFilter.TextAlign = [System.Drawing.ContentAlignment]::MiddleLeft
    $lblFilter.Dock = [System.Windows.Forms.DockStyle]::Fill
    [void]$cfgPanel.Controls.Add($lblFilter, 0, 2)

    $txtFilter = New-Object System.Windows.Forms.TextBox
    $txtFilter.Dock = [System.Windows.Forms.DockStyle]::Fill
    $txtFilter.Margin = New-Object System.Windows.Forms.Padding(2, 3, 4, 2)
    [void]$cfgPanel.Controls.Add($txtFilter, 1, 2)

    $btnFilterClear = New-Object System.Windows.Forms.Button
    $btnFilterClear.Text = 'クリア'
    $btnFilterClear.Dock = [System.Windows.Forms.DockStyle]::Fill
    $btnFilterClear.Margin = New-Object System.Windows.Forms.Padding(2, 2, 2, 2)
    $btnFilterClear.FlatStyle = [System.Windows.Forms.FlatStyle]::System
    [void]$cfgPanel.Controls.Add($btnFilterClear, 2, 2)

    $lblHint = New-Object System.Windows.Forms.Label
    $lblHint.Text = 'Space: 切替'
    $lblHint.Font = $fonts.Small
    $lblHint.ForeColor = $C.Muted
    $lblHint.TextAlign = [System.Drawing.ContentAlignment]::MiddleCenter
    $lblHint.Dock = [System.Windows.Forms.DockStyle]::Fill
    [void]$cfgPanel.Controls.Add($lblHint, 3, 2)

    # ---- メイン一覧（DataGridView）
    $gridHost = New-Object System.Windows.Forms.Panel
    $gridHost.Dock = [System.Windows.Forms.DockStyle]::Fill
    $gridHost.Padding = New-Object System.Windows.Forms.Padding(12, 8, 12, 6)
    $gridHost.BackColor = $C.White

    $grid = New-Object System.Windows.Forms.DataGridView
    $grid.Dock = [System.Windows.Forms.DockStyle]::Fill
    $grid.BackgroundColor = $C.White
    $grid.BorderStyle = [System.Windows.Forms.BorderStyle]::FixedSingle
    $grid.GridColor = $C.Border
    $grid.AllowUserToAddRows = $false
    $grid.AllowUserToDeleteRows = $false
    $grid.AllowUserToResizeRows = $false
    $grid.AllowUserToOrderColumns = $false
    $grid.RowHeadersVisible = $false
    $grid.MultiSelect = $false
    $grid.SelectionMode = [System.Windows.Forms.DataGridViewSelectionMode]::FullRowSelect
    $grid.EditMode = [System.Windows.Forms.DataGridViewEditMode]::EditOnEnter
    $grid.EnableHeadersVisualStyles = $false
    $grid.ColumnHeadersHeightSizeMode = [System.Windows.Forms.DataGridViewColumnHeadersHeightSizeMode]::DisableResizing
    $grid.ColumnHeadersHeight = 30
    $grid.RowTemplate.Height = 28

    $grid.ColumnHeadersDefaultCellStyle.BackColor = $C.Accent
    $grid.ColumnHeadersDefaultCellStyle.ForeColor = $C.White
    $grid.ColumnHeadersDefaultCellStyle.Font = $fonts.Bold
    $grid.ColumnHeadersDefaultCellStyle.Alignment = [System.Windows.Forms.DataGridViewContentAlignment]::MiddleLeft
    $grid.DefaultCellStyle.BackColor = $C.White
    $grid.DefaultCellStyle.ForeColor = $C.Text
    $grid.DefaultCellStyle.SelectionBackColor = $C.AccentSoft
    $grid.DefaultCellStyle.SelectionForeColor = $C.Text
    $grid.AlternatingRowsDefaultCellStyle.BackColor = $C.AltRow

    $colChk = New-Object System.Windows.Forms.DataGridViewCheckBoxColumn
    $colChk.Name = 'ColCheck'
    $colChk.HeaderText = '選択'
    $colChk.Width = 48
    $colChk.MinimumWidth = 44
    $colChk.Resizable = [System.Windows.Forms.DataGridViewTriState]::False
    $colChk.ReadOnly = $false
    $colChk.SortMode = [System.Windows.Forms.DataGridViewColumnSortMode]::NotSortable
    $colChk.HeaderCell.Style.Alignment = [System.Windows.Forms.DataGridViewContentAlignment]::MiddleCenter
    [void]$grid.Columns.Add($colChk)

    $colName = New-Object System.Windows.Forms.DataGridViewTextBoxColumn
    $colName.Name = 'ColName'
    $colName.HeaderText = '結果の名前'
    $colName.ReadOnly = $true
    $colName.AutoSizeMode = [System.Windows.Forms.DataGridViewAutoSizeColumnMode]::Fill
    $colName.FillWeight = 46
    $colName.MinimumWidth = 220
    [void]$grid.Columns.Add($colName)

    $colType = New-Object System.Windows.Forms.DataGridViewTextBoxColumn
    $colType.Name = 'ColType'
    $colType.HeaderText = '構成'
    $colType.ReadOnly = $true
    $colType.Width = 80
    $colType.MinimumWidth = 72
    $colType.DefaultCellStyle.Alignment = [System.Windows.Forms.DataGridViewContentAlignment]::MiddleCenter
    $colType.HeaderCell.Style.Alignment = [System.Windows.Forms.DataGridViewContentAlignment]::MiddleCenter
    [void]$grid.Columns.Add($colType)

    $colTime = New-Object System.Windows.Forms.DataGridViewTextBoxColumn
    $colTime.Name = 'ColTime'
    $colTime.HeaderText = '実行日時'
    $colTime.ReadOnly = $true
    $colTime.Width = 148
    $colTime.MinimumWidth = 136
    [void]$grid.Columns.Add($colTime)

    $colData = New-Object System.Windows.Forms.DataGridViewTextBoxColumn
    $colData.Name = 'ColData'
    $colData.HeaderText = 'データ概要'
    $colData.ReadOnly = $true
    $colData.Width = 180
    $colData.MinimumWidth = 140
    [void]$grid.Columns.Add($colData)

    $colRel = New-Object System.Windows.Forms.DataGridViewTextBoxColumn
    $colRel.Name = 'ColRel'
    $colRel.HeaderText = 'フォルダ（output 配下）'
    $colRel.ReadOnly = $true
    $colRel.AutoSizeMode = [System.Windows.Forms.DataGridViewAutoSizeColumnMode]::Fill
    $colRel.FillWeight = 26
    $colRel.MinimumWidth = 140
    [void]$grid.Columns.Add($colRel)

    $lblEmpty = New-Object System.Windows.Forms.Label
    $lblEmpty.Dock = [System.Windows.Forms.DockStyle]::Fill
    $lblEmpty.TextAlign = [System.Drawing.ContentAlignment]::MiddleCenter
    $lblEmpty.Font = $fonts.Empty
    $lblEmpty.ForeColor = $C.Muted
    $lblEmpty.BackColor = $C.White
    $lblEmpty.Visible = $false
    [void]$gridHost.Controls.Add($grid)
    [void]$gridHost.Controls.Add($lblEmpty)

    # ---- 詳細プレビューパネル
    $detPanel = New-Object System.Windows.Forms.Panel
    $detPanel.Dock = [System.Windows.Forms.DockStyle]::Bottom
    $detPanel.Height = 112
    $detPanel.BackColor = $C.Panel
    $detPanel.Padding = New-Object System.Windows.Forms.Padding(14, 8, 14, 6)

    $txtDetail = New-Object System.Windows.Forms.TextBox
    $txtDetail.Dock = [System.Windows.Forms.DockStyle]::Fill
    $txtDetail.Multiline = $true
    $txtDetail.ReadOnly = $true
    $txtDetail.ScrollBars = [System.Windows.Forms.ScrollBars]::Vertical
    $txtDetail.BorderStyle = [System.Windows.Forms.BorderStyle]::None
    $txtDetail.BackColor = $C.Panel
    $txtDetail.ForeColor = $C.Text
    $txtDetail.Font = $fonts.Small
    $txtDetail.TabStop = $false
    [void]$detPanel.Controls.Add($txtDetail)

    # ---- 下部ボタンバー（DPI 変更・リサイズ時も右寄せが崩れないよう FlowLayoutPanel を使用）
    $btnPanel = New-Object System.Windows.Forms.Panel
    $btnPanel.Dock = [System.Windows.Forms.DockStyle]::Bottom
    $btnPanel.Height = 54
    $btnPanel.BackColor = $C.White
    $btnPanel.Padding = New-Object System.Windows.Forms.Padding(12, 8, 12, 8)

    $leftFlow = New-Object System.Windows.Forms.FlowLayoutPanel
    $leftFlow.Dock = [System.Windows.Forms.DockStyle]::Left
    $leftFlow.AutoSize = $true
    $leftFlow.WrapContents = $false
    $leftFlow.FlowDirection = [System.Windows.Forms.FlowDirection]::LeftToRight

    $btnSelAll = New-Object System.Windows.Forms.Button
    $btnSelAll.Text = 'すべて選択'
    $btnSelAll.Size = New-Object System.Drawing.Size(96, 34)
    $btnSelAll.Margin = New-Object System.Windows.Forms.Padding(0, 1, 8, 0)
    $btnSelAll.FlatStyle = [System.Windows.Forms.FlatStyle]::System
    [void]$leftFlow.Controls.Add($btnSelAll)

    $btnClrAll = New-Object System.Windows.Forms.Button
    $btnClrAll.Text = 'すべて解除'
    $btnClrAll.Size = New-Object System.Drawing.Size(96, 34)
    $btnClrAll.Margin = New-Object System.Windows.Forms.Padding(0, 1, 14, 0)
    $btnClrAll.FlatStyle = [System.Windows.Forms.FlatStyle]::System
    [void]$leftFlow.Controls.Add($btnClrAll)

    $lblCount = New-Object System.Windows.Forms.Label
    $lblCount.Text = '選択中: 0 件 ／ 検出: 0 件'
    $lblCount.Font = $fonts.Bold
    $lblCount.ForeColor = $C.Text
    $lblCount.AutoSize = $true
    $lblCount.Margin = New-Object System.Windows.Forms.Padding(0, 9, 0, 0)
    [void]$leftFlow.Controls.Add($lblCount)

    $rightFlow = New-Object System.Windows.Forms.FlowLayoutPanel
    $rightFlow.Dock = [System.Windows.Forms.DockStyle]::Right
    $rightFlow.AutoSize = $true
    $rightFlow.WrapContents = $false
    $rightFlow.FlowDirection = [System.Windows.Forms.FlowDirection]::RightToLeft

    $btnCancel = New-Object System.Windows.Forms.Button
    $btnCancel.Text = 'キャンセル'
    $btnCancel.Size = New-Object System.Drawing.Size(104, 34)
    $btnCancel.Margin = New-Object System.Windows.Forms.Padding(8, 1, 0, 0)
    $btnCancel.FlatStyle = [System.Windows.Forms.FlatStyle]::System
    [void]$rightFlow.Controls.Add($btnCancel)

    $btnOk = New-Object System.Windows.Forms.Button
    $btnOk.Text = 'レポート出力'
    $btnOk.Font = $fonts.Bold
    $btnOk.ForeColor = $C.White
    $btnOk.BackColor = $C.Accent
    $btnOk.FlatStyle = [System.Windows.Forms.FlatStyle]::Flat
    $btnOk.FlatAppearance.BorderSize = 0
    $btnOk.Size = New-Object System.Drawing.Size(136, 34)
    $btnOk.Margin = New-Object System.Windows.Forms.Padding(0, 1, 0, 0)
    [void]$rightFlow.Controls.Add($btnOk)

    [void]$btnPanel.Controls.Add($leftFlow)
    [void]$btnPanel.Controls.Add($rightFlow)

    # WinForms の Dock 順: Fill → Bottom → Top の順に追加すると期待どおりの領域分割になる
    [void]$form.Controls.Add($gridHost)
    [void]$form.Controls.Add($detPanel)
    [void]$form.Controls.Add($btnPanel)
    [void]$form.Controls.Add($cfgPanel)
    [void]$form.Controls.Add($hdrPanel)

    $form.CancelButton = $btnCancel

    $controls = @{
        InputBox       = $txtIn
        OutputBox      = $txtOut
        FilterBox      = $txtFilter
        Grid           = $grid
        EmptyLabel     = $lblEmpty
        DetailBox      = $txtDetail
        CountLabel     = $lblCount
        BadgeLabel     = $lblBadge
        BtnOk          = $btnOk
        BtnCancel      = $btnCancel
        BtnSelectAll   = $btnSelAll
        BtnClearAll    = $btnClrAll
        BtnReload      = $btnReload
        BtnInBrowse    = $btnInBrowse
        BtnOutBrowse   = $btnOutBrowse
        BtnFilterClear = $btnFilterClear
        SubLabel       = $lblSub
    }
    $state = @{
        Mode           = 'Normal'
        InputDir       = ''
        OutputTarget   = if ($fixedOutFile) { $fixedOutFile } else { $initialOutputDir }
        FixedOutFile   = $fixedOutFile
        Candidates     = New-Object System.Collections.Generic.List[object]
        CheckedDirs    = New-Object 'System.Collections.Generic.HashSet[string]' ([System.StringComparer]::OrdinalIgnoreCase)
        Confirmed      = $false
        Selected       = New-Object System.Collections.Generic.List[object]
        Updating       = $false
        Colors         = $C
        Controls       = $controls
    }
    $form.Tag = $state

    # ---- イベント（すべての状態は Form.Tag 経由で参照し、PS 5.1 のクロージャ依存を避ける）
    $form.Add_Shown({
        $this.TopMost = $true
        $this.Activate()
        $this.TopMost = $false
    })
    $grid.Add_CurrentCellDirtyStateChanged({
        $f = $this.FindForm()
        if ($null -eq $f -or $null -eq $f.Tag -or $f.Tag.Updating) { return }
        if ($this.IsCurrentCellDirty -and $null -ne $this.CurrentCell -and $this.CurrentCell.ColumnIndex -eq 0) {
            [void]$this.CommitEdit([System.Windows.Forms.DataGridViewDataErrorContexts]::Commit)
        }
    })
    $grid.Add_CellValueChanged({
        $f = $this.FindForm()
        if ($null -eq $f -or $null -eq $f.Tag -or $f.Tag.Updating) { return }
        if ($_.RowIndex -lt 0 -or $_.ColumnIndex -ne 0) { return }
        $st = $f.Tag
        $row = $this.Rows[$_.RowIndex]
        $c = $row.Tag
        if ($null -eq $c) { return }
        if ([bool]$row.Cells[0].Value) { [void]$st.CheckedDirs.Add($c.Dir) } else { [void]$st.CheckedDirs.Remove($c.Dir) }
        Update-SelectionSummary $st
    })
    $grid.Add_SelectionChanged({
        $f = $this.FindForm()
        if ($null -eq $f -or $null -eq $f.Tag -or $f.Tag.Updating) { return }
        Update-CandidateDetail $f.Tag
    })
    $grid.Add_CellDoubleClick({
        $f = $this.FindForm()
        if ($null -eq $f -or $null -eq $f.Tag -or $f.Tag.Updating) { return }
        if ($_.RowIndex -ge 0 -and $_.ColumnIndex -gt 0) {
            Toggle-GridRowCheck $f.Tag $_.RowIndex
        }
    })
    $grid.Add_KeyDown({
        $f = $this.FindForm()
        if ($null -eq $f -or $null -eq $f.Tag) { return }
        $st = $f.Tag
        if ($_.KeyCode -eq [System.Windows.Forms.Keys]::Space -and $null -ne $this.CurrentRow) {
            Toggle-GridRowCheck $st $this.CurrentRow.Index
            $_.Handled = $true
            $_.SuppressKeyPress = $true
        } elseif ($_.KeyCode -eq [System.Windows.Forms.Keys]::Enter -and $st.Controls.BtnOk.Enabled) {
            $_.Handled = $true
            $_.SuppressKeyPress = $true
            $st.Controls.BtnOk.PerformClick()
        }
    })
    $txtFilter.Add_TextChanged({
        $f = $this.FindForm()
        if ($null -eq $f -or $null -eq $f.Tag -or $f.Tag.Updating) { return }
        Update-CandidateGrid $f.Tag
    })
    $txtFilter.Add_KeyDown({
        if ($_.KeyCode -eq [System.Windows.Forms.Keys]::Enter) {
            $_.SuppressKeyPress = $true
            $f = $this.FindForm()
            if ($null -ne $f -and $null -ne $f.Tag) {
                $targetGrid = $f.Tag.Controls.Grid
                if ($targetGrid.Rows.Count -gt 0) { [void]$targetGrid.Focus() }
            }
        }
    })
    $btnFilterClear.Add_Click({
        $f = $this.FindForm()
        if ($null -eq $f -or $null -eq $f.Tag) { return }
        $f.Tag.Controls.FilterBox.Text = ''
        [void]$f.Tag.Controls.FilterBox.Focus()
    })
    $txtIn.Add_KeyDown({
        if ($_.KeyCode -eq [System.Windows.Forms.Keys]::Enter) {
            $_.SuppressKeyPress = $true
            $f = $this.FindForm()
            if ($null -ne $f -and $null -ne $f.Tag) {
                Reload-CandidateDialog $f.Tag $false
            }
        }
    })
    $txtOut.Add_TextChanged({
        $f = $this.FindForm()
        if ($null -eq $f -or $null -eq $f.Tag -or $f.Tag.Updating) { return }
        Update-CandidateDetail $f.Tag
    })
    $btnReload.Add_Click({
        $f = $this.FindForm()
        if ($null -eq $f -or $null -eq $f.Tag) { return }
        Reload-CandidateDialog $f.Tag $false
    })
    $btnInBrowse.Add_Click({
        $f = $this.FindForm()
        if ($null -eq $f -or $null -eq $f.Tag) { return }
        $st = $f.Tag
        $picked = Show-FolderPicker $f 'JMeter の結果フォルダがある場所を選択してください' $st.Controls.InputBox.Text.Trim() $false
        if ($picked) {
            $st.Controls.InputBox.Text = $picked
            Reload-CandidateDialog $st $true
        }
    })
    $btnOutBrowse.Add_Click({
        $f = $this.FindForm()
        if ($null -eq $f -or $null -eq $f.Tag) { return }
        $st = $f.Tag
        $picked = Show-FolderPicker $f 'レポート（Excel）の出力先フォルダを選択してください' $st.Controls.OutputBox.Text.Trim() $true
        if ($picked) {
            $st.Controls.OutputBox.Text = $picked
            Update-CandidateDetail $st
        }
    })
    $btnSelAll.Add_Click({
        $f = $this.FindForm()
        if ($null -eq $f -or $null -eq $f.Tag) { return }
        Set-AllVisibleChecked $f.Tag $true
    })
    $btnClrAll.Add_Click({
        $f = $this.FindForm()
        if ($null -eq $f -or $null -eq $f.Tag) { return }
        Set-AllVisibleChecked $f.Tag $false
    })
    $btnCancel.Add_Click({
        $f = $this.FindForm()
        if ($null -eq $f) { return }
        $f.DialogResult = [System.Windows.Forms.DialogResult]::Cancel
        $f.Close()
    })
    $btnOk.Add_Click({
        $f = $this.FindForm()
        if ($null -eq $f -or $null -eq $f.Tag) { return }
        $st = $f.Tag
        $outVal = if ($st.FixedOutFile) { $st.FixedOutFile } else { $st.Controls.OutputBox.Text.Trim() }
        if (-not $outVal) { $outVal = Get-DefaultOutputDir }
        try {
            $fullCheck = FullPath ($outVal.TrimEnd('"'))
            [void][System.IO.Path]::GetFullPath($fullCheck)
        } catch {
            [void][System.Windows.Forms.MessageBox]::Show($f, ('出力先パスが不正です: ' + $outVal), 'JMeter レポート', [System.Windows.Forms.MessageBoxButtons]::OK, [System.Windows.Forms.MessageBoxIcon]::Warning)
            return
        }
        $chosen = New-Object System.Collections.Generic.List[object]
        foreach ($c in $st.Candidates) {
            if ($st.CheckedDirs.Contains($c.Dir)) { $chosen.Add($c) }
        }
        if ($chosen.Count -eq 0) {
            [void][System.Windows.Forms.MessageBox]::Show($f, 'レポートを作成する結果フォルダを 1 つ以上選択してください。', 'JMeter レポート', [System.Windows.Forms.MessageBoxButtons]::OK, [System.Windows.Forms.MessageBoxIcon]::Information)
            return
        }
        $st.OutputTarget = $outVal
        $st.Selected = $chosen
        $st.Confirmed = $true
        $f.DialogResult = [System.Windows.Forms.DialogResult]::OK
        $f.Close()
    })

    Reload-CandidateDialog $state $true
    return @{ Form = $form; State = $state; Controls = $controls; Fonts = $fonts }
}
# 選択ダイアログを表示し、選択結果（Cancelled / Selected / OutputTarget / InputDir）を返す
function Show-CandidateDialog([string]$initialInputDir, [string]$initialOutputDir, [string]$fixedOutFile = '') {
    $dlg = New-CandidateDialog $initialInputDir $initialOutputDir $fixedOutFile
    try {
        $dr = $dlg.Form.ShowDialog()
        $hasOk = ($dr -eq [System.Windows.Forms.DialogResult]::OK -and $dlg.State.Confirmed)
        if ($hasOk -and $dlg.State.Selected.Count -gt 0) {
            return @{ Cancelled = $false; Selected = $dlg.State.Selected; OutputTarget = $dlg.State.OutputTarget; InputDir = $dlg.State.InputDir }
        }
        return @{ Cancelled = $true; Selected = (New-Object System.Collections.Generic.List[object]); OutputTarget = $dlg.State.OutputTarget; InputDir = $dlg.State.InputDir }
    } finally {
        $dlg.Form.Dispose()
        foreach ($fk in $dlg.Fonts.Keys) { $dlg.Fonts[$fk].Dispose() }
    }
}
# 選択された 1 件以上の候補に対してレポートを作成し、結果一覧を返す
function Invoke-ReportBatch($selectedCandidates, [string]$outputTarget) {
    $plan = Resolve-BatchOutputPaths $selectedCandidates $outputTarget
    $okList = New-Object System.Collections.Generic.List[object]
    $ngList = New-Object System.Collections.Generic.List[object]
    $total = $plan.Count
    for ($i = 0; $i -lt $total; $i++) {
        $item = $plan[$i]
        if ($total -gt 1) {
            Write-Host ''
            Write-Info ([string]::Format($script:Inv, '[{0}/{1}] 対象: {2}', ($i + 1), $total, $item.Candidate.DisplayName))
        } else {
            Write-Info ('対象: ' + $item.Candidate.DisplayName)
        }
        try {
            $res = Invoke-Report -TargetInput $item.Candidate.Dir -TargetOut $item.OutPath
            $okList.Add(@{ Candidate = $item.Candidate; Result = $res })
        } catch {
            Write-Host ('[ERROR] ' + $item.Candidate.DisplayName + ': ' + $_.Exception.Message) -ForegroundColor Red
            $ngList.Add(@{ Candidate = $item.Candidate; Error = $_.Exception.Message })
        }
    }
    $outDir = if ($okList.Count -gt 0) { [System.IO.Path]::GetDirectoryName($okList[0].Result.OutPath) } elseif ($plan.Count -gt 0) { [System.IO.Path]::GetDirectoryName($plan[0].OutPath) } else { Get-DefaultOutputDir }
    if ($total -gt 1) {
        Write-Host ''
        Write-Info ('一括出力結果: 成功 ' + $okList.Count + ' 件 / 失敗 ' + $ngList.Count + ' 件（出力先: ' + $outDir + '）')
    }
    return @{ Succeeded = $okList; Failed = $ngList; OutputDir = $outDir }
}
# 対話モード完了後の案内ダイアログを表示する（出力フォルダを開くかも確認）
function Show-CompletionDialog($batch) {
    Initialize-WinForms
    $lines = New-Object System.Collections.Generic.List[string]
    if ($batch.Succeeded.Count -gt 0 -and $batch.Failed.Count -eq 0) {
        $lines.Add('レポートの出力が完了しました（' + $batch.Succeeded.Count + ' 件）。')
    } elseif ($batch.Succeeded.Count -gt 0) {
        $lines.Add('レポートの出力が完了しました（成功 ' + $batch.Succeeded.Count + ' 件 ／ 失敗 ' + $batch.Failed.Count + ' 件）。')
    } else {
        $lines.Add('レポートの出力に失敗しました（' + $batch.Failed.Count + ' 件）。')
    }
    $lines.Add('出力先: ' + $batch.OutputDir)
    $lines.Add('')
    $shown = 0
    foreach ($s in $batch.Succeeded) {
        if ($shown -ge 8) { $lines.Add('…ほか ' + ($batch.Succeeded.Count - $shown) + ' 件'); break }
        $lines.Add('・[' + $s.Result.Verdict.Level + '] ' + [System.IO.Path]::GetFileName($s.Result.OutPath))
        $shown++
    }
    $shownF = 0
    foreach ($f in $batch.Failed) {
        if ($shownF -ge 8) { $lines.Add('…ほかエラー ' + ($batch.Failed.Count - $shownF) + ' 件'); break }
        $lines.Add('・[エラー] ' + $f.Candidate.DisplayName + ' : ' + (OneLine $f.Error 120))
        $shownF++
    }
    if ($batch.Succeeded.Count -gt 0) {
        $lines.Add('')
        $lines.Add('出力フォルダを開きますか？')
        $icon = if ($batch.Failed.Count -eq 0) { [System.Windows.Forms.MessageBoxIcon]::Information } else { [System.Windows.Forms.MessageBoxIcon]::Warning }
        $ans = [System.Windows.Forms.MessageBox]::Show(($lines -join "`r`n"), 'JMeter レポート出力完了', [System.Windows.Forms.MessageBoxButtons]::YesNo, $icon)
        if ($ans -eq [System.Windows.Forms.DialogResult]::Yes -and (Test-Path -LiteralPath $batch.OutputDir -PathType Container)) {
            Start-Process -FilePath 'explorer.exe' -ArgumentList ('"' + $batch.OutputDir + '"')
        }
    } else {
        [void][System.Windows.Forms.MessageBox]::Show(($lines -join "`r`n"), 'JMeter レポート出力エラー', [System.Windows.Forms.MessageBoxButtons]::OK, [System.Windows.Forms.MessageBoxIcon]::Error)
    }
}
# 引数なしの場合の対話モード: output 配下の結果フォルダを探す → 選択ダイアログ → reports にレポートを出力
function Invoke-InteractiveReport {
    $scanRoot = if ($InputPath) { FullPath ($InputPath.Trim().TrimEnd('"')) } else { Get-DefaultInputDir }
    $fixedFile = ''
    $initOutDir = Get-DefaultOutputDir
    if ($OutFile) {
        $oRaw = $OutFile.Trim()
        $oHadTrailingQuote = $oRaw.EndsWith('"')
        $oTrim = $oRaw.TrimEnd('"')
        $oFull = FullPath $oTrim
        if ((-not $oHadTrailingQuote) -and (-not (Test-Path -LiteralPath $oFull -PathType Container)) -and (-not $oTrim.EndsWith('\')) -and (-not $oTrim.EndsWith('/')) -and
            [System.IO.Path]::GetExtension($oTrim).Equals('.xlsx', [System.StringComparison]::OrdinalIgnoreCase)) {
            $fixedFile = $oFull
            $initOutDir = [System.IO.Path]::GetDirectoryName($oFull)
        } else {
            $initOutDir = $oFull
        }
    }
    $sel = Show-CandidateDialog $scanRoot $initOutDir $fixedFile
    if ($sel.Cancelled) {
        Write-Info 'キャンセルされました。'
        return $true
    }
    if ($sel.Selected.Count -eq 0) {
        Write-Info 'キャンセルされました。'
        return $true
    }
    $batch = Invoke-ReportBatch $sel.Selected $sel.OutputTarget
    Show-CompletionDialog $batch
    return ($batch.Failed.Count -eq 0)
}

# ============================================================================= 使い方・起動
function Show-Usage {
    Write-Host @'
jmeter_report.ps1 - JMeter の画面テストの結果から Excel レポートを作成します（Excel・追加モジュール不要）
（.ps1 の実行が禁止されている環境では jmeter_report.bat から実行してください）

使い方:
  jmeter_report.bat [オプション]
  jmeter_report.bat -i <結果フォルダ または JTL> [オプション]
  jmeter_report.bat -Guide [-o <出力先.xlsx>]

既定の動作（-i を省略した場合）:
  選択ダイアログを表示します。同階層の output フォルダの配下から、結果フォルダ
  （jmeter_scrn_tool の JMX を GUI で実行した results\JMX名_日時\）を自動で認識し、選んだものを
  Excel レポートにします。既定の出力先は同階層の reports フォルダです。

オプション:
  -i, -InputPath <パス>      結果フォルダ（output\results\JMX名_日時）または JTL ファイル。
                             省略時は選択ダイアログを表示します。
                             結果ファイルのないフォルダ（output\results など）を指定すると、その中の最も新しい
                             結果フォルダを使います（名前末尾の日時、なければ結果ファイルの更新日時で判定）。
  -o, -OutFile <パス>        出力先の xlsx またはフォルダ。
                             既定: ダイアログ選択時は同階層の reports フォルダ、-i 直接指定時は結果フォルダ。
                             同じフォルダに出力項目一覧（<レポート名>_Items.xlsx: このレポートに出力した
                             表・グラフ・項目の一覧と説明）も出力します
  -Select                    -i で指定したフォルダ配下（省略時は output）をスキャンして選択ダイアログを表示します
  -Title <名前>              レポートに表示するテストプラン名（既定: JMX の TestPlan の名前）
  -ErrorRateLimit <%>        エラー率の基準（0～100、既定 1.0。超えると不合格）
  -Percentile <50|90|95|99>  判定に使う応答時間のパーセンタイル（既定 90）
  -ResponseTimeLimit <ms>    画面操作の応答時間の基準（0 以上、既定 3000）
  -ApdexSatisfied <ms>       Apdex の満足のしきい値 T（画面操作は応答時間基準の 1/3、リクエストはプロパティの値 または 500）
  -ApdexTolerated <ms>       Apdex の許容のしきい値 F（画面操作は応答時間基準、リクエストはプロパティの値 または 1500）
  -Interval <秒>             時系列の集計の間隔（既定: 自動）
  -SlowThreshold <ms>        周期・スパイク分析で「遅いリクエスト」とみなす応答時間（既定 0 = 自動: 同じリクエストの
                             中央値の 2 倍以上、かつ中央値より 200 ms 以上長いもの）
  -Base64                    レポートと出力項目一覧の Base64 文字列（<ファイル名>_base64.txt）も出力します
  -Guide                     レポートの各数値項目の説明書（docs\JMeter_Report_Metrics_Guide.xlsx）と
                             その Base64 文字列（JMeter_Report_Metrics_Guide_base64.txt）を出力します
  -h, -Help                  この使い方を表示します

シート: サマリー／画面別統計／リクエスト別統計／埋め込みリソース／時系列／周期・スパイク分析／
        応答時間分布／エラー分析／ログ分析／試験情報（その結果にある内容だけを出力します）

例:
  jmeter_report.bat
  jmeter_report.bat -i output\results\scrn_test_20261218_100000
  jmeter_report.bat -i output\results                     （最も新しい結果フォルダ）
  jmeter_report.bat -i output\results\scrn_test_20261218_100000 -Percentile 95 -ResponseTimeLimit 2000
  jmeter_report.bat -Select -i output -o reports
  jmeter_report.bat -Guide
'@
}

if ($MyInvocation.InvocationName -ne '.') {
    if ($Help) { Show-Usage; exit 0 }
    try {
        Initialize-Core
        if ($Guide) { Invoke-Guide; exit 0 }
        if ($Select -or -not $InputPath) {
            if (-not (Invoke-InteractiveReport)) { exit 1 }
            exit 0
        }
        [void](Invoke-Report -TargetInput $InputPath -TargetOut $OutFile)
        exit 0
    } catch {
        Write-Host ('[ERROR] ' + $_.Exception.Message) -ForegroundColor Red
        if (-not ($_.Exception -is [System.InvalidOperationException])) { Write-Host $_.ScriptStackTrace -ForegroundColor DarkGray }
        exit 1
    }
}
