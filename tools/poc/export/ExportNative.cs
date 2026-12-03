// 全件の出力の PoC: 照合（本文インデックスのファイルの全文への照合とヒットの組み立て）と、出力（CSV・TSV・.xlsx の行の組み立てと書き込み）の C# 版。
// 製品のコードではない（Add-Type で読み込む）。今の PowerShell の実装（content_index_search.ps1 の searchContentIndexFiles、
// search_export.ps1 の writeSearchExportHitList、search_run.ps1 の toResultCsvLine・toResultCells、xlsx_writer.ps1、csv_writer.ps1）を写し、
// 出力したファイルの中身が同じになることを measure_poc_export.ps1 -Verify で確かめる。
// 口の形は設計の決まり（docs/design/structure/native.md「インターフェース」）に沿う:
//   ・公開メソッドは「要求のオブジェクト」を 1 つ受け取り「結果のオブジェクト」を 1 つ返す。項目を足しても形が変わらない。
//   ・受け渡しは string・int・long・bool・その配列と、公開の項目だけの単純なクラス。Regex は文字列とオプションで受け取り、中で作る。
//   ・定数（本文インデックスの印・版・場所のキー・拡張子の表など）は持たず、要求の Rules で受け取る。
//   ・静的な変数に書かない。スレッドを作らない。中止は int[1] の印を Volatile.Read で見る。
// 時間の内訳（読む・場所の一覧・正規表現・ヒットの組み立て／行の組み立て・書き込み・閉じる）を Stopwatch の刻みで数えて返す。
using System;
using System.Collections.Generic;
using System.Globalization;
using System.IO;
using System.IO.Compression;
using System.Text;
using System.Text.RegularExpressions;
using System.Threading;

namespace TebunkoPoc
{
    // ヒット（設計の「ヒット」: ファイル・場所・行番号・行）。今の pscustomobject と同じ 8 項目・同じ順
    public sealed class Hit
    {
        public string Root { get; set; }
        public string RelPath { get; set; }
        public string RelDir { get; set; }
        public string FileName { get; set; }
        public string Book { get; set; }
        public string Location { get; set; }
        public int LineNumber { get; set; }
        public string Line { get; set; }
    }

    // PowerShell の判断層が正本の定数（呼ぶ側が毎回渡す）
    public sealed class ContentRules
    {
        public string Mark;                 // メタ情報の行の印（U+001E）
        public string[] Versions;           // 読める版（"2"・"3"）
        public string[] PlaceKeys;          // 場所を始めるキー
        public string[] OfficeExtensions;   // Office の拡張子（小文字・. 付き）
        public string[] OfficeKinds;        // 上と同じ並びの種類（Excel・Word・PowerPoint）
        public string[] TextExtensions;
        public string[] PdfExtensions;
        public string DisplayControlChars;  // 名前に使えない向きを変える文字など（正規表現の文字クラスの中身）
        public string ShapeKind;
        public string CommentKind;
        public string HeaderFooterKind;
        public string EmbedKind;
        public string ObjectPlacePattern;   // 場所の名前を元の場所と種類に分ける正規表現（index_name.ps1 の objectPlacePattern）
        public int HitLineMaxChars;
        public int HitLineBeforeMatchChars;
        public long MaxBytes;               // 読む本文インデックスのファイル 1 つの大きさの上限
        public string CellNewLine;          // セル内改行（U+2028）
    }

    // 照合の条件（search_query.ps1 の newSearchRegex・newFileFilter・newPlaceExclude の結果をパターンとオプションで渡す）
    public sealed class MatchSpec
    {
        public string Pattern;
        public int Options;            // 行用（RegexOptions の値）
        public int TextOptions;        // 全文用（Multiline を足したもの）
        public string ScanMode;        // lines・filter・scan（判断層の getRegexScanMode が決める）
        public int TimeoutMs;          // 0 以下は時間切れなし
        public string IncludePattern;  // 元のファイル名の条件（null は条件なし）
        public int IncludeOptions;
        public string ExcludePattern;
        public int ExcludeOptions;
        public string ExcludePlacePattern;  // 除く場所（null は除かない）
        public int ExcludePlaceOptions;
        // 文字どおりの語で、大文字・小文字の区別が結果を変えない語のとき、正規表現の代わりに序数の IndexOf で探す（判断層が決めて渡す。null は正規表現）
        public string Literal;
    }

    public sealed class MatchRequest
    {
        public int Contract;
        public string[] Paths;      // 本文インデックスのファイル（\\?\ 付き）
        public string[] Roots;
        public string[] RelPaths;
        public string[] RelDirs;
        public long[] Sizes;
        public int Start;
        public int Count;
        public MatchSpec Spec;
        public ContentRules Rules;
        public int Limit = -1;      // 0 以上なら、Limit+1 件目を作った時点で返す（今の max と同じ）
        public int[] Stop;          // 中止の印（0 以外で止める）
    }

    public sealed class MatchResult
    {
        public Hit[] Hits;          // 照合の時間切れのときは null
        public string[] Skipped;
        public int Count;
        public bool Timeout;
        public bool Stopped;
        // 時間の内訳（Stopwatch の刻み）
        public long ReadTicks;
        public long PlacesTicks;
        public long RegexTicks;
        public long TotalTicks;
        public long ReadChars;
    }

    public static class Contract
    {
        public const int Version = 1;
    }

    internal sealed class Place
    {
        public string Book;
        public string Location;
        public bool CellPrefixed;
        public int FirstLine;
        public int Start;
        public int End;
    }

    // 本文インデックスの形・名前の規則（判断層の関数の写し。定数は Rules から）
    internal sealed class RuleSet
    {
        public readonly ContentRules R;
        readonly Dictionary<string, string> officeKinds = new Dictionary<string, string>(StringComparer.Ordinal);
        readonly HashSet<string> textExt = new HashSet<string>(StringComparer.Ordinal);
        readonly HashSet<string> pdfExt = new HashSet<string>(StringComparer.Ordinal);
        readonly HashSet<string> sourceExt = new HashSet<string>(StringComparer.Ordinal);
        readonly HashSet<string> placeKeys = new HashSet<string>(StringComparer.OrdinalIgnoreCase);
        readonly Regex officeExtRegex = new Regex(@"(\.[^.\\/]*)$", RegexOptions.IgnoreCase);
        readonly Regex badNameRegex;
        readonly Regex decodeRegex = new Regex("%(?:[01][0-9A-F]|25)");
        readonly Dictionary<string, string> kindCache = new Dictionary<string, string>(StringComparer.Ordinal);
        readonly Dictionary<string, bool> sourceCache = new Dictionary<string, bool>(StringComparer.Ordinal);
        public readonly char Mark;

        public RuleSet(ContentRules rules)
        {
            R = rules;
            Mark = rules.Mark[0];
            for (int i = 0; i < rules.OfficeExtensions.Length; i++) officeKinds[rules.OfficeExtensions[i]] = rules.OfficeKinds[i];
            foreach (string e in rules.TextExtensions) textExt.Add(e);
            foreach (string e in rules.PdfExtensions) pdfExt.Add(e);
            foreach (string e in rules.OfficeExtensions) sourceExt.Add(e);
            foreach (string e in rules.TextExtensions) sourceExt.Add(e);
            foreach (string e in rules.PdfExtensions) sourceExt.Add(e);
            foreach (string k in rules.PlaceKeys) placeKeys.Add(k);
            badNameRegex = new Regex("[\\\\/:*?\"<>|\\x00-\\x1F" + rules.DisplayControlChars + "]");
        }

        public bool IsPlaceKey(string key) { return placeKeys.Contains(key); }

        // getContentIndexFileKind
        public string Kind(string book)
        {
            string kind;
            if (kindCache.TryGetValue(book, out kind)) return kind;
            kind = "";
            Match m = officeExtRegex.Match(book);
            string office;
            if (m.Success && officeKinds.TryGetValue(m.Groups[1].Value.ToLowerInvariant(), out office)) kind = office;
            else if (textExt.Contains(Path.GetExtension(book).ToLowerInvariant())) kind = "テキスト";
            else if (pdfExt.Contains(Path.GetExtension(book).ToLowerInvariant())) kind = "PDF";
            if (kindCache.Count > 100000) kindCache.Clear();
            kindCache[book] = kind;
            return kind;
        }

        public bool IsText(string book) { return textExt.Contains(Path.GetExtension(book).ToLowerInvariant()); }
        public bool IsPdf(string book) { return pdfExt.Contains(Path.GetExtension(book).ToLowerInvariant()); }

        // testSourceBookName
        public bool IsSourceBookName(string book)
        {
            bool ok;
            if (book == null) return false;
            if (sourceCache.TryGetValue(book, out ok)) return ok;
            ok = false;
            if (book.Length > 0 && !badNameRegex.IsMatch(book))
            {
                string name = book.TrimEnd('.', ' ');
                int dot = name.LastIndexOf('.');
                if (name.Length > 0 && dot >= 0) ok = sourceExt.Contains(name.Substring(dot).ToLowerInvariant());
            }
            if (sourceCache.Count > 100000) sourceCache.Clear();
            sourceCache[book] = ok;
            return ok;
        }

        // decodeContentIndexValue
        public string Decode(string value)
        {
            if (value.IndexOf('%') < 0) return value;
            return decodeRegex.Replace(value, delegate (Match m) { return ((char)Convert.ToInt32(m.Value.Substring(1), 16)).ToString(); });
        }

        static string Get(Dictionary<string, string> meta, string key)
        {
            string v;
            return meta.TryGetValue(key, out v) ? v : null;
        }

        // convertContentIndexMetaToPlace
        public string MetaToPlace(Dictionary<string, string> meta)
        {
            string target = Get(meta, "対象") ?? "";
            string suffix = "";
            if (Eq(target, R.ShapeKind) || Eq(target, R.CommentKind) || Eq(target, R.HeaderFooterKind)) suffix = "[" + target + "]";
            if (Eq(target, R.EmbedKind) && meta.ContainsKey("埋め込み")) suffix = "[" + target + Get(meta, "埋め込み") + "]";
            if (meta.ContainsKey("シート")) return Get(meta, "シート") + suffix;
            int number;
            if (meta.ContainsKey("ページ"))
            {
                string pageText = Get(meta, "ページ") ?? "";
                string pageName = int.TryParse(pageText, NumberStyles.Integer, CultureInfo.CurrentCulture, out number) ? "ページ" + number.ToString("D3", CultureInfo.CurrentCulture) : pageText;
                return pageName + suffix;
            }
            if (meta.ContainsKey("スライド"))
            {
                string slideText = Get(meta, "スライド") ?? "";
                string b = int.TryParse(slideText, NumberStyles.Integer, CultureInfo.CurrentCulture, out number) ? "スライド" + number.ToString("D3", CultureInfo.CurrentCulture) : slideText;
                if (Eq(target, "ノート")) return b + "_ノート";
                if (Eq(Get(meta, "非表示"), "はい")) b += "（非表示）";
                return b + suffix;
            }
            if (Eq(target, "本文")) return Get(meta, "部分") ?? "";
            return (Get(meta, "部分") ?? "") + suffix;
        }

        // PowerShell の -eq（文字列は大文字小文字を区別しない）
        public static bool Eq(string a, string b)
        {
            if (a == null || b == null) return a == null && b == null;
            return string.Equals(a, b, StringComparison.CurrentCultureIgnoreCase);
        }
    }

    public static class Matcher
    {
        public static MatchResult Run(MatchRequest request)
        {
            if (request.Contract != Contract.Version) throw new ArgumentException("口の版が違います: " + request.Contract);
            long total0 = System.Diagnostics.Stopwatch.GetTimestamp();
            MatchSpec spec = request.Spec;
            RuleSet rules = new RuleSet(request.Rules);
            TimeSpan timeout = spec.TimeoutMs > 0 ? TimeSpan.FromMilliseconds(spec.TimeoutMs) : Regex.InfiniteMatchTimeout;
            Regex regex = new Regex(spec.Pattern, (RegexOptions)spec.Options, timeout);
            Regex textRegex = new Regex(spec.Pattern, (RegexOptions)spec.TextOptions, timeout);
            Regex include = spec.IncludePattern == null ? null : new Regex(spec.IncludePattern, (RegexOptions)spec.IncludeOptions);
            Regex exclude = spec.ExcludePattern == null ? null : new Regex(spec.ExcludePattern, (RegexOptions)spec.ExcludeOptions);
            Regex excludePlace = spec.ExcludePlacePattern == null ? null : new Regex(spec.ExcludePlacePattern, (RegexOptions)spec.ExcludePlaceOptions);

            MatchResult result = new MatchResult();
            List<Hit> hits = new List<Hit>();
            List<string> skipped = new List<string>();
            int end = Math.Min(request.Paths.Length, request.Start + request.Count);
            int limit = request.Limit;
            for (int i = request.Start; i < end; i++)
            {
                if (request.Stop != null && Volatile.Read(ref request.Stop[0]) != 0) { result.Stopped = true; break; }
                int before = hits.Count;
                try
                {
                    if (request.Sizes[i] > request.Rules.MaxBytes) throw new InvalidDataException("インデックスのファイルが大きすぎます");
                    long t0 = System.Diagnostics.Stopwatch.GetTimestamp();
                    string text;
                    using (FileStream stream = new FileStream(request.Paths[i], FileMode.Open, FileAccess.Read, FileShare.ReadWrite | FileShare.Delete, 65536))
                    using (StreamReader reader = new StreamReader(stream, Encoding.Unicode, true, 65536))
                    {
                        text = reader.ReadToEnd();
                    }
                    result.ReadTicks += System.Diagnostics.Stopwatch.GetTimestamp() - t0;
                    result.ReadChars += text.Length;
                    string mode = spec.ScanMode;
                    bool matched = true;
                    if (mode != "scan")
                    {
                        long r0 = System.Diagnostics.Stopwatch.GetTimestamp();
                        try { matched = spec.Literal != null ? text.IndexOf(spec.Literal, StringComparison.Ordinal) >= 0 : textRegex.IsMatch(text); }
                        catch (RegexMatchTimeoutException) { mode = "scan"; }
                        result.RegexTicks += System.Diagnostics.Stopwatch.GetTimestamp() - r0;
                    }
                    if (!matched) continue;
                    long p0 = System.Diagnostics.Stopwatch.GetTimestamp();
                    List<Place> places = ReadPlaces(text, rules);
                    result.PlacesTicks += System.Diagnostics.Stopwatch.GetTimestamp() - p0;
                    Context ctx = new Context { Literal = mode == "lines" ? spec.Literal : null, Text = text, Places = places, Rules = rules, Regex = regex, TextRegex = textRegex, Include = include, Exclude = exclude, ExcludePlace = excludePlace, Hits = hits, Limit = limit, Request = request, Index = i, Result = result };
                    if (mode == "lines")
                    {
                        try
                        {
                            if (MatchLines(ctx)) { result.Hits = hits.ToArray(); result.Skipped = skipped.ToArray(); result.Count = hits.Count; result.TotalTicks = System.Diagnostics.Stopwatch.GetTimestamp() - total0; return result; }
                            continue;
                        }
                        catch (RegexMatchTimeoutException)
                        {
                            if (hits.Count > before) hits.RemoveRange(before, hits.Count - before);
                        }
                    }
                    if (MatchScan(ctx)) { result.Hits = hits.ToArray(); result.Skipped = skipped.ToArray(); result.Count = hits.Count; result.TotalTicks = System.Diagnostics.Stopwatch.GetTimestamp() - total0; return result; }
                }
                catch (RegexMatchTimeoutException)
                {
                    // 合図の無い照合（出力の照合し直し）は、時間切れを呼ぶ側へ伝える（今の作業のスクリプトの Hits = $null・Timeout = $true と同じ）
                    result.Hits = null;
                    result.Timeout = true;
                    result.TotalTicks = System.Diagnostics.Stopwatch.GetTimestamp() - total0;
                    return result;
                }
                catch (Exception)
                {
                    if (hits.Count > before) hits.RemoveRange(before, hits.Count - before);
                    skipped.Add(request.Paths[i]);
                }
            }
            result.Hits = hits.ToArray();
            result.Skipped = skipped.ToArray();
            result.Count = hits.Count;
            result.TotalTicks = System.Diagnostics.Stopwatch.GetTimestamp() - total0;
            return result;
        }

        sealed class Context
        {
            public string Literal;
            public string Text;
            public List<Place> Places;
            public RuleSet Rules;
            public Regex Regex;
            public Regex TextRegex;
            public Regex Include;
            public Regex Exclude;
            public Regex ExcludePlace;
            public List<Hit> Hits;
            public int Limit;
            public MatchRequest Request;
            public int Index;
            public MatchResult Result;
        }

        static Hit NewHit(Context c, Place place, int number, string line)
        {
            MatchRequest r = c.Request;
            Hit hit = new Hit();
            hit.Root = r.Roots[c.Index];
            hit.RelPath = r.RelPaths[c.Index];
            hit.RelDir = r.RelDirs[c.Index];
            hit.FileName = place.Book;
            hit.Book = place.Book;
            hit.Location = place.Location;
            hit.LineNumber = number;
            hit.Line = line;
            return hit;
        }

        static bool Skip(Context c, Place place)
        {
            return (c.Include != null && !c.Include.IsMatch(place.Book)) || (c.Exclude != null && c.Exclude.IsMatch(place.Book)) ||
                (c.ExcludePlace != null && c.ExcludePlace.IsMatch(place.Location));
        }

        static bool CellPrefixedHit(Regex regex, string line)
        {
            int tab = line.IndexOf('\t');
            return tab >= 0 && regex.IsMatch(line, tab + 1);
        }

        static string TruncateHitLine(string line, int matchIndex, ContentRules rules)
        {
            int max = rules.HitLineMaxChars;
            if (line.Length <= max) return line;
            int start = matchIndex < 0 ? 0 : Math.Max(0, matchIndex - rules.HitLineBeforeMatchChars);
            int end = Math.Min(line.Length, start + max);
            string result = line.Substring(start, end - start);
            if (start > 0) result = "…" + result;
            if (end < line.Length) result = result + "…";
            return result;
        }

        // lines の照合（全文への照合の位置から行を求める）。上限に達したら true
        static bool MatchLines(Context c)
        {
            string text = c.Text;
            List<Place> places = c.Places;
            char mark = c.Rules.Mark;
            int length = text.Length;
            int p = 0, number = 0, pos = -1, lastP = -1;
            bool isTextBook = false;
            long r0 = System.Diagnostics.Stopwatch.GetTimestamp();
            int index = Find(c, 0);
            c.Result.RegexTicks += System.Diagnostics.Stopwatch.GetTimestamp() - r0;
            while (index >= 0)
            {
                if (index >= length) break;
                int lineStart = index == 0 ? 0 : text.LastIndexOf('\n', index - 1) + 1;
                int lineEnd = text.IndexOf('\n', index);
                if (lineEnd < 0) lineEnd = length;
                int next;
                if (lineStart < length && text[lineStart] == mark)
                {
                    if (lineEnd >= length) break;
                    next = lineEnd + 1;
                }
                else
                {
                    while (p < places.Count && places[p].End <= lineStart) { p++; pos = -1; }
                    if (p >= places.Count) break;
                    Place place = places[p];
                    if (p != lastP) { isTextBook = c.Rules.Kind(place.Book) == "テキスト"; lastP = p; }
                    if (Skip(c, place))
                    {
                        if (place.End >= length) break;
                        next = place.End;
                    }
                    else
                    {
                        if (pos < 0) { pos = place.Start; number = place.FirstLine; }
                        while (pos < lineStart)
                        {
                            int n = text.IndexOf('\n', pos, lineStart - pos);
                            if (n < 0) break;
                            number++;
                            pos = n + 1;
                        }
                        pos = lineStart;
                        string line = text.Substring(lineStart, lineEnd - lineStart);
                        if (!(place.CellPrefixed && !CellPrefixedHit(c.Regex, line)))
                        {
                            if (isTextBook) line = TruncateHitLine(line, index - lineStart, c.Rules.R);
                            c.Hits.Add(NewHit(c, place, number, line));
                            if (c.Limit >= 0 && c.Hits.Count > c.Limit) return true;
                        }
                        if (lineEnd >= length) break;
                        next = lineEnd + 1;
                    }
                }
                r0 = System.Diagnostics.Stopwatch.GetTimestamp();
                index = Find(c, next);
                c.Result.RegexTicks += System.Diagnostics.Stopwatch.GetTimestamp() - r0;
            }
            return false;
        }

        // 全文の start から後ろの、次の一致の位置（無ければ -1）
        static int Find(Context c, int start)
        {
            if (c.Literal != null) return start >= c.Text.Length ? -1 : c.Text.IndexOf(c.Literal, start, StringComparison.Ordinal);
            Match m = c.TextRegex.Match(c.Text, start);
            return m.Success ? m.Index : -1;
        }

        // filter・scan（と lines の時間切れ）: 場所ごとに 1 行ずつ照合する。上限に達したら true
        static bool MatchScan(Context c)
        {
            string text = c.Text;
            foreach (Place place in c.Places)
            {
                if (Skip(c, place)) continue;
                bool isTextBook = c.Rules.Kind(place.Book) == "テキスト";
                int number = place.FirstLine - 1;
                int pos = place.Start;
                while (pos < place.End)
                {
                    int n = text.IndexOf('\n', pos, place.End - pos);
                    if (n < 0) n = place.End;
                    number++;
                    string line = text.Substring(pos, n - pos);
                    pos = n + 1;
                    long r0 = System.Diagnostics.Stopwatch.GetTimestamp();
                    Match lineMatch = c.Regex.Match(line);
                    c.Result.RegexTicks += System.Diagnostics.Stopwatch.GetTimestamp() - r0;
                    if (!lineMatch.Success) continue;
                    if (place.CellPrefixed && !CellPrefixedHit(c.Regex, line)) continue;
                    if (isTextBook) line = TruncateHitLine(line, lineMatch.Index, c.Rules.R);
                    c.Hits.Add(NewHit(c, place, number, line));
                    if (c.Limit >= 0 && c.Hits.Count > c.Limit) return true;
                }
            }
            return false;
        }

        // readContentIndexPlaces の写し。版が分からなければ例外
        internal static List<Place> ReadPlaces(string text, RuleSet rules)
        {
            List<Place> places = new List<Place>();
            char mark = rules.Mark;
            string book = "";
            Place current = null;
            Dictionary<string, string> meta = null;
            bool versionSeen = false;
            int pos = text.IndexOf(mark);
            while (pos >= 0)
            {
                int lineEnd = text.IndexOf('\n', pos);
                if (lineEnd < 0) lineEnd = text.Length;
                string line = text.Substring(pos + 2, Math.Max(0, lineEnd - pos - 2));
                int eq = line.IndexOf('=');
                if (eq > 0)
                {
                    string key = line.Substring(0, eq);
                    string value = rules.Decode(line.Substring(eq + 1));
                    if (RuleSet.Eq(key, "版"))
                    {
                        bool known = false;
                        foreach (string v in rules.R.Versions) if (RuleSet.Eq(value, v)) known = true;
                        if (!known) throw new InvalidDataException("古い形式です");
                        versionSeen = true;
                    }
                    else if (RuleSet.Eq(key, "ファイル名") || rules.IsPlaceKey(key))
                    {
                        if (current != null) { AddPlace(places, current, meta, pos, rules); current = null; }
                        if (RuleSet.Eq(key, "ファイル名"))
                        {
                            book = value;
                        }
                        else
                        {
                            meta = new Dictionary<string, string>(StringComparer.OrdinalIgnoreCase);
                            meta[key] = value;
                            current = new Place { Book = book, Location = "", CellPrefixed = false, FirstLine = 1, Start = lineEnd + 1, End = lineEnd + 1 };
                        }
                    }
                    else if (current != null)
                    {
                        meta[key] = value;
                        current.Start = lineEnd + 1;
                    }
                }
                pos = lineEnd < text.Length ? text.IndexOf(mark, lineEnd + 1) : -1;
            }
            if (current != null) AddPlace(places, current, meta, text.Length, rules);
            if (!versionSeen && text.Length > 0) throw new InvalidDataException("古い形式です");
            return places;
        }

        static void AddPlace(List<Place> places, Place current, Dictionary<string, string> meta, int end, RuleSet rules)
        {
            current.End = end;
            if (!rules.IsSourceBookName(current.Book)) return;
            current.Location = rules.MetaToPlace(meta);
            string target;
            meta.TryGetValue("対象", out target);
            current.CellPrefixed = rules.Kind(current.Book) == "Excel" && (RuleSet.Eq(target, rules.R.ShapeKind) || RuleSet.Eq(target, rules.R.CommentKind));
            string firstText;
            int firstLine;
            if (meta.TryGetValue("開始行", out firstText) && int.TryParse(firstText, NumberStyles.Integer, CultureInfo.CurrentCulture, out firstLine) && firstLine > 0) current.FirstLine = firstLine;
            places.Add(current);
        }
    }

    // ---- 出力 ----

    public sealed class ExportOpenRequest
    {
        public int Contract;
        public string Format;          // xlsx・csv・tsv
        public string BodyPath;        // csv・tsv の本文の一時ファイル
        public string NewPath;         // 出力先の .new（置き換えは呼ぶ側）
        public string[] XlsxHeaders;
        public int XlsxMaxRows = 1048576;
        public int XlsxCompression = 1;  // CompressionLevel（0 Optimal・1 Fastest・2 NoCompression）。今の製品は Fastest
        public string XlsxSheetName;
        public string ObjectPlacePattern;
        public ContentRules Rules;
    }

    // 開いた書き手（呼ぶ側が持つ。中身は C# の中だけで使う）
    public sealed class ExportSink
    {
        internal string Format;
        internal string Delimiter;
        internal StreamWriter Body;
        internal FileStream XlsxFile;
        internal ZipArchive XlsxZip;
        internal StreamWriter XlsxSheet;
        internal string[] XlsxHeaders;
        internal string[] XlsxColumns;
        internal int XlsxMaxRows;
        internal int RowCount;
        internal string BodyPath;
        internal string NewPath;
        internal string SheetName;
        internal RuleSet Rules;
        internal Regex ObjectPlace;
        internal Dictionary<string, PlaceInfo> PlaceCache = new Dictionary<string, PlaceInfo>(StringComparer.Ordinal);
        internal StringBuilder Sb = new StringBuilder(1024);
        public int Count;
        public int Columns;
        public int Seen;
        public int TruncatedCells;
        public int DroppedRows;
        public long BuildTicks;
        public long WriteTicks;
        public long CloseTicks;
    }

    internal sealed class PlaceInfo
    {
        public string Name;
        public string Place;
        public string Kind;
        public bool IsExcel;
    }

    public sealed class ExportWriteRequest
    {
        public int Contract;
        public ExportSink Sink;
        public Hit[] Hits;
        public int Skip;            // 先頭から飛ばす件数（表の分）
        public string FilterText;   // 絞り込み（元のファイル名の一部。空は絞らない）
        public int[] Stop;
    }

    public sealed class ExportWriteResult
    {
        public int SkipUsed;
        public bool Stopped;
        public int Count;
    }

    public sealed class ExportCloseResult
    {
        public int Count;
        public int Columns;
        public int TruncatedCells;
        public int DroppedRows;
    }

    // 行の組み立てを作業のスレッドで行う形（pool-build）。作業 1 つ分のヒットを、書く前の行にする。
    // 飛ばす件数は作業のスレッドには分からないので、全部のヒットの行を作り、絞り込みに合うかを Pass で返す（書く側が飛ばしてから Pass を見る）
    public sealed class ExportBuildRequest
    {
        public int Contract;
        public string Format;          // xlsx・csv・tsv
        public Hit[] Hits;
        public string FilterText;
        public string ObjectPlacePattern;
        public ContentRules Rules;
        public int XlsxColumnCount = 5;
    }

    public sealed class ExportBuildResult
    {
        public string Text;        // 行をつないだもの（csv・tsv は行末の CRLF まで。xlsx は行の番号の所に U+0001 を置いた <row> の型）
        public int[] RowEnds;      // 行 k の終わりの位置（Text の中）
        public bool[] Pass;        // 絞り込みに合うか
        public int[] Cells;        // csv・tsv: 該当行のセルの数。xlsx: 切り詰めたセルの数
        public long BuildTicks;
    }

    public sealed class ExportWriteBuiltRequest
    {
        public int Contract;
        public ExportSink Sink;
        public ExportBuildResult Built;
        public int Skip;
        public int[] Stop;
    }

    public static class ExportWriter
    {
        static readonly Regex TsvCell = new Regex("\\t(?:\"(?<inner>(?:[^\"]|\"\")*)\"(?<rest>[^\\t]*)|(?<plain>[^\\t]*))", RegexOptions.Compiled);
        static readonly Regex Controls = new Regex("[\\x00-\\x1F]");
        static readonly Regex CrLf = new Regex("\\r\\n?");
        static readonly Regex BadXml = new Regex("[\\x00-\\x08\\x0B\\x0C\\x0E-\\x1F\\uFFFE\\uFFFF]|[\\uD800-\\uDBFF](?![\\uDC00-\\uDFFF])|(?<![\\uD800-\\uDBFF])[\\uDC00-\\uDFFF]");
        static readonly char[] QuoteChars = new char[] { '"', '\r', '\n' };
        const string XlsxNs = "http://schemas.openxmlformats.org/spreadsheetml/2006/main";
        const string XmlHead = "<?xml version=\"1.0\" encoding=\"UTF-8\" standalone=\"yes\"?>\n";
        const int XlsxMaxCellLength = 32767;

        public static ExportSink Open(ExportOpenRequest request)
        {
            if (request.Contract != Contract.Version) throw new ArgumentException("口の版が違います: " + request.Contract);
            ExportSink sink = new ExportSink();
            sink.Format = request.Format;
            sink.Rules = new RuleSet(request.Rules);
            sink.ObjectPlace = new Regex(request.ObjectPlacePattern, RegexOptions.IgnoreCase);
            sink.BodyPath = request.BodyPath;
            sink.NewPath = request.NewPath;
            if (request.Format == "xlsx")
            {
                sink.XlsxFile = new FileStream(request.NewPath, FileMode.Create, FileAccess.Write, FileShare.None);
                try
                {
                    sink.XlsxZip = new ZipArchive(sink.XlsxFile, ZipArchiveMode.Create, false);
                    ZipArchiveEntry entry = sink.XlsxZip.CreateEntry("xl/worksheets/sheet1.xml", (CompressionLevel)request.XlsxCompression);
                    sink.XlsxSheet = new StreamWriter(entry.Open(), new UTF8Encoding(false), 65536);
                }
                catch
                {
                    sink.XlsxFile.Dispose();
                    throw;
                }
                sink.XlsxHeaders = request.XlsxHeaders;
                sink.XlsxMaxRows = request.XlsxMaxRows;
                sink.SheetName = request.XlsxSheetName;
                sink.XlsxColumns = new string[request.XlsxHeaders.Length];
                for (int i = 0; i < sink.XlsxColumns.Length; i++) sink.XlsxColumns[i] = ColumnName(i + 1);
                StreamWriter sheet = sink.XlsxSheet;
                sheet.Write(XmlHead);
                sheet.Write("<worksheet xmlns=\"" + XlsxNs + "\">");
                sheet.Write("<sheetViews><sheetView workbookViewId=\"0\"><pane ySplit=\"1\" topLeftCell=\"A2\" activePane=\"bottomLeft\" state=\"frozen\"/><selection pane=\"bottomLeft\" activeCell=\"A2\" sqref=\"A2\"/></sheetView></sheetViews>");
                sheet.Write("<cols>");
                for (int i = 1; i <= request.XlsxHeaders.Length; i++)
                {
                    int width = i == request.XlsxHeaders.Length ? 80 : 20;
                    sheet.Write("<col min=\"" + i + "\" max=\"" + i + "\" width=\"" + width + "\" customWidth=\"1\"/>");
                }
                sheet.Write("</cols><sheetData>");
                WriteXlsxRow(sink, request.XlsxHeaders, 1, true);
                sink.RowCount = 1;
                return sink;
            }
            sink.Delimiter = request.Format == "tsv" ? "\t" : ",";
            FileStream stream = new FileStream(request.BodyPath, FileMode.Create, FileAccess.Write, FileShare.Read);
            sink.Body = new StreamWriter(stream, new UTF8Encoding(false), 65536);
            sink.Body.NewLine = "\r\n";
            return sink;
        }

        public static ExportWriteResult Write(ExportWriteRequest request)
        {
            if (request.Contract != Contract.Version) throw new ArgumentException("口の版が違います: " + request.Contract);
            ExportSink sink = request.Sink;
            ExportWriteResult result = new ExportWriteResult();
            Hit[] hits = request.Hits;
            int count = hits.Length;
            int first = Math.Min(Math.Max(request.Skip, 0), count);
            result.SkipUsed = first;
            string filter = request.FilterText ?? "";
            bool isXlsx = sink.Format == "xlsx";
            for (int k = first; k < count; k++)
            {
                if (request.Stop != null && Volatile.Read(ref request.Stop[0]) != 0) { result.Stopped = true; break; }
                sink.Seen++;
                Hit hit = hits[k];
                if (filter.Length > 0 && (hit.Book ?? "").IndexOf(filter, StringComparison.CurrentCultureIgnoreCase) < 0) continue;
                long t0 = System.Diagnostics.Stopwatch.GetTimestamp();
                if (isXlsx)
                {
                    if (sink.RowCount >= sink.XlsxMaxRows) { sink.DroppedRows++; continue; }
                    sink.RowCount++;
                    string[] cells = ResultCellsXlsx(sink, hit);
                    WriteXlsxRow(sink, cells, sink.RowCount, false);
                    sink.Count++;
                }
                else
                {
                    int hitCells;
                    string line = ResultCsvLine(sink, hit, out hitCells);
                    long t1 = System.Diagnostics.Stopwatch.GetTimestamp();
                    sink.BuildTicks += t1 - t0;
                    sink.Body.Write(line);
                    sink.Body.Write("\r\n");
                    sink.WriteTicks += System.Diagnostics.Stopwatch.GetTimestamp() - t1;
                    sink.Count++;
                    if (hitCells > sink.Columns) sink.Columns = hitCells;
                }
                result.Count++;
            }
            return result;
        }

        // 作業のスレッドで行を組み立てる（書き手は持たない。どのスレッドからも呼べる）
        public static ExportBuildResult Build(ExportBuildRequest request)
        {
            if (request.Contract != Contract.Version) throw new ArgumentException("口の版が違います: " + request.Contract);
            long t0 = System.Diagnostics.Stopwatch.GetTimestamp();
            ExportSink sink = new ExportSink();
            sink.Format = request.Format;
            sink.Rules = new RuleSet(request.Rules);
            sink.ObjectPlace = new Regex(request.ObjectPlacePattern, RegexOptions.IgnoreCase);
            sink.Delimiter = request.Format == "tsv" ? "\t" : ",";
            sink.XlsxColumns = new string[request.XlsxColumnCount];
            for (int i = 0; i < sink.XlsxColumns.Length; i++) sink.XlsxColumns[i] = ColumnName(i + 1);
            Hit[] hits = request.Hits;
            string filter = request.FilterText ?? "";
            ExportBuildResult result = new ExportBuildResult();
            result.RowEnds = new int[hits.Length];
            result.Pass = new bool[hits.Length];
            result.Cells = new int[hits.Length];
            StringBuilder text = new StringBuilder(hits.Length * 160 + 16);
            for (int k = 0; k < hits.Length; k++)
            {
                Hit hit = hits[k];
                result.Pass[k] = filter.Length == 0 || (hit.Book ?? "").IndexOf(filter, StringComparison.CurrentCultureIgnoreCase) >= 0;
                if (sink.Format == "xlsx")
                {
                    int truncated = sink.TruncatedCells;
                    AppendXlsxRow(sink, text, ResultCellsXlsx(sink, hit), "\u0001", false);
                    result.Cells[k] = sink.TruncatedCells - truncated;
                }
                else
                {
                    int hitCells;
                    text.Append(ResultCsvLine(sink, hit, out hitCells)).Append("\r\n");
                    result.Cells[k] = hitCells;
                }
                result.RowEnds[k] = text.Length;
            }
            result.Text = text.ToString();
            result.BuildTicks = System.Diagnostics.Stopwatch.GetTimestamp() - t0;
            return result;
        }

        // 組み立てた行を書く（司令のスレッド）。先頭の Skip 件を飛ばし、絞り込みに合う行だけを書く
        public static ExportWriteResult WriteBuilt(ExportWriteBuiltRequest request)
        {
            if (request.Contract != Contract.Version) throw new ArgumentException("口の版が違います: " + request.Contract);
            ExportSink sink = request.Sink;
            ExportBuildResult built = request.Built;
            ExportWriteResult result = new ExportWriteResult();
            int count = built.RowEnds.Length;
            int first = Math.Min(Math.Max(request.Skip, 0), count);
            result.SkipUsed = first;
            string text = built.Text;
            long t0 = System.Diagnostics.Stopwatch.GetTimestamp();
            TextWriter target = sink.Format == "xlsx" ? (TextWriter)sink.XlsxSheet : sink.Body;
            for (int k = first; k < count; k++)
            {
                if (request.Stop != null && Volatile.Read(ref request.Stop[0]) != 0) { result.Stopped = true; break; }
                sink.Seen++;
                if (!built.Pass[k]) continue;
                int start = k == 0 ? 0 : built.RowEnds[k - 1];
                int end = built.RowEnds[k];
                if (sink.Format == "xlsx")
                {
                    if (sink.RowCount >= sink.XlsxMaxRows) { sink.DroppedRows++; continue; }
                    sink.RowCount++;
                    string row = sink.RowCount.ToString(CultureInfo.InvariantCulture);
                    int pos = start;
                    while (pos < end)
                    {
                        int mark = text.IndexOf('\u0001', pos, end - pos);
                        if (mark < 0) { WriteSpan(target, text, pos, end - pos); break; }
                        WriteSpan(target, text, pos, mark - pos);
                        target.Write(row);
                        pos = mark + 1;
                    }
                    sink.TruncatedCells += built.Cells[k];
                    sink.Count++;
                }
                else
                {
                    WriteSpan(target, text, start, end - start);
                    sink.Count++;
                    if (built.Cells[k] > sink.Columns) sink.Columns = built.Cells[k];
                }
                result.Count++;
            }
            sink.WriteTicks += System.Diagnostics.Stopwatch.GetTimestamp() - t0;
            return result;
        }

        // 文字列の一部を、写しを作らずに書く
        static void WriteSpan(TextWriter target, string text, int start, int length)
        {
            char[] buffer = new char[Math.Min(length, 4096)];
            while (length > 0)
            {
                int n = Math.Min(length, buffer.Length);
                text.CopyTo(start, buffer, 0, n);
                target.Write(buffer, 0, n);
                start += n;
                length -= n;
            }
        }

        public static ExportCloseResult Close(ExportSink sink)
        {
            long t0 = System.Diagnostics.Stopwatch.GetTimestamp();
            ExportCloseResult result = new ExportCloseResult();
            if (sink.Format == "xlsx")
            {
                int lastRow = sink.RowCount;
                string lastColumn = sink.XlsxColumns[sink.XlsxColumns.Length - 1];
                try
                {
                    sink.XlsxSheet.Write("</sheetData><autoFilter ref=\"A1:" + lastColumn + lastRow + "\"/></worksheet>");
                    sink.XlsxSheet.Dispose();
                    sink.XlsxSheet = null;
                    string rel = "http://schemas.openxmlformats.org/officeDocument/2006/relationships";
                    string name = sink.SheetName;
                    AddEntry(sink.XlsxZip, "[Content_Types].xml", XmlHead + "<Types xmlns=\"http://schemas.openxmlformats.org/package/2006/content-types\"><Default Extension=\"rels\" ContentType=\"application/vnd.openxmlformats-package.relationships+xml\"/><Default Extension=\"xml\" ContentType=\"application/xml\"/><Override PartName=\"/xl/workbook.xml\" ContentType=\"application/vnd.openxmlformats-officedocument.spreadsheetml.sheet.main+xml\"/><Override PartName=\"/xl/worksheets/sheet1.xml\" ContentType=\"application/vnd.openxmlformats-officedocument.spreadsheetml.worksheet+xml\"/><Override PartName=\"/xl/styles.xml\" ContentType=\"application/vnd.openxmlformats-officedocument.spreadsheetml.styles+xml\"/></Types>");
                    AddEntry(sink.XlsxZip, "_rels/.rels", XmlHead + "<Relationships xmlns=\"http://schemas.openxmlformats.org/package/2006/relationships\"><Relationship Id=\"rId1\" Type=\"" + rel + "/officeDocument\" Target=\"xl/workbook.xml\"/></Relationships>");
                    AddEntry(sink.XlsxZip, "xl/workbook.xml", XmlHead + "<workbook xmlns=\"" + XlsxNs + "\" xmlns:r=\"" + rel + "\"><sheets><sheet name=\"" + name + "\" sheetId=\"1\" r:id=\"rId1\"/></sheets><definedNames><definedName name=\"_xlnm._FilterDatabase\" localSheetId=\"0\" hidden=\"1\">'" + name + "'!$A$1:$" + lastColumn + "$" + lastRow + "</definedName></definedNames></workbook>");
                    AddEntry(sink.XlsxZip, "xl/_rels/workbook.xml.rels", XmlHead + "<Relationships xmlns=\"http://schemas.openxmlformats.org/package/2006/relationships\"><Relationship Id=\"rId1\" Type=\"" + rel + "/worksheet\" Target=\"worksheets/sheet1.xml\"/><Relationship Id=\"rId2\" Type=\"" + rel + "/styles\" Target=\"styles.xml\"/></Relationships>");
                    AddEntry(sink.XlsxZip, "xl/styles.xml", XmlHead + "<styleSheet xmlns=\"" + XlsxNs + "\"><fonts count=\"2\"><font><sz val=\"11\"/><name val=\"Meiryo UI\"/></font><font><b/><sz val=\"11\"/><name val=\"Meiryo UI\"/></font></fonts><fills count=\"2\"><fill><patternFill patternType=\"none\"/></fill><fill><patternFill patternType=\"gray125\"/></fill></fills><borders count=\"1\"><border><left/><right/><top/><bottom/><diagonal/></border></borders><cellStyleXfs count=\"1\"><xf numFmtId=\"0\" fontId=\"0\" fillId=\"0\" borderId=\"0\"/></cellStyleXfs><cellXfs count=\"3\"><xf numFmtId=\"0\" fontId=\"0\" fillId=\"0\" borderId=\"0\" xfId=\"0\"/><xf numFmtId=\"0\" fontId=\"1\" fillId=\"0\" borderId=\"0\" xfId=\"0\" applyFont=\"1\"/><xf numFmtId=\"0\" fontId=\"0\" fillId=\"0\" borderId=\"0\" xfId=\"0\" applyAlignment=\"1\"><alignment wrapText=\"1\" vertical=\"top\"/></xf></cellXfs><cellStyles count=\"1\"><cellStyle name=\"Normal\" xfId=\"0\" builtinId=\"0\"/></cellStyles></styleSheet>");
                }
                finally
                {
                    sink.XlsxZip.Dispose();
                    sink.XlsxFile.Dispose();
                    sink.XlsxZip = null;
                    sink.XlsxFile = null;
                }
                result.Count = lastRow - 1;
            }
            else
            {
                sink.Body.Dispose();
                sink.Body = null;
                // 見出し（toResultHeader）を付けて、本文を書き写す（writeCsvFile）
                List<string> headers = new List<string> { "ファイル名", "場所", "種別", "行" };
                for (int i = 1; i <= sink.Columns; i++) headers.Add(ColumnName(i));
                UTF8Encoding encoding = new UTF8Encoding(true);
                byte[] preamble = encoding.GetPreamble();
                byte[] head = encoding.GetBytes(CsvLine(headers.ToArray(), sink.Delimiter) + "\r\n");
                using (FileStream input = new FileStream(sink.BodyPath, FileMode.Open, FileAccess.Read, FileShare.Read, 1 << 20))
                using (FileStream output = new FileStream(sink.NewPath, FileMode.Create, FileAccess.Write, FileShare.None, 1 << 20))
                {
                    output.Write(preamble, 0, preamble.Length);
                    output.Write(head, 0, head.Length);
                    input.CopyTo(output, 1 << 20);
                }
                result.Count = sink.Count;
            }
            result.Columns = sink.Columns;
            result.TruncatedCells = sink.TruncatedCells;
            result.DroppedRows = sink.DroppedRows;
            sink.CloseTicks += System.Diagnostics.Stopwatch.GetTimestamp() - t0;
            return result;
        }

        public static void Abort(ExportSink sink)
        {
            if (sink == null) return;
            IDisposable[] targets = new IDisposable[] { sink.Body, sink.XlsxSheet, sink.XlsxZip, sink.XlsxFile };
            foreach (IDisposable target in targets)
            {
                if (target == null) continue;
                try { target.Dispose(); } catch (Exception) { }
            }
        }

        static void AddEntry(ZipArchive zip, string name, string content)
        {
            ZipArchiveEntry entry = zip.CreateEntry(name, CompressionLevel.Fastest);
            using (Stream stream = entry.Open())
            {
                byte[] bytes = new UTF8Encoding(false).GetBytes(content);
                stream.Write(bytes, 0, bytes.Length);
            }
        }

        static string ColumnName(int index)
        {
            string name = "";
            while (index > 0)
            {
                index--;
                name = ((char)(65 + (index % 26))).ToString() + name;
                index = index / 26;
            }
            return name;
        }

        // toCsvLine
        static string CsvLine(string[] cells, string delimiter)
        {
            string[] parts = new string[cells.Length];
            for (int i = 0; i < cells.Length; i++) parts[i] = Quote(cells[i] ?? "", delimiter);
            return string.Join(delimiter, parts);
        }

        static string Quote(string cell, string delimiter)
        {
            if (cell.IndexOfAny(QuoteChars) >= 0 || cell.Contains(delimiter)) return "\"" + cell.Replace("\"", "\"\"") + "\"";
            return cell;
        }

        // getResultCellsPlaceInfo（describePlace を含む）
        static PlaceInfo GetPlaceInfo(ExportSink sink, string relDir, string book, string location)
        {
            string key = relDir + "\0" + book + "\0" + location;
            PlaceInfo info;
            if (sink.PlaceCache.TryGetValue(key, out info)) return info;
            string cleanBook = Controls.Replace(book, " ");
            string name = cleanBook;
            if (!string.IsNullOrEmpty(relDir)) name = Controls.Replace(relDir, " ") + "\\" + name;
            string place, kind;
            DescribePlace(sink, cleanBook, location, out place, out kind);
            info = new PlaceInfo();
            info.Name = name;
            info.Place = Controls.Replace(place, " ");
            info.Kind = kind;
            info.IsExcel = sink.Rules.Kind(cleanBook) == "Excel";
            if (sink.PlaceCache.Count >= 20000) sink.PlaceCache.Clear();
            sink.PlaceCache[key] = info;
            return info;
        }

        static readonly Regex PageRegex = new Regex("^ページ(\\d+)$", RegexOptions.IgnoreCase);
        static readonly Regex NoteRegex = new Regex("^スライド(\\d+)_ノート$", RegexOptions.IgnoreCase);
        static readonly Regex SlideRegex = new Regex("^スライド(\\d+)(（非表示）)?$", RegexOptions.IgnoreCase);

        // describePlace（index_name.ps1）
        static void DescribePlace(ExportSink sink, string book, string location, out string place, out string kind)
        {
            RuleSet rules = sink.Rules;
            if (rules.IsText(book)) { place = ""; kind = "本文"; return; }
            string b = location ?? "";
            string k = "";
            Match split = sink.ObjectPlace.Match(location ?? "");
            if (split.Success)
            {
                b = split.Groups["base"].Value;
                if (split.Groups["numberedKind"].Success && split.Groups["numberedKind"].Value.Length > 0)
                {
                    int number = int.Parse(split.Groups["number"].Value, CultureInfo.InvariantCulture);
                    k = split.Groups["numberedKind"].Value;
                    if (number > 0) k = k + " " + number.ToString(CultureInfo.InvariantCulture);
                }
                else
                {
                    k = split.Groups["kind"].Value;
                }
            }
            if (rules.Kind(book) == "Excel") { place = "[シート]" + b; kind = k.Length > 0 ? k : "セル"; return; }
            if (b.Length == 0) { place = ""; kind = k.Length > 0 ? k : "本文"; return; }
            Match m = PageRegex.Match(b);
            if (m.Success)
            {
                int n = int.Parse(m.Groups[1].Value, CultureInfo.InvariantCulture);
                place = rules.IsPdf(book) ? n + " ページ" : n + " ページ（目安）";
                kind = k.Length > 0 ? k : "本文";
                return;
            }
            m = NoteRegex.Match(b);
            if (m.Success) { place = "スライド " + int.Parse(m.Groups[1].Value, CultureInfo.InvariantCulture); kind = k.Length > 0 ? k : "ノート"; return; }
            m = SlideRegex.Match(b);
            if (m.Success) { place = "スライド " + int.Parse(m.Groups[1].Value, CultureInfo.InvariantCulture) + m.Groups[2].Value; kind = k.Length > 0 ? k : "本文"; return; }
            if (b == "ノートマスター") { place = b; kind = k.Length > 0 ? k : "ノート"; return; }
            place = b;
            kind = k.Length > 0 ? k : "本文";
        }

        // splitTsvCells（行に LF は無い前提。本文インデックスの行は LF で分けてあるため）
        static string[] SplitTsvCells(string line)
        {
            if (line.IndexOf('"') < 0) return line.Split('\t');
            MatchCollection found = TsvCell.Matches("\t" + line);
            string[] cells = new string[found.Count];
            for (int i = 0; i < cells.Length; i++)
            {
                Match match = found[i];
                Group inner = match.Groups["inner"];
                if (inner.Success) cells[i] = inner.Value.Replace("\"\"", "\"") + match.Groups["rest"].Value;
                else cells[i] = match.Groups["plain"].Value;
            }
            return cells;
        }

        // toResultCsvLine
        static string ResultCsvLine(ExportSink sink, Hit hit, out int hitCellCount)
        {
            PlaceInfo info = GetPlaceInfo(sink, hit.RelDir ?? "", hit.Book ?? "", hit.Location ?? "");
            string line = hit.Line ?? "";
            string[] hitCells;
            if (info.IsExcel)
            {
                hitCells = SplitTsvCells(line);
                if (line.IndexOf('\u2028') >= 0 || line.IndexOf('\r') >= 0)
                {
                    string newLine = sink.Rules.R.CellNewLine;
                    for (int i = 0; i < hitCells.Length; i++) hitCells[i] = hitCells[i].Replace(newLine, "\n").Replace("\r\n", "\n").Replace("\r", "\n");
                }
            }
            else
            {
                if (line.IndexOf('\r') >= 0) line = line.Replace("\r\n", "\n").Replace("\r", "\n");
                hitCells = line.Split('\t');
            }
            int count = hitCells.Length;
            hitCellCount = count;
            string delimiter = sink.Delimiter;
            StringBuilder sb = sink.Sb;
            sb.Length = 0;
            AppendCsvCell(sb, info.Name, delimiter);
            sb.Append(delimiter);
            AppendCsvCell(sb, info.Place, delimiter);
            sb.Append(delimiter);
            AppendCsvCell(sb, info.Kind, delimiter);
            sb.Append(delimiter);
            sb.Append(hit.LineNumber.ToString(CultureInfo.InvariantCulture));
            for (int i = 0; i < count; i++)
            {
                sb.Append(delimiter);
                AppendCsvCell(sb, hitCells[i], delimiter);
            }
            return sb.ToString();
        }

        static void AppendCsvCell(StringBuilder sb, string cell, string delimiter)
        {
            if (cell.IndexOfAny(QuoteChars) >= 0 || cell.Contains(delimiter)) sb.Append('"').Append(cell.Replace("\"", "\"\"")).Append('"');
            else sb.Append(cell);
        }

        // toResultCells（xlsx）
        static string[] ResultCellsXlsx(ExportSink sink, Hit hit)
        {
            PlaceInfo info = GetPlaceInfo(sink, hit.RelDir ?? "", hit.Book ?? "", hit.Location ?? "");
            string line = hit.Line ?? "";
            string[] hitCells;
            if (info.IsExcel)
            {
                hitCells = SplitTsvCells(line);
                string newLine = sink.Rules.R.CellNewLine;
                for (int i = 0; i < hitCells.Length; i++) hitCells[i] = hitCells[i].Replace(newLine, "\n").Replace("\r\n", "\n").Replace("\r", "\n");
            }
            else
            {
                hitCells = line.Split('\t');
                for (int i = 0; i < hitCells.Length; i++) hitCells[i] = hitCells[i].Replace("\r\n", "\n").Replace("\r", "\n");
            }
            return new string[] { info.Name, info.Place, info.Kind, hit.LineNumber.ToString(CultureInfo.InvariantCulture), string.Join(" │ ", hitCells) };
        }

        // limitXlsxCellText
        static string LimitCell(string text, out bool truncated)
        {
            truncated = false;
            if (string.IsNullOrEmpty(text)) return "";
            bool odd = false;
            for (int i = 0; i < text.Length; i++)
            {
                char c = text[i];
                if ((c < 0x20 && c != '\t' && c != '\n') || c == '\uFFFE' || c == '\uFFFF' || char.IsSurrogate(c)) { odd = true; break; }
            }
            if (odd)
            {
                text = CrLf.Replace(text, "\n");
                text = BadXml.Replace(text, " ");
            }
            if (text.Length <= XlsxMaxCellLength) return text;
            int cut = XlsxMaxCellLength - 1;
            if (char.IsHighSurrogate(text[cut - 1])) cut--;
            truncated = true;
            return text.Substring(0, cut) + "\u2026";
        }

        static void AppendEscaped(StringBuilder sb, string text)
        {
            int start = 0;
            for (int i = 0; i < text.Length; i++)
            {
                char c = text[i];
                string rep = c == '&' ? "&amp;" : c == '<' ? "&lt;" : c == '>' ? "&gt;" : null;
                if (rep == null) continue;
                sb.Append(text, start, i - start).Append(rep);
                start = i + 1;
            }
            sb.Append(text, start, text.Length - start);
        }

        // writeXlsxRowXml
        static void WriteXlsxRow(ExportSink sink, string[] cells, int rowNumber, bool isHeader)
        {
            long t0 = System.Diagnostics.Stopwatch.GetTimestamp();
            StringBuilder sb = sink.Sb;
            sb.Length = 0;
            AppendXlsxRow(sink, sb, cells, rowNumber.ToString(CultureInfo.InvariantCulture), isHeader);
            long t1 = System.Diagnostics.Stopwatch.GetTimestamp();
            sink.BuildTicks += t1 - t0;
            sink.XlsxSheet.Write(sb.ToString());
            sink.WriteTicks += System.Diagnostics.Stopwatch.GetTimestamp() - t1;
        }

        static void AppendXlsxRow(ExportSink sink, StringBuilder sb, string[] cells, string row, bool isHeader)
        {
            sb.Append("<row r=\"").Append(row).Append("\">");
            for (int i = 0; i < sink.XlsxColumns.Length; i++)
            {
                bool truncated;
                string text = LimitCell(i < cells.Length ? cells[i] : "", out truncated);
                if (!isHeader && truncated) sink.TruncatedCells++;
                int style = 0;
                if (isHeader) style = 1;
                else if (text.IndexOf('\n') >= 0) style = 2;
                sb.Append("<c r=\"").Append(sink.XlsxColumns[i]).Append(row).Append("\" t=\"inlineStr\"");
                if (style != 0) sb.Append(" s=\"").Append(style.ToString(CultureInfo.InvariantCulture)).Append('"');
                sb.Append("><is><t xml:space=\"preserve\">");
                AppendEscaped(sb, text);
                sb.Append("</t></is></c>");
            }
            sb.Append("</row>");
        }
    }
}
