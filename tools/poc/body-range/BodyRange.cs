// 本文インデックスの読み方を比べる PoC（製品には入れない）。measure_body_range.ps1 が Add-Type で読み込む。
// 本文インデックスのファイル（UTF-16LE・BOM 付き・LF 区切り。メタ情報の行は先頭が U+001E）の形は変えない。
//   Plan      … （計測の外）ファイルを 1 回読み、場所の表・一定の行ごとの点（記録の表の代わり）・語ごとの候補の行（語の 2 文字の組を全部含む行）を作る。
//               候補の行は、行まで絞る索引が返す行の仮の作り方。索引の側ができたら、同じ形（ファイルごとの行の番号の昇順の並び）で渡す
//   ReadWhole … 候補のファイルを頭から全部読み、全文に正規表現をかける（今の読み方を C# で）
//   ReadRange … 候補の行の手前の点へ Seek し、候補の行まで読み進めて、その行だけを照合する（本文の途中から読む）
// C# 5（.NET Framework の csc）で書く。
using System;
using System.Collections.Generic;
using System.Diagnostics;
using System.IO;
using System.Text.RegularExpressions;

namespace TebunkoPoc
{
    public sealed class BrPlace
    {
        public string Book;
        public string Meta;
        public int FirstLine = 1;
    }

    // 点: この行の先頭の文字の位置と、そこでの場所の状態（記録の表の 1 点に当たる）
    public sealed class BrPoint
    {
        public int Line;        // ファイルの頭からの行の番号（0 から）
        public long Char;       // 行の先頭の文字の位置（BOM の後から数える）
        public int Place;       // 今の場所（-1 は場所の外）
        public int NextPlace;   // 次に始まる場所の番号
        public int Number;      // この行が中身の行なら付く行番号
    }

    public sealed class BrFilePlan
    {
        public string Path;
        public long Size;
        public int TotalLines;
        public BrPoint[] Points;
        public List<BrPlace> Places = new List<BrPlace>();
        public int[][] Lines;   // 語ごとの候補の行（昇順）
        public bool[] DocHas;   // 語ごとに、語の組を全部ファイルのどこかに含むか（文書まで絞る索引の候補）
    }

    public sealed class BrHit
    {
        public int File;
        public int Place;
        public int LineNumber;
        public string Line;
    }

    public sealed class BrRun
    {
        public double TotalMs;
        public double FirstHitMs = -1;
        public double ScreenMs = -1;
        public double PageMs = -1;
        public double OpenMs;
        public double ReadMs;
        public long BytesRequested;
        public int FilesOpened;
        public int Seeks;
        public int LinesParsed;
        public bool Truncated;
        public List<BrHit> Hits = new List<BrHit>();
    }

    public static class BodyRange
    {
        const char Mark = (char)0x1E;
        const FileShare Share = FileShare.ReadWrite | FileShare.Delete;
        static readonly string[] PlaceKeys = { "シート", "ページ", "スライド", "部分" };

        static bool IsPlaceKey(string key)
        {
            return Array.IndexOf(PlaceKeys, key) >= 0;
        }

        // メタ情報の行（先頭の印の後に空白 1 つ、key=value）の key と value
        static bool ParseMeta(string text, int start, int end, out string key, out string value)
        {
            key = null; value = null;
            int from = start + 2;
            if (from > end) return false;
            int eq = text.IndexOf('=', from, end - from);
            if (eq <= from) return false;
            key = text.Substring(from, eq - from);
            value = text.Substring(eq + 1, end - eq - 1);
            return true;
        }

        // 場所の状態を 1 行ぶん進める。中身の行で場所の中なら、その行の行番号を返す（それ以外は -1）
        sealed class State
        {
            public int Place = -1;
            public int NextPlace;
            public int Number;

            public int Step(string text, int start, int end, List<BrPlace> places, bool build, ref string book)
            {
                if (end > start && text[start] == Mark)
                {
                    string key, value;
                    if (!ParseMeta(text, start, end, out key, out value)) return -1;
                    if (key == "ファイル名")
                    {
                        Place = -1;
                        if (build) book = value;
                    }
                    else if (IsPlaceKey(key))
                    {
                        Place = NextPlace++;
                        if (build) places.Add(new BrPlace { Book = book, Meta = key + "=" + value });
                        Number = places[Place].FirstLine;
                    }
                    else if (Place >= 0)
                    {
                        if (build && key == "開始行")
                        {
                            int first;
                            if (int.TryParse(value, out first) && first > 0) places[Place].FirstLine = first;
                        }
                        Number = places[Place].FirstLine;
                    }
                    return -1;
                }
                if (Place < 0) return -1;
                return Number++;
            }
        }

        static string ReadAll(string path)
        {
            using (var stream = new FileStream(path, FileMode.Open, FileAccess.Read, Share))
            using (var reader = new StreamReader(stream, System.Text.Encoding.Unicode, true))
            {
                return reader.ReadToEnd();
            }
        }

        // 計測の外の用意。ファイルを 1 回読み、点（every 行ごと）・場所の表・語ごとの候補の行を作る
        public static BrFilePlan Plan(string path, long size, string[][] grams, int every)
        {
            string text = ReadAll(path);
            var plan = new BrFilePlan { Path = path, Size = size };
            var points = new List<BrPoint>();
            var lines = new List<int>[grams.Length];
            plan.DocHas = new bool[grams.Length];
            for (int w = 0; w < grams.Length; w++)
            {
                lines[w] = new List<int>();
                bool all = grams[w].Length > 0;
                foreach (string g in grams[w]) if (text.IndexOf(g, StringComparison.Ordinal) < 0) { all = false; break; }
                plan.DocHas[w] = all;
            }
            var state = new State();
            string book = "";
            int pos = 0, line = 0, length = text.Length;
            while (pos < length)
            {
                int end = text.IndexOf('\n', pos);
                if (end < 0) end = length;
                if (line % every == 0)
                {
                    points.Add(new BrPoint { Line = line, Char = pos, Place = state.Place, NextPlace = state.NextPlace, Number = state.Number });
                }
                int number = state.Step(text, pos, end, plan.Places, true, ref book);
                if (number >= 0)
                {
                    for (int w = 0; w < grams.Length; w++)
                    {
                        if (!plan.DocHas[w]) continue;
                        bool all = true;
                        foreach (string g in grams[w])
                        {
                            if (text.IndexOf(g, pos, end - pos, StringComparison.Ordinal) < 0) { all = false; break; }
                        }
                        if (all) lines[w].Add(line);
                    }
                }
                line++;
                pos = end + 1;
            }
            plan.TotalLines = line;
            plan.Points = points.ToArray();
            plan.Lines = new int[grams.Length][];
            for (int w = 0; w < grams.Length; w++) plan.Lines[w] = lines[w].ToArray();
            return plan;
        }

        static void NoteHit(BrRun run, Stopwatch watch, BrHit hit, int screen, int page)
        {
            run.Hits.Add(hit);
            int n = run.Hits.Count;
            if (n == 1) run.FirstHitMs = watch.Elapsed.TotalMilliseconds;
            if (n == screen) run.ScreenMs = watch.Elapsed.TotalMilliseconds;
            if (n == page) run.PageMs = watch.Elapsed.TotalMilliseconds;
        }

        // 今の読み方: ファイルを頭から全部読み、全文に正規表現をかけ、当たった行の場所と行番号を頭から数えて求める。
        // files はファイルの番号（検索の順）。limit を超えた（limit+1 件目）か、stopAt 件に届いたら止める（0 は止めない）
        public static BrRun ReadWhole(BrFilePlan[] plans, int[] files, Regex textRegex, int limit, int screen, int page, int stopAt)
        {
            return ReadWhole(plans, files, textRegex, limit, screen, page, stopAt, 1);
        }

        // threads が 2 以上なら、照合する前のファイルを threads 個まで先に別のスレッドで読む（照合は検索の順に 1 本で行う）。
        // そのときの ReadMs は、照合の側が読み終わりを待った時間（OpenMs は測らない）
        public static BrRun ReadWhole(BrFilePlan[] plans, int[] files, Regex textRegex, int limit, int screen, int page, int stopAt, int threads)
        {
            var run = new BrRun();
            var watch = Stopwatch.StartNew();
            var io = new Stopwatch();
            var open = new Stopwatch();
            var ahead = new System.Threading.Tasks.Task<string>[files.Length];
            int started = 0;
            for (int i = 0; i < files.Length; i++)
            {
                int f = files[i];
                var plan = plans[f];
                string text;
                if (threads > 1)
                {
                    while (started < files.Length && started < i + threads)
                    {
                        string path = plans[files[started]].Path;
                        ahead[started] = System.Threading.Tasks.Task.Run(() => ReadAll(path));
                        started++;
                    }
                    io.Start();
                    text = ahead[i].Result;
                    io.Stop();
                    ahead[i] = null;
                    run.FilesOpened++;
                }
                else
                {
                    io.Start(); open.Start();
                    using (var stream = new FileStream(plan.Path, FileMode.Open, FileAccess.Read, Share))
                    {
                        open.Stop();
                        run.FilesOpened++;
                        using (var reader = new StreamReader(stream, System.Text.Encoding.Unicode, true))
                        {
                            text = reader.ReadToEnd();
                        }
                    }
                    io.Stop();
                }
                run.BytesRequested += plan.Size;
                var state = new State();
                string book = "";
                int pos = 0, length = text.Length;
                Match m = textRegex.Match(text);
                while (m.Success && m.Index < length)
                {
                    // 当たった位置の行まで、行ごとに場所の状態を進める
                    int lineStart = pos, lineEnd = -1, number = -1;
                    while (pos <= m.Index && pos < length)
                    {
                        lineEnd = text.IndexOf('\n', pos);
                        if (lineEnd < 0) lineEnd = length;
                        lineStart = pos;
                        number = state.Step(text, pos, lineEnd, plan.Places, false, ref book);
                        run.LinesParsed++;
                        pos = lineEnd + 1;
                    }
                    if (number >= 0)
                    {
                        NoteHit(run, watch, new BrHit { File = f, Place = state.Place, LineNumber = number, Line = text.Substring(lineStart, lineEnd - lineStart) }, screen, page);
                        if (limit >= 0 && run.Hits.Count > limit) { run.Truncated = true; break; }
                        if (stopAt > 0 && run.Hits.Count >= stopAt) break;
                    }
                    if (pos >= length) break;
                    m = textRegex.Match(text, pos);
                }
                if (run.Truncated || (stopAt > 0 && run.Hits.Count >= stopAt)) break;
            }
            run.TotalMs = watch.Elapsed.TotalMilliseconds;
            // 先に読み始めた分は、時間を測った後に待つ（次の計測に読みが混ざらないように）
            foreach (var task in ahead) { if (task != null) { try { task.Wait(); } catch (AggregateException) { } } }
            run.ReadMs = io.Elapsed.TotalMilliseconds;
            run.OpenMs = open.Elapsed.TotalMilliseconds;
            return run;
        }

        // 目当ての行の手前（以下）でいちばん近い点の番号
        public static int FindPoint(BrPoint[] points, int line)
        {
            int lo = 0, hi = points.Length - 1;
            while (lo < hi)
            {
                int mid = (lo + hi + 1) >> 1;
                if (points[mid].Line <= line) lo = mid; else hi = mid - 1;
            }
            return lo;
        }

        // 本文の途中から読む: 候補の行ごとに、手前の点が今の位置より先なら Seek し、候補の行まで読み進めてその行だけを照合する。
        // bufferChars は 1 回に読む文字の数（バイトはその 2 倍）。読んだ量は FileStream に頼んだバイト数で数える
        public static BrRun ReadRange(BrFilePlan[] plans, int[] files, int word, Regex regex, int limit, int screen, int page, int stopAt, int bufferChars)
        {
            var run = new BrRun();
            var watch = Stopwatch.StartNew();
            var io = new Stopwatch();
            var open = new Stopwatch();
            byte[] bytes = new byte[bufferChars * 2];
            char[] chars = new char[bufferChars];
            foreach (int f in files)
            {
                var plan = plans[f];
                int[] targets = plan.Lines[word];
                if (targets.Length == 0) continue;
                io.Start(); open.Start();
                var stream = new FileStream(plan.Path, FileMode.Open, FileAccess.Read, Share, 1, FileOptions.RandomAccess);
                open.Stop(); io.Stop();
                run.FilesOpened++;
                try
                {
                    var state = new State();
                    string book = "";
                    int cur = -1;           // 次に読む行の番号（-1 はまだ Seek していない）
                    int len = 0, at = 0;    // chars の中の有効な長さと、次に読む位置
                    bool eof = false;
                    foreach (int target in targets)
                    {
                        BrPoint p = plan.Points[FindPoint(plan.Points, target)];
                        if (cur < 0 || p.Line > cur)
                        {
                            io.Start();
                            stream.Seek(2L + 2L * p.Char, SeekOrigin.Begin);
                            io.Stop();
                            run.Seeks++;
                            cur = p.Line; len = 0; at = 0; eof = false;
                            state.Place = p.Place; state.NextPlace = p.NextPlace; state.Number = p.Number;
                        }
                        while (cur <= target)
                        {
                            // 1 行を取り出す（足りなければ読み足す。長い行は入れ物を広げる）
                            int nl = Array.IndexOf(chars, '\n', at, len - at);
                            while (nl < 0 && !eof)
                            {
                                if (at > 0) { Array.Copy(chars, at, chars, 0, len - at); len -= at; at = 0; }
                                if (len == chars.Length)
                                {
                                    Array.Resize(ref chars, chars.Length * 2);
                                    bytes = new byte[chars.Length * 2];
                                }
                                int want = (chars.Length - len) * 2;
                                io.Start();
                                int got = stream.Read(bytes, 0, want);
                                io.Stop();
                                run.BytesRequested += want;
                                if (got <= 0) { eof = true; break; }
                                Buffer.BlockCopy(bytes, 0, chars, len * 2, got & ~1);
                                int before = len;
                                len += got / 2;
                                nl = Array.IndexOf(chars, '\n', before, len - before);
                            }
                            int end = nl < 0 ? len : nl;
                            if (nl < 0 && at >= len) { cur = int.MaxValue; break; }
                            run.LinesParsed++;
                            if (cur != target && (end == at || chars[at] != Mark))
                            {
                                // 読み飛ばす中身の行は、文字列を作らずに行番号だけ進める
                                if (state.Place >= 0) state.Number++;
                            }
                            else
                            {
                                string text = new string(chars, at, end - at);
                                int number = state.Step(text, 0, text.Length, plan.Places, false, ref book);
                                if (cur == target && number >= 0 && regex.IsMatch(text))
                                {
                                    NoteHit(run, watch, new BrHit { File = f, Place = state.Place, LineNumber = number, Line = text }, screen, page);
                                }
                            }
                            cur++;
                            at = nl < 0 ? len : nl + 1;
                            if (nl < 0) { cur = int.MaxValue; break; }
                        }
                        if ((limit >= 0 && run.Hits.Count > limit) || (stopAt > 0 && run.Hits.Count >= stopAt)) break;
                    }
                }
                finally
                {
                    stream.Dispose();
                }
                if (limit >= 0 && run.Hits.Count > limit) { run.Truncated = true; break; }
                if (stopAt > 0 && run.Hits.Count >= stopAt) break;
            }
            run.TotalMs = watch.Elapsed.TotalMilliseconds;
            run.ReadMs = io.Elapsed.TotalMilliseconds;
            run.OpenMs = open.Elapsed.TotalMilliseconds;
            return run;
        }
    }
}
