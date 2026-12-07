// 照合（検索の作業の、本文インデックスのファイル 1 つ分）。
//
// PowerShell の道（scripts\tebunko\search\content_index_search.ps1 の searchContentIndexFiles の、ファイル 1 つの中の照合）と同じ結果を返す。
// ファイルを読む・キャッシュに入れる・ファイルとファイルの間で中止と件数の合図を見るのは PowerShell の側に残し、ここはファイル 1 つ分の文字列だけを受け取る
// （中止と件数の扱いを、2 つの実装で同じにするため）。2 つの道の結果が同じことは tests\tebunko\search\native_match.Tests.ps1 の表のテストで守る。
//
// 口は「頼みの入れ物」を 1 つ受け取り、「答えの入れ物」を 1 つ返す（docs/design/structure/native.md「インターフェース」）。
// 照合の条件（正規表現のパターンとオプション・照合のしかた）と、本文インデックスの形の定数（ContentRules）は、PowerShell の判断層が決めて渡す。
// 静的な変数に書かない。スレッドを作らない。件数の合図（Gate）は Volatile で読み書きする（ほかの作業のスレッドが書くため）。
// gram 索引で候補の行が分かっているとき（MatchRequest.Range）は、ファイル 1 つ分の文字列を受け取らず、候補の行だけを本文の途中から読む（MatchRange.cs）。
using System;
using System.Collections.Generic;
using System.Globalization;
using System.IO;
using System.Text.RegularExpressions;
using System.Threading;

namespace Tebunko.Native
{
    // 検索のヒット。PowerShell の道が作る pscustomobject と同じ 8 項目を、同じ順に持つ（画面・出力・コピーは項目の名前で読む）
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

    // 本文インデックスの形と名前の規則の定数（正本は PowerShell。content_index_format.ps1・index_name.ps1・search_query.ps1 などの値をそのまま渡す）
    public sealed class ContentRules
    {
        // メタ情報の行の印（U+001E。1 文字）
        public string Mark;
        // 読める版（「版=」の値）
        public string[] Versions;
        // 場所を始めるキー
        public string[] PlaceKeys;
        // Office の拡張子（小文字・. 付き）と、同じ並びの種類（Excel・Word・PowerPoint）
        public string[] OfficeExtensions;
        public string[] OfficeKinds;
        // テキスト・PDF の拡張子（小文字・. 付き）
        public string[] TextExtensions;
        public string[] PdfExtensions;
        // 開いてよい名前に使えない、向きを変える文字など（正規表現の文字クラスの中身）
        public string DisplayControlChars;
        // 場所の種類の名前
        public string ShapeKind;
        public string CommentKind;
        public string HeaderFooterKind;
        public string EmbedKind;
        // テキストのヒットの行を切る長さと、一致の位置から遡る長さ（文字）
        public int HitLineMaxChars;
        public int HitLineBeforeMatchChars;
    }

    // 照合の条件（search_query.ps1 の newSearchRegex・newFileFilter・newPlaceExclude が作った正規表現を、パターンとオプションで渡す）
    public sealed class MatchSpec
    {
        // 照合のしかたの名前（今は regex だけ。正規表現で表せない当たり方を、口を変えずに足せるようにするため）
        public string Method = "regex";
        // 行用の正規表現
        public string Pattern;
        public int Options;
        public long TimeoutTicks;
        // 全文用の正規表現（Multiline 付き）
        public string TextPattern;
        public int TextOptions;
        public long TextTimeoutTicks;
        // 照合のしかた（lines・filter・scan。判断層の getRegexScanMode が決める）
        public string ScanMode;
        // 元のファイル名の条件（null は条件なし）と、除く場所（null は除かない）
        public string IncludePattern;
        public int IncludeOptions;
        public string ExcludePattern;
        public int ExcludeOptions;
        public string ExcludePlacePattern;
        public int ExcludePlaceOptions;
    }

    // 照合の頼み（本文インデックスのファイル 1 つ分）
    public sealed class MatchRequest
    {
        // 口の版（NativeInfo.Contract と同じ値）
        public int Contract;
        // 本文インデックスのファイルの中身と、ヒットに入れる本文インデックスのファイルの名前
        public string Text;
        public string Root;
        public string RelPath;
        public string RelDir;
        public MatchSpec Spec;
        public ContentRules Rules;
        // 一致しなくても場所の一覧を読む（キャッシュに入れる前に、形が崩れていないかを確かめる。崩れていれば例外）
        public bool CheckFormat;
        // 件数の上限（負は上限なし）と、この作業で前のファイルまでに作ったヒットの数。HitsBefore + 作った数 が Max を超えたら止まる（Gate が無いとき）か、数えるだけにする
        public int Max = -1;
        public int HitsBefore;
        // 数えるだけの照合に切り替えているか・この作業で前のファイルまでに数えた件数（作ったヒットを含む）
        public bool Counting;
        public int Total;
        // 照合の合図（searchContentIndex が作る int[]。null は合図なし）。[0]=止める印・[1]=件数の上限・[2..]=作業ごとの件数の欄。Slot は自分の番号
        public int[] Gate;
        public int Slot;
        // 合図を見る間隔（ヒットの数）
        public int CheckEvery = 64;
        // 数えるだけの 1 行ずつの照合で、止める印を見るまでの行の数え（作業の中で続けて数える）
        public int LineTick;
        // 候補の行だけを本文インデックスの途中から読むときの道しるべ（GramQuery の答え。null は Text の全体を照合する）。
        // 渡すときは Text を渡さず、読むファイル（Path）と、索引に載っていた更新日時（UTC の Ticks）・大きさを渡す。
        // 開いたときの大きさか、読んだ後の更新日時と大きさが違う・BOM が UTF-16LE でない・1 行目が読める版の行でない・点が行の頭を指さないときは、
        // 読んだ分を捨てて RangeFailed を返す（呼ぶ側が全体を読んで照合し直す）
        public RecordRange Range;
        public string Path;
        public long Ticks;
        public long Size;
    }

    // 照合の答え
    public sealed class MatchResult
    {
        // 作ったヒット（見つかった順）
        public Hit[] Hits;
        // 全文に一致したか（一致しなければ場所の一覧も作らない）
        public bool Matched;
        // 照合を終えた後の、数えるだけの照合に切り替えているか・件数（Total は前のファイルまでの分を含む）
        public bool Counting;
        public int Total;
        public int LineTick;
        // 止める印を見て止めたか
        public bool Stopped;
        // Gate が無いときに、件数の上限を超えたので止めたか
        public bool LimitReached;
        // 1 行ずつの照合が時間切れになったか（それまでに作ったヒットと件数は返す）
        public bool TimedOut;
        // 読んだ場所の一覧（一致したか CheckFormat のとき。読まなかったときは null）。呼ぶ側がキャッシュに入れて使い回す
        public ContentPlace[] Places;
        // 候補の行だけを途中から読めなかった（MatchRequest.Range の条件）。ほかの項目は頼みの件数のまま
        public bool RangeFailed;
    }

    public static class Matcher
    {
        public static MatchResult Run(MatchRequest request)
        {
            if (request == null)
            {
                throw new ArgumentNullException("request");
            }
            if (request.Contract != NativeInfo.Contract)
            {
                throw new ArgumentException("口の版が違います（頼み " + request.Contract + "・DLL " + NativeInfo.Contract + "）。", "request");
            }
            bool ranged = request.Range != null;
            if ((ranged ? request.Path == null : request.Text == null) || request.Spec == null || request.Rules == null)
            {
                throw new ArgumentException("照合の頼みに、本文・照合の条件・規則のどれかがありません。", "request");
            }
            if (request.Spec.Method != "regex")
            {
                throw new ArgumentException("知らない照合のしかたです: " + request.Spec.Method, "request");
            }
            MatchRun run = new MatchRun(request);
            return ranged ? run.RunRange() : run.Run();
        }
    }

    // 照合 1 回分の状態（呼び出しごとに作る。静的な状態は持たない）。候補の行だけを途中から読む照合は MatchRange.cs
    internal sealed partial class MatchRun
    {
        // MatchLine の答え: 続ける・上限を超えたのですぐ返す・止める印で止める
        const int LineNext = 0;
        const int LineLimit = 1;
        const int LineHalt = 2;

        readonly MatchRequest request;
        readonly string text;
        readonly ContentRules rules;
        readonly ContentNames names;
        readonly Regex regex;
        readonly Regex textRegex;
        readonly Regex include;
        readonly Regex exclude;
        readonly Regex excludePlace;
        readonly string scanMode;
        readonly bool gated;
        readonly int[] gate;
        readonly int slotIndex;
        readonly List<Hit> hits = new List<Hit>();
        Regex countRegex;
        bool counting;
        int total;
        int sinceCheck;
        int lineTick;
        bool halt;
        bool limitReached;

        public MatchRun(MatchRequest request)
        {
            this.request = request;
            text = request.Text;
            rules = request.Rules;
            names = new ContentNames(rules);
            MatchSpec spec = request.Spec;
            regex = new Regex(spec.Pattern, (RegexOptions)spec.Options, TimeSpan.FromTicks(spec.TimeoutTicks));
            textRegex = new Regex(spec.TextPattern, (RegexOptions)spec.TextOptions, TimeSpan.FromTicks(spec.TextTimeoutTicks));
            include = spec.IncludePattern == null ? null : new Regex(spec.IncludePattern, (RegexOptions)spec.IncludeOptions);
            exclude = spec.ExcludePattern == null ? null : new Regex(spec.ExcludePattern, (RegexOptions)spec.ExcludeOptions);
            excludePlace = spec.ExcludePlacePattern == null ? null : new Regex(spec.ExcludePlacePattern, (RegexOptions)spec.ExcludePlaceOptions);
            scanMode = spec.ScanMode ?? "scan";
            gate = request.Gate;
            gated = gate != null;
            slotIndex = 2 + request.Slot;
            counting = request.Counting;
            total = request.Total;
            lineTick = request.LineTick;
        }

        public MatchResult Run()
        {
            MatchResult result = new MatchResult();
            // 一致しなければ、場所の一覧も作らずに返す。全文への照合が時間切れなら、このファイルは 1 行ずつ照合する
            string mode = scanMode;
            bool matched = true;
            if (mode != "scan")
            {
                try
                {
                    matched = textRegex.IsMatch(text);
                }
                catch (RegexMatchTimeoutException)
                {
                    mode = "scan";
                }
            }
            List<ContentPlace> places = null;
            if (matched || request.CheckFormat)
            {
                places = ContentPlaces.Read(text, names);
            }
            result.Matched = matched;
            result.Places = places == null ? null : places.ToArray();
            if (matched)
            {
                bool timedOut = false;
                if (mode == "lines")
                {
                    int fileTotal = total;
                    bool fileCounting = counting;
                    try
                    {
                        MatchLines(places);
                        mode = "";
                    }
                    catch (RegexMatchTimeoutException)
                    {
                        // 全文への照合が時間切れなら、1 行ずつ照合し直す（このファイルで足した行・数えた件数は元に戻す）
                        hits.Clear();
                        total = fileTotal;
                        counting = fileCounting;
                    }
                }
                if (mode != "")
                {
                    try
                    {
                        MatchScan(places);
                    }
                    catch (RegexMatchTimeoutException)
                    {
                        // 1 行ずつの照合の時間切れは、それまでに作った行を付けて返す（呼ぶ側が、合図の有無で中止か総数だけの時間切れかを決める）
                        timedOut = true;
                    }
                }
                result.TimedOut = timedOut;
            }
            result.Hits = hits.ToArray();
            result.Counting = counting;
            result.Total = total;
            result.LineTick = lineTick;
            result.Stopped = halt;
            result.LimitReached = limitReached;
            return result;
        }

        bool IsSkipped(ContentPlace place)
        {
            return (include != null && !include.IsMatch(place.Book)) || (exclude != null && exclude.IsMatch(place.Book)) ||
                (excludePlace != null && excludePlace.IsMatch(place.Location));
        }

        // セル番地 + 区切りのタブ + 文字 の行で、区切りのタブ（最初のタブ）より後から始まる一致があるか（testCellPrefixedHit）
        bool IsCellPrefixedHit(string line)
        {
            int tab = line.IndexOf('\t');
            return tab >= 0 && regex.IsMatch(line, tab + 1);
        }

        // 長い行を、一致の位置を中心に切る（truncateHitLine）
        string TruncateHitLine(string line, int matchIndex)
        {
            int max = rules.HitLineMaxChars;
            if (line.Length <= max)
            {
                return line;
            }
            int start = matchIndex < 0 ? 0 : Math.Max(0, matchIndex - rules.HitLineBeforeMatchChars);
            int end = Math.Min(line.Length, start + max);
            string cut = line.Substring(start, end - start);
            if (start > 0)
            {
                cut = "…" + cut;
            }
            if (end < line.Length)
            {
                cut = cut + "…";
            }
            return cut;
        }

        // ヒットを 1 件足す。Gate が無く上限を超えたら true（呼ぶ側はすぐに返す）
        bool AddHit(ContentPlace place, int number, string line)
        {
            Hit hit = new Hit();
            hit.Root = request.Root;
            hit.RelPath = request.RelPath;
            hit.RelDir = request.RelDir;
            hit.FileName = place.Book;
            hit.Book = place.Book;
            hit.Location = place.Location;
            hit.LineNumber = number;
            hit.Line = line;
            hits.Add(hit);
            total++;
            if (request.Max >= 0 && request.HitsBefore + hits.Count > request.Max)
            {
                if (!gated)
                {
                    limitReached = true;
                    return true;
                }
                counting = true;
            }
            return false;
        }

        // 自分より前の作業の欄の和 + 自分の件数が上限を超えたか
        bool IsOverLimit()
        {
            int prior = 0;
            for (int g = 2; g < slotIndex; g++)
            {
                prior += Volatile.Read(ref gate[g]);
            }
            return prior + total > Volatile.Read(ref gate[1]);
        }

        // ヒット（か数えた 1 件）ごとに、間隔ごとに合図を見る。止めるなら true
        bool CheckGate()
        {
            if (!gated)
            {
                return false;
            }
            sinceCheck++;
            if (sinceCheck >= request.CheckEvery)
            {
                sinceCheck = 0;
                if (Volatile.Read(ref gate[0]) != 0)
                {
                    halt = true;
                }
                else if (!counting && IsOverLimit())
                {
                    counting = true;
                }
            }
            return halt;
        }

        // 数えるだけの照合で、行を 1 件ずつ見ずに .NET の中で数えてよいか（testContentIndexCountable）
        bool IsCountable(List<ContentPlace> places)
        {
            if (include != null || exclude != null || excludePlace != null || places.Count == 0)
            {
                return false;
            }
            foreach (ContentPlace place in places)
            {
                if (place.CellPrefixed)
                {
                    return false;
                }
            }
            // 場所の外（最初の場所より前・場所の間・最後の場所より後ろ）に、メタ情報でない行（開いてよい名前でない元のファイルの中など。数えない行）があれば、1 件ずつ数える
            int from = 0;
            for (int i = 0; i <= places.Count; i++)
            {
                // 場所の名前の行が改行なしで末尾にあると、Start は文字列の長さより 1 大きい（抑えないと IndexOf が範囲外で投げる）
                int to = i < places.Count ? Math.Min(places[i].Start, text.Length) : text.Length;
                if (!IsMetaOnly(from, to))
                {
                    return false;
                }
                if (i < places.Count)
                {
                    from = places[i].End;
                }
            }
            return true;
        }

        // from から to の前までの行が、すべてメタ情報の行か（IsCountable の場所の外の確かめ）
        bool IsMetaOnly(int from, int to)
        {
            char mark = names.Mark;
            int pos = from;
            while (pos < to)
            {
                if (text[pos] != mark)
                {
                    return false;
                }
                pos = text.IndexOf('\n', pos, to - pos) + 1;
                if (pos <= 0)
                {
                    break;
                }
            }
            return true;
        }

        // startAt（行の先頭）から後ろで、全文用の正規表現に一致する行の数（countContentIndexLineHits）
        int CountLineHits(int startAt)
        {
            int length = text.Length;
            if (startAt >= length)
            {
                return 0;
            }
            if (countRegex == null)
            {
                // 一致のあと、その行の残りと改行までを食べるので、同じ行の 2 つ目の一致は数えない（newContentIndexCountRegex）
                countRegex = new Regex("(?:" + textRegex.ToString() + @")[^\n]*\n?", textRegex.Options, textRegex.MatchTimeout);
            }
            char mark = names.Mark;
            int count = countRegex.Matches(text, startAt).Count;
            // 文字列の終わりの位置での空の一致は数えない
            if (countRegex.Match(text, length).Success)
            {
                count--;
            }
            // メタ情報の行の中の一致は捨てる
            int pos = text.IndexOf(mark, startAt);
            while (pos >= 0)
            {
                int lineEnd = text.IndexOf('\n', pos);
                if (lineEnd < 0)
                {
                    lineEnd = length;
                }
                if ((pos == 0 || text[pos - 1] == '\n') && textRegex.Match(text, pos, lineEnd - pos).Success)
                {
                    count--;
                }
                if (lineEnd >= length)
                {
                    break;
                }
                pos = text.IndexOf(mark, lineEnd + 1);
            }
            return count;
        }

        // lines の照合（全文への照合の位置から行を求める）
        void MatchLines(List<ContentPlace> places)
        {
            int length = text.Length;
            char mark = names.Mark;
            int p = 0;          // 今の場所（places の番号）
            int number = 0;     // 今の場所で、pos までに数えた行の数
            int pos = -1;       // 行を数え終えた位置（-1 は場所が変わったので数え直し）
            int lastP = -1;     // 直前に判定した場所の番号
            bool isTextBook = false;
            if (counting && IsCountable(places))
            {
                total += CountLineHits(0);
                return;
            }
            int countable = -1;  // 数えるだけのときに .NET の中で数えてよいか（-1 はまだ決めていない）
            Match m = textRegex.Match(text);
            while (m.Success)
            {
                int index = m.Index;
                if (index >= length)
                {
                    break;
                }
                int lineStart = index == 0 ? 0 : text.LastIndexOf('\n', index - 1) + 1;
                int lineEnd = text.IndexOf('\n', index);
                if (lineEnd < 0)
                {
                    lineEnd = length;
                }
                if (lineStart < length && text[lineStart] == mark)
                {
                    // メタ情報の行（ファイル名・場所の名前）の中の一致は捨てる
                    if (lineEnd >= length)
                    {
                        break;
                    }
                    m = textRegex.Match(text, lineEnd + 1);
                    continue;
                }
                while (p < places.Count && places[p].End <= lineStart)
                {
                    p++;
                    pos = -1;
                }
                if (p >= places.Count)
                {
                    break;
                }
                ContentPlace place = places[p];
                if (p != lastP)
                {
                    isTextBook = names.Kind(place.Book) == "テキスト";
                    lastP = p;
                }
                // 場所の一覧に無い行（場所より前。開いてよい名前でない元のファイルの中など）は、場所の先頭から照合し直す。除く場所は、場所の終わりから
                int skipTo = lineStart < place.Start ? place.Start : IsSkipped(place) ? place.End : -1;
                if (skipTo >= 0)
                {
                    if (skipTo >= length)
                    {
                        break;
                    }
                    m = textRegex.Match(text, skipTo);
                    continue;
                }
                // 行番号と行の文字列は、行を作るときだけ作る（数えるだけなら、セル番地の判定に要るときの行だけ）
                bool needLine = !counting;
                string line = null;
                if (needLine)
                {
                    if (pos < 0)
                    {
                        pos = place.Start;
                        number = place.FirstLine;
                    }
                    while (pos < lineStart)
                    {
                        int n = text.IndexOf('\n', pos, lineStart - pos);
                        if (n < 0)
                        {
                            break;
                        }
                        number++;
                        pos = n + 1;
                    }
                    pos = lineStart;
                }
                if (needLine || place.CellPrefixed)
                {
                    line = text.Substring(lineStart, lineEnd - lineStart);
                }
                if (place.CellPrefixed && !IsCellPrefixedHit(line))
                {
                    // セル番地だけに一致した行はヒットにしない
                    if (lineEnd >= length)
                    {
                        break;
                    }
                    m = textRegex.Match(text, lineEnd + 1);
                    continue;
                }
                if (counting)
                {
                    total++;
                }
                else
                {
                    if (isTextBook)
                    {
                        line = TruncateHitLine(line, index - lineStart);
                    }
                    if (AddHit(place, number, line))
                    {
                        return;
                    }
                }
                if (CheckGate())
                {
                    break;
                }
                if (lineEnd >= length)
                {
                    break;
                }
                // 数えるだけに切り替わったら、このファイルの残りは .NET の中で数える
                if (counting)
                {
                    if (countable < 0)
                    {
                        countable = IsCountable(places) ? 1 : 0;
                    }
                    if (countable == 1)
                    {
                        total += CountLineHits(lineEnd + 1);
                        break;
                    }
                }
                m = textRegex.Match(text, lineEnd + 1);
            }
        }

        // filter・scan（と lines の時間切れ）: 場所ごとに 1 行ずつ照合する
        void MatchScan(List<ContentPlace> places)
        {
            foreach (ContentPlace place in places)
            {
                if (IsSkipped(place))
                {
                    continue;
                }
                bool isTextBook = names.Kind(place.Book) == "テキスト";
                int number = place.FirstLine - 1;
                int pos = place.Start;
                while (pos < place.End)
                {
                    int n = text.IndexOf('\n', pos, place.End - pos);
                    if (n < 0)
                    {
                        n = place.End;
                    }
                    number++;
                    string line = text.Substring(pos, n - pos);
                    pos = n + 1;
                    int step = MatchLine(place, number, line, isTextBook);
                    if (step == LineLimit)
                    {
                        return;
                    }
                    if (step == LineHalt)
                    {
                        break;
                    }
                }
                if (halt)
                {
                    break;
                }
            }
        }

        // 場所 place の number 行目 line を 1 行だけ照合する（1 行ずつの照合と、候補の行だけを途中から読む照合が使う）
        int MatchLine(ContentPlace place, int number, string line, bool isTextBook)
        {
            if (counting)
            {
                // 数えるだけの間は、1,024 行ごとにも止める印を見る
                lineTick++;
                if (lineTick >= 1024)
                {
                    lineTick = 0;
                    if (gated && Volatile.Read(ref gate[0]) != 0)
                    {
                        halt = true;
                        return LineHalt;
                    }
                }
            }
            Match lineMatch = regex.Match(line);
            if (!lineMatch.Success || (place.CellPrefixed && !IsCellPrefixedHit(line)))
            {
                return LineNext;
            }
            if (counting)
            {
                total++;
            }
            else
            {
                if (isTextBook)
                {
                    line = TruncateHitLine(line, lineMatch.Index);
                }
                if (AddHit(place, number, line))
                {
                    return LineLimit;
                }
            }
            return CheckGate() ? LineHalt : LineNext;
        }
    }
}
