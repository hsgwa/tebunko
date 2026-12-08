// 検索結果の出力（CSV・TSV・.xlsx）の、ヒット 1 件ごとの行の組み立てと書き込み（T6）。
//
// PowerShell の道（scripts\tebunko\search\search_export.ps1 の writeSearchExportShown・writeSearchExportHitList が 1 件ごとに通る、
// search_run.ps1 の toResultCsvLine・toResultCells・getResultCellsPlaceInfo、index_name.ps1 の describePlace・splitObjectPlace、
// shared\core\text.ps1 の splitTsvCells、shared\office\xlsx_writer.ps1 の writeXlsxRowXml・limitXlsxCellText・escapeXlsxText、
// tebunko\search\content_index_search.ps1 の expandHitRuns）を写したもの。
// 書き手（CSV・TSV の本文と .xlsx のシートの StreamWriter）を開く・閉じる・見出しを書く・置き換えるのは PowerShell の側に残し、
// ここは、渡された書き手（ExportSink）に行を足すことと、その件数を進めることだけを行う。
// 中止の確かめと、書いた件数を要求に出すのは PowerShell の側が、Write を呼ぶ合間に行う（1 回の Write は、見た件数が CheckLines の倍数になる所までにする）。
// 2 つの道で書いたファイルが同じことは tests\tebunko\search\native_export.Tests.ps1 の表のテストで守る。
//
// ヒットは照合（Matcher）が作った Hit をそのまま受け取る。静的な変数に書かない。覚えた場所の表記は、呼ぶ側が持つ書き手（ExportSink。出力 1 回ごとに 1 つ）の中に置く。
// スレッドを作らない。
using System;
using System.Collections.Generic;
using System.Globalization;
using System.IO;
using System.Text;
using System.Text.RegularExpressions;

namespace Tebunko.Native
{
    // 開いた書き手と件数（呼ぶ側が出力 1 回ごとに 1 つ作って持つ。PowerShell の書き手の state と、Write の前後で件数をそろえる）
    public sealed class ExportSink
    {
        // CSV・TSV の本文の書き手と区切り（PowerShell の newSearchExportSink が開いたもの）
        public TextWriter Body;
        public string Delimiter;
        // .xlsx のシートの書き手・列の名前（A〜E）・見出しの列の数・行の上限（PowerShell の newXlsxWriter が開いたもの）
        public TextWriter Sheet;
        public string[] ColumnNames;
        public int HeaderCount;
        public int MaxRows;
        // 件数（PowerShell の state の Count・Columns・Seen と、.xlsx の書き手の RowCount・TruncatedCells・DroppedRows）
        public int Count;
        public int Columns;
        public int Seen;
        public int RowCount;
        public int TruncatedCells;
        public int DroppedRows;
        // 行の組み立てに使う正規表現と、覚えた場所の表記（初めての Write で作る）
        internal ExportRows Rows;
    }

    // 書く頼み（ヒットの配列の Start から、見た件数が CheckLines の倍数になる所まで）
    public sealed class ExportWriteRequest
    {
        // 口の版（NativeInfo.Contract と同じ値）
        public int Contract;
        // 形式（xlsx・csv・tsv）
        public string Format;
        // 本文インデックスの形と名前の規則の定数（元のファイルの種類を決めるのに使う。正本は PowerShell）
        public ContentRules Rules;
        // 場所を元の場所と種類に分ける正規表現（index_name.ps1 の objectPlacePattern。PowerShell の -match と同じく大文字小文字を区別しない）
        public string ObjectPlacePattern;
        // セル内改行の文字（shared\core\text.ps1 の cellNewLine）
        public string CellNewLine;
        // ファイル名検索のヒット（場所が空・行番号が 0。search_query.ps1 の testFileNameHit）の種別（search_query.ps1 の fileNameHitKind）
        public string FileNameKind;
        // 何件ごとに、書いた件数を要求に出すか（search_export.ps1 の searchExportCheckLines）
        public int CheckLines = 1000;
        // 書き手と、書くヒット・書き始める番号・絞り込み（元のファイル名の一部。空は絞らない）
        public ExportSink Sink;
        public Hit[] Hits;
        public int Start;
        public string FilterText;
    }

    // 書いた答え
    public sealed class ExportWriteResult
    {
        // 次に書く番号（Hits の数なら全部書いた）
        public int Next;
        // 見た件数が CheckLines の倍数になったときの、書いた件数（PowerShell の道が要求の Written に出す値）。-1 は、この Write の中でならなかった
        public int WrittenMark = -1;
    }

    // 表に出ている分の、場所ごとのまとまり（画面の Runs の 1 つ。expandHitRuns の runs の要素と同じ項目）
    public sealed class ExportRun
    {
        public string RelDir;
        public string Book;
        public string Location;
        public int[] LineNumbers;
        public string[] Lines;
    }

    // まとまりを 1 件ずつのヒットに広げる頼み（Order は見つかった順の 0 始まりの番号の並び。null は見つかった順）
    public sealed class ExportExpandRequest
    {
        public int Contract;
        public ExportRun[] Runs;
        public int[] Order;
    }

    public sealed class ExportExpandResult
    {
        public Hit[] Hits;
    }

    public static class ExportWriter
    {
        // 書き手に行を足す（stepSearchExport・絞り込み・addSearchExportHit と同じ順）
        public static ExportWriteResult Write(ExportWriteRequest request)
        {
            if (request == null)
            {
                throw new ArgumentNullException("request");
            }
            if (request.Contract != NativeInfo.Contract)
            {
                throw new ArgumentException("口の版が違います: " + request.Contract);
            }
            ExportSink sink = request.Sink;
            if (sink.Rows == null)
            {
                sink.Rows = new ExportRows(request);
            }
            return sink.Rows.Write(sink, request);
        }

        // まとまりの一覧を、Order の順に 1 件ずつのヒットにする（expandHitRuns）
        public static ExportExpandResult Expand(ExportExpandRequest request)
        {
            if (request == null)
            {
                throw new ArgumentNullException("request");
            }
            if (request.Contract != NativeInfo.Contract)
            {
                throw new ArgumentException("口の版が違います: " + request.Contract);
            }
            ExportRun[] runs = request.Runs;
            int[] order = request.Order;
            List<int> runOf = new List<int>();
            List<int> offsetOf = new List<int>();
            for (int r = 0; r < runs.Length; r++)
            {
                int lineCount = runs[r].Lines == null ? 0 : runs[r].Lines.Length;
                for (int i = 0; i < lineCount; i++)
                {
                    runOf.Add(r);
                    offsetOf.Add(i);
                }
            }
            int total = order == null ? runOf.Count : order.Length;
            Hit[] hits = new Hit[total];
            for (int k = 0; k < total; k++)
            {
                int number = order == null ? k : order[k];
                ExportRun run = runs[runOf[number]];
                int i = offsetOf[number];
                Hit hit = new Hit();
                hit.RelDir = run.RelDir;
                hit.Book = run.Book;
                hit.Location = run.Location;
                hit.LineNumber = run.LineNumbers[i];
                hit.Line = run.Lines[i];
                hits[k] = hit;
            }
            ExportExpandResult result = new ExportExpandResult();
            result.Hits = hits;
            return result;
        }
    }

    // 行の組み立て（書き手 1 つごとに 1 つ。正規表現と、覚えた場所の表記を持つ）
    internal sealed class ExportRows
    {
        // 場所の表記の入れ物（getResultCellsPlaceInfo の結果）
        sealed class PlaceInfo
        {
            public string Name;
            public string Place;
            public string Kind;
            public bool IsExcel;
            // CSV・TSV の行の頭（ファイル名・場所・種別を囲んで区切りでつないだもの。行番号の前の区切りまで）。初めて CSV・TSV に書くときに作る
            public string CsvPrefix;
        }

        readonly Regex tsvCellRegex = new Regex("\\t(?:\"(?<inner>(?:[^\"]|\"\")*)\"(?<rest>[^\\t]*)|(?<plain>[^\\t]*))");
        readonly Regex controlRegex = new Regex("[\\x00-\\x1F]");
        readonly Regex crLfRegex = new Regex("\\r\\n?");
        readonly Regex badXmlRegex = new Regex("[\\x00-\\x08\\x0B\\x0C\\x0E-\\x1F\\uFFFE\\uFFFF]|[\\uD800-\\uDBFF](?![\\uDC00-\\uDFFF])|(?<![\\uD800-\\uDBFF])[\\uDC00-\\uDFFF]");
        readonly Regex pageRegex = new Regex("^ページ(\\d+)$", RegexOptions.IgnoreCase);
        readonly Regex noteRegex = new Regex("^スライド(\\d+)_ノート$", RegexOptions.IgnoreCase);
        readonly Regex slideRegex = new Regex("^スライド(\\d+)(（非表示）)?$", RegexOptions.IgnoreCase);
        readonly Regex objectPlaceRegex;
        readonly char[] quoteChars = new char[] { '"', '\r', '\n' };
        readonly char[] oddChars;
        readonly HashSet<string> textExtensions = new HashSet<string>(StringComparer.InvariantCultureIgnoreCase);
        readonly HashSet<string> pdfExtensions = new HashSet<string>(StringComparer.InvariantCultureIgnoreCase);
        readonly Dictionary<string, PlaceInfo> places = new Dictionary<string, PlaceInfo>(StringComparer.Ordinal);
        readonly ContentNames names;
        readonly bool isXlsx;
        readonly string cellNewLine;
        readonly string fileNameKind;
        readonly int checkLines;
        readonly StringBuilder builder = new StringBuilder(1024);
        // 文字列の一部を書き手に渡すための写し場所（TextWriter には文字列の一部を書く口が無いため）
        char[] span = new char[1024];
        // 前の行の場所と、その表記（同じ場所の行が続くので、鍵をつながず辞書も引かない）
        string lastRelDir;
        string lastBook;
        string lastLocation;
        bool lastFileName;
        PlaceInfo lastInfo;
        // 今の Write の書き手
        ExportSink sink;

        const int XlsxMaxCellLength = 32767;
        const string XlsxCellJoin = " │ ";

        public ExportRows(ExportWriteRequest request)
        {
            isXlsx = request.Format == "xlsx";
            names = new ContentNames(request.Rules);
            foreach (string extension in request.Rules.TextExtensions)
            {
                textExtensions.Add(extension);
            }
            foreach (string extension in request.Rules.PdfExtensions)
            {
                pdfExtensions.Add(extension);
            }
            objectPlaceRegex = new Regex(request.ObjectPlacePattern, RegexOptions.IgnoreCase);
            cellNewLine = request.CellNewLine;
            fileNameKind = request.FileNameKind ?? "";
            oddChars = new char[] { cellNewLine[0], '\r' };
            checkLines = request.CheckLines;
        }

        public ExportWriteResult Write(ExportSink target, ExportWriteRequest request)
        {
            sink = target;
            ExportWriteResult result = new ExportWriteResult();
            Hit[] hits = request.Hits;
            int k = Math.Max(request.Start, 0);
            if (hits == null)
            {
                result.Next = k;
                return result;
            }
            string filter = request.FilterText ?? "";
            int end = Math.Min(hits.Length, k + checkLines - (sink.Seen % checkLines));
            for (; k < end; k++)
            {
                // 空の要素は、PowerShell の道と同じく、どの値も空（行番号 0）のヒットとして書く
                Hit hit = hits[k] ?? new Hit();
                sink.Seen++;
                if (sink.Seen % checkLines == 0)
                {
                    result.WrittenMark = sink.Count;
                }
                string book = hit.Book ?? "";
                if (filter.Length > 0 && book.IndexOf(filter, StringComparison.CurrentCultureIgnoreCase) < 0)
                {
                    continue;
                }
                AddRow(hit.RelDir ?? "", book, hit.Location ?? "", hit.LineNumber, hit.Line ?? "");
            }
            result.Next = k;
            return result;
        }

        // 1 件の行を書き手に足す（addSearchExportHit）
        void AddRow(string relDir, string book, string location, int lineNumber, string line)
        {
            if (isXlsx)
            {
                // addXlsxRow: 行の上限を超える分は書かずに数える
                if (sink.RowCount >= sink.MaxRows)
                {
                    sink.DroppedRows++;
                    return;
                }
                sink.RowCount++;
                WriteXlsxRow(ResultCells(relDir, book, location, lineNumber, line), sink.RowCount);
                sink.Count++;
                return;
            }
            int hitCells = WriteCsvRow(relDir, book, location, lineNumber, line);
            sink.Count++;
            if (hitCells > sink.Columns)
            {
                sink.Columns = hitCells;
            }
        }

        // ファイル名検索のヒットか（testFileNameHit。場所が空・行番号が 0）
        static bool IsFileNameHit(string location, int lineNumber)
        {
            return lineNumber == 0 && location.Length == 0;
        }

        // getResultCellsPlaceInfo（組ごとに 1 回だけ求める）。fileName はファイル名検索のヒット（場所は空・種別は FileNameKind）
        PlaceInfo GetPlaceInfo(string relDir, string book, string location, bool fileName)
        {
            if (lastInfo != null && fileName == lastFileName && string.Equals(location, lastLocation) && string.Equals(book, lastBook) && string.Equals(relDir, lastRelDir))
            {
                return lastInfo;
            }
            PlaceInfo info = LookUpPlaceInfo(relDir, book, location, fileName);
            lastRelDir = relDir;
            lastBook = book;
            lastLocation = location;
            lastFileName = fileName;
            lastInfo = info;
            return info;
        }

        PlaceInfo LookUpPlaceInfo(string relDir, string book, string location, bool fileName)
        {
            // ファイル名のヒットは、本文の組と分けるため末尾に NUL を足す（getResultCellsPlaceInfo と同じ）
            string key = relDir + "\0" + book + "\0" + location + (fileName ? "\0" : "");
            PlaceInfo info;
            if (places.TryGetValue(key, out info))
            {
                return info;
            }
            string cleanBook = controlRegex.Replace(book, " ");
            string name = cleanBook;
            if (relDir.Length > 0)
            {
                name = controlRegex.Replace(relDir, " ") + "\\" + name;
            }
            string place = "";
            string kind = fileNameKind;
            if (!fileName)
            {
                DescribePlace(cleanBook, location, out place, out kind);
            }
            info = new PlaceInfo();
            info.Name = name;
            info.Place = controlRegex.Replace(place, " ");
            info.Kind = kind;
            info.IsExcel = names.Kind(cleanBook) == "Excel";
            places[key] = info;
            return info;
        }

        // testTextExtension・testPdfExtension
        bool IsText(string book)
        {
            return textExtensions.Contains(Path.GetExtension(book).ToLowerInvariant());
        }

        bool IsPdf(string book)
        {
            return pdfExtensions.Contains(Path.GetExtension(book).ToLowerInvariant());
        }

        // describePlace（index_name.ps1）と splitObjectPlace
        void DescribePlace(string book, string location, out string place, out string kind)
        {
            if (IsText(book))
            {
                place = "";
                kind = "本文";
                return;
            }
            string baseName = location;
            string split = "";
            Match match = objectPlaceRegex.Match(location);
            if (match.Success)
            {
                baseName = match.Groups["base"].Value;
                Group numbered = match.Groups["numberedKind"];
                if (numbered.Success && numbered.Value.Length > 0)
                {
                    split = numbered.Value;
                    int number = int.Parse(match.Groups["number"].Value, CultureInfo.InvariantCulture);
                    if (number > 0)
                    {
                        split = split + " " + number.ToString(CultureInfo.InvariantCulture);
                    }
                }
                else
                {
                    split = match.Groups["kind"].Value;
                }
            }
            if (names.Kind(book) == "Excel")
            {
                place = "[シート]" + baseName;
                kind = split.Length > 0 ? split : "セル";
                return;
            }
            if (baseName.Length == 0)
            {
                place = "";
                kind = split.Length > 0 ? split : "本文";
                return;
            }
            Match page = pageRegex.Match(baseName);
            if (page.Success)
            {
                string number = ParseNumber(page.Groups[1].Value);
                place = IsPdf(book) ? number + " ページ" : number + " ページ（目安）";
                kind = split.Length > 0 ? split : "本文";
                return;
            }
            Match note = noteRegex.Match(baseName);
            if (note.Success)
            {
                place = "スライド " + ParseNumber(note.Groups[1].Value);
                kind = split.Length > 0 ? split : "ノート";
                return;
            }
            Match slide = slideRegex.Match(baseName);
            if (slide.Success)
            {
                place = "スライド " + ParseNumber(slide.Groups[1].Value) + slide.Groups[2].Value;
                kind = split.Length > 0 ? split : "本文";
                return;
            }
            if (ContentNames.Same(baseName, "ノートマスター"))
            {
                place = baseName;
                kind = split.Length > 0 ? split : "ノート";
                return;
            }
            place = baseName;
            kind = split.Length > 0 ? split : "本文";
        }

        // "$([int]$Matches[1])"（先頭の 0 を落とす）
        static string ParseNumber(string digits)
        {
            return int.Parse(digits, NumberStyles.Integer, CultureInfo.InvariantCulture).ToString(CultureInfo.InvariantCulture);
        }

        // splitTsvCells（shared\core\text.ps1）
        string[] SplitTsvCells(string line)
        {
            if (line.IndexOf('"') < 0)
            {
                return line.Split('\t');
            }
            MatchCollection found = tsvCellRegex.Matches("\t" + line);
            string[] cells = new string[found.Count];
            for (int i = 0; i < cells.Length; i++)
            {
                Match match = found[i];
                Group inner = match.Groups["inner"];
                if (inner.Success)
                {
                    string rest = match.Groups["rest"].Value;
                    int lf = rest.IndexOf('\n');
                    if (lf < 0)
                    {
                        cells[i] = inner.Value.Replace("\"\"", "\"") + rest;
                    }
                    else if (lf == rest.Length - 1)
                    {
                        cells[i] = inner.Value.Replace("\"\"", "\"") + rest.Substring(0, lf);
                    }
                    else
                    {
                        cells[i] = match.Value.Substring(1);
                    }
                }
                else
                {
                    cells[i] = match.Groups["plain"].Value;
                }
            }
            return cells;
        }

        // toResultCsvLine（search_run.ps1）の 1 行を、文字列にせずに書き手へ直に書く（改行まで）。ヒットの列の数を返す
        int WriteCsvRow(string relDir, string book, string location, int lineNumber, string line)
        {
            bool fileName = IsFileNameHit(location, lineNumber);
            PlaceInfo info = GetPlaceInfo(relDir, book, location, fileName);
            TextWriter writer = sink.Body;
            string delimiter = sink.Delimiter;
            if (info.CsvPrefix == null)
            {
                StringBuilder sb = builder;
                sb.Length = 0;
                AppendCsvCell(sb, info.Name, delimiter);
                sb.Append(delimiter);
                AppendCsvCell(sb, info.Place, delimiter);
                sb.Append(delimiter);
                AppendCsvCell(sb, info.Kind, delimiter);
                sb.Append(delimiter);
                info.CsvPrefix = sb.ToString();
            }
            writer.Write(info.CsvPrefix);
            // ファイル名検索のヒットは行番号を空にする
            if (!fileName)
            {
                WriteNumberCell(writer, lineNumber, delimiter);
            }
            int hitCellCount;
            if (info.IsExcel)
            {
                string[] hitCells = SplitTsvCells(line);
                bool odd = line.IndexOfAny(oddChars) >= 0;
                for (int i = 0; i < hitCells.Length; i++)
                {
                    string cell = hitCells[i];
                    if (odd)
                    {
                        cell = cell.Replace(cellNewLine, "\n").Replace("\r\n", "\n").Replace("\r", "\n");
                    }
                    writer.Write(delimiter);
                    WriteCsvCell(writer, cell, 0, cell.Length, delimiter);
                }
                hitCellCount = hitCells.Length;
            }
            else
            {
                if (line.IndexOf('\r') >= 0)
                {
                    line = line.Replace("\r\n", "\n").Replace("\r", "\n");
                }
                // line.Split('\t') の各セルを、切り出さずに書く
                hitCellCount = 0;
                int start = 0;
                while (true)
                {
                    int tab = line.IndexOf('\t', start);
                    int end = tab < 0 ? line.Length : tab;
                    writer.Write(delimiter);
                    WriteCsvCell(writer, line, start, end - start, delimiter);
                    hitCellCount++;
                    if (tab < 0)
                    {
                        break;
                    }
                    start = tab + 1;
                }
            }
            writer.WriteLine();
            return hitCellCount;
        }

        // 行番号のセル。区切りが数字と - を含まない 1 文字なら囲むことは無いので、文字列を作らずに書く
        void WriteNumberCell(TextWriter writer, int number, string delimiter)
        {
            if (number < 0 || delimiter.Length != 1 || (delimiter[0] >= '0' && delimiter[0] <= '9') || delimiter[0] == '-')
            {
                string text = number.ToString(CultureInfo.InvariantCulture);
                WriteCsvCell(writer, text, 0, text.Length, delimiter);
                return;
            }
            int length = 0;
            do
            {
                span[length++] = (char)('0' + number % 10);
                number /= 10;
            } while (number > 0);
            Array.Reverse(span, 0, length);
            writer.Write(span, 0, length);
        }

        // toCsvLine のセルの囲み（区切り文字・"・CR・LF を含むセルだけ " で囲み、中の " は "" にする）を、text の start から length 文字に行って書く
        void WriteCsvCell(TextWriter writer, string text, int start, int length, string delimiter)
        {
            // cell.Contains(delimiter) と同じく、序数で比べる（空の区切りは常に含む）
            if (text.IndexOfAny(quoteChars, start, length) < 0 && text.IndexOf(delimiter, start, length, StringComparison.Ordinal) < 0)
            {
                WriteSpan(writer, text, start, length);
                return;
            }
            writer.Write('"');
            int end = start + length;
            int from = start;
            while (from < end)
            {
                int quote = text.IndexOf('"', from, end - from);
                if (quote < 0)
                {
                    break;
                }
                WriteSpan(writer, text, from, quote + 1 - from);
                writer.Write('"');
                from = quote + 1;
            }
            WriteSpan(writer, text, from, end - from);
            writer.Write('"');
        }

        // text の start から length 文字を書く（全体なら文字列のまま、一部なら写し場所を通す）
        void WriteSpan(TextWriter writer, string text, int start, int length)
        {
            if (length <= 0)
            {
                return;
            }
            if (start == 0 && length == text.Length)
            {
                writer.Write(text);
                return;
            }
            if (span.Length < length)
            {
                span = new char[Math.Max(length, span.Length * 2)];
            }
            text.CopyTo(start, span, 0, length);
            writer.Write(span, 0, length);
        }

        // CSV・TSV の行の頭のセルの囲み（WriteCsvCell と同じ判定）
        void AppendCsvCell(StringBuilder sb, string cell, string delimiter)
        {
            if (cell.IndexOfAny(quoteChars) >= 0 || cell.Contains(delimiter))
            {
                sb.Append('"').Append(cell.Replace("\"", "\"\"")).Append('"');
            }
            else
            {
                sb.Append(cell);
            }
        }

        // toResultCells（search_run.ps1）の xlsx の 5 列
        string[] ResultCells(string relDir, string book, string location, int lineNumber, string line)
        {
            bool fileName = IsFileNameHit(location, lineNumber);
            PlaceInfo info = GetPlaceInfo(relDir, book, location, fileName);
            string[] hitCells;
            if (info.IsExcel)
            {
                hitCells = SplitTsvCells(line);
                for (int i = 0; i < hitCells.Length; i++)
                {
                    hitCells[i] = hitCells[i].Replace(cellNewLine, "\n").Replace("\r\n", "\n").Replace("\r", "\n");
                }
            }
            else
            {
                hitCells = line.Split('\t');
                for (int i = 0; i < hitCells.Length; i++)
                {
                    hitCells[i] = hitCells[i].Replace("\r\n", "\n").Replace("\r", "\n");
                }
            }
            string number = fileName ? "" : lineNumber.ToString(CultureInfo.InvariantCulture);
            return new string[] { info.Name, info.Place, info.Kind, number, string.Join(XlsxCellJoin, hitCells) };
        }

        // limitXlsxCellText（xlsx_writer.ps1）。XML に入れられない文字と CR が無ければ、正規表現を通さない（結果は同じ）
        string LimitCell(string text, out bool truncated)
        {
            truncated = false;
            if (string.IsNullOrEmpty(text))
            {
                return "";
            }
            for (int i = 0; i < text.Length; i++)
            {
                char c = text[i];
                if ((c < ' ' && c != '\t' && c != '\n') || c == (char)0xFFFE || c == (char)0xFFFF || char.IsSurrogate(c))
                {
                    text = crLfRegex.Replace(text, "\n");
                    text = badXmlRegex.Replace(text, " ");
                    break;
                }
            }
            if (text.Length <= XlsxMaxCellLength)
            {
                return text;
            }
            int cut = XlsxMaxCellLength - 1;
            if (char.IsHighSurrogate(text[cut - 1]))
            {
                cut--;
            }
            truncated = true;
            return text.Substring(0, cut) + (char)0x2026;
        }

        // writeXlsxRowXml（見出しでない行）を、文字列にせずにシートの書き手へ直に書く
        void WriteXlsxRow(string[] cells, int rowNumber)
        {
            TextWriter writer = sink.Sheet;
            string row = rowNumber.ToString(CultureInfo.InvariantCulture);
            writer.Write("<row r=\"");
            writer.Write(row);
            writer.Write("\">");
            for (int i = 0; i < sink.HeaderCount; i++)
            {
                bool truncated;
                string text = LimitCell(i < cells.Length ? cells[i] : "", out truncated);
                if (truncated)
                {
                    sink.TruncatedCells++;
                }
                writer.Write("<c r=\"");
                writer.Write(sink.ColumnNames[i]);
                writer.Write(row);
                writer.Write("\" t=\"inlineStr\"");
                if (text.IndexOf('\n') >= 0)
                {
                    writer.Write(" s=\"2\"");
                }
                writer.Write("><is><t xml:space=\"preserve\">");
                WriteEscaped(writer, text);
                writer.Write("</t></is></c>");
            }
            writer.Write("</row>");
        }

        // escapeXlsxText（& < > だけ）
        void WriteEscaped(TextWriter writer, string text)
        {
            int start = 0;
            for (int i = 0; i < text.Length; i++)
            {
                char c = text[i];
                string replacement = c == '&' ? "&amp;" : c == '<' ? "&lt;" : c == '>' ? "&gt;" : null;
                if (replacement == null)
                {
                    continue;
                }
                WriteSpan(writer, text, start, i - start);
                writer.Write(replacement);
                start = i + 1;
            }
            WriteSpan(writer, text, start, text.Length - start);
        }
    }
}
