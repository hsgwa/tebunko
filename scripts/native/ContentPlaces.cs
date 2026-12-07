// 本文インデックスのファイルの場所の一覧の読み（readContentIndexPlaces）と、元のファイルの名前の規則（照合が使う分だけ）。
//
// PowerShell の判断層の関数を写したもの。定数は ContentRules で受け取る（正本は PowerShell）。
// 写した関数: readContentIndexPlaces・addContentIndexPlace・convertContentIndexMetaToPlace・decodeContentIndexValue（content_index_format.ps1）、
// getContentIndexFileKind・testCellPrefixedPlace（同）、getOfficeFileKind（office_file_kind_view.ps1）、testSourceBookName（index_name.ps1）。
// 文字列の比べは PowerShell に合わせる: -eq・-contains は InvariantCulture の大文字小文字を区別しない比べ、
// [ordered]・hashtable のキーは CurrentCulture の大文字小文字を区別しない比べ（どちらも、ソフトハイフンなどの無視される文字を無視する）。
// 2 つの実装で結果が同じことは、tests\tebunko\search\native_match.Tests.ps1 の表のテストで守る。
// 場所の区切り（ReadSpans）は gram 索引の場所の表（GramBuilder.cs）が使う。readContentIndexPlaces と同じ区切りになることは
// tests\tebunko\index\gram_native.Tests.ps1 の表のテストで守る。
using System;
using System.Collections.Generic;
using System.Globalization;
using System.IO;
using System.Text;
using System.Text.RegularExpressions;

namespace Tebunko.Native
{
    // 場所 1 つ（readContentIndexPlaces の要素と同じ項目・同じ名前。照合の答えで返し、PowerShell がキャッシュに入れて、
    // PowerShell の道の照合と前後の行の読み（readContentIndexLines）が同じ項目の名前で読む）
    public sealed class ContentPlace
    {
        public string Book;
        public string Location;
        public bool CellPrefixed;
        public int FirstLine;
        public int Start;
        public int End;
    }

    // 元のファイルの名前の規則（呼び出しごとに作る。覚えた判定は、その呼び出しの中だけで使う）
    internal sealed class ContentNames
    {
        readonly ContentRules rules;
        // 拡張子の表の比べは、PowerShell の [ordered] のキー（officeFileKinds の Contains）と -contains（textExtensions など）に合わせ、
        // 文化を考えた大文字小文字を区別しない比べにする（序数の比べにすると、ソフトハイフンのような無視される文字を含む名前で結果が変わる）
        readonly Dictionary<string, string> officeKinds = new Dictionary<string, string>(StringComparer.CurrentCultureIgnoreCase);
        readonly HashSet<string> textExtensions = new HashSet<string>(StringComparer.InvariantCultureIgnoreCase);
        readonly HashSet<string> pdfExtensions = new HashSet<string>(StringComparer.InvariantCultureIgnoreCase);
        readonly HashSet<string> sourceExtensions = new HashSet<string>(StringComparer.InvariantCultureIgnoreCase);
        readonly Regex extensionRegex = new Regex(@"(\.[^.\\/]*)$", RegexOptions.IgnoreCase);
        readonly Regex badNameRegex;
        readonly Regex decodeRegex = new Regex("%(?:[01][0-9A-F]|25)");
        readonly Dictionary<string, string> kindCache = new Dictionary<string, string>(StringComparer.Ordinal);
        public readonly char Mark;

        public ContentNames(ContentRules rules)
        {
            this.rules = rules;
            Mark = rules.Mark[0];
            for (int i = 0; i < rules.OfficeExtensions.Length; i++)
            {
                officeKinds[rules.OfficeExtensions[i]] = rules.OfficeKinds[i];
                sourceExtensions.Add(rules.OfficeExtensions[i]);
            }
            foreach (string extension in rules.TextExtensions)
            {
                textExtensions.Add(extension);
                sourceExtensions.Add(extension);
            }
            foreach (string extension in rules.PdfExtensions)
            {
                pdfExtensions.Add(extension);
                sourceExtensions.Add(extension);
            }
            badNameRegex = new Regex(@"[\\/:*?""<>|\x00-\x1F" + rules.DisplayControlChars + "]");
        }

        public ContentRules Rules
        {
            get { return rules; }
        }

        // PowerShell の -eq（文字列。大文字小文字を区別しない）
        public static bool Same(string a, string b)
        {
            return string.Compare(a ?? "", b ?? "", CultureInfo.InvariantCulture, CompareOptions.IgnoreCase) == 0;
        }

        // PowerShell の -contains（文字列。大文字小文字を区別しない）
        public static bool Contains(string[] list, string value)
        {
            foreach (string item in list)
            {
                if (Same(item, value))
                {
                    return true;
                }
            }
            return false;
        }

        // 元のファイル名から種類（Excel・Word・PowerPoint・テキスト・PDF。分からなければ空）を返す（getContentIndexFileKind）
        public string Kind(string book)
        {
            string kind;
            if (kindCache.TryGetValue(book, out kind))
            {
                return kind;
            }
            kind = "";
            Match match = extensionRegex.Match(book);
            string office;
            if (match.Success && officeKinds.TryGetValue(match.Groups[1].Value.ToLowerInvariant(), out office))
            {
                kind = office;
            }
            else if (textExtensions.Contains(Path.GetExtension(book).ToLowerInvariant()))
            {
                kind = "テキスト";
            }
            else if (pdfExtensions.Contains(Path.GetExtension(book).ToLowerInvariant()))
            {
                kind = "PDF";
            }
            kindCache[book] = kind;
            return kind;
        }

        // インデックスの「ファイル名」が、開いてよい名前か（testSourceBookName）
        public bool IsSourceBookName(string book)
        {
            if (string.IsNullOrEmpty(book) || badNameRegex.IsMatch(book))
            {
                return false;
            }
            string name = book.TrimEnd('.', ' ');
            int dot = name.LastIndexOf('.');
            if (name.Length == 0 || dot < 0)
            {
                return false;
            }
            return sourceExtensions.Contains(name.Substring(dot).ToLowerInvariant());
        }

        // メタ情報の値の "%XX" を戻す（decodeContentIndexValue）
        public string Decode(string value)
        {
            if (value.IndexOf('%') < 0)
            {
                return value;
            }
            return decodeRegex.Replace(value, delegate (Match m) { return ((char)Convert.ToInt32(m.Value.Substring(1), 16)).ToString(); });
        }

        static string Get(Dictionary<string, string> meta, string key)
        {
            string value;
            return meta.TryGetValue(key, out value) ? value : null;
        }

        // 場所のメタ情報から、今の場所の名前を組み立てる（convertContentIndexMetaToPlace）
        public string MetaToPlace(Dictionary<string, string> meta)
        {
            string target = Get(meta, "対象") ?? "";
            string suffix = "";
            if (Same(target, rules.ShapeKind) || Same(target, rules.CommentKind) || Same(target, rules.HeaderFooterKind))
            {
                suffix = "[" + target + "]";
            }
            if (Same(target, rules.EmbedKind) && meta.ContainsKey("埋め込み"))
            {
                suffix = "[" + target + (Get(meta, "埋め込み") ?? "") + "]";
            }
            if (meta.ContainsKey("シート"))
            {
                return (Get(meta, "シート") ?? "") + suffix;
            }
            // 番号が数でないときは、その値の文字列のまま場所に使う
            int number;
            if (meta.ContainsKey("ページ"))
            {
                string pageText = Get(meta, "ページ") ?? "";
                string pageName = int.TryParse(pageText, out number) ? string.Format(CultureInfo.CurrentCulture, "ページ{0:D3}", number) : pageText;
                return pageName + suffix;
            }
            if (meta.ContainsKey("スライド"))
            {
                string slideText = Get(meta, "スライド") ?? "";
                string slideName = int.TryParse(slideText, out number) ? string.Format(CultureInfo.CurrentCulture, "スライド{0:D3}", number) : slideText;
                if (Same(target, "ノート"))
                {
                    return slideName + "_ノート";
                }
                string hidden = Get(meta, "非表示");
                if (hidden != null && Same(hidden, "はい"))
                {
                    slideName += "（非表示）";
                }
                return slideName + suffix;
            }
            if (Same(target, "本文"))
            {
                return Get(meta, "部分") ?? "";
            }
            return (Get(meta, "部分") ?? "") + suffix;
        }

        // 場所の行が「セル番地 + 区切りのタブ + 文字」の形か（testCellPrefixedPlace）
        public bool IsCellPrefixed(string book, string target)
        {
            return Kind(book) == "Excel" && (Same(target, rules.ShapeKind) || Same(target, rules.CommentKind));
        }
    }

    // 場所 1 つの区切り（readContentIndexPlaces が場所を開いた順に全部。開いてよい名前でない元のファイルの場所も含む。gram 索引の場所の表 PLAC の材料）
    internal sealed class ContentPlaceSpan
    {
        // 中身の先頭の位置と、中身の終わりの次の位置（ContentPlace の Start・End と同じ）
        public int Start;
        public int End;
        // その場所の元のファイル名の行と、メタ情報に入れた行（場所を開いた行と、その後ろに足した行）を、書かれた順に LF でつないだもの。
        // どの行も、頭の印と半角スペースを除いた「キー=値」で、値は %XX のまま。元のファイル名の行が前に無ければ「ファイル名=」
        public string Text;
    }

    internal static class ContentPlaces
    {
        const string BookKey = "ファイル名";
        const string VersionKey = "版";

        // 本文インデックスのファイルの文字列を読み、場所の一覧を先頭から順に返す（readContentIndexPlaces）。版が分からないときは例外
        public static List<ContentPlace> Read(string text, ContentNames names)
        {
            return Walk(text, names.Mark, names.Rules.PlaceKeys, names, null);
        }

        // Read と同じ進め方で場所を区切り、開いてよい名前かによらず全部の場所の区切りとメタ情報の行を返す（版の値は確かめない）。
        // versionElsewhere: 版の行が、全体の頭（記録 0）でない所にもあるか（あれば、版を記録 0 だけで確かめられない）
        public static List<ContentPlaceSpan> ReadSpans(string text, char mark, string[] placeKeys, out bool versionElsewhere)
        {
            List<ContentPlaceSpan> spans = new List<ContentPlaceSpan>();
            bool[] elsewhere = new bool[1];
            Walk(text, mark, placeKeys, null, spans, elsewhere);
            versionElsewhere = elsewhere[0];
            return spans;
        }

        // 記録 0 の行（本文インデックスの 1 行目。LF を含まない）が、読める版の行か（Read が版を確かめるのと同じ読み方）。
        // 版の行が記録 0 にしか無い文書（ReadSpans の versionElsewhere が偽）では、Read が版で例外にするかを、この行だけで決められる
        public static bool IsReadableVersionLine(string line, ContentNames names)
        {
            // Read は記録 0 の中の最初の RS だけを、その行の頭として読む（同じ行の 2 つ目の RS は、その行の中身になる）
            int at = line.IndexOf(names.Mark);
            if (at < 0)
            {
                return false;
            }
            string body = line.Substring(Math.Min(at + 2, line.Length));
            int eq = body.IndexOf("=", StringComparison.CurrentCulture);
            return eq > 0 && ContentNames.Same(body.Substring(0, eq), VersionKey) &&
                ContentNames.Contains(names.Rules.Versions, names.Decode(body.Substring(eq + 1)));
        }

        // 場所の表（PLAC）の場所の文字（ReadSpans の ContentPlaceSpan.Text と同じ形）から、Read が作るのと同じ場所を作る（Start・End は 0）。
        // 開いてよい名前でない元のファイルの場所は null（Read も一覧に入れない）
        public static ContentPlace FromSpanText(string spanText, ContentNames names)
        {
            string[] lines = spanText.Split('\n');
            string first = lines[0];
            int bookEq = first.IndexOf("=", StringComparison.CurrentCulture);
            ContentPlace place = new ContentPlace { Book = names.Decode(bookEq < 0 ? "" : first.Substring(bookEq + 1)), Location = "", CellPrefixed = false, FirstLine = 1 };
            Dictionary<string, string> meta = new Dictionary<string, string>(StringComparer.CurrentCultureIgnoreCase);
            for (int i = 1; i < lines.Length; i++)
            {
                int eq = lines[i].IndexOf("=", StringComparison.CurrentCulture);
                if (eq > 0)
                {
                    meta[lines[i].Substring(0, eq)] = names.Decode(lines[i].Substring(eq + 1));
                }
            }
            List<ContentPlace> places = new List<ContentPlace>(1);
            Add(places, place, meta, 0, names);
            return places.Count == 0 ? null : places[0];
        }

        // 場所の進め方（readContentIndexPlaces）。names があれば場所の一覧を作って返し（版も確かめる）、spans があれば全部の場所の区切りを足す。
        // elsewhere があれば、版の行が記録 0（最初の LF より前）でない所にあったかを [0] に入れる
        static List<ContentPlace> Walk(string text, char mark, string[] placeKeys, ContentNames names, List<ContentPlaceSpan> spans, bool[] elsewhere = null)
        {
            List<ContentPlace> places = names == null ? null : new List<ContentPlace>();
            string book = "";
            string bookLine = BookKey + "=";
            ContentPlace current = null;
            Dictionary<string, string> meta = null;
            StringBuilder lines = null;
            bool versionSeen = false;
            int pos = text.IndexOf(mark);
            while (pos >= 0)
            {
                int lineEnd = text.IndexOf('\n', pos);
                if (lineEnd < 0)
                {
                    lineEnd = text.Length;
                }
                string line = text.Substring(pos + 2, Math.Max(0, lineEnd - pos - 2));
                int eq = line.IndexOf("=", StringComparison.CurrentCulture);
                if (eq > 0)
                {
                    string key = line.Substring(0, eq);
                    string raw = line.Substring(eq + 1);
                    if (ContentNames.Same(key, VersionKey))
                    {
                        if (names != null && !ContentNames.Contains(names.Rules.Versions, names.Decode(raw)))
                        {
                            throw new InvalidDataException("古い形式です。");
                        }
                        versionSeen = true;
                        if (elsewhere != null && pos > 0 && text.LastIndexOf('\n', pos - 1) >= 0)
                        {
                            elsewhere[0] = true;
                        }
                    }
                    else if (ContentNames.Same(key, BookKey) || ContentNames.Contains(placeKeys, key))
                    {
                        if (current != null)
                        {
                            Close(places, current, meta, pos, names, spans, lines);
                            current = null;
                        }
                        if (ContentNames.Same(key, BookKey))
                        {
                            book = names == null ? raw : names.Decode(raw);
                            bookLine = line;
                        }
                        else
                        {
                            if (names != null)
                            {
                                meta = new Dictionary<string, string>(StringComparer.CurrentCultureIgnoreCase);
                                meta[key] = names.Decode(raw);
                            }
                            if (spans != null)
                            {
                                lines = new StringBuilder(bookLine).Append('\n').Append(line);
                            }
                            current = new ContentPlace { Book = book, Location = "", CellPrefixed = false, FirstLine = 1, Start = lineEnd + 1, End = lineEnd + 1 };
                        }
                    }
                    else if (current != null)
                    {
                        if (names != null)
                        {
                            meta[key] = names.Decode(raw);
                        }
                        if (spans != null)
                        {
                            lines.Append('\n').Append(line);
                        }
                        current.Start = lineEnd + 1;
                    }
                }
                pos = lineEnd < text.Length ? text.IndexOf(mark, lineEnd + 1) : -1;
            }
            if (current != null)
            {
                Close(places, current, meta, text.Length, names, spans, lines);
            }
            if (names != null && !versionSeen && text.Length > 0)
            {
                throw new InvalidDataException("古い形式です。");
            }
            return places;
        }

        // 場所 1 つを閉じる。区切りは全部の場所を足し、場所の一覧は開いてよい名前の場所だけを足す（Add）
        static void Close(List<ContentPlace> places, ContentPlace current, Dictionary<string, string> meta, int end, ContentNames names,
            List<ContentPlaceSpan> spans, StringBuilder lines)
        {
            if (spans != null)
            {
                spans.Add(new ContentPlaceSpan { Start = current.Start, End = end, Text = lines.ToString() });
            }
            if (names != null)
            {
                Add(places, current, meta, end, names);
            }
        }

        // 場所 1 つを閉じる（addContentIndexPlace）。開いてよい名前でない場所は、検索にもプレビューにも出さない
        static void Add(List<ContentPlace> places, ContentPlace current, Dictionary<string, string> meta, int end, ContentNames names)
        {
            current.End = end;
            if (!names.IsSourceBookName(current.Book))
            {
                return;
            }
            current.Location = names.MetaToPlace(meta);
            string target;
            meta.TryGetValue("対象", out target);
            current.CellPrefixed = names.IsCellPrefixed(current.Book, target ?? "");
            // 開始行は正の整数だけを受け付ける（それ以外は 1）
            string firstText;
            int firstLine;
            if (meta.TryGetValue("開始行", out firstText) && int.TryParse(firstText, out firstLine) && firstLine > 0)
            {
                current.FirstLine = firstLine;
            }
            places.Add(current);
        }
    }
}
