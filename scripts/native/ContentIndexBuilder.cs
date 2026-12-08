// 本文の組み立て（置き場のフォルダ 1 つ → 本文インデックスのファイルの中身）。
//
// PowerShell の convertFolderToContentIndex（scripts\tebunko\index\content_index_store.ps1）と、そこから呼ぶ判断層
// （scripts\tebunko\index\content_index_format.ps1・index_name.ps1）と同じ中身を作る。読むのは、置き場のフォルダの
// <元のファイル名>\<場所>.tsv と、前の本文インデックスのファイルだけ。ファイルは書かない・消さない（書く・消すのは PowerShell）。
// 形式の定数（区切りの印・版・ファイル名のパターン・元のファイルのフォルダのパターン・場所の種類と英語の名前・拡張子と種類・大きさの上限）は
// 持たず、頼み（ContentIndexRequest）で受け取る。2 つの実装（ここと PowerShell）にあるのは、計算の規則: メタ情報のキー（ファイル名・種類・
// シート・ページ・スライド・部分・対象・非表示・埋め込み）と「本文」「ノート」「はい」の値、決まった場所の固定名（page_・slide_ など）、
// 値と場所の名前の符号化（%XX）、本文の改行と区切りの文字のそろえ方、並べ方。同じ結果は表のテスト（content_index_native.Tests.ps1）で守る。
//
// 次のときは組み立てずに Done = false を返し、呼ぶ側が PowerShell の道でやり直す（例外の文言・取り込み直しは PowerShell が作る）:
//   ・新しく入れる元のファイルが 1 つで検索の上限を超える・TSV の合計が上限の半分を超える（塊に分けるかもしれない・入れずに取り込み直しにする）
//   ・前の本文インデックスのファイルが検索の上限を超える・版が違う・形が崩れている・同じ番号が 2 つある
//   ・場所の番号が整数にできない・本文インデックスのファイルの番号が整数の上限に届いている
//   ・並べ替えの鍵が、序数の比べでも同じになる（並べ方の安定さに頼らないと順が決まらない）
// 名前の比べ・名前を鍵にする表は、大文字と小文字だけを区別しない序数の比べ（testSameName・newNameTable と同じ）。
// 並べ方は sortByCultureThenOrdinal と同じ（現在のカルチャ・大文字と小文字を区別しない比べで並べ、それで同じになる鍵は序数の比べで並べる）。
using System;
using System.Collections.Generic;
using System.Globalization;
using System.IO;
using System.Text;
using System.Text.RegularExpressions;

namespace Tebunko.Native
{
    // 本文の組み立ての頼み
    public sealed class ContentIndexRequest
    {
        // 口の版（NativeInfo.Contract と同じ値）
        public int Contract;
        // 置き場のフォルダ（直下の <元のファイル名>\<場所>.tsv を読む。長いパスの形のまま渡す）
        public string Folder;
        // 前の本文インデックスのファイルがあるフォルダ（長いパスの形のまま渡す）
        public string DestFolder;
        // 外す元のファイル名（元のファイルが無くなった）
        public string[] RemoveBooks;
        // この大きさ（UTF-16 のバイト数）以上の本文インデックスのファイルには、もう足さない（contentIndexFileMaxBytes）
        public long PartMaxBytes;
        // 読む本文インデックスのファイル 1 つの大きさの上限（contentIndexSearchMaxBytes）
        public long SearchMaxBytes;
        // メタ情報の行の頭の印（contentIndexMark）・版（contentIndexVersion）・分けた塊のファイルの版（contentIndexSplitVersion）
        public string Mark;
        public int Version;
        public int SplitVersion;
        // 本文インデックスのファイルの名前の頭（contentIndexFileNamePrefix）・列挙のワイルドカード（contentIndexFilePattern）・名前の正規表現（contentIndexFileNamePattern）
        public string FileNamePrefix;
        public string FilePattern;
        public string FileNamePattern;
        // 元のファイルごとのフォルダの名前の正規表現（indexBookDirPattern。大文字と小文字を区別しない）
        public string BookDirPattern;
        // 場所の種類を分ける正規表現（objectPlacePattern）と、埋め込みの番号の正規表現（objectPlaceNumberPattern）
        public string ObjectPlacePattern;
        public string ObjectPlaceNumberPattern;
        // 場所の種類（図形・コメント・ヘッダー・フッター・埋め込み）と、TSV のファイル名に付ける英語の名前（placeKindFileNames。同じ並び）
        public string[] PlaceKinds;
        public string[] PlaceKindFileNames;
        public string PlaceKindShape;
        public string PlaceKindComment;
        public string PlaceKindHeaderFooter;
        public string PlaceKindEmbed;
        // 拡張子（小文字・先頭の . 付き）と、本文インデックスの種類（Excel・Word・PowerPoint・テキスト・PDF。同じ並び）
        public string[] KindExtensions;
        public string[] KindNames;
        // メモリで渡す元のファイルの本文（置き場の TSV の代わり。無ければ null か空）。MemoryBookNames は元のファイル名、
        // MemoryPlaceBooks・MemoryPlaces・MemoryTexts は同じ並びで、場所ごとの元のファイルの番号（MemoryBookNames の添字）・場所・TSV のファイルの中身（BOM を除く）。
        // 同じ名前の置き場のフォルダ（大文字と小文字を区別しない）があれば、メモリの本文を使い、フォルダは消す対象（BookDirs）にだけ入れる
        public string[] MemoryBookNames;
        public int[] MemoryPlaceBooks;
        public string[] MemoryPlaces;
        public string[] MemoryTexts;
    }

    // 本文インデックスのファイル 1 つ分（計画の並びの順）
    public sealed class ContentIndexPart
    {
        // ファイルの名前（content_index.<拡張子>.<番号>.tsv）
        public string Name;
        // 元のファイルが無くなった（ファイルを消す）
        public bool Empty;
        // 書き直しが要る
        public bool Changed;
        // ファイルの中身（Empty のときは null。Changed でなければ前の中身）
        public string Text;
    }

    // 本文の組み立ての答え
    public sealed class ContentIndexResult
    {
        // 組み立てたか（false なら PowerShell の道でやり直す。理由は Reason）
        public bool Done;
        public string Reason;
        public ContentIndexPart[] Parts;
        // 入れ終えたら消す、元のファイルごとのフォルダ（読んだ順）
        public string[] BookDirs;
        // 本文インデックスに入った元のファイルの数・読んだ TSV の数
        public int Books;
        public int Tsv;
    }

    public static class ContentIndexBuilder
    {
        public static ContentIndexResult Build(ContentIndexRequest request)
        {
            if (request == null)
            {
                throw new ArgumentNullException("request");
            }
            if (request.Contract != NativeInfo.Contract)
            {
                throw new ArgumentException("口の版が違います（頼み " + request.Contract + "・DLL " + NativeInfo.Contract + "）。", "request");
            }
            try
            {
                return new ContentIndexWork(request).Run();
            }
            catch (ContentIndexFallback ex)
            {
                return new ContentIndexResult { Done = false, Reason = ex.Message };
            }
        }
    }

    // 組み立てずに PowerShell の道へ戻す理由
    sealed class ContentIndexFallback : Exception
    {
        public ContentIndexFallback(string message) : base(message)
        {
        }
    }

    sealed class ContentIndexWork
    {
        sealed class NewBook
        {
            public string Name;
            public string Block;
        }

        // 入れる元のファイルの場所 1 つ（置き場の TSV は Path、メモリで渡した本文は Text）
        sealed class SourcePlace
        {
            public string Place;
            public string Path;
            public string Text;
        }

        sealed class PlanBook
        {
            public string Name;
            public string Block;
        }

        sealed class PlanPart
        {
            public string Extension;
            public int Part;
            public List<PlanBook> Books = new List<PlanBook>();
            public bool Changed;
            public int Version;
        }

        sealed class Meta
        {
            public List<string> Keys = new List<string>();
            public List<string> Values = new List<string>();

            public void Set(string key, string value)
            {
                int i = Keys.IndexOf(key);
                if (i >= 0)
                {
                    Values[i] = value;
                    return;
                }
                Keys.Add(key);
                Values.Add(value);
            }

            public string Get(string key)
            {
                int i = Keys.IndexOf(key);
                return i >= 0 ? Values[i] : null;
            }

            public bool Has(string key)
            {
                return Keys.IndexOf(key) >= 0;
            }
        }

        readonly ContentIndexRequest r;
        readonly string mark;
        readonly Regex bookDirRegex;
        readonly Regex fileNameRegex;
        readonly Regex fileWildcardRegex;
        readonly Regex objectPlaceRegex;
        readonly Regex fileKindRegex;
        // 決まった規則の正規表現（PowerShell の -match と同じく、大文字と小文字を区別しない。呼び出しごとに作り直さない）
        readonly Regex pageFileRegex = new Regex(@"^page_(\d+)$", RegexOptions.IgnoreCase);
        readonly Regex slideHiddenFileRegex = new Regex(@"^slide_(\d+)_hidden$", RegexOptions.IgnoreCase);
        readonly Regex slideNotesFileRegex = new Regex(@"^slide_(\d+)_notes$", RegexOptions.IgnoreCase);
        readonly Regex slideFileRegex = new Regex(@"^slide_(\d+)$", RegexOptions.IgnoreCase);
        readonly Regex pageRegex = new Regex(@"^ページ(\d+)$", RegexOptions.IgnoreCase);
        readonly Regex slideNotesRegex = new Regex(@"^スライド(\d+)_ノート$", RegexOptions.IgnoreCase);
        readonly Regex slideRegex = new Regex(@"^スライド(\d+)(（非表示）)?$", RegexOptions.IgnoreCase);
        readonly Regex encodePlaceRegex = new Regex(@"[\x00-\x1F""%*/:<>?\\_|]");
        readonly Regex decodePlaceRegex = new Regex(@"%(?:[01][0-9A-F]|2[25AF]|3[ACEF]|5[CF]|7C)");
        readonly Regex encodeValueRegex = new Regex(@"[\x00-\x08\x0A-\x1F%]");
        readonly Regex decodeValueRegex = new Regex(@"%(?:[01][0-9A-F]|25)");
        readonly Regex separatorRegex = new Regex(@"[\x1C-\x1F]");
        readonly Dictionary<string, string> kinds = new Dictionary<string, string>(StringComparer.Ordinal);

        public ContentIndexWork(ContentIndexRequest request)
        {
            r = request;
            mark = request.Mark;
            // PowerShell の -match・-like と同じく、大文字と小文字を区別しない
            bookDirRegex = new Regex(request.BookDirPattern, RegexOptions.IgnoreCase);
            fileNameRegex = new Regex(request.FileNamePattern, RegexOptions.IgnoreCase);
            fileWildcardRegex = new Regex("^" + Regex.Escape(request.FilePattern).Replace("\\*", ".*").Replace("\\?", ".") + "$", RegexOptions.IgnoreCase | RegexOptions.Singleline);
            objectPlaceRegex = new Regex(request.ObjectPlacePattern, RegexOptions.IgnoreCase);
            var names = new List<string>();
            foreach (var name in request.PlaceKindFileNames)
            {
                names.Add(Regex.Escape(name));
            }
            fileKindRegex = new Regex("^(?<base>.+)\\[(?<kind>" + string.Join("|", names) + ")(?<number>" + request.ObjectPlaceNumberPattern + ")?\\]$", RegexOptions.IgnoreCase);
            for (int i = 0; i < request.KindExtensions.Length; i++)
            {
                if (!kinds.ContainsKey(request.KindExtensions[i]))
                {
                    kinds[request.KindExtensions[i]] = request.KindNames[i];
                }
            }
        }

        public ContentIndexResult Run()
        {
            // 置き場の TSV とメモリで渡した本文（getIndexFolderBooks・readNewContentIndexBooks）
            var bookNames = new List<string>();
            var bookDirs = new List<string>();
            var places = new List<List<SourcePlace>>();
            ReadFolderBooks(bookNames, bookDirs, places);
            var newBooks = new List<NewBook>();
            int tsv = 0;
            long splitBase = 1 + (mark + " 版=" + Num(r.SplitVersion) + "\n").Length;
            for (int i = 0; i < bookNames.Count; i++)
            {
                // TSV の大きさの合計（UTF-8 のバイト数）が上限の半分を超える元のファイルは、読まずに PowerShell の道へ戻す
                // （上限に近い元のファイルは塊に分けるかもしれず、大きな中身を C# と PowerShell で 2 回読まないため。戻すのは早めでよい）
                long tsvBytes = 0;
                foreach (var place in places[i])
                {
                    tsvBytes += SourceBytes(place);
                }
                if (tsvBytes > r.SearchMaxBytes / 2)
                {
                    throw new ContentIndexFallback("検索の上限に近い元のファイル（分けて入れるかもしれない）: " + bookNames[i]);
                }
                var texts = new List<KeyValuePair<string, string>>();
                foreach (var place in places[i])
                {
                    texts.Add(new KeyValuePair<string, string>(place.Place, place.Text ?? File.ReadAllText(place.Path)));
                    tsv++;
                }
                string block = BookBlock(bookNames[i], texts);
                if ((splitBase + block.Length) * 2L > r.SearchMaxBytes)
                {
                    throw new ContentIndexFallback("検索の上限を超える元のファイル（分けて入れる）: " + bookNames[i]);
                }
                newBooks.Add(new NewBook { Name = bookNames[i], Block = block });
            }

            // 前の本文インデックスのファイル（readPreviousContentIndexParts）
            var oldTexts = new Dictionary<string, string>(StringComparer.OrdinalIgnoreCase);
            var parts = new List<PlanPart>();
            if (Directory.Exists(r.DestFolder))
            {
                foreach (var old in Directory.GetFiles(r.DestFolder, r.FilePattern))
                {
                    string file = Path.GetFileName(old);
                    string extension;
                    int number;
                    if (!ReadFileName(file, out extension, out number))
                    {
                        continue;
                    }
                    if (new FileInfo(old).Length > r.SearchMaxBytes)
                    {
                        throw new ContentIndexFallback("検索の上限を超える前の本文インデックスのファイル: " + file);
                    }
                    string text = ReadText(old);
                    string key = FileName(extension, number);
                    if (oldTexts.ContainsKey(key))
                    {
                        throw new ContentIndexFallback("同じ番号の本文インデックスのファイルが 2 つある: " + file);
                    }
                    oldTexts[key] = text;
                    var part = new PlanPart { Extension = extension, Part = number, Version = TextVersion(text) };
                    part.Books.AddRange(SplitByBook(text));
                    parts.Add(part);
                }
            }

            var remove = new List<string>(r.RemoveBooks ?? new string[0]);
            var plan = Plan(parts, newBooks, remove);
            var result = new List<ContentIndexPart>();
            var inIndex = new HashSet<string>(StringComparer.OrdinalIgnoreCase);
            foreach (var part in plan)
            {
                string name = FileName(part.Extension, part.Part);
                if (part.Books.Count == 0)
                {
                    result.Add(new ContentIndexPart { Name = name, Empty = true, Changed = part.Changed });
                    continue;
                }
                string text;
                if (part.Changed)
                {
                    text = PartText(part.Books, part.Version);
                }
                else
                {
                    oldTexts.TryGetValue(name, out text);
                }
                result.Add(new ContentIndexPart { Name = name, Changed = part.Changed, Text = text ?? "" });
                foreach (var book in part.Books)
                {
                    inIndex.Add(book.Name);
                }
            }
            return new ContentIndexResult
            {
                Done = true, Parts = result.ToArray(), BookDirs = bookDirs.FindAll(d => d != null).ToArray(), Books = inIndex.Count, Tsv = tsv
            };
        }

        // ---- 置き場のフォルダを読む（getIndexFolderBooks・testIndexBookDir） ----

        // 元のファイルは、フォルダごとに分けてから並べる（名前がハイフン・ソフトハイフン・全角と半角などだけ違う元のファイルでも、
        // 場所が混ざらず、1 つにもまとまらない）。元のファイルの中の場所は鍵の順、元のファイルは最初の場所の鍵の順（どちらも SortedOrder）
        // メモリで渡した元のファイルは、同じ名前の置き場のフォルダがあるときと同じ鍵で並べる。同じ名前の置き場のフォルダは読まず、消す対象（bookDirs）にだけ入れる。
        // bookDirs は、入れ終えたら消すフォルダ（メモリで渡した元のファイルで、残りのフォルダが無いものは入れない）
        void ReadFolderBooks(List<string> bookNames, List<string> bookDirs, List<List<SourcePlace>> places)
        {
            var names = new List<string>();
            var dirs = new List<string>();
            var bookPlaces = new List<List<SourcePlace>>();
            var firstKeys = new List<string>();
            var memory = MemoryBooks();
            var staleDirs = new Dictionary<string, string>(StringComparer.OrdinalIgnoreCase);
            foreach (var sub in Directory.EnumerateDirectories(r.Folder))
            {
                if (!IsBookDir(sub))
                {
                    continue;
                }
                string name = Path.GetFileName(sub);
                if (memory.ContainsKey(name))
                {
                    staleDirs[name] = sub;
                    continue;
                }
                var entries = new List<SourcePlace>();
                foreach (var path in Directory.GetFiles(sub, "*.tsv", SearchOption.TopDirectoryOnly))
                {
                    entries.Add(new SourcePlace { Place = FileNameToPlace(Path.GetFileNameWithoutExtension(path)), Path = path });
                }
                AddFolderBook(names, dirs, bookPlaces, firstKeys, sub, name, entries, sub);
            }
            foreach (var book in memory)
            {
                string stale;
                staleDirs.TryGetValue(book.Key, out stale);
                AddFolderBook(names, dirs, bookPlaces, firstKeys, Path.Combine(r.Folder, book.Key), book.Key, book.Value, stale);
            }
            foreach (int i in SortedOrder(firstKeys, "元のファイル"))
            {
                bookNames.Add(names[i]);
                bookDirs.Add(dirs[i]);
                places.Add(bookPlaces[i]);
            }
        }

        // 元のファイル 1 つの場所を鍵（sub + encodeIndexPlace 場所 + ".tsv"）の順に並べて足す（場所が無ければ足さない。addIndexFolderBook）
        void AddFolderBook(List<string> names, List<string> dirs, List<List<SourcePlace>> bookPlaces, List<string> firstKeys, string sub, string name, List<SourcePlace> entries, string dir)
        {
            if (entries.Count == 0)
            {
                return;
            }
            var keys = new List<string>();
            foreach (var entry in entries)
            {
                keys.Add(Path.Combine(sub, EncodeIndexPlace(entry.Place) + ".tsv"));
            }
            var order = SortedOrder(keys, "置き場の TSV");
            var sorted = new List<SourcePlace>();
            foreach (int i in order)
            {
                sorted.Add(entries[i]);
            }
            names.Add(name);
            dirs.Add(dir);
            bookPlaces.Add(sorted);
            firstKeys.Add(keys[order[0]]);
        }

        // メモリで渡した元のファイルの本文（元のファイル名 → 場所の並び。渡した順）。場所の無い元のファイルも入れる（同じ名前の置き場のフォルダを読まないため）。
        // 頼みの形が崩れている（並びの長さが違う・元のファイルの番号が範囲の外・名前が空）、同じ名前（大文字と小文字を区別しない）が 2 つあるときは組み立てない
        // （PowerShell の道でやり直す。同じ名前が 2 つのときは、PowerShell の道も呼び出しの誤りとして例外にする）
        Dictionary<string, List<SourcePlace>> MemoryBooks()
        {
            var books = new Dictionary<string, List<SourcePlace>>(StringComparer.OrdinalIgnoreCase);
            var names = r.MemoryBookNames ?? new string[0];
            var placeBooks = r.MemoryPlaceBooks ?? new int[0];
            var places = r.MemoryPlaces ?? new string[0];
            var texts = r.MemoryTexts ?? new string[0];
            if (places.Length != placeBooks.Length || texts.Length != placeBooks.Length)
            {
                throw new ContentIndexFallback("メモリで渡した本文の並びの長さが合わない");
            }
            var lists = new List<SourcePlace>[names.Length];
            for (int i = 0; i < names.Length; i++)
            {
                if (string.IsNullOrEmpty(names[i]))
                {
                    throw new ContentIndexFallback("メモリで渡した本文の元のファイル名が空");
                }
                if (books.ContainsKey(names[i]))
                {
                    throw new ContentIndexFallback("メモリで渡した本文に、同じ名前の元のファイルが 2 つある: " + names[i]);
                }
                lists[i] = new List<SourcePlace>();
                books[names[i]] = lists[i];
            }
            for (int i = 0; i < placeBooks.Length; i++)
            {
                if (placeBooks[i] < 0 || placeBooks[i] >= names.Length || places[i] == null)
                {
                    throw new ContentIndexFallback("メモリで渡した本文の元のファイルの番号か場所が正しくない");
                }
                lists[placeBooks[i]].Add(new SourcePlace { Place = places[i], Text = texts[i] ?? "" });
            }
            return books;
        }

        // 場所 1 つの TSV のファイルの大きさ（UTF-8 のバイト数・BOM を含む）。メモリで渡した本文は、BOM 付きの UTF-8 で書いたときの大きさ
        // （取り込みは TSV を BOM 付きの UTF-8 で書くので、同じ本文を置き場の TSV で渡したときと、組み立てない判定がそろう）
        static long SourceBytes(SourcePlace place)
        {
            if (place.Text != null)
            {
                return Encoding.UTF8.GetPreamble().Length + Encoding.UTF8.GetByteCount(place.Text);
            }
            return new FileInfo(place.Path).Length;
        }

        bool IsBookDir(string dir)
        {
            if (!bookDirRegex.IsMatch(Path.GetFileName(dir.TrimEnd('\\'))))
            {
                return false;
            }
            try
            {
                using (var e = Directory.EnumerateDirectories(dir).GetEnumerator())
                {
                    if (e.MoveNext())
                    {
                        return false;
                    }
                }
                bool hasTsv = false;
                foreach (var file in Directory.GetFiles(dir, "*.tsv"))
                {
                    if (fileWildcardRegex.IsMatch(Path.GetFileName(file)))
                    {
                        return false;
                    }
                    hasTsv = true;
                }
                return hasTsv;
            }
            catch (Exception)
            {
                // 読めないフォルダは、本文インデックスに入れる・消す対象にしない（testIndexBookDir と同じ）
                return false;
            }
        }

        // ---- 場所の名前（index_name.ps1） ----

        // convertIndexFileNameToPlace
        string FileNameToPlace(string fileBase)
        {
            string kind = "";
            string body = fileBase;
            var m = fileKindRegex.Match(fileBase);
            if (m.Success)
            {
                string kindName = m.Groups["kind"].Value;
                for (int i = 0; i < r.PlaceKindFileNames.Length; i++)
                {
                    if (TextEquals(r.PlaceKindFileNames[i], kindName))
                    {
                        kind = r.PlaceKinds[i];
                        break;
                    }
                }
                bool hasNumber = m.Groups["number"].Success && m.Groups["number"].Value != "";
                if (TextEquals(kind, r.PlaceKindEmbed) == hasNumber)
                {
                    body = m.Groups["base"].Value;
                    if (hasNumber)
                    {
                        kind = kind + m.Groups["number"].Value;
                    }
                }
                else
                {
                    kind = "";
                }
            }
            string placeBase = body.IndexOf('_') >= 0 ? FixedFileNameToPlaceBase(body) : DecodeIndexPlace(body);
            return kind != "" ? placeBase + "[" + kind + "]" : placeBase;
        }

        // convertFixedFileNameToPlaceBase
        string FixedFileNameToPlaceBase(string fileBase)
        {
            Match m;
            if ((m = pageFileRegex.Match(fileBase)).Success) return "ページ" + m.Groups[1].Value;
            if ((m = slideHiddenFileRegex.Match(fileBase)).Success) return "スライド" + m.Groups[1].Value + "（非表示）";
            if ((m = slideNotesFileRegex.Match(fileBase)).Success) return "スライド" + m.Groups[1].Value + "_ノート";
            if ((m = slideFileRegex.Match(fileBase)).Success) return "スライド" + m.Groups[1].Value;
            if (TextEquals(fileBase, "header_footer")) return "ヘッダー・フッター";
            if (TextEquals(fileBase, "slide_master")) return "スライドマスター";
            if (TextEquals(fileBase, "notes_master")) return "ノートマスター";
            if (TextEquals(fileBase, "doc_footnotes")) return "脚注";
            if (TextEquals(fileBase, "doc_whole")) return "文書";
            if (TextEquals(fileBase, "doc_body")) return "本文";
            return "";
        }

        // encodeIndexPlace
        string EncodeIndexPlace(string place)
        {
            return encodePlaceRegex.Replace(place, HexEvaluator);
        }

        // decodeIndexPlace
        string DecodeIndexPlace(string place)
        {
            if (place.IndexOf('%') < 0)
            {
                return place;
            }
            return decodePlaceRegex.Replace(place, CharEvaluator);
        }

        static string HexEvaluator(Match m)
        {
            return "%" + ((int)m.Value[0]).ToString("X2", CultureInfo.CurrentCulture);
        }

        static string CharEvaluator(Match m)
        {
            return ((char)Convert.ToInt32(m.Value.Substring(1), 16)).ToString();
        }

        // splitObjectPlace。kind は種類（ふつうの場所は空）、number は埋め込みの番号（ほかは 0）
        string SplitObjectPlace(string place, out string kind, out int number)
        {
            var m = objectPlaceRegex.Match(place);
            if (m.Success)
            {
                if (m.Groups["numberedKind"].Success && m.Groups["numberedKind"].Value != "")
                {
                    kind = m.Groups["numberedKind"].Value;
                    number = ParseInt(m.Groups["number"].Value);
                    return m.Groups["base"].Value;
                }
                kind = m.Groups["kind"].Value;
                number = 0;
                return m.Groups["base"].Value;
            }
            kind = "";
            number = 0;
            return place;
        }

        // ---- 本文インデックスのまとまり（content_index_format.ps1） ----

        // getContentIndexFileKind
        string FileKind(string book)
        {
            int dot = book.LastIndexOf('.');
            if (dot < 0 || book.IndexOfAny(new[] { '\\', '/' }, dot) >= 0)
            {
                return "";
            }
            string kind;
            return kinds.TryGetValue(book.Substring(dot).ToLowerInvariant(), out kind) ? kind : "";
        }

        // convertPlaceToContentIndexMeta
        Meta PlaceMeta(string book, string place)
        {
            string kind;
            int number;
            string placeBase = SplitObjectPlace(place, out kind, out number);
            string target = kind != "" ? kind : "本文";
            var meta = new Meta();
            Match m;
            switch (FileKind(book))
            {
                case "Excel":
                    meta.Set("シート", placeBase);
                    meta.Set("対象", target);
                    break;
                case "Word":
                    if ((m = pageRegex.Match(placeBase)).Success)
                    {
                        meta.Set("ページ", IntText(m.Groups[1].Value));
                    }
                    else
                    {
                        meta.Set("部分", placeBase);
                    }
                    meta.Set("対象", target);
                    break;
                case "PowerPoint":
                    if (kind == "" && (m = slideNotesRegex.Match(placeBase)).Success)
                    {
                        meta.Set("スライド", IntText(m.Groups[1].Value));
                        meta.Set("対象", "ノート");
                    }
                    else if ((m = slideRegex.Match(placeBase)).Success)
                    {
                        meta.Set("スライド", IntText(m.Groups[1].Value));
                        meta.Set("対象", target);
                        if (m.Groups[2].Value != "")
                        {
                            meta.Set("非表示", "はい");
                        }
                    }
                    else
                    {
                        meta.Set("部分", placeBase);
                        meta.Set("対象", target);
                    }
                    break;
                default:
                    meta.Set("部分", placeBase);
                    meta.Set("対象", target);
                    break;
            }
            if (number > 0)
            {
                meta.Set("埋め込み", number.ToString(CultureInfo.InvariantCulture));
            }
            if (!string.Equals(MetaToPlace(meta), place, StringComparison.Ordinal))
            {
                meta = new Meta();
                meta.Set("部分", place);
                meta.Set("対象", "本文");
            }
            return meta;
        }

        // convertContentIndexMetaToPlace
        string MetaToPlace(Meta meta)
        {
            string target = meta.Get("対象") ?? "";
            string suffix = TextEquals(target, r.PlaceKindShape) || TextEquals(target, r.PlaceKindComment) || TextEquals(target, r.PlaceKindHeaderFooter) ? "[" + target + "]" : "";
            if (TextEquals(target, r.PlaceKindEmbed) && meta.Has("埋め込み"))
            {
                suffix = "[" + target + meta.Get("埋め込み") + "]";
            }
            if (meta.Has("シート"))
            {
                return meta.Get("シート") + suffix;
            }
            int number;
            if (meta.Has("ページ"))
            {
                string pageText = meta.Get("ページ");
                string pageName = int.TryParse(pageText, NumberStyles.Integer, CultureInfo.CurrentCulture, out number) ? string.Format(CultureInfo.CurrentCulture, "ページ{0:D3}", number) : pageText;
                return pageName + suffix;
            }
            if (meta.Has("スライド"))
            {
                string slideText = meta.Get("スライド");
                string slideBase = int.TryParse(slideText, NumberStyles.Integer, CultureInfo.CurrentCulture, out number) ? string.Format(CultureInfo.CurrentCulture, "スライド{0:D3}", number) : slideText;
                if (TextEquals(target, "ノート"))
                {
                    return slideBase + "_ノート";
                }
                if (TextEquals(meta.Get("非表示") ?? "", "はい"))
                {
                    slideBase += "（非表示）";
                }
                return slideBase + suffix;
            }
            if (TextEquals(target, "本文"))
            {
                return meta.Get("部分") ?? "";
            }
            return (meta.Get("部分") ?? "") + suffix;
        }

        // convertBookToContentIndexBlock（TSV から新しく作るまとまり）
        string BookBlock(string name, List<KeyValuePair<string, string>> placeTexts)
        {
            var sb = new StringBuilder();
            sb.Append(mark).Append(" ファイル名=").Append(EncodeValue(name)).Append('\n');
            string kind = FileKind(name);
            if (kind != "")
            {
                sb.Append(mark).Append(" 種類=").Append(kind).Append('\n');
            }
            foreach (var place in placeTexts)
            {
                var meta = PlaceMeta(name, place.Key);
                for (int i = 0; i < meta.Keys.Count; i++)
                {
                    sb.Append(mark).Append(' ').Append(meta.Keys[i]).Append('=').Append(EncodeValue(meta.Values[i])).Append('\n');
                }
                sb.Append(Body(place.Value));
            }
            return sb.ToString();
        }

        // encodeContentIndexValue
        string EncodeValue(string value)
        {
            if (!encodeValueRegex.IsMatch(value))
            {
                return value;
            }
            return encodeValueRegex.Replace(value, HexEvaluator);
        }

        // decodeContentIndexValue
        string DecodeValue(string value)
        {
            if (value.IndexOf('%') < 0)
            {
                return value;
            }
            return decodeValueRegex.Replace(value, CharEvaluator);
        }

        // convertToContentIndexBody
        string Body(string text)
        {
            if (text.Length == 0)
            {
                return "";
            }
            string body = text.Replace("\r\n", "\n").Replace("\r", "\n");
            if (body.IndexOfAny(new[] { (char)0x1C, (char)0x1D, (char)0x1E, (char)0x1F }) >= 0)
            {
                body = separatorRegex.Replace(body, "");
            }
            return body.EndsWith("\n", StringComparison.Ordinal) ? body : body + "\n";
        }

        // ---- 前の本文インデックスのファイル（content_index_store.ps1・content_index_format.ps1） ----

        // readContentIndexFileName
        bool ReadFileName(string name, out string extension, out int number)
        {
            extension = null;
            number = 0;
            var m = fileNameRegex.Match(name);
            if (!m.Success)
            {
                return false;
            }
            if (!int.TryParse(m.Groups["part"].Value, NumberStyles.Integer, CultureInfo.CurrentCulture, out number))
            {
                return false;
            }
            extension = m.Groups["ext"].Value.ToLowerInvariant();
            return true;
        }

        // getContentIndexFileName
        string FileName(string extension, int part)
        {
            return string.Format(CultureInfo.CurrentCulture, "{0}.{1}.{2:D3}.tsv", r.FileNamePrefix, extension, part);
        }

        // readContentIndexText
        static string ReadText(string path)
        {
            using (var stream = new FileStream(path, FileMode.Open, FileAccess.Read, FileShare.ReadWrite | FileShare.Delete))
            using (var reader = new StreamReader(stream, Encoding.Unicode, true))
            {
                return reader.ReadToEnd();
            }
        }

        // getContentIndexTextVersion
        int TextVersion(string text)
        {
            return text.StartsWith(mark + " 版=" + Num(r.SplitVersion) + "\n", StringComparison.Ordinal) ? r.SplitVersion : r.Version;
        }

        // splitContentIndexTextByBook
        List<PlanBook> SplitByBook(string text)
        {
            var books = new List<PlanBook>();
            if (text.Length == 0)
            {
                return books;
            }
            int firstEnd = text.IndexOf('\n');
            if (firstEnd < 0)
            {
                throw new ContentIndexFallback("前の本文インデックスのファイルの版の行が無い");
            }
            string first = text.Substring(0, firstEnd).TrimEnd('\r');
            if (!string.Equals(first, mark + " 版=" + Num(r.Version), StringComparison.Ordinal) && !string.Equals(first, mark + " 版=" + Num(r.SplitVersion), StringComparison.Ordinal))
            {
                throw new ContentIndexFallback("前の本文インデックスのファイルの版が違う");
            }
            string head = "\n" + mark + " ファイル名=";
            int pos = text.IndexOf(head, StringComparison.Ordinal);
            while (pos >= 0)
            {
                int start = pos + 1;
                int lineEnd = text.IndexOf('\n', start);
                if (lineEnd < 0)
                {
                    throw new ContentIndexFallback("ファイル名の行に改行が無い");
                }
                string name = DecodeValue(text.Substring(start + head.Length - 1, lineEnd - start - head.Length + 1));
                int next = text.IndexOf(head, lineEnd, StringComparison.Ordinal);
                int end = next >= 0 ? next + 1 : text.Length;
                books.Add(new PlanBook { Name = name, Block = text.Substring(start, end - start) });
                pos = next;
            }
            return books;
        }

        // ---- 計画（planContentIndexParts・addContentIndexBookToPlan） ----

        List<PlanPart> Plan(List<PlanPart> parts, List<NewBook> books, List<string> remove)
        {
            var removeSet = new HashSet<string>(remove, StringComparer.OrdinalIgnoreCase);
            var replace = new Dictionary<string, NewBook>(StringComparer.OrdinalIgnoreCase);
            foreach (var book in books)
            {
                replace[book.Name] = book;
            }
            var plan = new List<PlanPart>();
            foreach (var part in SortParts(parts))
            {
                var kept = new PlanPart { Extension = part.Extension, Part = part.Part };
                bool isSplit = part.Version == r.SplitVersion;
                foreach (var book in part.Books)
                {
                    NewBook next;
                    replace.TryGetValue(book.Name, out next);
                    if (removeSet.Contains(book.Name) || (isSplit && next != null))
                    {
                        kept.Changed = true;
                    }
                    else if (next != null)
                    {
                        kept.Books.Add(new PlanBook { Name = next.Name, Block = next.Block });
                        replace.Remove(book.Name);
                        kept.Changed = true;
                    }
                    else
                    {
                        kept.Books.Add(book);
                    }
                }
                kept.Version = isSplit ? r.SplitVersion : r.Version;
                plan.Add(kept);
            }
            // 新しい元のファイルを、元のファイル名の順に足す
            var rest = new List<NewBook>(replace.Values);
            var names = new List<string>();
            foreach (var book in rest)
            {
                names.Add(book.Name);
            }
            foreach (int i in SortedOrder(names, "元のファイル名"))
            {
                AddBook(plan, rest[i]);
            }
            return SortParts(plan);
        }

        void AddBook(List<PlanPart> plan, NewBook book)
        {
            string extension = Path.GetExtension(book.Name).TrimStart('.').ToLowerInvariant();
            PlanPart last = null;
            int lastNumber = 0;
            foreach (var p in plan)
            {
                if (!TextEquals(p.Extension, extension))
                {
                    continue;
                }
                if (p.Part > lastNumber)
                {
                    lastNumber = p.Part;
                }
                if (p.Version != r.SplitVersion && (last == null || p.Part > last.Part))
                {
                    last = p;
                }
            }
            if (last == null || PartBytes(last.Books) >= r.PartMaxBytes)
            {
                if (lastNumber == int.MaxValue)
                {
                    throw new ContentIndexFallback("本文インデックスのファイルの番号が整数の上限に届いている");
                }
                last = new PlanPart { Extension = extension, Part = lastNumber + 1, Changed = true, Version = r.Version };
                plan.Add(last);
            }
            last.Books.Add(new PlanBook { Name = book.Name, Block = book.Block });
            last.Changed = true;
        }

        // measureContentIndexPartBytes
        long PartBytes(List<PlanBook> books)
        {
            long chars = 1 + (mark + " 版=" + Num(r.Version) + "\n").Length;
            foreach (var book in books)
            {
                chars += book.Block.Length;
            }
            return chars * 2;
        }

        // convertToContentIndexText
        string PartText(List<PlanBook> books, int version)
        {
            var sb = new StringBuilder();
            sb.Append(mark).Append(" 版=").Append(Num(version)).Append('\n');
            foreach (var book in books)
            {
                sb.Append(book.Block);
            }
            return sb.ToString();
        }

        // 拡張子（現在のカルチャ・大文字と小文字を区別しない）・番号の順（Sort-Object と同じ鍵）
        List<PlanPart> SortParts(List<PlanPart> parts)
        {
            var comparer = StringComparer.CurrentCultureIgnoreCase;
            var index = new int[parts.Count];
            for (int i = 0; i < index.Length; i++)
            {
                index[i] = i;
            }
            Array.Sort(index, (a, b) =>
            {
                int c = comparer.Compare(parts[a].Extension, parts[b].Extension);
                return c != 0 ? c : parts[a].Part.CompareTo(parts[b].Part);
            });
            var sorted = new List<PlanPart>();
            for (int i = 0; i < index.Length; i++)
            {
                if (i > 0 && comparer.Compare(parts[index[i - 1]].Extension, parts[index[i]].Extension) == 0 && parts[index[i - 1]].Part == parts[index[i]].Part)
                {
                    throw new ContentIndexFallback("本文インデックスのファイルの拡張子と番号が同じ順になる");
                }
                sorted.Add(parts[index[i]]);
            }
            return sorted;
        }

        // 鍵の順に並べた添え字（sortByCultureThenOrdinal と同じ順）。現在のカルチャ・大文字と小文字を区別しない比べで並べ、
        // それで同じになる鍵（ハイフン・ソフトハイフン・ß と ss・NFC と NFD などだけ違う鍵）は序数の比べで並べる。
        // 序数でも同じ鍵（並べ方の安定さで順が決まるとき）は PowerShell の道へ戻す
        static int[] SortedOrder(List<string> keys, string what)
        {
            var culture = StringComparer.CurrentCultureIgnoreCase;
            var index = new int[keys.Count];
            for (int i = 0; i < index.Length; i++)
            {
                index[i] = i;
            }
            Array.Sort(index, (a, b) =>
            {
                int c = culture.Compare(keys[a], keys[b]);
                return c != 0 ? c : string.CompareOrdinal(keys[a], keys[b]);
            });
            for (int i = 1; i < index.Length; i++)
            {
                if (string.CompareOrdinal(keys[index[i - 1]], keys[index[i]]) == 0)
                {
                    throw new ContentIndexFallback(what + "の並びが決まらない: " + keys[index[i]]);
                }
            }
            return index;
        }

        // ---- 小さな道具 ----

        // PowerShell の -eq（文字列。インバリアントのカルチャで大文字と小文字を区別しない）
        static bool TextEquals(string a, string b)
        {
            return string.Compare(a, b, CultureInfo.InvariantCulture, CompareOptions.IgnoreCase) == 0;
        }

        // PowerShell の [string][int] と同じ（ASCII の数字だけを受け付ける。整数にできなければ PowerShell の道へ戻す）
        static string IntText(string digits)
        {
            return ParseInt(digits).ToString(CultureInfo.InvariantCulture);
        }

        static int ParseInt(string digits)
        {
            int value;
            foreach (char c in digits)
            {
                if (c < '0' || c > '9')
                {
                    throw new ContentIndexFallback("場所の番号が整数にできない: " + digits);
                }
            }
            if (!int.TryParse(digits, NumberStyles.None, CultureInfo.InvariantCulture, out value))
            {
                throw new ContentIndexFallback("場所の番号が整数にできない: " + digits);
            }
            return value;
        }

        static string Num(int value)
        {
            return value.ToString(CultureInfo.InvariantCulture);
        }
    }
}
