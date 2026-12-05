// PoC: 取り込みの 1 件分（セルを読む → 本文インデックスのまとまりを作る）と、フォルダごとの本文インデックスのファイル
// （content_index.<拡張子>.<番号>.tsv。UTF-16LE・BOM 付き）を書くところまでを C# でまとめて行う。
// 今の製品（extract_office.ps1・index_migrate.ps1・content_index_store.ps1・content_index_format.ps1）と同じバイト列を作る。
// 作りたてのインデックス（前の本文インデックスのファイルが無い）だけを扱う。図形などの読み手が要るブックは、呼び手（PowerShell の
// readXlsxObjectUnits）が読んだ場所を AddObjectPlace で足してから WriteIndex を呼ぶ。
using System;
using System.Collections.Generic;
using System.Globalization;
using System.IO;
using System.Text;
using System.Text.RegularExpressions;
using System.Threading.Tasks;

namespace PocXlsx {

public class IngestPlace {
    public string Place;   // 今の場所の名前（シート名・"シート名[図形]" など）
    public string Text;    // TSV の中身（製品が TSV のファイルに書く文字そのもの）
}

public class IngestBook {
    public string Path;          // 元のファイルのフルパス
    public string RelDir;        // 対象のフォルダからの相対のフォルダ（"" か "フォルダ001" など）
    public string Name;          // 元のファイル名
    public List<IngestPlace> Places = new List<IngestPlace>();
    public bool NeedsObjectReader;
    public string Error;
}

public static class Ingest {
    const char Mark = '\u001E';
    const long FileMaxBytes = 4L * 1024 * 1024;
    static readonly Regex EncodePlaceRegex = new Regex("[\\x00-\\x1F\"%*/:<>?\\\\_|]", RegexOptions.Compiled);
    static readonly Regex EncodeValueRegex = new Regex("[\\x00-\\x08\\x0A-\\x1F%]", RegexOptions.Compiled);
    static readonly Regex ObjectPlaceRegex = new Regex("^(?<base>.*)\\[(?:(?<kind>図形|コメント|ヘッダー・フッター)|(?<nk>埋め込み)(?<n>[1-9][0-9]{0,8}))\\]$", RegexOptions.Compiled);

    // true なら、図形などの読み手が要るブックを C# 版（XlsxObjects.cs）で読む。false なら呼び手が PowerShell で読んで AddObjectPlace で足す
    public static bool ObjectsInCSharp = true;

    // 1. 元のファイルを並列に読み、セルの場所を作る
    public static IngestBook[] ReadBooks(string root, string[] files, int threads) {
        var books = new IngestBook[files.Length];
        string rootFull = System.IO.Path.GetFullPath(root).TrimEnd('\\');
        Parallel.For(0, files.Length, new ParallelOptions { MaxDegreeOfParallelism = threads }, i => {
            string f = files[i];
            var book = new IngestBook { Path = f, Name = System.IO.Path.GetFileName(f) };
            string dir = System.IO.Path.GetDirectoryName(f);
            book.RelDir = dir.Length > rootFull.Length ? dir.Substring(rootFull.Length + 1) : "";
            try {
                var result = Reader.Export(f);
                book.NeedsObjectReader = result.NeedsObjectReader;
                foreach (var sheet in result.Sheets) {
                    if (sheet.UnsupportedParts.Count > 0) { book.Error = "未対応: " + string.Join(",", sheet.UnsupportedParts); break; }
                    // prettyTsv: 中身が空なら書かない。書くときは末尾に CRLF を足す
                    if (sheet.Text == "") continue;
                    book.Places.Add(new IngestPlace { Place = sheet.Name, Text = sheet.Text + "\r\n" });
                }
                if (book.Error == null && book.NeedsObjectReader && ObjectsInCSharp) {
                    foreach (var unit in Objects.ReadUnits(f)) AddObjectPlace(book, unit.Place, unit.Lines.ToArray());
                    book.NeedsObjectReader = false;
                }
            } catch (Exception ex) { book.Error = ex.Message; }
            books[i] = book;
        });
        return books;
    }

    // 図形・コメント・ヘッダー/フッターの場所を足す（writeUnits と同じ: 行の末尾の空白を落とし、空の行を捨て、空なら足さない）
    public static void AddObjectPlace(IngestBook book, string place, string[] lines) {
        var kept = new List<string>();
        foreach (var line in lines) { string t = (line ?? "").TrimEnd(); if (t != "") kept.Add(t); }
        if (kept.Count == 0) return;
        var sb = new StringBuilder();
        foreach (var line in kept) sb.Append(line).Append("\r\n");
        book.Places.Add(new IngestPlace { Place = place, Text = sb.ToString() });
    }

    static string EncodePlace(string place) {
        return EncodePlaceRegex.Replace(place, m => "%" + ((int)m.Value[0]).ToString("X2"));
    }

    static string EncodeValue(string value) {
        if (!EncodeValueRegex.IsMatch(value)) return value;
        return EncodeValueRegex.Replace(value, m => "%" + ((int)m.Value[0]).ToString("X2"));
    }

    static string Body(string text) {
        if (text.Length == 0) return "";
        string body = text.Replace("\r\n", "\n").Replace("\r", "\n");
        if (body.IndexOfAny(new[] { '\u001C', '\u001D', '\u001E', '\u001F' }) >= 0) body = Regex.Replace(body, "[\\x1C-\\x1F]", "");
        return body.EndsWith("\n") ? body : body + "\n";
    }

    // Excel の場所のメタ情報（シート=・対象=。埋め込みは無い）
    static string PlaceMeta(string place) {
        string baseName = place, target = "本文";
        var m = ObjectPlaceRegex.Match(place);
        if (m.Success && !m.Groups["nk"].Success) { baseName = m.Groups["base"].Value; target = m.Groups["kind"].Value; }
        else if (m.Success) throw new NotSupportedException("Excel の場所に埋め込み: " + place);
        return Mark + " シート=" + EncodeValue(baseName) + "\n" + Mark + " 対象=" + target + "\n";
    }

    static string Block(IngestBook book, List<IngestPlace> places) {
        var sb = new StringBuilder();
        sb.Append(Mark).Append(" ファイル名=").Append(EncodeValue(book.Name)).Append('\n');
        sb.Append(Mark).Append(" 種類=Excel\n");
        foreach (var p in places) { sb.Append(PlaceMeta(p.Place)); sb.Append(Body(p.Text)); }
        return sb.ToString();
    }

    // 2. フォルダごと・拡張子ごとに本文インデックスのファイルを書く（作りたて）。書いたファイルの数を返す
    public static int WriteIndex(IngestBook[] books, string indexDir, int threads) {
        return UpdateIndex(books, new Dictionary<string, string[]>(), indexDir, threads);
    }

    // 2'. 前の本文インデックスのファイルとまぜて書く（publishIndexFolders → convertFolderToContentIndex → planContentIndexParts と同じ）。
    //   books  : この回に取り込んだ元のファイル（場所が 0 のものは、製品と同じく入れ替えない）
    //   removed: フォルダ（相対）→ 無くなった元のファイル名
    // 書き直した・消したファイルの数を返す
    public static int UpdateIndex(IngestBook[] books, Dictionary<string, string[]> removed, string indexDir, int threads) {
        var folders = new Dictionary<string, List<IngestBook>>(StringComparer.OrdinalIgnoreCase);
        foreach (var b in books) {
            if (b == null || b.Error != null || b.Places.Count == 0) continue;
            List<IngestBook> list;
            if (!folders.TryGetValue(b.RelDir, out list)) { list = new List<IngestBook>(); folders[b.RelDir] = list; }
            list.Add(b);
        }
        foreach (var rel in removed.Keys) if (!folders.ContainsKey(rel)) folders[rel] = new List<IngestBook>();
        int written = 0;
        var keys = new List<string>(folders.Keys);
        Parallel.ForEach(keys, new ParallelOptions { MaxDegreeOfParallelism = threads }, rel => {
            string[] gone;
            if (!removed.TryGetValue(rel, out gone)) gone = new string[0];
            int n = UpdateFolder(folders[rel], gone, Path.Combine(indexDir, rel), rel);
            System.Threading.Interlocked.Add(ref written, n);
        });
        return written;
    }

    class PartBook { public string Name; public string Block; }
    class Part { public string Ext; public int Number; public int Version = 2; public List<PartBook> Books = new List<PartBook>(); public bool Changed; }

    static readonly Regex FileNameRegex = new Regex("^content_index\\.(?<ext>[^.]+)\\.(?<part>[0-9]{3,})\\.tsv$", RegexOptions.Compiled | RegexOptions.IgnoreCase);
    static readonly string BookHead = Mark + " ファイル名=";

    static string DecodeValue(string value) {
        if (value.IndexOf('%') < 0) return value;
        return Regex.Replace(value, "%(?:[01][0-9A-F]|25)", m => ((char)Convert.ToInt32(m.Value.Substring(1), 16)).ToString());
    }

    // splitContentIndexTextByBook
    static List<PartBook> SplitByBook(string text) {
        var books = new List<PartBook>();
        if (text.Length == 0) return books;
        int firstEnd = text.IndexOf('\n');
        string first = firstEnd < 0 ? "" : text.Substring(0, firstEnd);
        if (first != Mark + " 版=2" && first != Mark + " 版=3") throw new NotSupportedException("前の本文インデックスの版が違う");
        int pos = text.IndexOf("\n" + BookHead, StringComparison.Ordinal);
        while (pos >= 0) {
            int start = pos + 1;
            int lineEnd = text.IndexOf('\n', start);
            if (lineEnd < 0) throw new FormatException("ファイル名の行に改行が無い");
            string name = DecodeValue(text.Substring(start + BookHead.Length, lineEnd - start - BookHead.Length));
            int next = text.IndexOf("\n" + BookHead, lineEnd, StringComparison.Ordinal);
            int end = next >= 0 ? next + 1 : text.Length;
            books.Add(new PartBook { Name = name, Block = text.Substring(start, end - start) });
            pos = next;
        }
        return books;
    }

    static long PartBytes(List<PartBook> books) {
        long chars = 1 + (Mark + " 版=2\n").Length;
        foreach (var b in books) chars += b.Block.Length;
        return chars * 2;
    }

    static int UpdateFolder(List<IngestBook> newBooks, string[] gone, string dest, string rel) {
        var culture = StringComparer.CurrentCultureIgnoreCase;
        // getIndexFolderBooks: 全部の場所を「元のファイルのフォルダ\符号化した場所.tsv」で並べ、続く同じ名前を 1 つの元のファイルにまとめる
        var entryKeys = new List<string>();
        var entries = new List<KeyValuePair<IngestBook, IngestPlace>>();
        foreach (var b in newBooks) foreach (var p in b.Places) {
            entryKeys.Add("X:\\" + rel + "\\" + b.Name + "\\" + EncodePlace(p.Place) + ".tsv");
            entries.Add(new KeyValuePair<IngestBook, IngestPlace>(b, p));
        }
        var ka = entryKeys.ToArray(); var ea = entries.ToArray();
        Array.Sort(ka, ea, culture);
        var ordered = new List<KeyValuePair<IngestBook, List<IngestPlace>>>();
        foreach (var e in ea) {
            if (ordered.Count == 0 || !string.Equals(ordered[ordered.Count - 1].Key.Name, e.Key.Name, StringComparison.Ordinal))
                ordered.Add(new KeyValuePair<IngestBook, List<IngestPlace>>(e.Key, new List<IngestPlace>()));
            ordered[ordered.Count - 1].Value.Add(e.Value);
        }
        var replace = new Dictionary<string, PartBook>(StringComparer.OrdinalIgnoreCase);
        var replaceOrder = new List<string>();
        foreach (var o in ordered) {
            string block = Block(o.Key, o.Value);
            if ((1 + (Mark + " 版=3\n").Length + block.Length) * 2L > 64L * 1024 * 1024) throw new NotSupportedException("64MB を超える元のファイル（分けて入れる）: " + o.Key.Name);
            if (!replace.ContainsKey(o.Key.Name)) replaceOrder.Add(o.Key.Name);
            replace[o.Key.Name] = new PartBook { Name = o.Key.Name, Block = block };
        }
        var removeSet = new HashSet<string>(gone, StringComparer.OrdinalIgnoreCase);

        // readPreviousContentIndexParts
        var parts = new List<Part>();
        if (Directory.Exists(dest)) {
            foreach (var file in Directory.GetFiles(dest, "content_index.*.tsv")) {
                var m = FileNameRegex.Match(Path.GetFileName(file));
                if (!m.Success) continue;
                int number;
                if (!int.TryParse(m.Groups["part"].Value, out number)) continue;
                if (new FileInfo(file).Length > 64L * 1024 * 1024) throw new NotSupportedException("64MB を超える前の本文インデックス: " + file);
                string text;
                using (var fs = new FileStream(file, FileMode.Open, FileAccess.Read, FileShare.ReadWrite | FileShare.Delete))
                using (var r = new StreamReader(fs, Encoding.Unicode, true)) text = r.ReadToEnd();
                var part = new Part { Ext = m.Groups["ext"].Value.ToLowerInvariant(), Number = number, Books = SplitByBook(text) };
                if (text.StartsWith(Mark + " 版=3\n", StringComparison.Ordinal)) part.Version = 3;
                parts.Add(part);
            }
        }
        // planContentIndexParts
        parts.Sort((a, b) => { int c = culture.Compare(a.Ext, b.Ext); return c != 0 ? c : a.Number.CompareTo(b.Number); });
        var plan = new List<Part>();
        foreach (var part in parts) {
            var kept = new Part { Ext = part.Ext, Number = part.Number, Version = part.Version };
            bool isSplit = part.Version == 3;
            foreach (var book in part.Books) {
                PartBook next;
                replace.TryGetValue(book.Name, out next);
                if (removeSet.Contains(book.Name) || (isSplit && next != null)) kept.Changed = true;
                else if (next != null) { kept.Books.Add(next); replace.Remove(book.Name); kept.Changed = true; }
                else kept.Books.Add(book);
            }
            plan.Add(kept);
        }
        // 新しい元のファイルを名前の順に足す
        var newNames = new List<string>();
        foreach (var name in replaceOrder) if (replace.ContainsKey(name)) newNames.Add(name);
        var nameArr = newNames.ToArray();
        var idx = new int[nameArr.Length];
        for (int i = 0; i < idx.Length; i++) idx[i] = i;
        Array.Sort(idx, (a, b) => { int c = culture.Compare(nameArr[a], nameArr[b]); return c != 0 ? c : a.CompareTo(b); });
        foreach (int i in idx) {
            var book = replace[nameArr[i]];
            string ext = Path.GetExtension(book.Name).TrimStart('.').ToLowerInvariant();
            Part last = null; int lastNumber = 0;
            foreach (var p in plan) {
                if (p.Ext != ext) continue;
                if (p.Number > lastNumber) lastNumber = p.Number;
                if (p.Version != 3 && (last == null || p.Number > last.Number)) last = p;
            }
            if (last == null || PartBytes(last.Books) >= FileMaxBytes) { last = new Part { Ext = ext, Number = lastNumber + 1, Changed = true }; plan.Add(last); }
            last.Books.Add(book);
            last.Changed = true;
        }
        plan.Sort((a, b) => { int c = culture.Compare(a.Ext, b.Ext); return c != 0 ? c : a.Number.CompareTo(b.Number); });
        // 書く・消す
        int count = 0;
        var enc = new UnicodeEncoding(false, true);
        foreach (var part in plan) {
            string path = Path.Combine(dest, "content_index." + part.Ext + "." + part.Number.ToString("D3") + ".tsv");
            if (part.Books.Count == 0) { if (File.Exists(path)) { File.Delete(path); count++; } continue; }
            if (!part.Changed) continue;
            var sb = new StringBuilder();
            sb.Append(Mark).Append(" 版=").Append(part.Version).Append('\n');
            foreach (var b in part.Books) sb.Append(b.Block);
            Directory.CreateDirectory(dest);
            string tmp = path + ".tmp";
            File.WriteAllText(tmp, sb.ToString(), enc);
            if (File.Exists(path)) File.Replace(tmp, path, null); else File.Move(tmp, path);
            count++;
        }
        return count;
    }
    // 取り込みの PoC（tools/poc/ingest）が使う: 置き場のフォルダ 1 つ（直下の <元のファイル名>\<場所>.tsv）を、
    // 製品の updateFolderContentIndex（convertFolderToContentIndex $folder $folder $removeBooks $true）の代わりに C# でまとめる。
    // Excel のブック（.xlsx・.xlsm・.xls）のシートと、図形・コメント・ヘッダー/フッターの場所だけを扱う。
    // ほかの形（Word・PowerPoint の決まった場所・埋め込み・64MB を超えるもの）は、何も書かずに NotSupportedException を投げる（呼び手が製品の関数に戻す）。
    // 書き終えたら、元のファイルごとのフォルダ（TSV）を消す。書き直した・消した本文インデックスのファイルの数を返す
    static readonly Regex BookDirRegex = new Regex("\\.(xlsx|xlsm|xls)$", RegexOptions.Compiled | RegexOptions.IgnoreCase);
    static readonly Regex FileKindRegex = new Regex("^(?<base>.+)\\[(?<kind>shape|comment|header_footer)\\]$", RegexOptions.Compiled);
    static readonly Regex DecodePlaceRegex = new Regex("%(?:[01][0-9A-F]|2[25AF]|3[ACEF]|5[CF]|7C)", RegexOptions.Compiled);

    static string PlaceFromFileName(string fileBase) {
        string body = fileBase, kind = "";
        var m = FileKindRegex.Match(fileBase);
        if (m.Success) {
            body = m.Groups["base"].Value;
            string k = m.Groups["kind"].Value;
            kind = k == "shape" ? "[図形]" : k == "comment" ? "[コメント]" : "[ヘッダー・フッター]";
        } else if (fileBase.EndsWith("]") && fileBase.Contains("[embed")) {
            throw new NotSupportedException("埋め込みの場所: " + fileBase);
        }
        if (body.IndexOf('_') >= 0) throw new NotSupportedException("決まった場所の名前: " + fileBase);
        if (body.IndexOf('%') >= 0) body = DecodePlaceRegex.Replace(body, x => ((char)Convert.ToInt32(x.Value.Substring(1), 16)).ToString());
        return body + kind;
    }

    public static int PublishFolder(string folder, string[] gone) {
        var books = new List<IngestBook>();
        foreach (var dir in Directory.GetDirectories(folder)) {
            string name = System.IO.Path.GetFileName(dir);
            if (Directory.GetDirectories(dir).Length > 0) continue;
            var files = Directory.GetFiles(dir, "*.tsv");
            if (files.Length == 0) continue;
            if (!BookDirRegex.IsMatch(name)) throw new NotSupportedException("Excel でない元のファイル: " + name);
            var book = new IngestBook { Path = dir, Name = name, RelDir = "" };
            foreach (var f in files) {
                book.Places.Add(new IngestPlace { Place = PlaceFromFileName(System.IO.Path.GetFileNameWithoutExtension(f)), Text = File.ReadAllText(f, Encoding.UTF8) });
            }
            books.Add(book);
        }
        int count = UpdateFolder(books, gone ?? new string[0], folder, "");
        foreach (var b in books) Directory.Delete(b.Path, true);
        return count;
    }

    // Sort-Object と同じく、同じ鍵の並びを変えない並べ替え
    static void StableSort(string[] keys, KeyValuePair<string, string>[] items, StringComparer comparer) {
        var idx = new int[keys.Length];
        for (int i = 0; i < idx.Length; i++) idx[i] = i;
        Array.Sort(idx, (a, b) => { int c = comparer.Compare(keys[a], keys[b]); return c != 0 ? c : a.CompareTo(b); });
        var k2 = (string[])keys.Clone(); var i2 = (KeyValuePair<string, string>[])items.Clone();
        for (int i = 0; i < idx.Length; i++) { keys[i] = k2[idx[i]]; items[i] = i2[idx[i]]; }
    }
}
}
