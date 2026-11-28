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

    // 2. フォルダごと・拡張子ごとに本文インデックスのファイルを書く。書いたファイルの数を返す
    public static int WriteIndex(IngestBook[] books, string indexDir, int threads) {
        var culture = StringComparer.CurrentCultureIgnoreCase;
        var folders = new Dictionary<string, List<IngestBook>>(StringComparer.OrdinalIgnoreCase);
        foreach (var b in books) {
            if (b == null || b.Error != null || b.Places.Count == 0) continue;
            List<IngestBook> list;
            if (!folders.TryGetValue(b.RelDir, out list)) { list = new List<IngestBook>(); folders[b.RelDir] = list; }
            list.Add(b);
        }
        int written = 0;
        var keys = new List<string>(folders.Keys);
        Parallel.ForEach(keys, new ParallelOptions { MaxDegreeOfParallelism = threads }, rel => {
            // getIndexFolderBooks: 全部の場所を「元のファイルのフォルダ\符号化した場所.tsv」で並べ、続く同じ名前を 1 つの元のファイルにまとめる
            var entryKeys = new List<string>();
            var entries = new List<KeyValuePair<IngestBook, IngestPlace>>();
            foreach (var b in folders[rel]) foreach (var p in b.Places) {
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
            // planContentIndexParts: 新しい元のファイルを名前の順（Sort-Object と同じ、今の文化・大文字小文字を区別しない）に、
            // 拡張子ごとの最後のファイルが 4MB 未満ならそこに、以上なら次の番号に足す
            var blocks = new List<KeyValuePair<string, string>>();
            foreach (var o in ordered) blocks.Add(new KeyValuePair<string, string>(o.Key.Name, Block(o.Key, o.Value)));
            var names = new string[blocks.Count]; var arr = blocks.ToArray();
            for (int i = 0; i < arr.Length; i++) names[i] = arr[i].Key;
            StableSort(names, arr, culture);
            string head = Mark + " 版=2\n";
            var parts = new Dictionary<string, List<StringBuilder>>(StringComparer.Ordinal);
            var sizes = new Dictionary<string, List<long>>(StringComparer.Ordinal);
            var extOrder = new List<string>();
            foreach (var kv in arr) {
                string ext = System.IO.Path.GetExtension(kv.Key).TrimStart('.').ToLowerInvariant();
                List<StringBuilder> ps; List<long> ss;
                if (!parts.TryGetValue(ext, out ps)) { ps = new List<StringBuilder>(); ss = new List<long>(); parts[ext] = ps; sizes[ext] = ss; extOrder.Add(ext); }
                ss = sizes[ext];
                if (ps.Count == 0 || (1 + head.Length + ss[ss.Count - 1]) * 2 >= FileMaxBytes) { ps.Add(new StringBuilder(head)); ss.Add(0); }
                ps[ps.Count - 1].Append(kv.Value);
                ss[ss.Count - 1] += kv.Value.Length;
            }
            string dest = System.IO.Path.Combine(indexDir, rel);
            Directory.CreateDirectory(dest);
            var enc = new UnicodeEncoding(false, true);
            foreach (var ext in extOrder) {
                var ps = parts[ext];
                for (int n = 0; n < ps.Count; n++) {
                    File.WriteAllText(System.IO.Path.Combine(dest, "content_index." + ext + "." + (n + 1).ToString("D3") + ".tsv"), ps[n].ToString(), enc);
                    System.Threading.Interlocked.Increment(ref written);
                }
            }
        });
        return written;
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
