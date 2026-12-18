// PoC: シート（sheetN.xml）と共有文字列（sharedStrings.xml）を、XmlReader を使わずにバイト列のまま走査する速い読み手。
// 想定外の形（DOCTYPE・CDATA・UTF-8 でない文字コード・壊れたタグ）に当たったら null を返し、呼び手は XmlReader の読み（Reader）に戻す。
// XML の決まりのうち、ここで再現するもの: 名前空間の接頭辞（x:c など）を無視する、実体参照（&amp; &#13; など）を戻す、
// 文字の中の改行（CRLF・CR）を LF にする（XmlReader と同じ）、コメント・処理命令を読み飛ばす。
using System;
using System.Collections.Generic;
using System.Globalization;
using System.IO;
using System.IO.Compression;
using System.Text;

namespace PocXlsx {

public static class Scan {
    static readonly UTF8Encoding Utf8 = new UTF8Encoding(false, false);

    public static byte[] ReadAll(ZipArchiveEntry entry) {
        using (var s = entry.Open()) {
            long len = entry.Length;
            if (len > 0 && len < int.MaxValue) {
                var buf = new byte[len];
                int off = 0;
                while (off < buf.Length) { int n = s.Read(buf, off, buf.Length - off); if (n <= 0) break; off += n; }
                if (off == buf.Length && s.ReadByte() < 0) return buf;
            }
            using (var ms = new MemoryStream()) { s.CopyTo(ms); return ms.ToArray(); }
        }
    }

    // 文書の先頭を確かめる: UTF-8（BOM あり・なし）で、encoding の指定が UTF-8 か無い。DOCTYPE が無い
    static int CheckStart(byte[] b) {
        int i = 0;
        if (b.Length >= 3 && b[0] == 0xEF && b[1] == 0xBB && b[2] == 0xBF) i = 3;
        if (b.Length >= 2 && (b[0] == 0xFE || b[0] == 0xFF)) return -1;
        if (b.Length >= i + 5 && b[i] == '<' && b[i + 1] == '?') {
            int end = IndexOf(b, i, "?>");
            if (end < 0) return -1;
            string decl = Encoding.ASCII.GetString(b, i, end - i).ToLowerInvariant();
            int e = decl.IndexOf("encoding");
            if (e >= 0) {
                string rest = decl.Substring(e);
                if (rest.IndexOf("utf-8") < 0 && rest.IndexOf("utf8") < 0) return -1;
            }
            i = end + 2;
        }
        if (IndexOf(b, i, "<!DOCTYPE") >= 0 || IndexOf(b, i, "<![CDATA[") >= 0) return -1;
        return i;
    }

    static int IndexOf(byte[] b, int start, string ascii) {
        int n = ascii.Length;
        byte first = (byte)ascii[0];
        for (int i = start; i <= b.Length - n; i++) {
            if (b[i] != first) continue;
            int k = 1;
            while (k < n && b[i + k] == (byte)ascii[k]) k++;
            if (k == n) return i;
        }
        return -1;
    }

    // 文字の範囲を文字列にする。実体参照を戻し、改行を LF にそろえる
    static string Text(byte[] b, int start, int end) {
        bool plain = true;
        for (int i = start; i < end; i++) { byte c = b[i]; if (c == '&' || c == '\r') { plain = false; break; } }
        if (plain) return Utf8.GetString(b, start, end - start);
        var sb = new StringBuilder(end - start);
        int run = start;
        for (int i = start; i < end; i++) {
            byte c = b[i];
            if (c != '&' && c != '\r') continue;
            if (i > run) sb.Append(Utf8.GetString(b, run, i - run));
            if (c == '\r') {
                sb.Append('\n');
                if (i + 1 < end && b[i + 1] == '\n') i++;
                run = i + 1;
                continue;
            }
            int semi = -1;
            for (int k = i + 1; k < end && k < i + 12; k++) if (b[k] == ';') { semi = k; break; }
            if (semi < 0) throw new FormatException("実体参照が閉じていない");
            string name = Encoding.ASCII.GetString(b, i + 1, semi - i - 1);
            switch (name) {
                case "amp": sb.Append('&'); break;
                case "lt": sb.Append('<'); break;
                case "gt": sb.Append('>'); break;
                case "quot": sb.Append('"'); break;
                case "apos": sb.Append('\''); break;
                default:
                    if (name.Length > 1 && name[0] == '#') {
                        int code = name[1] == 'x' || name[1] == 'X'
                            ? int.Parse(name.Substring(2), NumberStyles.HexNumber, CultureInfo.InvariantCulture)
                            : int.Parse(name.Substring(1), CultureInfo.InvariantCulture);
                        sb.Append(char.ConvertFromUtf32(code));
                    } else throw new FormatException("知らない実体参照: " + name);
                    break;
            }
            i = semi;
            run = semi + 1;
        }
        if (end > run) sb.Append(Utf8.GetString(b, run, end - run));
        return sb.ToString();
    }

    // タグ 1 つを読む。b[i] は '<'。名前（接頭辞を除いた位置）・終わりのタグか・空のタグか・属性の範囲・タグの次の位置を返す
    struct Tag {
        public int NameStart, NameEnd, AttrStart, AttrEnd, Next;
        public bool Closing, Empty, Skip;
    }

    static bool ReadTag(byte[] b, int i, out Tag tag) {
        tag = new Tag();
        int n = b.Length;
        if (i + 1 >= n) return false;
        if (b[i + 1] == '!') {
            // コメント
            if (i + 3 < n && b[i + 2] == '-' && b[i + 3] == '-') {
                int e = IndexOf(b, i + 4, "-->");
                if (e < 0) return false;
                tag.Skip = true; tag.Next = e + 3; return true;
            }
            return false;
        }
        if (b[i + 1] == '?') {
            int e = IndexOf(b, i + 2, "?>");
            if (e < 0) return false;
            tag.Skip = true; tag.Next = e + 2; return true;
        }
        int p = i + 1;
        if (b[p] == '/') { tag.Closing = true; p++; }
        int nameStart = p;
        while (p < n && b[p] != ' ' && b[p] != '>' && b[p] != '/' && b[p] != '\t' && b[p] != '\r' && b[p] != '\n') {
            if (b[p] == ':') nameStart = p + 1;
            p++;
        }
        tag.NameStart = nameStart; tag.NameEnd = p;
        tag.AttrStart = p;
        // 属性の値の中の > を飛ばしてタグの終わりを探す
        byte quote = 0;
        while (p < n) {
            byte c = b[p];
            if (quote != 0) { if (c == quote) quote = 0; }
            else if (c == '"' || c == '\'') quote = c;
            else if (c == '>') break;
            p++;
        }
        if (p >= n) return false;
        tag.Empty = b[p - 1] == '/';
        tag.AttrEnd = tag.Empty ? p - 1 : p;
        tag.Next = p + 1;
        return true;
    }

    static bool NameIs(byte[] b, Tag t, string name) {
        int len = t.NameEnd - t.NameStart;
        if (len != name.Length) return false;
        for (int k = 0; k < len; k++) if (b[t.NameStart + k] != (byte)name[k]) return false;
        return true;
    }

    // 属性の値の範囲を探す（接頭辞は無視。xml:space は "space" を探すと xml: の接頭辞の付いたものに当たる）
    static bool Attr(byte[] b, Tag t, string name, out int vs, out int ve) {
        vs = ve = -1;
        int p = t.AttrStart, end = t.AttrEnd;
        while (p < end) {
            while (p < end && (b[p] == ' ' || b[p] == '\t' || b[p] == '\r' || b[p] == '\n')) p++;
            int ns = p;
            while (p < end && b[p] != '=' && b[p] != ' ') { if (b[p] == ':') ns = p + 1; p++; }
            int ne = p;
            while (p < end && b[p] != '"' && b[p] != '\'') p++;
            if (p >= end) return false;
            byte q = b[p]; int s = ++p;
            while (p < end && b[p] != q) p++;
            int e = p; p++;
            if (ne - ns == name.Length) {
                bool same = true;
                for (int k = 0; k < name.Length; k++) if (b[ns + k] != (byte)name[k]) { same = false; break; }
                if (same) { vs = s; ve = e; return true; }
            }
        }
        return false;
    }

    static string AttrText(byte[] b, Tag t, string name) {
        int s, e;
        return Attr(b, t, name, out s, out e) ? Text(b, s, e) : null;
    }

    static int AttrInt(byte[] b, Tag t, string name, int def) {
        int s, e;
        if (!Attr(b, t, name, out s, out e) || s == e) return def;
        int v = 0;
        for (int k = s; k < e; k++) { byte c = b[k]; if (c < '0' || c > '9') return int.Parse(Text(b, s, e), CultureInfo.InvariantCulture); v = v * 10 + (c - '0'); }
        return v;
    }

    // 種類の属性（t）は、よく出る値を同じ文字列にして、文字列を作らない
    static string AttrType(byte[] b, Tag t) {
        int s, e;
        if (!Attr(b, t, "t", out s, out e)) return null;
        int len = e - s;
        if (len == 1) { switch (b[s]) { case (byte)'s': return "s"; case (byte)'n': return "n"; case (byte)'b': return "b"; case (byte)'e': return "e"; case (byte)'d': return "d"; } }
        if (len == 3 && b[s] == 's' && b[s + 1] == 't' && b[s + 2] == 'r') return "str";
        if (len == 9 && b[s] == 'i') return "inlineStr";
        return Text(b, s, e);
    }

    static bool IsPreserve(byte[] b, Tag t) {
        int s, e;
        return Attr(b, t, "space", out s, out e) && e - s == 8 && b[s] == 'p';
    }

    static string Trim(string text, bool preserve) { return preserve ? text : text.Trim(' ', '\t', '\r', '\n'); }

    public static string[] SharedStrings(byte[] b) {
        int i = CheckStart(b);
        if (i < 0) return null;
        var list = new List<string>();
        var sb = new StringBuilder();
        bool inSi = false, inPh = false, inT = false, preserve = false;
        int textStart = -1;
        try {
            int n = b.Length;
            while (i < n) {
                if (b[i] != '<') {
                    int lt = Array.IndexOf(b, (byte)'<', i);
                    i = lt < 0 ? n : lt;
                    continue;
                }
                Tag t;
                if (!ReadTag(b, i, out t)) return null;
                if (t.Skip) { i = t.Next; continue; }
                if (NameIs(b, t, "si")) {
                    if (!t.Closing) { sb.Clear(); inSi = true; if (t.Empty) { list.Add(""); inSi = false; } }
                    else { list.Add(sb.ToString()); inSi = false; }
                } else if (NameIs(b, t, "rPh")) {
                    inPh = !t.Closing && !t.Empty;
                } else if (NameIs(b, t, "t")) {
                    if (!t.Closing) { inT = !t.Empty; preserve = IsPreserve(b, t); textStart = t.Next; }
                    else {
                        if (inSi && !inPh && inT && textStart >= 0) sb.Append(Trim(Text(b, textStart, i), preserve));
                        inT = false;
                    }
                }
                i = t.Next;
            }
        } catch (FormatException) { return null; }
        return list.ToArray();
    }

    static void ParseRef(byte[] b, int s, int e, out int row, out int col) {
        col = 0; row = 0; int k = s;
        while (k < e && ((b[k] >= 'A' && b[k] <= 'Z') || (b[k] >= 'a' && b[k] <= 'z'))) { col = col * 26 + ((b[k] & 0xDF) - 64); k++; }
        while (k < e) { row = row * 10 + (b[k] - '0'); k++; }
    }

    public static SheetInfo Sheet(byte[] b) {
        int i = CheckStart(b);
        if (i < 0) return null;
        var info = new SheetInfo();
        int row = 0, col = 0;
        Cell cur = null;
        bool inV = false, inIs = false, inT = false, inPh = false, preserve = false, hasV = false;
        int vStart = -1, tStart = -1;
        string vText = null;
        StringBuilder inl = null;
        try {
            int n = b.Length;
            while (i < n) {
                if (b[i] != '<') {
                    int lt = Array.IndexOf(b, (byte)'<', i);
                    i = lt < 0 ? n : lt;
                    continue;
                }
                Tag t;
                if (!ReadTag(b, i, out t)) return null;
                if (t.Skip) { i = t.Next; continue; }
                int len = t.NameEnd - t.NameStart;
                byte c0 = b[t.NameStart];
                if (len == 1 && c0 == 'c') {
                    if (!t.Closing) {
                        int rs, re;
                        if (Attr(b, t, "r", out rs, out re)) ParseRef(b, rs, re, out row, out col); else col++;
                        cur = new Cell { Row = row, Col = col, T = AttrType(b, t), S = AttrInt(b, t, "s", 0), Vm = AttrText(b, t, "vm") };
                        vText = null; hasV = false; inl = null;
                        if (t.Empty) { info.Cells.Add(cur); cur = null; }
                    } else if (cur != null) {
                        if (vText != null || cur.T != null) cur.V = vText ?? "";
                        if (cur.T == "str" && !hasV) cur.V = null;
                        if (cur.T == "inlineStr") cur.Inline = inl == null ? "" : inl.ToString();
                        info.Cells.Add(cur); cur = null;
                    }
                } else if (len == 1 && c0 == 'v') {
                    if (!t.Closing) { inV = !t.Empty; hasV = true; vStart = t.Next; }
                    else { if (inV && cur != null) vText = Text(b, vStart, i); inV = false; }
                } else if (len == 1 && c0 == 'f') {
                    if (!t.Closing && cur != null) cur.F = true;
                } else if (len == 1 && c0 == 't') {
                    if (!t.Closing) { inT = !t.Empty; preserve = IsPreserve(b, t); tStart = t.Next; }
                    else {
                        if (inIs && !inPh && inT) { if (inl == null) inl = new StringBuilder(); inl.Append(Trim(Text(b, tStart, i), preserve)); }
                        inT = false;
                    }
                } else if (NameIs(b, t, "row")) {
                    if (!t.Closing) { row = AttrInt(b, t, "r", row + 1); col = 0; }
                } else if (NameIs(b, t, "is")) {
                    inIs = !t.Closing && !t.Empty;
                } else if (NameIs(b, t, "rPh")) {
                    inPh = !t.Closing && !t.Empty;
                } else if (!t.Closing && !t.Empty && len >= 9 && (NameIs(b, t, "oddHeader") || NameIs(b, t, "oddFooter") || NameIs(b, t, "evenHeader") || NameIs(b, t, "evenFooter") || NameIs(b, t, "firstHeader") || NameIs(b, t, "firstFooter"))) {
                    info.HasHeaderFooter = true;
                } else if (NameIs(b, t, "sheetView") && !t.Closing) {
                    string z = AttrText(b, t, "showZeros"); if (z == "0" || z == "false") info.ShowZeros = false;
                    string f = AttrText(b, t, "showFormulas"); if (f == "1" || f == "true") info.ShowFormulas = true;
                }
                i = t.Next;
            }
        } catch (FormatException) { return null; }
        return info;
    }
}
}
