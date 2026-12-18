// PoC: Excel の図形（グラフ・SmartArt を含む）・コメント・ヘッダー/フッターの文字を読む（製品の readXlsxObjectUnits の C# 版）。
// office_reader.ps1 の readXlsxObjectUnits・readXlsxShapeRows・readXmlLines（DrawingML の部分）・readChartText・readDiagramText・
// readXlsxCommentRows・getHeaderFooterLines・readXlsxHeaderFooterLines を、同じ規則・同じ XML の読み方（XmlDocument・XmlReader）で写した。
// ZIP の大きさの上限（zipPartMaxBytes など）と、読めなかった部品の記録は、PoC では持たない（読めなかったグラフ・SmartArt は空にする）。
using System;
using System.Collections.Generic;
using System.IO;
using System.IO.Compression;
using System.Text;
using System.Text.RegularExpressions;
using System.Xml;

namespace PocXlsx {

public class ObjectUnit {
    public string Place;
    public List<string> Lines = new List<string>();
}

public static class Objects {
    const string NsMain = "http://schemas.openxmlformats.org/spreadsheetml/2006/main";
    const string NsDrawing = "http://schemas.openxmlformats.org/drawingml/2006/main";
    const string NsSheetDrawing = "http://schemas.openxmlformats.org/drawingml/2006/spreadsheetDrawing";
    const string NsCompat = "http://schemas.openxmlformats.org/markup-compatibility/2006";
    const string NsRel = "http://schemas.openxmlformats.org/officeDocument/2006/relationships";
    const string NsPkgRel = "http://schemas.openxmlformats.org/package/2006/relationships";
    const string NsDiagram = "http://schemas.openxmlformats.org/drawingml/2006/diagram";
    const string NsChart = "http://schemas.openxmlformats.org/drawingml/2006/chart";
    const string NsOffice = "urn:schemas-microsoft-com:office:office";
    const string NsWord = "http://schemas.openxmlformats.org/wordprocessingml/2006/main";
    const string NsPresent = "http://schemas.openxmlformats.org/presentationml/2006/main";
    const string NsThreaded = "http://schemas.microsoft.com/office/spreadsheetml/2018/threadedcomments";
    static readonly string CellNewLine = ((char)0x2028).ToString();

    // ---- ZIP と XML（office_reader.ps1 の readZipEntry・newXmlDocument・readRelationships・resolveZipPath） ----

    static string ReadEntry(ZipArchive zip, string name) {
        var e = zip.GetEntry(name);
        if (e == null) return null;
        using (var r = new StreamReader(e.Open(), Encoding.UTF8, true)) return r.ReadToEnd();
    }

    static XmlDocument NewDoc(string xml) {
        var settings = new XmlReaderSettings { DtdProcessing = DtdProcessing.Prohibit, XmlResolver = null, CheckCharacters = false };
        using (var reader = XmlReader.Create(new StringReader(xml), settings)) {
            var doc = new XmlDocument { PreserveWhitespace = false };
            doc.Load(reader);
            return doc;
        }
    }

    static string ResolvePath(string baseDir, string target) {
        if (target.StartsWith("/")) return target.TrimStart('/');
        var parts = new List<string>();
        foreach (var p in (baseDir + "/" + target).Split('/')) {
            if (p == "..") { if (parts.Count > 0) parts.RemoveAt(parts.Count - 1); }
            else if (p != "" && p != ".") parts.Add(p);
        }
        return string.Join("/", parts);
    }

    // Id → (Type, Target)。外部を指すものは入れない
    static Dictionary<string, string[]> ReadRels(ZipArchive zip, string partName) {
        string dir = Path.GetDirectoryName(partName).Replace("\\", "/");
        string relsName = dir + "/_rels/" + Path.GetFileName(partName) + ".rels";
        var result = new Dictionary<string, string[]>(StringComparer.OrdinalIgnoreCase);
        string xml = ReadEntry(zip, relsName);
        if (xml == null) return result;
        var doc = NewDoc(xml);
        foreach (XmlElement rel in doc.GetElementsByTagName("Relationship", NsPkgRel)) {
            if (rel.GetAttribute("TargetMode") == "External") continue;
            result[rel.GetAttribute("Id")] = new[] { rel.GetAttribute("Type"), ResolvePath(dir, rel.GetAttribute("Target")) };
        }
        return result;
    }

    static bool TypeIs(string type, string suffix) {
        // PowerShell の -like "*/drawing"（大文字・小文字を区別しない）
        return type.EndsWith(suffix, StringComparison.OrdinalIgnoreCase);
    }

    // ---- readXmlLines（DrawingML。ページは数えない） ----

    class PFrame { public StringBuilder Text = new StringBuilder(); }
    class TrFrame { public List<string> Cells = new List<string>(); }
    public class XmlObject { public string Kind; public string RelId; }

    static List<string> ReadXmlLines(string xml, string ns, List<XmlObject> objects) {
        var lines = new List<string>();
        var pFrames = new List<PFrame>();
        var trFrames = new List<TrFrame>();
        var tcFrames = new List<PFrame>();
        bool inText = false;
        bool collect = objects != null;
        var settings = new XmlReaderSettings { DtdProcessing = DtdProcessing.Prohibit };
        using (var reader = XmlReader.Create(new StringReader(xml), settings)) {
            bool hasNode = reader.Read();
            while (hasNode) {
                var nodeType = reader.NodeType;
                if (nodeType == XmlNodeType.Element) {
                    string name = reader.LocalName, uri = reader.NamespaceURI;
                    bool isEmpty = reader.IsEmptyElement;
                    bool skip = (uri == NsCompat && name == "Fallback") || (uri == NsWord && name == "moveFrom") || (uri == ns && name == "rPr" && !isEmpty);
                    if (skip) { reader.Skip(); hasNode = !reader.EOF; continue; }
                    if (uri == ns) {
                        if (name == "p") { if (!isEmpty) pFrames.Add(new PFrame()); }
                        else if (name == "tr") { if (!isEmpty) trFrames.Add(new TrFrame()); }
                        else if (name == "tc") {
                            if (isEmpty) { if (trFrames.Count > 0) trFrames[trFrames.Count - 1].Cells.Add(""); }
                            else tcFrames.Add(new PFrame());
                        }
                        else if (name == "t") inText = !isEmpty;
                        else if (name == "tab" || name == "cr" || name == "noBreakHyphen") {
                            if (pFrames.Count > 0) pFrames[pFrames.Count - 1].Text.Append(name == "noBreakHyphen" ? "-" : " ");
                        } else if (name == "br") {
                            string breakType = reader.GetAttribute("type", ns);
                            if (breakType != "page" && breakType != "column") { if (pFrames.Count > 0) pFrames[pFrames.Count - 1].Text.Append(" "); }
                        }
                    } else if (collect && uri == NsOffice && name == "OLEObject") {
                        if (reader.GetAttribute("Type") == "Embed") objects.Add(new XmlObject { Kind = "embed", RelId = reader.GetAttribute("id", NsRel) });
                    } else if (collect && uri == NsDiagram && name == "relIds") {
                        objects.Add(new XmlObject { Kind = "diagram", RelId = reader.GetAttribute("dm", NsRel) });
                    } else if (collect && uri == NsChart && name == "chart") {
                        objects.Add(new XmlObject { Kind = "chart", RelId = reader.GetAttribute("id", NsRel) });
                    } else if (collect && uri == NsPresent && name == "oleObj") {
                        objects.Add(new XmlObject { Kind = "embed", RelId = reader.GetAttribute("id", NsRel) });
                    }
                } else if (nodeType == XmlNodeType.EndElement) {
                    if (reader.NamespaceURI == ns) {
                        string name = reader.LocalName;
                        string text = null;
                        if (name == "t") inText = false;
                        else if (name == "p") {
                            var p = pFrames[pFrames.Count - 1]; pFrames.RemoveAt(pFrames.Count - 1);
                            text = p.Text.ToString().Trim();
                        } else if (name == "tc") {
                            var cell = tcFrames[tcFrames.Count - 1]; tcFrames.RemoveAt(tcFrames.Count - 1);
                            if (trFrames.Count > 0) trFrames[trFrames.Count - 1].Cells.Add(cell.Text.ToString());
                        } else if (name == "tr") {
                            var row = trFrames[trFrames.Count - 1]; trFrames.RemoveAt(trFrames.Count - 1);
                            text = string.Join(tcFrames.Count > 0 ? " " : "\t", row.Cells).TrimEnd();
                        }
                        if (!string.IsNullOrEmpty(text)) {
                            if (tcFrames.Count > 0) {
                                var cell = tcFrames[tcFrames.Count - 1];
                                if (cell.Text.Length > 0) cell.Text.Append(" ");
                                cell.Text.Append(text);
                            } else lines.Add(text);
                        }
                    }
                } else if (inText && (nodeType == XmlNodeType.Text || nodeType == XmlNodeType.SignificantWhitespace || nodeType == XmlNodeType.Whitespace || nodeType == XmlNodeType.CDATA)) {
                    if (pFrames.Count > 0) pFrames[pFrames.Count - 1].Text.Append(reader.Value.Replace("\t", " ").Replace("\r", " ").Replace("\n", " "));
                }
                hasNode = reader.Read();
            }
        }
        return lines;
    }

    // ---- グラフ・SmartArt ----

    static List<string> ChartTxText(XmlElement parent) {
        var found = new List<string>();
        foreach (XmlNode child in parent.ChildNodes) {
            if (child.LocalName != "tx") continue;
            var el = child as XmlElement;
            if (el == null) break;
            foreach (XmlElement v in el.GetElementsByTagName("v", NsChart)) { string t = v.InnerText.Trim(); if (t != "") found.Add(t); }
            break;
        }
        return found;
    }

    static string ChartText(string xml) {
        var texts = new List<string>();
        var seen = new HashSet<string>(StringComparer.Ordinal);   // PowerShell の HashSet[string] は大文字小文字を区別する
        foreach (var line in ReadXmlLines(xml, NsDrawing, null)) if (seen.Add(line)) texts.Add(line);
        var doc = NewDoc(xml);
        foreach (XmlElement title in doc.GetElementsByTagName("title", NsChart)) foreach (var t in ChartTxText(title)) if (seen.Add(t)) texts.Add(t);
        foreach (XmlElement ser in doc.GetElementsByTagName("ser", NsChart)) foreach (var t in ChartTxText(ser)) if (seen.Add(t)) texts.Add(t);
        return string.Join(" ", texts);
    }

    static string ObjectText(ZipArchive zip, Dictionary<string, string[]> rels, XmlObject obj) {
        string[] rel;
        if (obj.RelId == null || !rels.TryGetValue(obj.RelId, out rel)) return "";
        string xml = ReadEntry(zip, rel[1]);
        if (xml == null) return "";
        if (obj.Kind == "diagram") return string.Join(" ", ReadXmlLines(xml, NsDrawing, null));
        return ChartText(xml);
    }

    // ---- 図形 ----

    class Shape { public int Row, Column, Order; public string Text; }

    public static string ToCellText(IList<string> lines) {
        string text = string.Join("\n", lines).Trim();
        if (text.IndexOfAny(new[] { '"', '\t', '\r', '\n' }) < 0) return text;
        text = Regex.Replace(text, "\r\n|\r|\n", CellNewLine).Replace("\"", "\"\"");
        return "\"" + text + "\"";
    }

    static List<Shape> ShapeRows(string xml, ZipArchive zip, string drawingPath) {
        var doc = NewDoc(xml);
        var rows = new List<Shape>();
        Dictionary<string, string[]> rels = null;
        foreach (XmlNode node in doc.DocumentElement.SelectNodes("//*")) {
            var anchor = node as XmlElement;
            if (anchor == null || anchor.NamespaceURI != NsSheetDrawing) continue;
            string ln = anchor.LocalName;
            if (!string.Equals(ln, "twoCellAnchor", StringComparison.OrdinalIgnoreCase) && !string.Equals(ln, "oneCellAnchor", StringComparison.OrdinalIgnoreCase) && !string.Equals(ln, "absoluteAnchor", StringComparison.OrdinalIgnoreCase)) continue;
            bool inFallback = false;
            for (var p = anchor.ParentNode; p != null; p = p.ParentNode) if (p.NamespaceURI == NsCompat && p.LocalName == "Fallback") { inFallback = true; break; }
            if (inFallback) continue;
            var objects = new List<XmlObject>();
            var lines = new List<string>(ReadXmlLines(anchor.OuterXml, NsDrawing, objects));
            foreach (var obj in objects) {
                if (obj.Kind != "chart" && obj.Kind != "diagram") continue;
                string text = "";
                try {
                    if (rels == null) rels = (zip != null && drawingPath != null) ? ReadRels(zip, drawingPath) : new Dictionary<string, string[]>();
                    text = ObjectText(zip, rels, obj);
                } catch (Exception) { text = ""; }
                if (text != "") lines.Add(text);
            }
            if (lines.Count == 0) continue;
            int row = 1, column = 1;
            var from = anchor.GetElementsByTagName("from", NsSheetDrawing);
            if (from.Count > 0) {
                var f = (XmlElement)from[0];
                row = 1 + int.Parse(f.GetElementsByTagName("row", NsSheetDrawing)[0].InnerText.Trim());
                column = 1 + int.Parse(f.GetElementsByTagName("col", NsSheetDrawing)[0].InnerText.Trim());
            }
            rows.Add(new Shape { Row = row, Column = column, Text = ToCellText(lines) });
        }
        return rows;
    }

    static string ColumnName(int number) {
        string name = "";
        while (number > 0) { number--; name = (char)(65 + number % 26) + name; number /= 26; }
        return name;
    }

    static void AddSortedShapes(List<ObjectUnit> units, string unitName, List<Shape> shapes) {
        for (int i = 0; i < shapes.Count; i++) shapes[i].Order = i;
        shapes.Sort((a, b) => a.Row != b.Row ? a.Row.CompareTo(b.Row) : a.Column != b.Column ? a.Column.CompareTo(b.Column) : a.Order.CompareTo(b.Order));
        var lines = new List<string>();
        foreach (var s in shapes) lines.Add(ColumnName(s.Column) + s.Row + "\t" + s.Text);
        if (lines.Count > 0) AddUnitLines(units, unitName, lines);
    }

    static void AddUnitLines(List<ObjectUnit> units, string name, List<string> lines) {
        var unit = units.Find(u => string.Equals(u.Place, name, StringComparison.Ordinal));   // OrderedDictionary は大文字小文字を区別する
        if (unit == null) { unit = new ObjectUnit { Place = name }; units.Add(unit); }
        unit.Lines.AddRange(lines);
    }

    // ---- コメント ----

    static readonly Regex CellRefRegex = new Regex(@"^\$?([A-Za-z]+)\$?(\d+)$");

    static int[] CellPosition(string r) {
        var m = CellRefRegex.Match(r);
        if (!m.Success) return new[] { 0, 0 };
        int column = 0;
        foreach (char ch in m.Groups[1].Value.ToUpperInvariant()) column = column * 26 + (ch - 'A' + 1);
        return new[] { int.Parse(m.Groups[2].Value), column };
    }

    static List<string> CommentLines(string commentsXml, List<string> threadedXmls) {
        var keys = new List<string>();
        var map = new Dictionary<string, string>(StringComparer.OrdinalIgnoreCase);   // [ordered]@{} は大文字小文字を区別しない
        foreach (var xml in threadedXmls) {
            if (string.IsNullOrEmpty(xml)) continue;
            var doc = NewDoc(xml);
            foreach (XmlElement c in doc.GetElementsByTagName("threadedComment", NsThreaded)) {
                string r = c.GetAttribute("ref");
                var parts = new List<string>();
                foreach (XmlElement t in c.GetElementsByTagName("text", NsThreaded)) parts.Add(t.InnerText);
                string text = string.Join("\n", parts);
                if (string.IsNullOrEmpty(r) || text.Trim() == "") continue;
                if (map.ContainsKey(r)) map[r] = map[r] + "\n" + text; else { map[r] = text; keys.Add(r); }
            }
        }
        if (!string.IsNullOrEmpty(commentsXml)) {
            var doc = NewDoc(commentsXml);
            foreach (XmlElement c in doc.GetElementsByTagName("comment", NsMain)) {
                string r = c.GetAttribute("ref");
                if (string.IsNullOrEmpty(r) || map.ContainsKey(r)) continue;
                var sb = new StringBuilder();
                foreach (XmlElement t in c.GetElementsByTagName("t", NsMain)) if (t.ParentNode.LocalName != "rPh") sb.Append(t.InnerText);
                string text = sb.ToString();
                if (text.Trim() != "") { map[r] = text; keys.Add(r); }
            }
        }
        var order = new List<KeyValuePair<int[], string>>();
        foreach (var k in keys) order.Add(new KeyValuePair<int[], string>(CellPosition(k), k));
        // Sort-Object の 2 つの鍵（行・列）。同じ位置は元の順を保つ
        var idx = new List<int>(); for (int i = 0; i < order.Count; i++) idx.Add(i);
        idx.Sort((a, b) => { int c = order[a].Key[0].CompareTo(order[b].Key[0]); if (c == 0) c = order[a].Key[1].CompareTo(order[b].Key[1]); return c != 0 ? c : a.CompareTo(b); });
        var lines = new List<string>();
        foreach (int i in idx) {
            string k = order[i].Value;
            lines.Add(k.Replace("$", "") + "\t" + ToCellText(Regex.Split(map[k], "\r\n|\r|\n")));
        }
        return lines;
    }

    // ---- ヘッダー・フッター ----

    static readonly Regex PageRegex = new Regex(@"^&P(?:[+-]\d+)?");
    static readonly Regex ColorRegex = new Regex(@"^&K(?:[0-9A-Fa-f]{6}|[0-9]{2}[+-][0-9]{3})");
    static readonly Regex SizeRegex = new Regex(@"^&\d{1,3}");

    public static List<string> HeaderFooterLines(string code) {
        var sections = new Dictionary<char, StringBuilder> { { 'L', new StringBuilder() }, { 'C', new StringBuilder() }, { 'R', new StringBuilder() } };
        var current = sections['C'];
        int i = 0, n = code.Length;
        while (i < n) {
            char ch = code[i];
            if (ch != '&' || i + 1 >= n) { current.Append(ch); i++; continue; }
            char next = code[i + 1];
            if (next == '&') { current.Append('&'); i += 2; }
            else if (next == 'L' || next == 'C' || next == 'R') { current = sections[next]; i += 2; }
            else if (next == 'P') { i += PageRegex.Match(code.Substring(i)).Length; }
            else if ("NDTZFAGBIUESXYOH".IndexOf(next) >= 0) { i += 2; }
            else if (next == '"') { int close = code.IndexOf('"', i + 2); if (close < 0) { current.Append('&'); i++; } else i = close + 1; }
            else if (next == 'K') { var m = ColorRegex.Match(code.Substring(i)); if (m.Success) i += m.Length; else { current.Append('&'); i++; } }
            else if (next >= '0' && next <= '9') { i += SizeRegex.Match(code.Substring(i)).Length; }
            else { current.Append('&'); i++; }
        }
        var lines = new List<string>();
        foreach (char key in new[] { 'L', 'C', 'R' }) {
            foreach (var part in Regex.Split(sections[key].ToString(), "\r\n|\r|\n")) {
                string text = part.Replace("\t", " ").Trim();
                if (text != "") lines.Add(ToCellText(new[] { text }));
            }
        }
        return lines;
    }

    static List<string> SheetHeaderFooter(XmlReader reader) {
        var texts = new Dictionary<string, string>(StringComparer.OrdinalIgnoreCase);
        bool differentFirst = false, differentOddEven = false;
        bool hasNode = reader.Read();
        while (hasNode) {
            if (reader.NodeType == XmlNodeType.Element && reader.NamespaceURI == NsMain) {
                if (reader.LocalName == "sheetData") { reader.Skip(); hasNode = !reader.EOF; continue; }
                if (reader.LocalName == "headerFooter") {
                    string df = reader.GetAttribute("differentFirst"), doe = reader.GetAttribute("differentOddEven");
                    differentFirst = df == "1" || string.Equals(df, "true", StringComparison.OrdinalIgnoreCase);
                    differentOddEven = doe == "1" || string.Equals(doe, "true", StringComparison.OrdinalIgnoreCase);
                    using (var sub = reader.ReadSubtree()) {
                        sub.Read();
                        bool hasChild = sub.Read();
                        while (hasChild) {
                            if (sub.NodeType == XmlNodeType.Element && sub.Depth == 1 && sub.NamespaceURI == NsMain) {
                                string childName = sub.LocalName;
                                texts[childName] = sub.ReadElementContentAsString();
                                hasChild = !sub.EOF;
                            } else hasChild = sub.Read();
                        }
                    }
                    break;
                }
            }
            hasNode = reader.Read();
        }
        var names = new List<string>();
        foreach (var kind in new[] { "Header", "Footer" }) {
            if (differentFirst) names.Add("first" + kind);
            names.Add("odd" + kind);
            if (differentOddEven) names.Add("even" + kind);
        }
        var lines = new List<string>();
        var seen = new HashSet<string>(StringComparer.Ordinal);
        foreach (var name in names) {
            string t;
            if (!texts.TryGetValue(name, out t)) continue;
            foreach (var line in HeaderFooterLines(t)) if (seen.Add(line)) lines.Add(line);
        }
        return lines;
    }

    static List<string> ReadSheetHeaderFooter(ZipArchive zip, string entryName, string xml) {
        var settings = new XmlReaderSettings { DtdProcessing = DtdProcessing.Prohibit };
        try {
            if (xml != null) { using (var r = XmlReader.Create(new StringReader(xml), settings)) return SheetHeaderFooter(r); }
            var e = zip.GetEntry(entryName);
            if (e == null) return new List<string>();
            using (var s = e.Open()) using (var r = XmlReader.Create(s, settings)) return SheetHeaderFooter(r);
        } catch (Exception) { return new List<string>(); }
    }

    // ---- 全体（readXlsxObjectUnits） ----

    public static List<ObjectUnit> ReadUnits(string path) {
        var units = new List<ObjectUnit>();
        var sheetHeaderFooters = new Dictionary<string, List<string>>(StringComparer.Ordinal);
        using (var fs = new FileStream(path, FileMode.Open, FileAccess.Read, FileShare.ReadWrite | FileShare.Delete))
        using (var zip = new ZipArchive(fs, ZipArchiveMode.Read, false)) {
            string workbookXml = ReadEntry(zip, "xl/workbook.xml");
            if (workbookXml == null) return units;
            var workbook = NewDoc(workbookXml);
            var workbookRels = ReadRels(zip, "xl/workbook.xml");
            foreach (XmlElement sheet in workbook.GetElementsByTagName("sheet", NsMain)) {
                string state = sheet.GetAttribute("state");
                if (string.Equals(state, "hidden", StringComparison.OrdinalIgnoreCase) || string.Equals(state, "veryHidden", StringComparison.OrdinalIgnoreCase)) continue;
                string[] rel;
                if (!workbookRels.TryGetValue(sheet.GetAttribute("id", NsRel), out rel)) continue;
                string sheetName = sheet.GetAttribute("name");
                if (TypeIs(rel[0], "/chartsheet")) {
                    string chartsheetXml = ReadEntry(zip, rel[1]);
                    if (chartsheetXml == null) continue;
                    var csShapes = new List<Shape>();
                    foreach (var csRel in ReadRels(zip, rel[1]).Values) {
                        if (!TypeIs(csRel[0], "/drawing")) continue;
                        string dx = ReadEntry(zip, csRel[1]);
                        if (dx != null) csShapes.AddRange(ShapeRows(dx, zip, csRel[1]));
                    }
                    AddSortedShapes(units, sheetName + "[図形]", csShapes);
                    var hf = ReadSheetHeaderFooter(zip, rel[1], chartsheetXml);
                    if (hf.Count > 0) AddUnitLines(units, sheetName + "[ヘッダー・フッター]", hf);
                    continue;
                }
                if (!TypeIs(rel[0], "/worksheet")) continue;
                var shapes = new List<Shape>();
                string commentsXml = null;
                var threaded = new List<string>();
                foreach (var sheetRel in ReadRels(zip, rel[1]).Values) {
                    if (!TypeIs(sheetRel[0], "/drawing") && !TypeIs(sheetRel[0], "/comments") && !TypeIs(sheetRel[0], "/threadedComment")) continue;
                    string x = ReadEntry(zip, sheetRel[1]);
                    if (x == null) continue;
                    if (TypeIs(sheetRel[0], "/drawing")) shapes.AddRange(ShapeRows(x, zip, sheetRel[1]));
                    else if (TypeIs(sheetRel[0], "/comments")) commentsXml = x;
                    else threaded.Add(x);
                }
                AddSortedShapes(units, sheetName + "[図形]", shapes);
                var comments = CommentLines(commentsXml, threaded);
                if (comments.Count > 0) AddUnitLines(units, sheetName + "[コメント]", comments);
                List<string> headerFooter;
                if (!sheetHeaderFooters.TryGetValue(rel[1], out headerFooter)) { headerFooter = ReadSheetHeaderFooter(zip, rel[1], null); sheetHeaderFooters[rel[1]] = headerFooter; }
                if (headerFooter.Count > 0) AddUnitLines(units, sheetName + "[ヘッダー・フッター]", headerFooter);
            }
        }
        return units;
    }
}
}
