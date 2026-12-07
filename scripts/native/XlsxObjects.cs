// Excel（.xlsx・.xlsm）のブックの図形・コメント・ヘッダー/フッターの読み手（抽出の部品。OfficeReader.Read の種類 "xlsx"）。
//
// scripts\shared\office\office_reader.ps1 の readXlsxObjectUnits と同じユニット（"<シート名>[図形]"・"<シート名>[コメント]"・
// "<シート名>[ヘッダー・フッター]" → 行の並び）を返す。規則の正本は PowerShell の読み手で、ここはその写し。2 つの読み手が同じ結果を出すことは、
// tests\tebunko\core\native_xlsx_objects.Tests.ps1 の表で守る。文字列の比べは OfficeReader.cs の説明と同じ。
//
// 読まずに返す（Done = false。呼ぶ側が PowerShell の読み手で読み直す）とき:
//   PowerShell の読み手が、読めなかった部品を記録する・例外にする入力（壊れた ZIP・XML、大きさ・入れ子・流れ読みの上限を超えた、
//   グラフ・SmartArt・ヘッダー/フッターの一部が読めないなど。記録と例外の文言は PowerShell の読み手が作る）と、PowerShell の hashtable・
//   Sort-Object の並びで結果が決まる形（1 つのシートに同じ種類のリレーションシップが 2 つ以上ある・コメントのセル番地の位置が重なる）、
//   数の書き方が PowerShell の [int] の変換に左右される形（図形の位置が数字だけで書かれていないなど）。
// 読む量の上限は PowerShell の読み手と同じ値（頼みで受け取る）を、同じ順で数える。シートの部品は文字列にせず流れで読み、sheetData は飛ばす。
using System;
using System.Collections.Generic;
using System.Globalization;
using System.IO;
using System.IO.Compression;
using System.Text;
using System.Text.RegularExpressions;
using System.Xml;

namespace Tebunko.Native
{
    internal static class XlsxObjectReader
    {
        private const string NsSheet = "http://schemas.openxmlformats.org/spreadsheetml/2006/main";
        private const string NsThreaded = "http://schemas.microsoft.com/office/spreadsheetml/2018/threadedcomments";
        private const string NsSheetDrawing = "http://schemas.openxmlformats.org/drawingml/2006/spreadsheetDrawing";
        // セル内の改行（scripts\shared\core\text.ps1 の cellNewLine。Excel のテキスト保存の改行の印）
        private const char CellNewLine = (char)0x2028;

        // 1 つのブックを読む間の状態（シートの流れ読みが読んだ合計と、シートの部品ごとのヘッダー・フッターの行）
        private sealed class BookState
        {
            public OfficePackage Package;
            public long StreamMax;
            public long StreamRead;
            public Dictionary<string, List<string>> HeaderFooters = new Dictionary<string, List<string>>(StringComparer.Ordinal);
        }

        // 図形 1 つ（左上のセルと文字。Order は XML の順）
        private sealed class ShapeRow
        {
            public int Row;
            public int Column;
            public string Text;
            public int Order;
        }

        // readXlsxObjectUnits の写し。streamMax はシートの流れ読みの上限（office_reader.ps1 の zipSheetStreamMaxBytes）
        public static OfficeUnits Read(OfficePackage package, long streamMax)
        {
            OfficeUnits units = new OfficeUnits();
            BookState state = new BookState();
            state.Package = package;
            state.StreamMax = streamMax;
            string workbookXml = package.ReadEntry("xl/workbook.xml");
            if (workbookXml == null)
            {
                return units;
            }
            XmlDocument workbook = OfficeXml.Load(workbookXml, package.MaxDepth);
            Dictionary<string, OfficeRelation> workbookRels = package.ReadRelations("xl/workbook.xml");
            foreach (XmlNode node in workbook.GetElementsByTagName("sheet", NsSheet))
            {
                XmlElement sheet = (XmlElement)node;
                if (OfficeXml.Eq(sheet.GetAttribute("state"), "hidden") || OfficeXml.Eq(sheet.GetAttribute("state"), "veryHidden"))
                {
                    continue;
                }
                OfficeRelation rel;
                if (!workbookRels.TryGetValue(sheet.GetAttribute("id", OfficeXml.NsRel), out rel))
                {
                    continue;
                }
                string sheetName = sheet.GetAttribute("name");
                if (Like(rel.Type, "/chartsheet"))
                {
                    ReadChartsheet(state, rel, sheetName, units);
                }
                else if (Like(rel.Type, "/worksheet"))
                {
                    ReadWorksheet(state, rel, sheetName, units);
                }
            }
            return units;
        }

        // -like "*<suffix>"（リレーションシップの種類の末尾）。比べ方（WildcardPattern）を ASCII の外まで写さないので、ASCII でなければ読み直す
        private static bool Like(string type, string suffix)
        {
            if (!OfficeXml.IsAscii(type))
            {
                throw new OfficeFallbackException("relation type");
            }
            return type.EndsWith(suffix, StringComparison.OrdinalIgnoreCase);
        }

        // 種類が「…<suffix>」のリレーションシップの先。無ければ null。2 つ以上あると、読む順が PowerShell の hashtable の並びで決まるので読み直す
        private static OfficeRelation OnlyOne(List<KeyValuePair<string, OfficeRelation>> rels, string suffix)
        {
            OfficeRelation found = null;
            foreach (KeyValuePair<string, OfficeRelation> pair in rels)
            {
                if (Like(pair.Value.Type, suffix))
                {
                    if (found != null)
                    {
                        throw new OfficeFallbackException("relation order: " + suffix);
                    }
                    found = pair.Value;
                }
            }
            return found;
        }

        // 表示のグラフシート: 図形の部品（absoluteAnchor のグラフ。セル番地は A1）と、ヘッダー・フッター
        private static void ReadChartsheet(BookState state, OfficeRelation rel, string sheetName, OfficeUnits units)
        {
            OfficePackage package = state.Package;
            string chartsheetXml = package.ReadEntry(rel.Target);
            if (chartsheetXml == null)
            {
                return;
            }
            List<ShapeRow> shapes = new List<ShapeRow>();
            OfficeRelation drawing = OnlyOne(package.ReadRelationList(rel.Target), "/drawing");
            if (drawing != null)
            {
                string xml = package.ReadEntry(drawing.Target);
                if (xml != null)
                {
                    shapes.AddRange(ReadShapeRows(package, xml, drawing.Target));
                }
            }
            AddSortedShapeLines(units, sheetName + "[図形]", shapes);
            List<string> headerFooter = ReadSheetHeaderFooter(state, rel.Target, chartsheetXml);
            if (headerFooter.Count > 0)
            {
                units.Add(sheetName + "[ヘッダー・フッター]", headerFooter);
            }
        }

        // 表示のワークシート: 図形・コメント・ヘッダー/フッター（関係のない部品は読まない）
        private static void ReadWorksheet(BookState state, OfficeRelation rel, string sheetName, OfficeUnits units)
        {
            OfficePackage package = state.Package;
            List<KeyValuePair<string, OfficeRelation>> sheetRels = package.ReadRelationList(rel.Target);
            OfficeRelation drawing = OnlyOne(sheetRels, "/drawing");
            OfficeRelation comments = OnlyOne(sheetRels, "/comments");
            OfficeRelation threaded = OnlyOne(sheetRels, "/threadedComment");
            List<ShapeRow> shapes = new List<ShapeRow>();
            string commentsXml = null;
            string threadedXml = null;
            // 読む順は PowerShell の読み手と違ってよい（読む部品の組が同じなので、上限を超えるかは同じ。超えたら読み直す）
            if (drawing != null)
            {
                string xml = package.ReadEntry(drawing.Target);
                if (xml != null)
                {
                    shapes.AddRange(ReadShapeRows(package, xml, drawing.Target));
                }
            }
            if (comments != null)
            {
                commentsXml = package.ReadEntry(comments.Target);
            }
            if (threaded != null)
            {
                threadedXml = package.ReadEntry(threaded.Target);
            }
            AddSortedShapeLines(units, sheetName + "[図形]", shapes);
            List<string> commentLines = ReadCommentLines(commentsXml, threadedXml, package.MaxDepth);
            if (commentLines.Count > 0)
            {
                units.Add(sheetName + "[コメント]", commentLines);
            }
            List<string> headerFooter;
            if (!state.HeaderFooters.TryGetValue(rel.Target, out headerFooter))
            {
                headerFooter = ReadSheetHeaderFooter(state, rel.Target, null);
                state.HeaderFooters.Add(rel.Target, headerFooter);
            }
            if (headerFooter.Count > 0)
            {
                units.Add(sheetName + "[ヘッダー・フッター]", headerFooter);
            }
        }

        // 図形の部品（xl/drawings/drawingN.xml）の図形ごとの文字（readXlsxShapeRows）。グループ化した図形は 1 つ。
        // テキストボックスの段落 → グラフ・SmartArt の文字（XML の順）の順に 1 つの図形にする。読めないグラフ・SmartArt があれば読み直す
        private static List<ShapeRow> ReadShapeRows(OfficePackage package, string xml, string drawingPath)
        {
            XmlDocument doc = OfficeXml.Load(xml, package.MaxDepth);
            List<ShapeRow> rows = new List<ShapeRow>();
            Dictionary<string, OfficeRelation> rels = null;
            foreach (XmlNode node in doc.DocumentElement.SelectNodes("//*"))
            {
                if (!IsAnchor(node) || IsInsideAnchorOrFallback(node))
                {
                    continue;
                }
                List<OfficeObject> objects = new List<OfficeObject>();
                List<string> lines = OfficeXml.Texts(OfficeXml.ReadLines(node, OfficeXml.NsDrawing, objects, package.MaxDepth));
                foreach (OfficeObject value in objects)
                {
                    if (value.Kind != "chart" && value.Kind != "diagram")
                    {
                        continue;
                    }
                    if (rels == null)
                    {
                        rels = package.ReadRelations(drawingPath);
                    }
                    string text = OfficeXml.ReadObjectText(package, rels, value);
                    if (!OfficeXml.Eq(text, ""))
                    {
                        lines.Add(text);
                    }
                }
                if (lines.Count == 0)
                {
                    continue;
                }
                // 位置をセルで持たない図形（absoluteAnchor）は A1 とする
                ShapeRow row = new ShapeRow();
                row.Row = 1;
                row.Column = 1;
                XmlNodeList from = ((XmlElement)node).GetElementsByTagName("from", NsSheetDrawing);
                if (from.Count > 0)
                {
                    XmlElement start = (XmlElement)from[0];
                    row.Row = 1 + ToInt(NodeTextOrEmpty(start.GetElementsByTagName("row", NsSheetDrawing)[0]));
                    row.Column = 1 + ToInt(NodeTextOrEmpty(start.GetElementsByTagName("col", NsSheetDrawing)[0]));
                }
                row.Text = ObjectCellText(lines);
                rows.Add(row);
            }
            return rows;
        }

        // 図形の位置（twoCellAnchor・oneCellAnchor・absoluteAnchor。名前は序数で大文字と小文字を区別せずに比べる。testSameName・testNameInList）
        private static bool IsAnchor(XmlNode node)
        {
            return string.Equals(node.NamespaceURI, NsSheetDrawing, StringComparison.OrdinalIgnoreCase) &&
                (string.Equals(node.LocalName, "twoCellAnchor", StringComparison.OrdinalIgnoreCase) ||
                 string.Equals(node.LocalName, "oneCellAnchor", StringComparison.OrdinalIgnoreCase) ||
                 string.Equals(node.LocalName, "absoluteAnchor", StringComparison.OrdinalIgnoreCase));
        }

        // 互換用の代替表示（mc:Fallback）の中か、図形の位置の中の図形の位置（外の図形の文字に含まれる）か
        private static bool IsInsideAnchorOrFallback(XmlNode anchor)
        {
            for (XmlNode node = anchor.ParentNode; node != null; node = node.ParentNode)
            {
                if ((OfficeXml.Eq(node.NamespaceURI, OfficeXml.NsCompat) && OfficeXml.Eq(node.LocalName, "Fallback")) || IsAnchor(node))
                {
                    return true;
                }
            }
            return false;
        }

        // readXmlNodeText（要素が無ければ空）
        private static string NodeTextOrEmpty(XmlNode node)
        {
            return node == null ? "" : OfficeXml.NodeText(node);
        }

        // PowerShell の [int]（文字列から）。空は 0。ASCII の数字だけの 9 桁までを数にし、ほかの書き方（空白・符号・小数・16 進・大きな数）は
        // PowerShell の変換の規則を写さずに読み直す
        private static int ToInt(string text)
        {
            if (text.Length == 0)
            {
                return 0;
            }
            if (text.Length > 9)
            {
                throw new OfficeFallbackException("number");
            }
            foreach (char c in text)
            {
                if (c < '0' || c > '9')
                {
                    throw new OfficeFallbackException("number");
                }
            }
            return int.Parse(text, NumberStyles.None, CultureInfo.InvariantCulture);
        }

        // 図形・コメントの文字を、Excel のテキスト保存と同じ形の 1 セルにする（toObjectCellText）
        private static string ObjectCellText(List<string> lines)
        {
            string text = string.Join("\n", lines).Trim();
            if (text.IndexOfAny(new char[] { '"', '\t', '\r', '\n' }) < 0)
            {
                return text;
            }
            text = Regex.Replace(text, "\r\n|\r|\n", CellNewLine.ToString(), RegexOptions.IgnoreCase, OfficeXml.RegexTimeout).Replace("\"", "\"\"");
            return "\"" + text + "\"";
        }

        // 改行（CRLF・CR・LF）で分ける（-split "\r\n|\r|\n"）
        private static List<string> SplitLines(string text)
        {
            return new List<string>(Regex.Split(text, "\r\n|\r|\n", RegexOptions.IgnoreCase, OfficeXml.RegexTimeout));
        }

        // 図形を、上の行から（同じ行は左から、同じセルは XML の順に）並べてユニットに加える（addSortedShapeLines）
        private static void AddSortedShapeLines(OfficeUnits units, string unitName, List<ShapeRow> shapes)
        {
            for (int i = 0; i < shapes.Count; i++)
            {
                shapes[i].Order = i;
            }
            shapes.Sort(delegate (ShapeRow a, ShapeRow b)
            {
                int byRow = a.Row.CompareTo(b.Row);
                if (byRow != 0)
                {
                    return byRow;
                }
                int byColumn = a.Column.CompareTo(b.Column);
                return byColumn != 0 ? byColumn : a.Order.CompareTo(b.Order);
            });
            List<string> lines = new List<string>(shapes.Count);
            foreach (ShapeRow shape in shapes)
            {
                lines.Add(ColumnName(shape.Column) + shape.Row.ToString(CultureInfo.InvariantCulture) + "\t" + shape.Text);
            }
            if (lines.Count > 0)
            {
                units.Add(unitName, lines);
            }
        }

        // 列番号を列名に（toColumnName。1 → A、27 → AA）
        private static string ColumnName(int number)
        {
            string name = "";
            while (number > 0)
            {
                number--;
                name = ((char)('A' + number % 26)).ToString() + name;
                number /= 26;
            }
            return name;
        }

        // コメントの 1 つ（セル番地・文字・並べる位置）
        private sealed class CommentRow
        {
            public string Ref;
            public string Text;
            public int Row;
            public int Column;
        }

        // コメント（メモ）とスレッド形式のコメントを、セルの順の "<セル番地><TAB><文字>" の行にする（readXlsxCommentRows と readXlsxObjectUnits の並べ方）。
        // スレッド形式のコメントがあるセルは、その文字（返信を含む）を使う。セル番地は CurrentCulture で大文字と小文字を区別せずに比べる（[ordered] と同じ）
        private static List<string> ReadCommentLines(string commentsXml, string threadedXml, int maxDepth)
        {
            List<CommentRow> rows = new List<CommentRow>();
            Dictionary<string, CommentRow> byRef = new Dictionary<string, CommentRow>(StringComparer.CurrentCultureIgnoreCase);
            if (!string.IsNullOrEmpty(threadedXml))
            {
                XmlDocument doc = OfficeXml.Load(threadedXml, maxDepth);
                foreach (XmlNode comment in doc.GetElementsByTagName("threadedComment", NsThreaded))
                {
                    if (OfficeXml.IsInside(comment, "threadedComment", NsThreaded))
                    {
                        continue;
                    }
                    string reference = ((XmlElement)comment).GetAttribute("ref");
                    string text = string.Join("\n", OfficeXml.ElementTexts(comment, "text", NsThreaded, null));
                    if (string.IsNullOrEmpty(reference) || OfficeXml.Eq(text.Trim(), ""))
                    {
                        continue;
                    }
                    CommentRow row;
                    if (byRef.TryGetValue(reference, out row))
                    {
                        row.Text += "\n" + text;
                    }
                    else
                    {
                        AddComment(rows, byRef, reference, text);
                    }
                }
            }
            if (!string.IsNullOrEmpty(commentsXml))
            {
                XmlDocument doc = OfficeXml.Load(commentsXml, maxDepth);
                foreach (XmlNode comment in doc.GetElementsByTagName("comment", NsSheet))
                {
                    string reference = ((XmlElement)comment).GetAttribute("ref");
                    if (string.IsNullOrEmpty(reference) || byRef.ContainsKey(reference) || OfficeXml.IsInside(comment, "comment", NsSheet))
                    {
                        continue;
                    }
                    // ふりがな（rPh）は読まない
                    string text = string.Join("", OfficeXml.ElementTexts(comment, "t", NsSheet, "rPh"));
                    if (!OfficeXml.Eq(text.Trim(), ""))
                    {
                        AddComment(rows, byRef, reference, text);
                    }
                }
            }
            return SortedCommentLines(rows);
        }

        private static void AddComment(List<CommentRow> rows, Dictionary<string, CommentRow> byRef, string reference, string text)
        {
            CommentRow row = new CommentRow();
            row.Ref = reference;
            row.Text = text;
            CellPosition(reference, out row.Row, out row.Column);
            rows.Add(row);
            byRef.Add(reference, row);
        }

        // セルの順（行、同じ行は列）に並べる。位置が同じセル番地が 2 つ以上あると、並びが PowerShell の Sort-Object で決まるので読み直す
        private static List<string> SortedCommentLines(List<CommentRow> rows)
        {
            List<CommentRow> sorted = new List<CommentRow>(rows);
            sorted.Sort(delegate (CommentRow a, CommentRow b)
            {
                int byRow = a.Row.CompareTo(b.Row);
                return byRow != 0 ? byRow : a.Column.CompareTo(b.Column);
            });
            List<string> lines = new List<string>(sorted.Count);
            for (int i = 0; i < sorted.Count; i++)
            {
                if (i > 0 && sorted[i - 1].Row == sorted[i].Row && sorted[i - 1].Column == sorted[i].Column)
                {
                    throw new OfficeFallbackException("comment order");
                }
                lines.Add(sorted[i].Ref.Replace("$", "") + "\t" + ObjectCellText(SplitLines(sorted[i].Text)));
            }
            return lines;
        }

        // セル番地（例 "AB12"）の行と列（getCellPosition。読めなければ 0, 0）。列の名前が 7 文字以上・行が 10 桁以上・ASCII でない数字は、
        // PowerShell の数の扱い（int を超えると double にする・[int] の変換）を写さずに読み直す
        private static void CellPosition(string reference, out int row, out int column)
        {
            row = 0;
            column = 0;
            Match m = Regex.Match(reference, "^\\$?([A-Za-z]+)\\$?(\\d+)$", RegexOptions.None, OfficeXml.RegexTimeout);
            if (!m.Success)
            {
                return;
            }
            string letters = m.Groups[1].Value;
            string digits = m.Groups[2].Value;
            if (letters.Length > 6)
            {
                throw new OfficeFallbackException("number");
            }
            foreach (char c in letters.ToUpperInvariant())
            {
                column = column * 26 + (c - 'A' + 1);
            }
            row = ToInt(digits);
        }

        // シート（ワークシート・グラフシート）のヘッダー・フッターの行（readXlsxSheetHeaderFooter）。xml を渡すと（グラフシート）その文字列を、
        // 渡さなければ ZIP の中の部品を流れで読む。流れ読みは、1 ファイルの合計の残りを超えたら止める（申告の大きさが残りを超える部品は開かない）。
        // 読めない（XML が壊れている・上限を超えたなど）ときは読み直す（PowerShell の読み手が、読めなかった部品として記録する）
        private static List<string> ReadSheetHeaderFooter(BookState state, string entryName, string xml)
        {
            XmlReaderSettings settings = new XmlReaderSettings();
            settings.DtdProcessing = DtdProcessing.Prohibit;
            settings.XmlResolver = null;
            if (!string.IsNullOrEmpty(xml))
            {
                using (XmlReader reader = XmlReader.Create(new StringReader(xml), settings))
                {
                    return ReadHeaderFooterLines(reader);
                }
            }
            ZipArchiveEntry entry = state.Package.Zip.GetEntry(entryName);
            if (entry == null)
            {
                return new List<string>();
            }
            long remaining = state.StreamMax - state.StreamRead;
            if (remaining <= 0 || entry.Length > remaining)
            {
                throw new OfficeFallbackException("size: sheet stream");
            }
            using (Stream inner = entry.Open())
            {
                XlsxLimitedStream stream = new XlsxLimitedStream(inner, remaining);
                try
                {
                    using (XmlReader reader = XmlReader.Create(stream, settings))
                    {
                        return ReadHeaderFooterLines(reader);
                    }
                }
                finally
                {
                    state.StreamRead += stream.ReadBytes;
                }
            }
        }

        // シートの XML から、ヘッダー・フッターの行（readXlsxHeaderFooterLines）。ヘッダー → フッター、それぞれ 先頭ページ（differentFirst のとき）→
        // 奇数（通常）→ 偶数（differentOddEven のとき）。同じ文字の行は 1 回だけ。sheetData は飛ばし、headerFooter を読んだら終わる
        private static List<string> ReadHeaderFooterLines(XmlReader reader)
        {
            Dictionary<string, string> texts = new Dictionary<string, string>(StringComparer.CurrentCultureIgnoreCase);
            bool differentFirst = false;
            bool differentOddEven = false;
            bool hasNode = reader.Read();
            while (hasNode)
            {
                if (reader.NodeType == XmlNodeType.Element && OfficeXml.Eq(reader.NamespaceURI, NsSheet))
                {
                    if (OfficeXml.Eq(reader.LocalName, "sheetData"))
                    {
                        reader.Skip();
                        hasNode = !reader.EOF;
                        continue;
                    }
                    if (OfficeXml.Eq(reader.LocalName, "headerFooter"))
                    {
                        differentFirst = IsOn(reader.GetAttribute("differentFirst"));
                        differentOddEven = IsOn(reader.GetAttribute("differentOddEven"));
                        ReadHeaderFooterTexts(reader, texts);
                        break;
                    }
                }
                hasNode = reader.Read();
            }

            List<string> names = new List<string>();
            foreach (string kind in new string[] { "Header", "Footer" })
            {
                if (differentFirst)
                {
                    names.Add("first" + kind);
                }
                names.Add("odd" + kind);
                if (differentOddEven)
                {
                    names.Add("even" + kind);
                }
            }
            List<string> lines = new List<string>();
            HashSet<string> seen = new HashSet<string>(StringComparer.Ordinal);
            foreach (string name in names)
            {
                string code;
                if (!texts.TryGetValue(name, out code))
                {
                    continue;
                }
                foreach (string line in HeaderFooterLines(code))
                {
                    if (seen.Add(line))
                    {
                        lines.Add(line);
                    }
                }
            }
            return lines;
        }

        // -in @("1", "true")
        private static bool IsOn(string value)
        {
            return OfficeXml.Eq(value, "1") || OfficeXml.Eq(value, "true");
        }

        // headerFooter の直下の要素（名前 → 書式コード付きの文字。後のもので上書き）
        private static void ReadHeaderFooterTexts(XmlReader reader, Dictionary<string, string> texts)
        {
            using (XmlReader sub = reader.ReadSubtree())
            {
                sub.Read();
                bool hasChild = sub.Read();
                while (hasChild)
                {
                    if (sub.NodeType == XmlNodeType.Element && sub.Depth == 1 && OfficeXml.Eq(sub.NamespaceURI, NsSheet))
                    {
                        string childName = sub.LocalName;
                        texts[childName] = sub.ReadElementContentAsString();
                        hasChild = !sub.EOF;
                    }
                    else
                    {
                        hasChild = sub.Read();
                    }
                }
            }
        }

        // ヘッダー・フッターの書式コード付きの文字を、検索する行の一覧にする（getHeaderFooterLines。規則は office_reader.ps1 の説明）。
        // PowerShell の文字の比べ（-eq・-cin・-ge）は、この規則で使う文字では序数と同じ。" の検索は PowerShell と同じく CurrentCulture
        private static List<string> HeaderFooterLines(string code)
        {
            StringBuilder left = new StringBuilder();
            StringBuilder center = new StringBuilder();
            StringBuilder right = new StringBuilder();
            StringBuilder current = center;
            Regex page = new Regex("\\G&P(?:[+-]\\d+)?", RegexOptions.None, OfficeXml.RegexTimeout);
            Regex color = new Regex("\\G&K(?:[0-9A-Fa-f]{6}|[0-9]{2}[+-][0-9]{3})", RegexOptions.None, OfficeXml.RegexTimeout);
            Regex size = new Regex("\\G&\\d{1,3}", RegexOptions.None, OfficeXml.RegexTimeout);
            int length = code.Length;
            int i = 0;
            while (i < length)
            {
                char ch = code[i];
                if (ch != '&' || i + 1 >= length)
                {
                    current.Append(ch);
                    i++;
                    continue;
                }
                char next = code[i + 1];
                if (next == '&')
                {
                    current.Append('&');
                    i += 2;
                }
                else if (next == 'L' || next == 'C' || next == 'R')
                {
                    current = next == 'L' ? left : (next == 'C' ? center : right);
                    i += 2;
                }
                else if (next == 'P')
                {
                    i += page.Match(code, i).Length;
                }
                else if ("NDTZFAGBIUESXYOH".IndexOf(next) >= 0)
                {
                    i += 2;
                }
                else if (next == '"')
                {
                    int close = code.IndexOf("\"", i + 2, StringComparison.CurrentCulture);
                    if (close < 0)
                    {
                        current.Append('&');
                        i++;
                    }
                    else
                    {
                        i = close + 1;
                    }
                }
                else if (next == 'K')
                {
                    Match m = color.Match(code, i);
                    if (m.Success)
                    {
                        i += m.Length;
                    }
                    else
                    {
                        current.Append('&');
                        i++;
                    }
                }
                else if (next >= '0' && next <= '9')
                {
                    i += size.Match(code, i).Length;
                }
                else
                {
                    current.Append('&');
                    i++;
                }
            }

            List<string> lines = new List<string>();
            foreach (StringBuilder section in new StringBuilder[] { left, center, right })
            {
                foreach (string part in SplitLines(section.ToString()))
                {
                    string text = part.Replace("\t", " ").Trim();
                    if (!OfficeXml.Eq(text, ""))
                    {
                        List<string> one = new List<string>();
                        one.Add(text);
                        lines.Add(ObjectCellText(one));
                    }
                }
            }
            return lines;
        }
    }

    // 読むだけの流れの包み。実際に読んだバイト数（展開後）を数え、上限を超えたら止める（office_reader.ps1 の LimitedReadStream と同じ）
    internal sealed class XlsxLimitedStream : Stream
    {
        private readonly Stream inner;
        private readonly long limit;
        public long ReadBytes;

        public XlsxLimitedStream(Stream inner, long limit)
        {
            this.inner = inner;
            this.limit = limit;
        }

        public override int Read(byte[] buffer, int offset, int count)
        {
            int n = inner.Read(buffer, offset, count);
            ReadBytes += n;
            if (ReadBytes > limit)
            {
                throw new OfficeFallbackException("size: sheet stream");
            }
            return n;
        }

        public override bool CanRead
        {
            get { return true; }
        }

        public override bool CanSeek
        {
            get { return false; }
        }

        public override bool CanWrite
        {
            get { return false; }
        }

        public override long Length
        {
            get { throw new NotSupportedException(); }
        }

        public override long Position
        {
            get { throw new NotSupportedException(); }
            set { throw new NotSupportedException(); }
        }

        public override void Flush()
        {
        }

        public override long Seek(long offset, SeekOrigin origin)
        {
            throw new NotSupportedException();
        }

        public override void SetLength(long value)
        {
            throw new NotSupportedException();
        }

        public override void Write(byte[] buffer, int offset, int count)
        {
            throw new NotSupportedException();
        }
    }
}
