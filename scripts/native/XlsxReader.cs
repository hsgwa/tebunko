// .xlsx のブックの読み手（抽出の部品。取り込みは native.ps1 の readNativeXlsx を通して呼ぶ）。
//
// 作業フォルダにコピーしたブック（ZIP）の workbook.xml・styles.xml・共有文字列・シートを読み、今の取り込みと同じ字
// （Excel のテキスト保存（SaveAs の xlUnicodeText）を formatTsv で整えたもの）で、シートごとの TSV の中身を返す。セルの書式の再現は XlsxFormat.cs。
// 頼みの Display を真にすると、画面の表示の字の型（テキスト保存に Local:=True を付けた字）で返す。シートの出し方の規則は同じ。
// テキスト保存の規則（試験ブックと Excel の答え tests\testdata\xlsx_answers で確かめたもの）:
//   表示しているワークシートだけを出す（非表示・完全に非表示のシートと、グラフシートは出さない）。非表示の行と列・フィルタで隠れた行・
//   結合で隠れたセルの値も出す。ゼロを表示しないシートの 0 は空（3 つ目の区切りのある書式は、その区切りで出す）。,・"・タブ・改行を含むセルは " で囲み、中の " は "" にする。
//   セル内の改行は U+2028（formatTsv の replaceCellNewLine）。行末の空のセルと末尾の空行は落とす（途中の空行は行番号を保つため残す）。
//   共有文字列・文字のセル・シート名の _xHHHH_ は文字に戻す。xml:space="preserve" の無い <t> は前後の空白を落とす。ふりがな（rPh）は出さない。
//
// 今の字と同じになると確かめていないブックは、読まずに返す（Done = false と Reason。呼ぶ側はそのブックを Excel に回す）。Reason:
//   not-zip                     ZIP として開けない（旧形式・暗号化・壊れたもの）
//   strict                      Strict OOXML
//   malformed: <部品>           ブックの部品が無い・形が違う（セルの行が 1〜1,048,576・列が 1〜16,384 の外、スタイルの番号が cellXfs の外、セルより後ろで字の出し方を変える sheetView など）
//   size: part・size: total     部品 1 つか合計の大きさの上限を超えた（OfficeReader と同じ数え方）
//   size: text                  1 冊の読んだ字（シートの TSV の中身の字の数の合計）の上限を超えた（共有文字列を繰り返し指すと、部品の大きさによらず字が膨らむ）
//   xml depth                   XML の入れ子の上限を超えた
//   sheet-type: <種類>          表示しているシートが、ワークシートでもグラフシートでもない（マクロのシートなど）
//   hidden-active-sheet         作業中のシート（bookViews の activeTab。無ければ 1 枚目）が非表示（ほかの道具が作ったブック）
//   show-formulas               数式を表示するシート
//   no-cached-value             数式の結果が保存されていないセル（保存値が空の <v/>・<v></v> も。文字の数式の空は、Excel 以外の道具が作ったブックだけ）
//   rich-value                  値のメタデータのあるセル（vm。データ型・セル内の画像）
//   date-cell                   日付の型のセル（t="d"）
//   cell-type: <型>             知らない型のセル
//   unsupported-format: <部品>  確かめていない書式の部品（XlsxFormat.cs。システムの長い日付・時刻の形を直せなかったときの system:F800 などを含む）
//   locale: <名前>              画面の表示の字の型（頼みの Display）で、PC の地域の設定が日本語（ja-JP）でない
//   <例外の型名>: <文言>        そのほかの例外（壊れた XML・数でない値など）
// 揮発性の関数のセルと、Excel 以外の道具が作ったブック（開くと Excel が全部の数式を計算し直す）は、決まりどおり保存された値で読み、
// 数と印だけを返す（VolatileCells・ForeignCalc。今の字と違いうる例外として数える）。この印のあるブックも Done = true で返るので、
// 呼ぶ側は Done だけで決めず、必ず印を見て扱いを決める（数える・Excel に回すかを決める）。表示形式を変える条件付き書式（dxf の numFmt）は
// テキスト保存には効かないので読み、印だけを返す（ConditionalNumberFormat）。
//
// メモリ: シートは ZIP の部品から前から流して読み（部品を丸ごとの文字列にしない）、セルを読んだ順に TSV の行にする（全部のセルを持たない）。
// 行・列の順が乱れたシート（ほかの道具が作ったもの）だけは、全部のセルの字を持って並べ直す道で読み直す。持つのは、読んだ字と共有文字列の表と、
// 乱れたシートのセルの字だけ（1 冊の読んだ字には上限を置く）。
//
// 口は「頼みの入れ物」を 1 つ受け取り、「答えの入れ物」を 1 つ返す。ファイルは読むだけで、書かない。OS の地域の設定は読まない
// （システムの長い日付・時刻の形は頼みで受け取る）。静的な変数に書かない。スレッドを作らない。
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
    // 読む頼み
    public sealed class XlsxReadRequest
    {
        // 口の版（NativeInfo.Contract と同じ値）
        public int Contract;
        // 読むファイル（作業フォルダのコピー。長いパスの形でもよい）
        public string Path;
        // ZIP の部品 1 つの展開後の大きさの上限と、1 ファイルの合計の上限（バイト。office_reader.ps1 の zipPartMaxBytes・zipTotalMaxBytes）
        public long PartMaxBytes;
        public long TotalMaxBytes;
        // 1 冊の読んだ字（中身のあるシートの TSV の中身の字の数の合計）の上限。超えたら読まずに返す（Reason は size: text）。0 以下は上限なし
        public long TextMaxChars;
        // XML の要素の入れ子の上限（段。根の要素を 1 段と数える。office_reader.ps1 の xmlMaxDepth）
        public int XmlMaxDepth;
        // システムの長い日付（[$-F800]）と時刻（[$-F400]）の形。PC の地域の設定の .NET の形のまま（DateTimeFormatInfo の LongDatePattern・
        // LongTimePattern。例 yyyy'年'M'月'd'日'・H:mm:ss）。Excel の書式コードへの直しは C# が行う（XlsxNumberFormat.SystemCode）。
        // 空か、直せない形なら、その書式のセルが 1 つでもあるブックは読まない
        public string LongDatePattern;
        public string LongTimePattern;
        // 画面の表示の字の型で読むか（XlsxFormatRequest.Display と同じ。偽なら今の字の型）
        public bool Display;
        // PC の地域の設定の名前（CultureInfo.Name。例 ja-JP）。画面の表示の字の型は日本語の規則だけを持つので、Display のときに
        // ja-JP でなければ読まない（Reason は locale: <名前>。Excel の Local:=True は地域の設定に従うため、Excel に回して字をそろえる）
        public string CultureName;
    }

    // 読んだ答え
    public sealed class XlsxReadResult
    {
        // 読んだか。false なら Reason に読まなかった理由（上の一覧）。シートなどは空
        public bool Done;
        public string Reason;
        // 中身のあるシートの名前とTSV の中身（ブックのシートの順。formatTsv の後と同じ字で、末尾の改行は付けない。空のシートは入れない）
        public string[] SheetNames;
        public string[] SheetTexts;
        // 図形・コメント・スレッドのコメント・ヘッダー/フッター・グラフシートのどれかがある（図形などの読み手 readXlsxObjectUnits を呼ぶ）
        public bool NeedsObjectReader;
        // 字にしたセルの数
        public int Cells;
        // 揮発性の関数（RAND・NOW・TODAY・OFFSET・INDIRECT など）を使うセルの数（保存された値で読んだ）
        public int VolatileCells;
        // Excel 以外の道具が作ったブックか（docProps/app.xml の作ったアプリが Excel でない・calcPr が無い・calcId が無いか古い・
        // fullCalcOnLoad。Excel は開くと全部の数式を計算し直す。保存された値で読んだ）
        public bool ForeignCalc;
        // 表示形式を変える条件付き書式（dxf の numFmt）がある（テキスト保存には効かない）
        public bool ConditionalNumberFormat;
    }

    public static class XlsxReader
    {
        // 画面の表示の字の型が規則を持つ地域の設定
        const string JapaneseCulture = "ja-JP";

        public static XlsxReadResult Read(XlsxReadRequest request)
        {
            if (request == null)
            {
                throw new ArgumentNullException("request");
            }
            if (request.Contract != NativeInfo.Contract)
            {
                throw new ArgumentException("口の版が違います（頼み " + request.Contract + "・DLL " + NativeInfo.Contract + "）。", "request");
            }
            if (request.XmlMaxDepth <= 0)
            {
                throw new ArgumentException("XML の入れ子の上限は 1 以上です: " + request.XmlMaxDepth, "request");
            }
            if (request.Display && !string.Equals(request.CultureName, JapaneseCulture, StringComparison.OrdinalIgnoreCase))
            {
                return NotDone("locale: " + (request.CultureName ?? ""));
            }
            try
            {
                using (FileStream stream = new FileStream(request.Path, FileMode.Open, FileAccess.Read, FileShare.Read, 4096))
                {
                    ZipArchive zip;
                    try
                    {
                        // 中央ディレクトリは、部品の一覧を初めて見たときに読まれるので、ここで読ませて、ZIP として開けないものを見分ける
                        zip = new ZipArchive(stream, ZipArchiveMode.Read);
                        if (zip.Entries.Count == 0)
                        {
                            zip.Dispose();
                            return NotDone("malformed: workbook");
                        }
                    }
                    catch (InvalidDataException)
                    {
                        return NotDone("not-zip");
                    }
                    using (zip)
                    {
                        OfficePackage package = new OfficePackage(zip, request.PartMaxBytes, request.TotalMaxBytes, request.XmlMaxDepth);
                        return new XlsxBook(package, request.LongDatePattern, request.LongTimePattern, request.Display, request.TextMaxChars).Read();
                    }
                }
            }
            catch (OfficeFallbackException e)
            {
                return NotDone(e.Message);
            }
            catch (XlsxFormatUnsupportedException e)
            {
                return NotDone("unsupported-format: " + e.Part);
            }
            catch (Exception e)
            {
                return NotDone(e.GetType().Name + ": " + e.Message);
            }
        }

        private static XlsxReadResult NotDone(string reason)
        {
            XlsxReadResult result = new XlsxReadResult();
            result.Done = false;
            result.Reason = reason;
            result.SheetNames = new string[0];
            result.SheetTexts = new string[0];
            return result;
        }
    }

    // シートの 1 セル（読んだまま）
    internal sealed class XlsxCell
    {
        public int Row;
        public int Col;
        public int Style;
        public string Type;
        public string Value;
        public bool HasValue;
        public bool HasFormula;
        public bool Volatile;
        public string Inline;
        public string Vm;
    }

    // シート 1 枚の印（読んだまま。セルは読んだ順に XlsxSheetParser.Parse の受け手に渡し、ここには持たない）
    internal sealed class XlsxSheet
    {
        public bool ShowZeros = true;
        public bool ShowFormulas;
        public bool HasHeaderFooter;
    }

    // ブック 1 つの読み（呼び出しごとに作る）
    internal sealed class XlsxBook
    {
        const string NsMain = "http://schemas.openxmlformats.org/spreadsheetml/2006/main";
        const string NsStrict = "http://purl.oclc.org/ooxml/spreadsheetml/main";
        const string NsExtended = "http://schemas.openxmlformats.org/officeDocument/2006/extended-properties";
        // numFmt の formatCode16 の名前空間（x16r2）
        const string NsFormatCode16 = "http://schemas.microsoft.com/office/spreadsheetml/2015/02/main";
        // Excel 16 の calcId。これより前の版が保存したブックを開くと、Excel は全部の数式を計算し直す（tools\count_xlsx_formats.ps1 と同じ値）
        const long CurrentCalcId = 191029;
        const string VolatilePattern = @"\b(RAND|RANDBETWEEN|RANDARRAY|NOW|TODAY|CELL|INFO|INDIRECT|OFFSET)\s*\(";
        const string EscapePattern = "_x([0-9A-Fa-f]{4})_";

        readonly OfficePackage package;
        readonly string longDatePattern;
        readonly string longTimePattern;
        readonly bool display;
        readonly CultureInfo inv = CultureInfo.InvariantCulture;
        readonly XlsxReadResult result = new XlsxReadResult();
        readonly Regex volatileRegex = new Regex(VolatilePattern, RegexOptions.IgnoreCase | RegexOptions.CultureInvariant, TimeSpan.FromSeconds(5));
        readonly Regex escapeRegex = new Regex(EscapePattern, RegexOptions.CultureInvariant, TimeSpan.FromSeconds(5));
        readonly Dictionary<int, string> numFmts = new Dictionary<int, string>();
        // formatCode16 に元年（x-gannen）のある書式の番号
        readonly HashSet<int> gannenFmts = new HashSet<int>();
        readonly List<int> xfNumFmts = new List<int>();
        readonly Dictionary<int, string> codeByStyle = new Dictionary<int, string>();
        readonly long textMax;
        XlsxNumberFormat format;
        string sharedStringsPart;
        List<string> sharedStrings;
        // 読んだシートの TSV の中身の字の数の合計（1 冊の読んだ字の上限 textMax と比べる）
        long textChars;

        public XlsxBook(OfficePackage package, string longDatePattern, string longTimePattern, bool display, long textMax)
        {
            this.package = package;
            this.longDatePattern = longDatePattern;
            this.longTimePattern = longTimePattern;
            this.textMax = textMax;
            this.display = display;
        }

        public XlsxReadResult Read()
        {
            List<OfficeRelation> rootRels = ReadRootRelations();
            string workbookPart = FindRelation(rootRels, "/officeDocument") ?? "xl/workbook.xml";
            XmlElement workbook = LoadPart(workbookPart, "workbook");
            if (workbook.NamespaceURI == NsStrict)
            {
                throw new OfficeFallbackException("strict");
            }
            if (workbook.NamespaceURI != NsMain || workbook.LocalName != "workbook")
            {
                throw new OfficeFallbackException("malformed: workbook");
            }
            result.ForeignCalc = IsForeignCalc(workbook, FindRelation(rootRels, "/extended-properties"));
            Dictionary<string, OfficeRelation> rels = package.ReadRelations(workbookPart);
            string stylesPart = null;
            foreach (OfficeRelation rel in rels.Values)
            {
                if (EndsWith(rel.Type, "/styles")) stylesPart = rel.Target;
                if (EndsWith(rel.Type, "/sharedStrings")) sharedStringsPart = rel.Target;
            }
            ReadStyles(stylesPart);
            XmlElement pr = Child(workbook, "workbookPr");
            bool date1904 = pr != null && IsTrue(pr.GetAttribute("date1904"));
            format = new XlsxNumberFormat(date1904, XlsxNumberFormat.SystemCode(longDatePattern), XlsxNumberFormat.SystemCode(longTimePattern), display);
            List<string> names = new List<string>();
            List<string> texts = new List<string>();
            XmlElement sheets = Child(workbook, "sheets");
            int activeTab = ActiveTab(workbook);
            int index = -1;
            foreach (XmlElement sheet in Children(sheets, "sheet"))
            {
                index++;
                string state = sheet.GetAttribute("state");
                if (state == "hidden" || state == "veryHidden")
                {
                    // 作業中のシート（bookViews の activeTab。無ければ 1 枚目）が非表示のブックは、Excel のテキスト保存が非表示のシートも出す
                    // （ほかの道具が作ったブック）。確かめていないので読まない
                    if (index == activeTab) throw new OfficeFallbackException("hidden-active-sheet");
                    continue;
                }
                OfficeRelation rel;
                if (!rels.TryGetValue(sheet.GetAttribute("id", OfficeXml.NsRel), out rel))
                {
                    throw new OfficeFallbackException("malformed: sheet");
                }
                if (EndsWith(rel.Type, "/chartsheet"))
                {
                    result.NeedsObjectReader = true;
                    continue;
                }
                if (!EndsWith(rel.Type, "/worksheet"))
                {
                    throw new OfficeFallbackException("sheet-type: " + rel.Type.Substring(rel.Type.LastIndexOf('/') + 1));
                }
                string text = ReadSheetText(rel.Target);
                if (text.Length > 0)
                {
                    names.Add(Decode(sheet.GetAttribute("name")));
                    texts.Add(text);
                }
            }
            result.Done = true;
            result.Reason = "";
            result.SheetNames = names.ToArray();
            result.SheetTexts = texts.ToArray();
            return result;
        }

        // ---------------------------------------------------------------- ブックの部品

        // 作業中のシートの添字（bookViews の最初の workbookView の activeTab。無ければ 0 = 1 枚目。非表示のシートも数える）
        int ActiveTab(XmlElement workbook)
        {
            XmlElement view = Child(Child(workbook, "bookViews"), "workbookView");
            int tab;
            if (view == null || !int.TryParse(view.GetAttribute("activeTab"), NumberStyles.None, inv, out tab))
            {
                return 0;
            }
            return tab;
        }

        // _rels/.rels のリレーションシップ（外へのリンクは除く）
        List<OfficeRelation> ReadRootRelations()
        {
            List<OfficeRelation> rels = new List<OfficeRelation>();
            string xml = package.ReadEntry("_rels/.rels");
            if (xml == null)
            {
                return rels;
            }
            foreach (XmlNode node in OfficeXml.Load(xml, package.MaxDepth).GetElementsByTagName("Relationship", OfficeXml.NsPkgRel))
            {
                XmlElement el = (XmlElement)node;
                if (OfficeXml.Eq(el.GetAttribute("TargetMode"), "External"))
                {
                    continue;
                }
                OfficeRelation rel = new OfficeRelation();
                rel.Type = el.GetAttribute("Type");
                rel.Target = OfficePackage.ResolvePath("", el.GetAttribute("Target"));
                rels.Add(rel);
            }
            return rels;
        }

        static string FindRelation(List<OfficeRelation> rels, string typeSuffix)
        {
            foreach (OfficeRelation rel in rels)
            {
                if (EndsWith(rel.Type, typeSuffix)) return rel.Target;
            }
            return null;
        }

        // 部品の根の要素。部品が無ければ読まない（malformed: <名前>）
        XmlElement LoadPart(string part, string name)
        {
            string xml = package.ReadEntry(part);
            if (xml == null)
            {
                throw new OfficeFallbackException("malformed: " + name);
            }
            return OfficeXml.Load(xml, package.MaxDepth).DocumentElement;
        }

        // Excel 以外の道具が作ったブックか（開くと Excel が全部の数式を計算し直す。calcPr の見分けは tools\count_xlsx_formats.ps1 と同じ）
        bool IsForeignCalc(XmlElement workbook, string appPart)
        {
            string application = null;
            string appXml = appPart == null ? null : package.ReadEntry(appPart);
            if (appXml != null)
            {
                XmlElement props = OfficeXml.Load(appXml, package.MaxDepth).DocumentElement;
                foreach (XmlNode child in props.ChildNodes)
                {
                    if (child.LocalName == "Application" && child.NamespaceURI == NsExtended) application = child.InnerText;
                }
            }
            XmlElement calc = Child(workbook, "calcPr");
            long calcId;
            if (calc == null || !long.TryParse(calc.GetAttribute("calcId"), NumberStyles.None, inv, out calcId) || calcId < CurrentCalcId)
            {
                return true;
            }
            return IsTrue(calc.GetAttribute("fullCalcOnLoad")) || application != "Microsoft Excel";
        }

        // styles.xml の numFmts（番号 → 書式コード）と cellXfs（スタイルの番号 → numFmtId）。条件付き書式の dxf の numFmt があれば印を付ける
        void ReadStyles(string part)
        {
            string xml = part == null ? null : package.ReadEntry(part);
            if (xml == null)
            {
                return;
            }
            XmlElement styles = OfficeXml.Load(xml, package.MaxDepth).DocumentElement;
            foreach (XmlElement fmt in Children(Child(styles, "numFmts"), "numFmt"))
            {
                int id = int.Parse(fmt.GetAttribute("numFmtId"), NumberStyles.Integer, inv);
                numFmts[id] = fmt.GetAttribute("formatCode");
                // Excel 2016 以降の書式コード（formatCode16）に元年（x-gannen）があれば、Excel は「元年」と出す（formatCode には書かれない）
                if (fmt.GetAttribute("formatCode16", NsFormatCode16).IndexOf("x-gannen", StringComparison.OrdinalIgnoreCase) >= 0)
                {
                    gannenFmts.Add(id);
                }
            }
            foreach (XmlElement xf in Children(Child(styles, "cellXfs"), "xf"))
            {
                string id = xf.GetAttribute("numFmtId");
                xfNumFmts.Add(id.Length > 0 ? int.Parse(id, NumberStyles.Integer, inv) : 0);
            }
            foreach (XmlElement dxf in Children(Child(styles, "dxfs"), "dxf"))
            {
                if (Child(dxf, "numFmt") != null) result.ConditionalNumberFormat = true;
            }
        }

        // ---------------------------------------------------------------- シート

        // シート 1 枚を TSV の中身にする（formatTsv の後と同じ字。中身が無ければ空文字）。部品は前から流して読み、セルを読んだ順に TSV の行にする。
        // 行・列の順が乱れていたら（XlsxUnorderedException）、同じ部品を読み直して、全部のセルの字を持って並べ直す（XlsxRows）
        string ReadSheetText(string part)
        {
            int cells = result.Cells;
            int volatileCells = result.VolatileCells;
            string text;
            using (TextReader reader = package.OpenEntryReader(part, true))
            {
                if (reader == null)
                {
                    throw new OfficeFallbackException("malformed: sheet");
                }
                foreach (OfficeRelation rel in package.ReadRelations(part).Values)
                {
                    if (EndsWith(rel.Type, "/drawing") || EndsWith(rel.Type, "/comments") || EndsWith(rel.Type, "/threadedComment")) result.NeedsObjectReader = true;
                }
                try
                {
                    text = ParseSheet(reader, new XlsxTsvWriter(TextLeft()));
                }
                catch (XlsxUnorderedException)
                {
                    text = null;
                }
            }
            if (text == null)
            {
                // 読み直しで同じセルを数え直す
                result.Cells = cells;
                result.VolatileCells = volatileCells;
                using (TextReader reader = package.OpenEntryReader(part, false))
                {
                    text = ParseSheet(reader, new XlsxRows(TextLeft()));
                }
            }
            textChars += text.Length;
            return text;
        }

        // このシートで読んでよい字の数（1 冊の読んだ字の上限の残り。上限が無ければ long.MaxValue）
        long TextLeft()
        {
            return textMax > 0 ? textMax - textChars : long.MaxValue;
        }

        // シートの部品を読み、セルを読んだ順に字にして sink に渡し、sink の TSV の中身を返す
        string ParseSheet(TextReader reader, IXlsxRowSink sink)
        {
            XlsxSheet sheet = new XlsxSheetParser(reader, package.MaxDepth, volatileRegex).Parse(delegate (XlsxCell cell, XlsxSheet flags)
            {
                // 数式を表示するシート（sheetView はセルより前にある）は、セルを字にする前に止める
                if (flags.ShowFormulas)
                {
                    throw new OfficeFallbackException("show-formulas");
                }
                string text = CellText(cell, flags);
                if (cell.Volatile) result.VolatileCells++;
                if (text == null) return;
                result.Cells++;
                sink.Add(cell.Row, cell.Col, text);
            });
            if (sheet.HasHeaderFooter) result.NeedsObjectReader = true;
            if (sheet.ShowFormulas)
            {
                throw new OfficeFallbackException("show-formulas");
            }
            return sink.Finish();
        }

        // セル 1 つの字。値が無ければ null。今の字と同じになると確かめていないセルなら、ブックを読まない
        string CellText(XlsxCell cell, XlsxSheet sheet)
        {
            if (cell.Vm != null) throw new OfficeFallbackException("rich-value");
            // 数式の保存値が無いか空（<v/>・<v></v>。ほかの道具が書く）。文字の数式（t="str"）の空は、Excel が空の文字の結果をこの形で書くので読む。
            // ただし Excel 以外の道具が作ったブック（ForeignCalc）の文字の数式の空は、結果を保存しなかったものと見分けられないので回す
            if (cell.HasFormula && (!cell.HasValue || (cell.Value.Length == 0 && (cell.Type != "str" || result.ForeignCalc)))) throw new OfficeFallbackException("no-cached-value");
            switch (cell.Type)
            {
                case "s":
                    return format.FormatText(Decode(SharedString(int.Parse(cell.Value, NumberStyles.Integer, inv))), CodeOf(cell.Style));
                case "inlineStr":
                    return format.FormatText(Decode(cell.Inline ?? ""), CodeOf(cell.Style));
                case "str":
                    return format.FormatText(Decode(cell.Value), CodeOf(cell.Style));
                case "b":
                    // 真偽は文字と同じく文字の区切りの書式で出る（"["@"]" で [TRUE]、;;; で空、会計の書式で前後に空白）。
                    // 値は 1・0 のほか、XML の真偽の書き方 true・false も受け取る（ほかの道具が書く）
                    return format.FormatText(BoolText(cell.Value), CodeOf(cell.Style));
                case "e":
                    return cell.Value;
                case "d":
                    throw new OfficeFallbackException("date-cell");
                case null:
                case "n":
                    break;
                default:
                    throw new OfficeFallbackException("cell-type: " + cell.Type);
            }
            if (!cell.HasValue || cell.Value.Length == 0)
            {
                return null;
            }
            string code = CodeOf(cell.Style);
            // formatCode16 に元年（x-gannen）のある書式で、和暦の年が 1 になる値は、Excel が「元年」と出す（令和元年5月1日）。確かめていないので読まない。
            // ほかの値は formatCode と同じ字（令和7年1月1日）なので読む
            if (gannenFmts.Contains(cell.Style < xfNumFmts.Count ? xfNumFmts[cell.Style] : 0) && format.RendersEraYearOne(cell.Value, code))
            {
                throw new XlsxFormatUnsupportedException("gannen", "formatCode16 の元年（x-gannen）で和暦の年が 1");
            }
            double value;
            if (!sheet.ShowZeros && double.TryParse(cell.Value, NumberStyles.Float, inv, out value) && XlsxNumberFormat.IsZero(value))
            {
                // ゼロを表示しないシートでも、3 つ目の区切り（0 の区切り）のある書式は、その区切りで出す（0.00;-0.00;"ゼロ" で ゼロ）
                return format.HasZeroSection(code) ? format.FormatNumberCell(cell.Value, code) : "";
            }
            return format.FormatNumberCell(cell.Value, code);
        }

        // 真偽のセルの値の字（1・true は TRUE、0・false は FALSE）。ほかの値は確かめていないので読まない
        static string BoolText(string value)
        {
            if (value == "1" || value == "true") return "TRUE";
            if (value == "0" || value == "false") return "FALSE";
            throw new OfficeFallbackException("malformed: bool");
        }

        // スタイルの番号の書式コード（組み込みの書式は英語の定義。XlsxNumberFormat.ResolveCode）
        string CodeOf(int style)
        {
            string code;
            if (codeByStyle.TryGetValue(style, out code))
            {
                return code;
            }
            // スタイルの番号が cellXfs の外（styles.xml が無いのに番号がある、を含む）なら、Excel がどう扱うか確かめていないので読まない。
            // 番号の無いセル（0）は、cellXfs が無くても標準の書式
            if (style != 0 && style >= xfNumFmts.Count)
            {
                throw new OfficeFallbackException("malformed: styles");
            }
            int id = style < xfNumFmts.Count ? xfNumFmts[style] : 0;
            string custom;
            numFmts.TryGetValue(id, out custom);
            code = format.ResolveCode(id, custom);
            codeByStyle[style] = code;
            return code;
        }

        string SharedString(int index)
        {
            if (sharedStrings == null)
            {
                // 共有文字列の部品も前から流して読む（表の字は持つ）
                using (TextReader reader = sharedStringsPart == null ? null : package.OpenEntryReader(sharedStringsPart, true))
                {
                    sharedStrings = XlsxSheetParser.ReadSharedStrings(reader, package.MaxDepth);
                }
            }
            return sharedStrings[index];
        }

        // _xHHHH_ を文字に戻す
        string Decode(string text)
        {
            if (text == null || text.IndexOf("_x", StringComparison.Ordinal) < 0)
            {
                return text;
            }
            return escapeRegex.Replace(text, m => ((char)Convert.ToInt32(m.Groups[1].Value, 16)).ToString());
        }

        static bool IsTrue(string value)
        {
            return value == "1" || value == "true";
        }

        static bool EndsWith(string value, string suffix)
        {
            return value != null && value.EndsWith(suffix, StringComparison.Ordinal);
        }

        // 子の要素のうち、SpreadsheetML の名前空間で名前が name のもの（親が無ければ null）
        static XmlElement Child(XmlElement parent, string name)
        {
            List<XmlElement> found = Children(parent, name);
            return found.Count > 0 ? found[0] : null;
        }

        static List<XmlElement> Children(XmlElement parent, string name)
        {
            List<XmlElement> found = new List<XmlElement>();
            if (parent == null)
            {
                return found;
            }
            foreach (XmlNode child in parent.ChildNodes)
            {
                XmlElement el = child as XmlElement;
                if (el != null && el.LocalName == name && el.NamespaceURI == NsMain) found.Add(el);
            }
            return found;
        }
    }

    // シートの XML を読む（XmlReader で前から順に。DTD を禁じ、入れ子の上限を超えたら読まない）。セルは読んだ順に、1 つずつ受け手に渡す
    internal sealed class XlsxSheetParser
    {
        // Excel のシートの大きさ（行と列の番号の上限）
        const int MaxRow = 1048576;
        const int MaxCol = 16384;

        readonly TextReader text;
        readonly int maxDepth;
        readonly Regex volatileRegex;
        readonly XlsxSheet sheet = new XlsxSheet();
        readonly HashSet<string> volatileShared = new HashSet<string>(StringComparer.Ordinal);
        readonly StringBuilder value = new StringBuilder();
        readonly StringBuilder inline = new StringBuilder();
        readonly StringBuilder run = new StringBuilder();
        readonly StringBuilder formula = new StringBuilder();
        // 読み終えたセル（とシートの印）の受け手（Parse の引数）
        Action<XlsxCell, XlsxSheet> onCell;
        XlsxCell cell;
        string sharedIndex;
        int row;
        int col;
        bool inValue;
        bool inInline;
        bool inText;
        bool inPhonetic;
        bool inFormula;
        bool preserve;
        // セルを 1 つでも受け手に渡したか
        bool cellsSeen;

        public XlsxSheetParser(TextReader text, int maxDepth, Regex volatileRegex)
        {
            this.text = text;
            this.maxDepth = maxDepth;
            this.volatileRegex = volatileRegex;
        }

        // 部品の字を前から読む XmlReader（字の流れは呼ぶ側が閉じる）
        public static XmlReader NewReader(TextReader text)
        {
            XmlReaderSettings settings = new XmlReaderSettings();
            settings.DtdProcessing = DtdProcessing.Prohibit;
            settings.XmlResolver = null;
            settings.CheckCharacters = false;
            settings.IgnoreComments = true;
            return XmlReader.Create(text, settings);
        }

        static bool IsText(XmlNodeType type)
        {
            return type == XmlNodeType.Text || type == XmlNodeType.SignificantWhitespace || type == XmlNodeType.Whitespace || type == XmlNodeType.CDATA;
        }

        static string Trim(string text, bool preserve)
        {
            return preserve ? text : text.Trim(' ', '\t', '\r', '\n');
        }

        static void CheckDepth(XmlReader reader, int maxDepth)
        {
            if (reader.Depth >= maxDepth)
            {
                throw new OfficeFallbackException("xml depth");
            }
        }

        // 共有文字列（si ごとの文字。ふりがなは除き、preserve の無い <t> は前後の空白を落とす）。source が null（部品が無い）なら空
        public static List<string> ReadSharedStrings(TextReader source, int maxDepth)
        {
            List<string> list = new List<string>();
            if (source == null)
            {
                return list;
            }
            StringBuilder text = new StringBuilder();
            StringBuilder part = new StringBuilder();
            bool inT = false, inPh = false, keep = false;
            using (XmlReader reader = NewReader(source))
            {
                while (reader.Read())
                {
                    XmlNodeType type = reader.NodeType;
                    if (type == XmlNodeType.Element)
                    {
                        CheckDepth(reader, maxDepth);
                        string name = reader.LocalName;
                        bool empty = reader.IsEmptyElement;
                        if (name == "si") { text.Clear(); if (empty) list.Add(""); }
                        else if (name == "rPh") inPh = !empty;
                        else if (name == "t") { inT = !empty; keep = reader.GetAttribute("xml:space") == "preserve"; part.Clear(); }
                    }
                    else if (type == XmlNodeType.EndElement)
                    {
                        string name = reader.LocalName;
                        if (name == "si") list.Add(text.ToString());
                        else if (name == "rPh") inPh = false;
                        else if (name == "t") { if (!inPh) text.Append(Trim(part.ToString(), keep)); inT = false; }
                    }
                    else if (inT && !inPh && IsText(type)) part.Append(reader.Value);
                }
            }
            return list;
        }

        // シートを読み、読み終えたセルを 1 つずつ receiver に渡す（セルとその時までのシートの印。sheetView はセルより前にある）。シートの印を返す
        public XlsxSheet Parse(Action<XlsxCell, XlsxSheet> receiver)
        {
            onCell = receiver;
            using (XmlReader reader = NewReader(text))
            {
                while (reader.Read())
                {
                    XmlNodeType type = reader.NodeType;
                    if (type == XmlNodeType.Element)
                    {
                        CheckDepth(reader, maxDepth);
                        StartElement(reader);
                    }
                    else if (type == XmlNodeType.EndElement)
                    {
                        EndElement(reader.LocalName);
                    }
                    else if (IsText(type))
                    {
                        if (inValue) value.Append(reader.Value);
                        else if (inFormula) formula.Append(reader.Value);
                        else if (inInline && inText && !inPhonetic) run.Append(reader.Value);
                    }
                }
            }
            return sheet;
        }

        void StartElement(XmlReader reader)
        {
            bool empty = reader.IsEmptyElement;
            switch (reader.LocalName)
            {
                case "row":
                    string r = reader.GetAttribute("r");
                    if (r != null)
                    {
                        row = ParseRow(r);
                    }
                    else
                    {
                        CheckRow(row + 1);
                        row++;
                    }
                    col = 0;
                    break;
                case "c":
                    StartCell(reader, empty);
                    break;
                case "v":
                    inValue = !empty;
                    if (cell != null) cell.HasValue = true;
                    break;
                case "f":
                    StartFormula(reader, empty);
                    break;
                case "is": inInline = !empty; break;
                case "rPh": inPhonetic = !empty; break;
                case "t":
                    inText = !empty;
                    preserve = reader.GetAttribute("xml:space") == "preserve";
                    run.Clear();
                    break;
                case "oddHeader": case "oddFooter": case "evenHeader": case "evenFooter": case "firstHeader": case "firstFooter":
                    if (!empty) sheet.HasHeaderFooter = true;
                    break;
                case "sheetView":
                    bool hideZeros = reader.GetAttribute("showZeros") == "0" || reader.GetAttribute("showZeros") == "false";
                    bool showFormulas = reader.GetAttribute("showFormulas") == "1" || reader.GetAttribute("showFormulas") == "true";
                    // セルより後ろの sheetView（スキーマの順と違う。ほかの道具が作ったもの）が字の出し方を変えるなら、もう渡したセルに効かせられないので読まない
                    if (cellsSeen && (hideZeros || showFormulas)) throw new OfficeFallbackException("malformed: sheet");
                    if (hideZeros) sheet.ShowZeros = false;
                    if (showFormulas) sheet.ShowFormulas = true;
                    break;
            }
        }

        void StartCell(XmlReader reader, bool empty)
        {
            string r = reader.GetAttribute("r");
            if (r != null)
            {
                ParseRef(r);
            }
            else
            {
                col++;
                CheckCol();
                // 行の要素の外のセル（row が 0 のまま）も、行の番号の外として読まない
                CheckRow(row);
            }
            string s = reader.GetAttribute("s");
            cell = new XlsxCell();
            cell.Row = row;
            cell.Col = col;
            cell.Type = reader.GetAttribute("t");
            cell.Style = s != null ? int.Parse(s, NumberStyles.None, CultureInfo.InvariantCulture) : 0;
            cell.Vm = reader.GetAttribute("vm");
            value.Clear();
            inline.Clear();
            if (empty) EndCell();
        }

        // 数式。共有の数式（t="shared"）は、親（式の文字を持つセル）が揮発性なら、同じ si の子も揮発性として数える
        void StartFormula(XmlReader reader, bool empty)
        {
            if (cell == null) return;
            cell.HasFormula = true;
            sharedIndex = reader.GetAttribute("t") == "shared" ? reader.GetAttribute("si") : null;
            formula.Clear();
            inFormula = !empty;
            if (empty) EndFormula();
        }

        void EndFormula()
        {
            inFormula = false;
            if (cell == null) return;
            bool hit = formula.Length > 0 && volatileRegex.IsMatch(formula.ToString());
            if (sharedIndex != null)
            {
                if (hit) volatileShared.Add(sharedIndex);
                else if (formula.Length == 0 && volatileShared.Contains(sharedIndex)) hit = true;
            }
            cell.Volatile = cell.Volatile || hit;
        }

        void EndElement(string name)
        {
            switch (name)
            {
                case "v": inValue = false; break;
                case "f": EndFormula(); break;
                case "is": inInline = false; break;
                case "rPh": inPhonetic = false; break;
                case "t":
                    if (inInline && !inPhonetic) inline.Append(Trim(run.ToString(), preserve));
                    inText = false;
                    break;
                case "c":
                    EndCell();
                    break;
            }
        }

        void EndCell()
        {
            if (cell == null) return;
            if (cell.HasValue || cell.Type != null) cell.Value = value.ToString();
            if (cell.Type == "inlineStr") cell.Inline = inline.ToString();
            XlsxCell done = cell;
            cell = null;
            cellsSeen = true;
            onCell(done, sheet);
        }

        // セルの位置（A1 の形）
        void ParseRef(string r)
        {
            int i = 0;
            col = 0;
            while (i < r.Length && ((r[i] >= 'A' && r[i] <= 'Z') || (r[i] >= 'a' && r[i] <= 'z')))
            {
                col = col * 26 + (char.ToUpperInvariant(r[i]) - 'A' + 1);
                i++;
                CheckCol();
            }
            if (i == 0)
            {
                throw new OfficeFallbackException("malformed: sheet");
            }
            row = ParseRow(r.Substring(i));
        }

        // 行の番号（1〜1,048,576。Excel のシートの大きさ）。外なら読まない（大きな番号の 1 セルで、空の行を数十億作らないため）
        static int ParseRow(string text)
        {
            int value;
            if (!int.TryParse(text, NumberStyles.None, CultureInfo.InvariantCulture, out value))
            {
                throw new OfficeFallbackException("malformed: sheet");
            }
            CheckRow(value);
            return value;
        }

        static void CheckRow(int value)
        {
            if (value < 1 || value > MaxRow)
            {
                throw new OfficeFallbackException("malformed: sheet");
            }
        }

        // 列の番号（1〜16,384。Excel のシートの大きさ）
        void CheckCol()
        {
            if (col > MaxCol)
            {
                throw new OfficeFallbackException("malformed: sheet");
            }
        }
    }

    // 字にしたセルの受け手。セルを読んだ順に Add し、Finish で TSV の中身（テキスト保存 → formatTsv と同じ字）を返す
    internal interface IXlsxRowSink
    {
        void Add(int row, int col, string text);
        string Finish();
    }

    // セルの行・列の順が乱れていた（XlsxTsvWriter が投げる。シートを XlsxRows で読み直す合図）
    internal sealed class XlsxUnorderedException : Exception
    {
    }

    // セルを読んだ順に TSV の行にする（全部のセルを持たない）。持つのは書いた字と、今の行と、まだ書いていない空白だけの行だけ。
    // 字は XlsxRows.ToTsv と同じ（行は 1 行目から、無い行は空の行。列は A 列から、間の空のセルはタブ。行末のタブと、末尾の空白だけの行は落とす）。
    // 前の行より前の行・同じ行の前の列か同じ列のセルが来たら XlsxUnorderedException（並べ直しは XlsxRows が行う）。
    // 書いた字・まだ書いていない空白だけの行・今の行の字の合計が maxChars を超えたら size: text（行末のタブや末尾の空白だけの行など、
    // 最後に落ちる字も数えるので、TSV が上限に収まるのに早めに止めることがある。Excel に回るだけで安全な側）
    internal sealed class XlsxTsvWriter : IXlsxRowSink
    {
        readonly StringBuilder output = new StringBuilder();
        // まだ書いていない、空白だけの行（区切りの CRLF を含めた形）。後ろに中身のある行が来たら書き、来なければ捨てる
        readonly StringBuilder pending = new StringBuilder();
        readonly StringBuilder line = new StringBuilder();
        readonly long maxChars;
        // 書いた行とまだ書いていない行の数（次の行が何行目か - 1）
        int lines;
        // 今の行の番号（0 はまだ無い）と、今の行の最後のセルの列（0 はまだ無い）
        int row;
        int col;

        public XlsxTsvWriter(long maxChars)
        {
            this.maxChars = maxChars;
        }

        public void Add(int cellRow, int cellCol, string text)
        {
            if (cellRow != row)
            {
                if (cellRow < row)
                {
                    throw new XlsxUnorderedException();
                }
                if (row != 0)
                {
                    EndRow();
                }
                row = cellRow;
                col = 0;
                line.Clear();
            }
            else if (cellCol <= col)
            {
                throw new XlsxUnorderedException();
            }
            for (int c = Math.Max(col, 1); c < cellCol; c++)
            {
                line.Append('\t');
            }
            line.Append(XlsxRows.Quote(text));
            col = cellCol;
            CheckChars();
        }

        public string Finish()
        {
            if (row != 0)
            {
                EndRow();
            }
            return output.ToString();
        }

        // 今の行を、前の無い行（空の行）とともに書く。空白だけの行は、後ろに中身のある行が来るまで書かない
        void EndRow()
        {
            string text = line.ToString().TrimEnd('\t');
            bool blank = text.Trim().Length == 0;
            if (!blank)
            {
                output.Append(pending);
                pending.Clear();
            }
            StringBuilder target = blank ? pending : output;
            while (lines < row - 1)
            {
                if (lines > 0) target.Append("\r\n");
                lines++;
            }
            if (lines > 0) target.Append("\r\n");
            target.Append(text);
            lines++;
            line.Clear();
            CheckChars();
        }

        // 書いた字・まだ書いていない空白だけの行（共有文字列の空白を繰り返し指すと、ここが膨らむ）・今の行の字の合計を上限と比べる
        void CheckChars()
        {
            if ((long)output.Length + pending.Length + line.Length > maxChars)
            {
                throw new OfficeFallbackException("size: text");
            }
        }
    }

    // セルの字を行と列に並べ、テキスト保存 → formatTsv と同じ TSV の中身にする（全部のセルの字を持つ。行・列の順が乱れたシートを並べ直す道）。
    // 字の数の合計が maxChars を超えたら size: text
    internal sealed class XlsxRows : IXlsxRowSink
    {
        // セル内の改行の代わりの文字（U+2028。scripts\shared\core\text.ps1 の cellNewLine）
        const char CellNewLine = (char)0x2028;

        readonly List<int> rowNumbers = new List<int>();
        readonly List<List<KeyValuePair<int, string>>> rowCells = new List<List<KeyValuePair<int, string>>>();
        readonly long maxChars;
        // 持ったセルの囲んだ字の数の合計（タブと改行は入らない。上限を超えたら、並べ終える前に止める）
        long chars;
        bool ordered = true;

        public XlsxRows(long maxChars)
        {
            this.maxChars = maxChars;
        }

        public void Add(int row, int col, string text)
        {
            // 囲んだ字で持ち、その字の数で数える（同じ位置を上書きする重複のセルや、末尾で落ちる空白だけの行の字も数えるので、
            // TSV が上限に収まるのに早めに止めることがある。Excel に回るだけで安全な側）
            string quoted = Quote(text);
            chars += quoted.Length;
            if (chars > maxChars)
            {
                throw new OfficeFallbackException("size: text");
            }
            int last = rowNumbers.Count - 1;
            if (last < 0 || rowNumbers[last] != row)
            {
                if (last >= 0 && rowNumbers[last] > row) ordered = false;
                rowNumbers.Add(row);
                rowCells.Add(new List<KeyValuePair<int, string>>());
                last++;
            }
            List<KeyValuePair<int, string>> cells = rowCells[last];
            if (cells.Count > 0 && cells[cells.Count - 1].Key >= col) ordered = false;
            cells.Add(new KeyValuePair<int, string>(col, quoted));
        }

        public string ToTsv()
        {
            List<string> lines = new List<string>();
            foreach (KeyValuePair<int, List<KeyValuePair<int, string>>> row in SortedRows())
            {
                while (lines.Count < row.Key - 1) lines.Add("");
                StringBuilder line = new StringBuilder();
                int col = 1;
                foreach (KeyValuePair<int, string> cell in row.Value)
                {
                    while (col < cell.Key) { line.Append('\t'); col++; }
                    line.Append(cell.Value);
                }
                lines.Add(line.ToString().TrimEnd('\t'));
            }
            while (lines.Count > 0 && lines[lines.Count - 1].Trim().Length == 0)
            {
                lines.RemoveAt(lines.Count - 1);
            }
            return string.Join("\r\n", lines);
        }

        public string Finish()
        {
            string text = ToTsv();
            if (text.Length > maxChars)
            {
                throw new OfficeFallbackException("size: text");
            }
            return text;
        }

        // 行の順。ファイルの順が乱れていれば、同じ位置は後のセルを使い、行・列の順に並べ直す
        List<KeyValuePair<int, List<KeyValuePair<int, string>>>> SortedRows()
        {
            List<KeyValuePair<int, List<KeyValuePair<int, string>>>> rows = new List<KeyValuePair<int, List<KeyValuePair<int, string>>>>();
            if (ordered)
            {
                for (int i = 0; i < rowNumbers.Count; i++) rows.Add(new KeyValuePair<int, List<KeyValuePair<int, string>>>(rowNumbers[i], rowCells[i]));
                return rows;
            }
            SortedDictionary<int, SortedDictionary<int, string>> sorted = new SortedDictionary<int, SortedDictionary<int, string>>();
            for (int i = 0; i < rowNumbers.Count; i++)
            {
                SortedDictionary<int, string> cells;
                if (!sorted.TryGetValue(rowNumbers[i], out cells))
                {
                    cells = new SortedDictionary<int, string>();
                    sorted[rowNumbers[i]] = cells;
                }
                foreach (KeyValuePair<int, string> cell in rowCells[i]) cells[cell.Key] = cell.Value;
            }
            foreach (KeyValuePair<int, SortedDictionary<int, string>> pair in sorted)
            {
                rows.Add(new KeyValuePair<int, List<KeyValuePair<int, string>>>(pair.Key, new List<KeyValuePair<int, string>>(pair.Value)));
            }
            return rows;
        }

        // テキスト保存の囲み（,・"・タブ・改行を含むセルは " で囲み、中の " は ""）と、セル内の改行の置き換え
        internal static string Quote(string text)
        {
            if (text.IndexOfAny(new char[] { '"', '\t', '\r', '\n', ',' }) < 0)
            {
                return text;
            }
            string quoted = "\"" + text.Replace("\"", "\"\"") + "\"";
            return quoted.Replace("\r\n", CellNewLine.ToString()).Replace('\r', CellNewLine).Replace('\n', CellNewLine);
        }
    }
}
