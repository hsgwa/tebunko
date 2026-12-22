// Word（.docx・.docm）・PowerPoint（.pptx・.pptm）の文書の読み手（抽出の部品）。Excel（.xlsx・.xlsm）の図形・コメント・ヘッダー/フッターの読み手
// （種類 "xlsx"）は XlsxObjects.cs にある。
//
// scripts\shared\office\office_reader.ps1 の readDocxUnits・readPptxUnits と同じユニット（場所の名前 → 行の並び。場所は出てきた順）を返す。
// 規則の正本は PowerShell の読み手で、ここはその写し。2 つの読み手が同じ結果を出すことは、tests\tebunko\core\native_office.Tests.ps1 の表で守る。
// 文字列の比べは PowerShell と同じにする: -eq・-in は InvariantCulture の IgnoreCase（OfficeXml.Eq）、@{}（hashtable）のキーは
// CurrentCultureIgnoreCase、-match は Regex の IgnoreCase、HashSet は序数（大文字と小文字を区別する）。-like（リレーションシップの種類の末尾）は
// ASCII のときだけ C# で比べ、ASCII でなければ PowerShell の読み手で読み直す。
//
// 読まずに返す（Done = false。呼ぶ側が PowerShell の読み手で読み直す）とき:
//   埋め込み（PowerShell の office_embedded.ps1 が読む）・大きさの上限か XML の入れ子の上限を超えた（例外と、ログに書く中身は PowerShell の読み手が作る）・
//   壊れた入力（ZIP・XML。例外の文言は PowerShell の読み手が作る）・PowerShell の hashtable の並びに結果が左右される形
//   （1 つのスライドに同じ種類のリレーションシップが 2 つ以上あるなど）。どれも PowerShell の読み手が、今と同じ結果か例外にする。
// 読む量の上限は PowerShell の読み手と同じ値（頼みで受け取る）を、同じ順で数える。読んだ量で止まるので、巨大な入力でも時間が延びない。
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
    public sealed class OfficeReadRequest
    {
        // 口の版（NativeInfo.Contract と同じ値）
        public int Contract;
        // 読むファイル（作業フォルダのコピー。長いパスの形でもよい）
        public string Path;
        // "docx"（Word）・"pptx"（PowerPoint）・"xlsx"（Excel の図形・コメント・ヘッダー/フッター。XlsxObjects.cs）
        public string Kind;
        // ZIP の部品 1 つの展開後の大きさの上限と、1 ファイルの合計の上限（バイト。office_reader.ps1 の zipPartMaxBytes・zipTotalMaxBytes）
        public long PartMaxBytes;
        public long TotalMaxBytes;
        // XML の要素の入れ子の上限（段。根の要素を 1 段と数える。office_reader.ps1 の xmlMaxDepth）。超えた部品があれば読まずに返す
        public int XmlMaxDepth;
        // シートの部品を流れで読むときの、1 ファイルの合計の上限（バイト。office_reader.ps1 の zipSheetStreamMaxBytes）。"xlsx" だけが使い、1 以上が要る。超えたら読まずに返す
        public long SheetStreamMaxBytes;
    }

    // 読んだ答え
    public sealed class OfficeReadResult
    {
        // 読んだか。false なら Places・Lines は空で、Reason に読まなかった理由（調べ物のため）
        public bool Done;
        public string Reason;
        // 場所の名前（出てきた順）と、場所ごとの行
        public string[] Places;
        public string[][] Lines;
    }

    public static class OfficeReader
    {
        public static OfficeReadResult Read(OfficeReadRequest request)
        {
            if (request == null)
            {
                throw new ArgumentNullException("request");
            }
            if (request.Contract != NativeInfo.Contract)
            {
                throw new ArgumentException("口の版が違います（頼み " + request.Contract + "・DLL " + NativeInfo.Contract + "）。", "request");
            }
            bool word = string.Equals(request.Kind, "docx", StringComparison.Ordinal);
            bool book = string.Equals(request.Kind, "xlsx", StringComparison.Ordinal);
            if (!word && !book && !string.Equals(request.Kind, "pptx", StringComparison.Ordinal))
            {
                throw new ArgumentException("種類は docx・pptx・xlsx のどれかです: " + request.Kind, "request");
            }
            if (request.XmlMaxDepth <= 0)
            {
                throw new ArgumentException("XML の入れ子の上限は 1 以上です: " + request.XmlMaxDepth, "request");
            }
            if (book && request.SheetStreamMaxBytes <= 0)
            {
                // 0 のままだと、シートのある全部のブックを読まずに返し、DLL を使っていないことに気付けないため、引数の誤りにする
                throw new ArgumentException("シートの流れ読みの上限は 1 以上です: " + request.SheetStreamMaxBytes, "request");
            }
            try
            {
                using (FileStream stream = new FileStream(request.Path, FileMode.Open, FileAccess.Read, FileShare.Read, 4096))
                using (ZipArchive zip = new ZipArchive(stream, ZipArchiveMode.Read))
                {
                    OfficePackage package = new OfficePackage(zip, request.PartMaxBytes, request.TotalMaxBytes, request.XmlMaxDepth);
                    OfficeUnits units = word ? WordReader.Read(package) : (book ? XlsxObjectReader.Read(package, request.SheetStreamMaxBytes) : SlideReader.Read(package));
                    return units.ToResult();
                }
            }
            catch (OfficeFallbackException e)
            {
                return NotDone(e.Message);
            }
            catch (Exception e)
            {
                // 壊れた ZIP・XML・使えない文字のパスなど。どの例外でも、PowerShell の読み手が読み直して、今と同じ結果か例外にする
                return NotDone(e.GetType().Name + ": " + e.Message);
            }
        }

        private static OfficeReadResult NotDone(string reason)
        {
            OfficeReadResult result = new OfficeReadResult();
            result.Done = false;
            result.Reason = reason;
            result.Places = new string[0];
            result.Lines = new string[0][];
            return result;
        }
    }

    // PowerShell の読み手で読み直すときの印（理由を持つ）
    internal sealed class OfficeFallbackException : Exception
    {
        public OfficeFallbackException(string reason) : base(reason)
        {
        }
    }

    // 場所 → 行の並び（office_reader.ps1 の OrderedDictionary と addUnitLines。名前は大文字と小文字を区別する）
    internal sealed class OfficeUnits
    {
        private readonly List<string> names = new List<string>();
        private readonly Dictionary<string, List<string>> lines = new Dictionary<string, List<string>>(StringComparer.Ordinal);

        public bool Contains(string name)
        {
            return lines.ContainsKey(name);
        }

        public List<string> Get(string name)
        {
            List<string> found;
            if (!lines.TryGetValue(name, out found))
            {
                found = new List<string>();
                lines.Add(name, found);
                names.Add(name);
            }
            return found;
        }

        public void Add(string name, IEnumerable<string> values)
        {
            Get(name).AddRange(values);
        }

        public void Add(string name, string value)
        {
            Get(name).Add(value);
        }

        public OfficeReadResult ToResult()
        {
            OfficeReadResult result = new OfficeReadResult();
            result.Done = true;
            result.Reason = "";
            result.Places = names.ToArray();
            result.Lines = new string[names.Count][];
            for (int i = 0; i < names.Count; i++)
            {
                result.Lines[i] = lines[names[i]].ToArray();
            }
            return result;
        }
    }

    // リレーションシップ 1 つ
    internal sealed class OfficeRelation
    {
        public string Type;
        public string Target;
    }

    // 本文以外の文字の在りか（readXmlLines の $objects）
    internal sealed class OfficeObject
    {
        public string Kind;
        public int Page;
        public string Text;
        public string RelId;
        public string Id;
    }

    // 1 行（readXmlLines の @{ Page; Text }。Page は無いことがある）
    internal sealed class OfficeLine
    {
        public int? Page;
        public string Text;
    }

    // 開いた ZIP と、1 ファイルの読んだ量（office_reader.ps1 の readZipEntry・readRelationships・newXmlDocument）
    internal sealed class OfficePackage
    {
        private readonly ZipArchive zip;
        private readonly long partMax;
        private readonly long totalMax;
        private readonly int maxDepth;
        private long total;

        public OfficePackage(ZipArchive zip, long partMax, long totalMax, int maxDepth)
        {
            this.zip = zip;
            this.partMax = partMax;
            this.totalMax = totalMax;
            this.maxDepth = maxDepth;
        }

        public ZipArchive Zip
        {
            get { return zip; }
        }

        // XML の要素の入れ子の上限（段。OfficeReadRequest.XmlMaxDepth）
        public int MaxDepth
        {
            get { return maxDepth; }
        }

        // ZIP の中のファイルを文字列で返す。無ければ null。大きさの数え方と上限は readZipEntry と同じ（超えたら PowerShell の読み手で読み直す）
        public string ReadEntry(string name)
        {
            ZipArchiveEntry entry = zip.GetEntry(name);
            if (entry == null)
            {
                return null;
            }
            long length = Count(entry, true);
            // 申告の大きさぶんを先に確保しない（申告を偽った部品で大きな配列を作らない）。32 KB ずつ読み、読んだ分だけ積む。
            // 読む量は申告の大きさ + 1 バイトまでに絞り、その 1 バイトが読めたら中身がヘッダーの値より長い（偽りのヘッダー）
            byte[] buffer = new byte[32768];
            long budget = length + 1;
            long totalRead = 0;
            using (MemoryStream data = new MemoryStream())
            {
                using (Stream stream = entry.Open())
                {
                    while (totalRead < budget)
                    {
                        int read = stream.Read(buffer, 0, (int)Math.Min(buffer.Length, budget - totalRead));
                        if (read <= 0)
                        {
                            break;
                        }
                        totalRead += read;
                        if (totalRead > length)
                        {
                            throw new OfficeFallbackException("size: part");
                        }
                        data.Write(buffer, 0, read);
                    }
                }
                return Decode(data.GetBuffer(), (int)data.Length);
            }
        }

        // ZIP の中のファイルを、前から読む TextReader で返す（丸ごとの文字列を作らない。大きいシートを読むため）。無ければ null。
        // 大きさの数え方と上限・文字コードの見分けは ReadEntry と同じ（申告の大きさで部品と合計の上限を確かめ、申告より長い中身は size: part。
        // BOM 付き UTF-8・UTF-16 LE/BE を見分け、無ければ UTF-8）。countTotal が偽なら合計に足さない（同じ部品を読み直すとき）。呼ぶ側が閉じる
        public TextReader OpenEntryReader(string name, bool countTotal)
        {
            ZipArchiveEntry entry = zip.GetEntry(name);
            if (entry == null)
            {
                return null;
            }
            long length = Count(entry, countTotal);
            Stream stream = new BoundedEntryStream(entry.Open(), length);
            try
            {
                byte[] head = new byte[3];
                int count = 0;
                while (count < head.Length)
                {
                    int read = stream.Read(head, count, head.Length - count);
                    if (read <= 0)
                    {
                        break;
                    }
                    count += read;
                }
                Encoding encoding = new UTF8Encoding(false);
                int skip = 0;
                if (count >= 3 && head[0] == 0xEF && head[1] == 0xBB && head[2] == 0xBF)
                {
                    skip = 3;
                }
                else if (count >= 2 && head[0] == 0xFF && head[1] == 0xFE)
                {
                    encoding = new UnicodeEncoding(false, false);
                    skip = 2;
                }
                else if (count >= 2 && head[0] == 0xFE && head[1] == 0xFF)
                {
                    encoding = new UnicodeEncoding(true, false);
                    skip = 2;
                }
                return new StreamReader(new PrefixedStream(head, skip, count - skip, stream), encoding, false, 32768);
            }
            catch
            {
                stream.Dispose();
                throw;
            }
        }

        // 部品の申告の大きさを部品の上限と比べ、countTotal なら合計に足して合計の上限と比べる。申告の大きさを返す
        private long Count(ZipArchiveEntry entry, bool countTotal)
        {
            long length = entry.Length;
            if (length > partMax)
            {
                throw new OfficeFallbackException("size: part");
            }
            if (countTotal)
            {
                total += length;
                if (total > totalMax)
                {
                    throw new OfficeFallbackException("size: total");
                }
            }
            return length;
        }

        // readZipEntry と同じ規則で文字列にする（BOM 付き UTF-8・UTF-16 LE/BE を見分け、無ければ UTF-8）
        private static string Decode(byte[] data, int count)
        {
            if (count >= 3 && data[0] == 0xEF && data[1] == 0xBB && data[2] == 0xBF)
            {
                return Encoding.UTF8.GetString(data, 3, count - 3);
            }
            if (count >= 2 && data[0] == 0xFF && data[1] == 0xFE)
            {
                return Encoding.Unicode.GetString(data, 2, count - 2);
            }
            if (count >= 2 && data[0] == 0xFE && data[1] == 0xFF)
            {
                return Encoding.BigEndianUnicode.GetString(data, 2, count - 2);
            }
            return Encoding.UTF8.GetString(data, 0, count);
        }

        // .rels を読み、Id → リレーションシップ（Id は大文字と小文字を区別しない。PowerShell の hashtable と同じ）。
        // 並びは読んだ順（PowerShell の hashtable の並びとは違うので、並びに結果が左右される所では、呼ぶ側が数で確かめる）
        public List<KeyValuePair<string, OfficeRelation>> ReadRelationList(string partName)
        {
            string dir = DirectoryOf(partName).Replace("\\", "/");
            string relsName = dir + "/_rels/" + Path.GetFileName(partName) + ".rels";
            List<KeyValuePair<string, OfficeRelation>> result = new List<KeyValuePair<string, OfficeRelation>>();
            string xml = ReadEntry(relsName);
            if (xml == null)
            {
                return result;
            }
            XmlDocument doc = OfficeXml.Load(xml, maxDepth);
            Dictionary<string, int> index = new Dictionary<string, int>(StringComparer.CurrentCultureIgnoreCase);
            foreach (XmlNode node in doc.GetElementsByTagName("Relationship", OfficeXml.NsPkgRel))
            {
                XmlElement rel = (XmlElement)node;
                if (OfficeXml.Eq(rel.GetAttribute("TargetMode"), "External"))
                {
                    continue;
                }
                OfficeRelation value = new OfficeRelation();
                value.Type = rel.GetAttribute("Type");
                value.Target = ResolvePath(dir, rel.GetAttribute("Target"));
                string id = rel.GetAttribute("Id");
                int at;
                if (index.TryGetValue(id, out at))
                {
                    // 同じ Id は後のもので上書きする（hashtable と同じ。並びの位置は前のまま）
                    result[at] = new KeyValuePair<string, OfficeRelation>(result[at].Key, value);
                }
                else
                {
                    index.Add(id, result.Count);
                    result.Add(new KeyValuePair<string, OfficeRelation>(id, value));
                }
            }
            return result;
        }

        public Dictionary<string, OfficeRelation> ReadRelations(string partName)
        {
            Dictionary<string, OfficeRelation> map = new Dictionary<string, OfficeRelation>(StringComparer.CurrentCultureIgnoreCase);
            foreach (KeyValuePair<string, OfficeRelation> pair in ReadRelationList(partName))
            {
                map[pair.Key] = pair.Value;
            }
            return map;
        }

        // Path.GetDirectoryName（PowerShell の readRelationships と同じ。使えない文字では同じく例外）
        private static string DirectoryOf(string partName)
        {
            return Path.GetDirectoryName(partName);
        }

        // リレーションシップの Target（相対パス）を、ZIP の中のパスにする（resolveZipPath）
        public static string ResolvePath(string baseDir, string target)
        {
            if (target.StartsWith("/", StringComparison.Ordinal))
            {
                return target.TrimStart('/');
            }
            List<string> parts = new List<string>();
            foreach (string part in (baseDir + "/" + target).Split('/'))
            {
                if (part == "..")
                {
                    if (parts.Count > 0)
                    {
                        parts.RemoveAt(parts.Count - 1);
                    }
                }
                else if (part != "" && part != ".")
                {
                    parts.Add(part);
                }
            }
            return string.Join("/", parts);
        }
    }

    // ZIP の部品の中身を読む流れ（OfficePackage.OpenEntryReader）。申告の大きさ + 1 バイトまでしか読まず、その 1 バイトが読めたら
    // 中身がヘッダーの値より長い（偽りのヘッダー）ので size: part（ReadEntry と同じ）
    internal sealed class BoundedEntryStream : Stream
    {
        private readonly Stream inner;
        private readonly long length;
        private long position;

        public BoundedEntryStream(Stream inner, long length)
        {
            this.inner = inner;
            this.length = length;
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
            get { return position; }
            set { throw new NotSupportedException(); }
        }

        public override int Read(byte[] buffer, int offset, int count)
        {
            int read = inner.Read(buffer, offset, (int)Math.Min(count, length + 1 - position));
            position += read;
            if (position > length)
            {
                throw new OfficeFallbackException("size: part");
            }
            return read;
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

        protected override void Dispose(bool disposing)
        {
            if (disposing)
            {
                inner.Dispose();
            }
            base.Dispose(disposing);
        }
    }

    // 先に読んだバイト（BOM を見分けた残り）を返してから、元の流れを読む
    internal sealed class PrefixedStream : Stream
    {
        private readonly byte[] prefix;
        private readonly int prefixEnd;
        private readonly Stream inner;
        private int prefixPosition;

        public PrefixedStream(byte[] prefix, int offset, int count, Stream inner)
        {
            this.prefix = prefix;
            this.prefixPosition = offset;
            this.prefixEnd = offset + count;
            this.inner = inner;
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

        public override int Read(byte[] buffer, int offset, int count)
        {
            if (count == 0)
            {
                return 0;
            }
            if (prefixPosition < prefixEnd)
            {
                int copied = Math.Min(count, prefixEnd - prefixPosition);
                Array.Copy(prefix, prefixPosition, buffer, offset, copied);
                prefixPosition += copied;
                return copied;
            }
            return inner.Read(buffer, offset, count);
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

        protected override void Dispose(bool disposing)
        {
            if (disposing)
            {
                inner.Dispose();
            }
            base.Dispose(disposing);
        }
    }

    // XML の読み方（office_reader.ps1 の newXmlDocument・readXmlLines とその仲間）
    internal static class OfficeXml
    {
        public const string NsWord = "http://schemas.openxmlformats.org/wordprocessingml/2006/main";
        public const string NsDrawing = "http://schemas.openxmlformats.org/drawingml/2006/main";
        public const string NsPresent = "http://schemas.openxmlformats.org/presentationml/2006/main";
        public const string NsCompat = "http://schemas.openxmlformats.org/markup-compatibility/2006";
        public const string NsRel = "http://schemas.openxmlformats.org/officeDocument/2006/relationships";
        public const string NsPkgRel = "http://schemas.openxmlformats.org/package/2006/relationships";
        public const string NsDiagram = "http://schemas.openxmlformats.org/drawingml/2006/diagram";
        public const string NsChart = "http://schemas.openxmlformats.org/drawingml/2006/chart";
        public const string NsOffice = "urn:schemas-microsoft-com:office:office";

        // 正規表現の時間切れ（docs/design/structure/native.md「C# に置くもの」。切れたら PowerShell の読み手で読み直す）
        public static TimeSpan RegexTimeout
        {
            get { return TimeSpan.FromSeconds(5); }
        }

        // PowerShell の -eq・-in と同じ比べ（LanguagePrimitives.Equals。文字列は InvariantCulture で大文字と小文字を区別しない）。
        // 序数で同じなら真。両方 ASCII なら序数で大文字と小文字を区別しない比べ（InvariantCulture と同じ結果で速い）。
        // それ以外は InvariantCulture の IgnoreCase（ソフトハイフンなど、比べで無視される文字も PowerShell と同じに扱う）
        public static bool Eq(string a, string b)
        {
            if (string.Equals(a, b, StringComparison.Ordinal))
            {
                return true;
            }
            if (a == null || b == null)
            {
                return false;
            }
            if (IsAscii(a) && IsAscii(b))
            {
                return string.Equals(a, b, StringComparison.OrdinalIgnoreCase);
            }
            return string.Compare(a, b, CultureInfo.InvariantCulture, CompareOptions.IgnoreCase) == 0;
        }

        public static bool IsAscii(string value)
        {
            foreach (char c in value)
            {
                if (c > 0x7F)
                {
                    return false;
                }
            }
            return true;
        }

        // PowerPoint で読み飛ばすプレースホルダー（office_reader.ps1 の skipPlaceholderTypes）
        private static bool IsSkippedPlaceholder(string type)
        {
            return Eq(type, "sldNum") || Eq(type, "dt") || Eq(type, "hdr") || Eq(type, "ftr") || Eq(type, "sldImg");
        }

        private static bool In(string value, string[] list)
        {
            foreach (string item in list)
            {
                if (Eq(value, item))
                {
                    return true;
                }
            }
            return false;
        }

        // newXmlDocument と同じ（DTD を禁じ、文字の検査はせず、余白は詰める）。入れ子の上限（maxDepth 段）を超える要素があれば、
        // PowerShell の読み手で読み直す（assertXmlDepth と同じ XPath で探す。例外の文言は PowerShell の読み手が作る）
        public static XmlDocument Load(string xml, int maxDepth)
        {
            XmlReaderSettings settings = new XmlReaderSettings();
            settings.DtdProcessing = DtdProcessing.Prohibit;
            settings.XmlResolver = null;
            settings.CheckCharacters = false;
            using (XmlReader reader = XmlReader.Create(new StringReader(xml), settings))
            {
                XmlDocument doc = new XmlDocument();
                doc.PreserveWhitespace = false;
                doc.Load(reader);
                if (doc.SelectSingleNode(new StringBuilder().Insert(0, "/*", maxDepth + 1).ToString()) != null)
                {
                    throw new OfficeFallbackException("xml depth");
                }
                return doc;
            }
        }

        // 要素の中の文字（readXmlNodeText。InnerText と同じ文字を、再帰せずに集める）
        public static string NodeText(XmlNode node)
        {
            StringBuilder text = new StringBuilder();
            using (XmlNodeReader reader = new XmlNodeReader(node))
            {
                while (reader.Read())
                {
                    if (IsTextNode(reader.NodeType))
                    {
                        text.Append(reader.Value);
                    }
                }
            }
            return text.ToString();
        }

        // node の中（node 自身は除く）の、名前が localName・名前空間が ns（序数で比べる）の要素ごとの文字（readXmlElementTexts）。
        // 見つけた要素の中の同じ名前の要素は別に返さない。名前が skipName（大文字と小文字を区別しない）の要素の中は読まない
        public static List<string> ElementTexts(XmlNode node, string localName, string ns, string skipName)
        {
            List<string> texts = new List<string>();
            StringBuilder text = null;
            int openDepth = -1;
            using (XmlNodeReader reader = new XmlNodeReader(node))
            {
                bool hasNode = reader.Read();
                while (hasNode)
                {
                    XmlNodeType type = reader.NodeType;
                    if (text != null)
                    {
                        if (type == XmlNodeType.EndElement && reader.Depth == openDepth)
                        {
                            texts.Add(text.ToString());
                            text = null;
                        }
                        else if (IsTextNode(type))
                        {
                            text.Append(reader.Value);
                        }
                    }
                    else if (type == XmlNodeType.Element && reader.Depth > 0)
                    {
                        if (string.Equals(reader.LocalName, localName, StringComparison.Ordinal) && string.Equals(reader.NamespaceURI, ns, StringComparison.Ordinal))
                        {
                            if (reader.IsEmptyElement)
                            {
                                texts.Add("");
                            }
                            else
                            {
                                text = new StringBuilder();
                                openDepth = reader.Depth;
                            }
                        }
                        else if (!string.IsNullOrEmpty(skipName) && string.Equals(reader.LocalName, skipName, StringComparison.OrdinalIgnoreCase))
                        {
                            reader.Skip();
                            hasNode = !reader.EOF;
                            continue;
                        }
                    }
                    hasNode = reader.Read();
                }
            }
            return texts;
        }

        // 祖先に、名前が localName で名前空間が ns（null なら問わない）の要素があるか（testInsideElement と同じく、序数で大文字と小文字を区別せずに比べる）
        public static bool IsInside(XmlNode node, string localName, string ns)
        {
            for (XmlNode parent = node.ParentNode; parent != null; parent = parent.ParentNode)
            {
                if (string.Equals(parent.LocalName, localName, StringComparison.OrdinalIgnoreCase) && (ns == null || string.Equals(parent.NamespaceURI, ns, StringComparison.OrdinalIgnoreCase)))
                {
                    return true;
                }
            }
            return false;
        }

        private static bool IsTextNode(XmlNodeType type)
        {
            return type == XmlNodeType.Text || type == XmlNodeType.CDATA || type == XmlNodeType.Whitespace || type == XmlNodeType.SignificantWhitespace;
        }

        public static List<string> Texts(List<OfficeLine> lines)
        {
            List<string> texts = new List<string>(lines.Count);
            foreach (OfficeLine line in lines)
            {
                texts.Add(line.Text);
            }
            return texts;
        }

        public static List<OfficeLine> ReadLines(string xml, string ns, int maxDepth)
        {
            return ReadLines(xml, ns, "none", null, null, false, maxDepth);
        }

        // 読み込み済みの要素（とその中）を読む（readXmlLines の -node。OuterXml で文字列にし直さない）
        public static List<OfficeLine> ReadLines(XmlNode node, string ns, int maxDepth)
        {
            return ReadLines(node, ns, null, maxDepth);
        }

        // 読み込み済みの要素を読み、本文以外の文字の在りかを objects に集める（readXmlLines の -node と $objects）
        public static List<OfficeLine> ReadLines(XmlNode node, string ns, List<OfficeObject> objects, int maxDepth)
        {
            using (XmlNodeReader reader = new XmlNodeReader(node))
            {
                return ReadLines(reader, ns, "none", null, objects, false, maxDepth);
            }
        }

        public static List<OfficeLine> ReadLines(string xml, string ns, string pageMode, string[] onlyPlaceholders, List<OfficeObject> objects, bool skipAllPlaceholders, int maxDepth)
        {
            XmlReaderSettings settings = new XmlReaderSettings();
            settings.DtdProcessing = DtdProcessing.Prohibit;
            settings.XmlResolver = null;
            using (XmlReader reader = XmlReader.Create(new StringReader(xml), settings))
            {
                return ReadLines(reader, ns, pageMode, onlyPlaceholders, objects, skipAllPlaceholders, maxDepth);
            }
        }

        private sealed class ParagraphFrame
        {
            public StringBuilder Text = new StringBuilder();
            public int? Page;
            public bool BreakAfter;
        }

        private sealed class RowFrame
        {
            public List<string> Cells = new List<string>();
            public int? Page;
        }

        private sealed class CellFrame
        {
            public StringBuilder Text = new StringBuilder();
            public int? Page;
        }

        private sealed class BoxFrame
        {
            public List<string> Lines = new List<string>();
            public int Page;
            public int CellBase;
        }

        // readXmlLines の写し。段落・表の行ごとの文字を文書の順に返す（規則は office_reader.ps1 の readXmlLines の説明）。
        // 入れ子の上限（maxDepth 段）を超える要素があれば、PowerShell の読み手で読み直す
        private static List<OfficeLine> ReadLines(XmlReader reader, string ns, string pageMode, string[] onlyPlaceholders, List<OfficeObject> objects, bool skipAllPlaceholders, int maxDepth)
        {
            List<OfficeLine> lines = new List<OfficeLine>();
            List<ParagraphFrame> pFrames = new List<ParagraphFrame>();
            List<RowFrame> trFrames = new List<RowFrame>();
            List<CellFrame> tcFrames = new List<CellFrame>();
            List<BoxFrame> boxFrames = new List<BoxFrame>();
            int page = 1;
            bool breakPending = false;
            bool inText = false;
            bool inSectPr = false;
            bool skipShapeText = false;
            bool collect = objects != null;
            bool onlyMode = onlyPlaceholders != null;
            bool countPages = !Eq(pageMode, "none");
            bool rendered = Eq(pageMode, "rendered");

            {
                bool hasNode = reader.Read();
                while (hasNode)
                {
                    XmlNodeType nodeType = reader.NodeType;
                    if (nodeType == XmlNodeType.Element)
                    {
                        if (reader.Depth >= maxDepth)
                        {
                            throw new OfficeFallbackException("xml depth");
                        }
                        string name = reader.LocalName;
                        string uri = reader.NamespaceURI;
                        bool isEmpty = reader.IsEmptyElement;
                        bool inNs = Eq(uri, ns);

                        bool skip = false;
                        if (Eq(uri, NsCompat) && Eq(name, "Fallback"))
                        {
                            skip = true;
                        }
                        else if (Eq(uri, NsWord) && Eq(name, "moveFrom"))
                        {
                            skip = true;
                        }
                        else if (Eq(uri, NsPresent) && Eq(name, "txBody") && skipShapeText)
                        {
                            skip = true;
                        }
                        else if (Eq(uri, NsPresent) && Eq(name, "graphicFrame") && onlyMode)
                        {
                            skip = true;
                        }
                        else if (inNs && Eq(name, "rPr") && !isEmpty)
                        {
                            skip = true;
                        }
                        if (skip)
                        {
                            reader.Skip();
                            hasNode = !reader.EOF;
                            continue;
                        }

                        if (inNs)
                        {
                            if (Eq(name, "p"))
                            {
                                if (!isEmpty)
                                {
                                    pFrames.Add(new ParagraphFrame());
                                }
                            }
                            else if (Eq(name, "tr"))
                            {
                                if (!isEmpty)
                                {
                                    trFrames.Add(new RowFrame());
                                }
                            }
                            else if (Eq(name, "tc"))
                            {
                                if (isEmpty)
                                {
                                    if (trFrames.Count > 0)
                                    {
                                        trFrames[trFrames.Count - 1].Cells.Add("");
                                    }
                                }
                                else
                                {
                                    tcFrames.Add(new CellFrame());
                                }
                            }
                            else if (Eq(name, "t"))
                            {
                                inText = !isEmpty;
                            }
                            else if (Eq(name, "tab") || Eq(name, "cr") || Eq(name, "noBreakHyphen"))
                            {
                                if (pFrames.Count > 0)
                                {
                                    pFrames[pFrames.Count - 1].Text.Append(Eq(name, "noBreakHyphen") ? "-" : " ");
                                }
                            }
                            else if (Eq(name, "br"))
                            {
                                string breakType = reader.GetAttribute("type", ns);
                                if (!Eq(breakType, "page") && !Eq(breakType, "column"))
                                {
                                    if (pFrames.Count > 0)
                                    {
                                        pFrames[pFrames.Count - 1].Text.Append(" ");
                                    }
                                }
                                else if (countPages && Eq(breakType, "page"))
                                {
                                    page++;
                                    breakPending = true;
                                }
                            }
                            else if (Eq(name, "lastRenderedPageBreak"))
                            {
                                if (rendered)
                                {
                                    if (breakPending)
                                    {
                                        breakPending = false;
                                    }
                                    else
                                    {
                                        page++;
                                    }
                                }
                            }
                            else if (Eq(name, "pageBreakBefore"))
                            {
                                string val = reader.GetAttribute("val", ns);
                                if (countPages && !Eq(val, "0") && !Eq(val, "false") && !Eq(val, "off"))
                                {
                                    page++;
                                    breakPending = true;
                                }
                            }
                            else if (Eq(name, "sectPr"))
                            {
                                if (countPages && pFrames.Count > 0)
                                {
                                    inSectPr = !isEmpty;
                                    pFrames[pFrames.Count - 1].BreakAfter = true;
                                }
                            }
                            else if (Eq(name, "type"))
                            {
                                if (inSectPr && Eq(reader.GetAttribute("val", ns), "continuous"))
                                {
                                    if (pFrames.Count > 0)
                                    {
                                        pFrames[pFrames.Count - 1].BreakAfter = false;
                                    }
                                }
                            }
                            else if (collect && Eq(name, "txbxContent"))
                            {
                                if (!isEmpty)
                                {
                                    BoxFrame box = new BoxFrame();
                                    box.Page = page;
                                    box.CellBase = tcFrames.Count;
                                    boxFrames.Add(box);
                                }
                            }
                            else if (collect && Eq(name, "commentReference"))
                            {
                                objects.Add(NewObject("comment", page, null, null, reader.GetAttribute("id", ns)));
                            }
                            else if (collect && Eq(name, "objectEmbed"))
                            {
                                objects.Add(NewObject("embed", page, null, reader.GetAttribute("id", NsRel), null));
                            }
                        }
                        else if (collect && Eq(uri, NsOffice) && Eq(name, "OLEObject"))
                        {
                            if (Eq(reader.GetAttribute("Type"), "Embed"))
                            {
                                objects.Add(NewObject("embed", page, null, reader.GetAttribute("id", NsRel), null));
                            }
                        }
                        else if (collect && Eq(uri, NsDiagram) && Eq(name, "relIds"))
                        {
                            objects.Add(NewObject("diagram", page, null, reader.GetAttribute("dm", NsRel), null));
                        }
                        else if (collect && Eq(uri, NsChart) && Eq(name, "chart"))
                        {
                            objects.Add(NewObject("chart", page, null, reader.GetAttribute("id", NsRel), null));
                        }
                        else if (Eq(uri, NsPresent))
                        {
                            if (Eq(name, "sp"))
                            {
                                skipShapeText = onlyMode;
                            }
                            else if (Eq(name, "ph"))
                            {
                                string phType = reader.GetAttribute("type");
                                skipShapeText = onlyMode ? !In(phType, onlyPlaceholders) : (skipAllPlaceholders || IsSkippedPlaceholder(phType));
                            }
                            else if (collect && Eq(name, "oleObj"))
                            {
                                objects.Add(NewObject("embed", page, null, reader.GetAttribute("id", NsRel), null));
                            }
                        }
                    }
                    else if (nodeType == XmlNodeType.EndElement)
                    {
                        if (Eq(reader.NamespaceURI, ns))
                        {
                            string name = reader.LocalName;
                            string text = null;
                            int? textPage = null;
                            if (Eq(name, "t"))
                            {
                                inText = false;
                            }
                            else if (Eq(name, "sectPr"))
                            {
                                inSectPr = false;
                            }
                            else if (Eq(name, "p"))
                            {
                                ParagraphFrame p = pFrames[pFrames.Count - 1];
                                pFrames.RemoveAt(pFrames.Count - 1);
                                text = p.Text.ToString().Trim();
                                textPage = p.Page;
                                if (p.BreakAfter)
                                {
                                    page++;
                                    breakPending = true;
                                }
                            }
                            else if (Eq(name, "tc"))
                            {
                                CellFrame cell = tcFrames[tcFrames.Count - 1];
                                tcFrames.RemoveAt(tcFrames.Count - 1);
                                if (trFrames.Count > 0)
                                {
                                    RowFrame row = trFrames[trFrames.Count - 1];
                                    row.Cells.Add(cell.Text.ToString());
                                    if (row.Page == null)
                                    {
                                        row.Page = cell.Page;
                                    }
                                }
                            }
                            else if (Eq(name, "tr"))
                            {
                                RowFrame row = trFrames[trFrames.Count - 1];
                                trFrames.RemoveAt(trFrames.Count - 1);
                                int cellBase = boxFrames.Count > 0 ? boxFrames[boxFrames.Count - 1].CellBase : 0;
                                text = string.Join(tcFrames.Count > cellBase ? " " : "\t", row.Cells).TrimEnd();
                                textPage = row.Page.HasValue ? row.Page : page;
                            }
                            else if (Eq(name, "txbxContent") && boxFrames.Count > 0)
                            {
                                BoxFrame box = boxFrames[boxFrames.Count - 1];
                                boxFrames.RemoveAt(boxFrames.Count - 1);
                                if (box.Lines.Count > 0)
                                {
                                    objects.Add(NewObject("shape", box.Page, string.Join(" ", box.Lines), null, null));
                                }
                            }
                            if (!string.IsNullOrEmpty(text))
                            {
                                BoxFrame box = null;
                                if (boxFrames.Count > 0 && tcFrames.Count <= boxFrames[boxFrames.Count - 1].CellBase)
                                {
                                    box = boxFrames[boxFrames.Count - 1];
                                }
                                if (box != null)
                                {
                                    box.Lines.Add(text);
                                }
                                else if (tcFrames.Count > 0)
                                {
                                    CellFrame cell = tcFrames[tcFrames.Count - 1];
                                    if (cell.Text.Length > 0)
                                    {
                                        cell.Text.Append(" ");
                                    }
                                    cell.Text.Append(text);
                                    if (cell.Page == null)
                                    {
                                        cell.Page = textPage;
                                    }
                                }
                                else
                                {
                                    OfficeLine line = new OfficeLine();
                                    line.Page = textPage;
                                    line.Text = text;
                                    lines.Add(line);
                                }
                            }
                        }
                    }
                    else if (inText && (nodeType == XmlNodeType.Text || nodeType == XmlNodeType.SignificantWhitespace ||
                                        nodeType == XmlNodeType.Whitespace || nodeType == XmlNodeType.CDATA))
                    {
                        if (pFrames.Count > 0)
                        {
                            ParagraphFrame p = pFrames[pFrames.Count - 1];
                            if (p.Page == null)
                            {
                                p.Page = page;
                            }
                            string value = reader.Value;
                            p.Text.Append(value.Replace("\t", " ").Replace("\r", " ").Replace("\n", " "));
                            if (value.Trim() != "")
                            {
                                breakPending = false;
                            }
                        }
                    }
                    hasNode = reader.Read();
                }
            }
            return lines;
        }

        private static OfficeObject NewObject(string kind, int page, string text, string relId, string id)
        {
            OfficeObject value = new OfficeObject();
            value.Kind = kind;
            value.Page = page;
            value.Text = text;
            value.RelId = relId;
            value.Id = id;
            return value;
        }

        // SmartArt のデータの文字（readDiagramText）
        public static string ReadDiagramText(string xml, int maxDepth)
        {
            return string.Join(" ", Texts(ReadLines(xml, NsDrawing, maxDepth)));
        }

        // グラフの文字（readChartText・readChartTxText）
        public static string ReadChartText(string xml, int maxDepth)
        {
            List<string> texts = new List<string>();
            HashSet<string> seen = new HashSet<string>(StringComparer.Ordinal);
            foreach (OfficeLine line in ReadLines(xml, NsDrawing, maxDepth))
            {
                if (seen.Add(line.Text))
                {
                    texts.Add(line.Text);
                }
            }
            XmlDocument doc = Load(xml, maxDepth);
            foreach (XmlNode title in doc.GetElementsByTagName("title", NsChart))
            {
                if (!IsInside(title, "title", NsChart))
                {
                    AddChartTxText(title, seen, texts);
                }
            }
            foreach (XmlNode ser in doc.GetElementsByTagName("ser", NsChart))
            {
                if (!IsInside(ser, "ser", NsChart))
                {
                    AddChartTxText(ser, seen, texts);
                }
            }
            return string.Join(" ", texts);
        }

        private static void AddChartTxText(XmlNode parent, HashSet<string> seen, List<string> texts)
        {
            foreach (XmlNode child in parent.ChildNodes)
            {
                if (!Eq(child.LocalName, "tx"))
                {
                    continue;
                }
                XmlElement element = child as XmlElement;
                if (element == null)
                {
                    // 名前が tx で要素でないもの（処理命令など。正しいグラフには無い）。PowerShell の読み手で読み直す
                    // （readXmlElementTexts が中に要素の無い節として読み、文字を出さずに次の系列・タイトルへ進む）
                    throw new OfficeFallbackException("chart tx");
                }
                foreach (string value in ElementTexts(element, "v", NsChart, null))
                {
                    string text = value.Trim();
                    if (text != "" && seen.Add(text))
                    {
                        texts.Add(text);
                    }
                }
                break;
            }
        }

        // SmartArt・グラフの参照から、その文字（readObjectText。読めなければ空）
        public static string ReadObjectText(OfficePackage package, Dictionary<string, OfficeRelation> rels, OfficeObject value)
        {
            OfficeRelation rel;
            if (!rels.TryGetValue(value.RelId ?? "", out rel))
            {
                return "";
            }
            string xml = package.ReadEntry(rel.Target);
            if (xml == null)
            {
                return "";
            }
            if (Eq(value.Kind, "diagram"))
            {
                return ReadDiagramText(xml, package.MaxDepth);
            }
            return ReadChartText(xml, package.MaxDepth);
        }

        // 子のうち、名前（大文字と小文字を区別しない）が name のもの
        public static List<XmlNode> Children(XmlNode parent, string name)
        {
            List<XmlNode> found = new List<XmlNode>();
            foreach (XmlNode child in parent.ChildNodes)
            {
                if (Eq(child.LocalName, name))
                {
                    found.Add(child);
                }
            }
            return found;
        }
    }

    // Word の文書（readDocxUnitsFromZip の写し。埋め込みを読むのは一番上の文書だけなので、埋め込みがあれば PowerShell の読み手で読み直す）
    internal static class WordReader
    {
        public static OfficeUnits Read(OfficePackage package)
        {
            OfficeUnits units = new OfficeUnits();
            string body = package.ReadEntry("word/document.xml");
            if (body == null)
            {
                throw new OfficeFallbackException("no word/document.xml");
            }
            string pageMode = body.Contains("lastRenderedPageBreak") ? "rendered" : "explicit";
            List<OfficeObject> objects = new List<OfficeObject>();
            List<OfficeLine> lines = OfficeXml.ReadLines(body, OfficeXml.NsWord, pageMode, null, objects, false, package.MaxDepth);
            body = null;
            foreach (OfficeObject value in objects)
            {
                if (value.Kind == "embed")
                {
                    throw new OfficeFallbackException("embed");
                }
            }
            List<string> pageLines = null;
            int? lastPage = null;
            foreach (OfficeLine line in lines)
            {
                if (pageLines == null || line.Page != lastPage)
                {
                    pageLines = units.Get(PageName(line.Page));
                    lastPage = line.Page;
                }
                pageLines.Add(line.Text);
            }

            Dictionary<string, OfficeRelation> rels = package.ReadRelations("word/document.xml");
            List<KeyValuePair<string, string>> comments = ReadComments(package.ReadEntry("word/comments.xml"), package.MaxDepth);
            Dictionary<string, string> commentById = new Dictionary<string, string>(StringComparer.CurrentCultureIgnoreCase);
            foreach (KeyValuePair<string, string> comment in comments)
            {
                commentById[comment.Key] = comment.Value;
            }
            HashSet<string> usedComments = new HashSet<string>(StringComparer.Ordinal);
            foreach (OfficeObject value in objects)
            {
                string place = PageName(value.Page);
                if (value.Kind == "shape")
                {
                    units.Add(place + "[図形]", value.Text);
                }
                else if (value.Kind == "comment")
                {
                    string id = value.Id ?? "";
                    string text;
                    if (commentById.TryGetValue(id, out text) && usedComments.Add(id))
                    {
                        units.Add(place + "[コメント]", text);
                    }
                }
                else
                {
                    string text = OfficeXml.ReadObjectText(package, rels, value);
                    if (text != "")
                    {
                        units.Add(place + "[図形]", text);
                    }
                }
            }
            AddUnusedComments(units, comments, commentById, usedComments);
            AddHeaderFooter(package, units);
            foreach (string partName in new string[] { "word/footnotes.xml", "word/endnotes.xml" })
            {
                string xml = package.ReadEntry(partName);
                if (xml != null)
                {
                    units.Add("脚注", OfficeXml.Texts(OfficeXml.ReadLines(xml, OfficeXml.NsWord, package.MaxDepth)));
                }
            }
            return units;
        }

        // "ページNNN"（PowerShell の "ページ{0:D3}" -f。ページが無い行は "ページ"）
        private static string PageName(int? page)
        {
            return string.Format(CultureInfo.InvariantCulture, "ページ{0:D3}", page.HasValue ? (object)page.Value : null);
        }

        private static string PageName(int page)
        {
            return string.Format(CultureInfo.InvariantCulture, "ページ{0:D3}", page);
        }

        // Word のコメント（readWordComments）。id → 文字を、出てきた順に返す（同じ id は呼ぶ側で後のもので上書きする）
        private static List<KeyValuePair<string, string>> ReadComments(string xml, int maxDepth)
        {
            List<KeyValuePair<string, string>> comments = new List<KeyValuePair<string, string>>();
            if (string.IsNullOrEmpty(xml))
            {
                return comments;
            }
            XmlDocument doc = OfficeXml.Load(xml, maxDepth);
            foreach (XmlNode node in doc.GetElementsByTagName("comment", OfficeXml.NsWord))
            {
                XmlElement comment = (XmlElement)node;
                if (OfficeXml.IsInside(comment, "comment", OfficeXml.NsWord))
                {
                    continue;
                }
                string text = string.Join(" ", OfficeXml.Texts(OfficeXml.ReadLines(comment, OfficeXml.NsWord, maxDepth)));
                if (text != "")
                {
                    comments.Add(new KeyValuePair<string, string>(comment.GetAttribute("id", OfficeXml.NsWord), text));
                }
            }
            return comments;
        }

        // 本文に参照の無いコメントを "文書[コメント]" に、id の数の順に入れる。
        // 数が同じ id が 2 つ以上あると、並びが PowerShell の hashtable の並びで決まるので、PowerShell の読み手で読み直す
        private static void AddUnusedComments(OfficeUnits units, List<KeyValuePair<string, string>> comments, Dictionary<string, string> commentById, HashSet<string> used)
        {
            List<string> keys = new List<string>();
            HashSet<string> seenKey = new HashSet<string>(StringComparer.CurrentCultureIgnoreCase);
            foreach (KeyValuePair<string, string> comment in comments)
            {
                if (seenKey.Add(comment.Key))
                {
                    keys.Add(comment.Key);
                }
            }
            List<KeyValuePair<int, string>> unused = new List<KeyValuePair<int, string>>();
            HashSet<int> numbers = new HashSet<int>();
            foreach (string key in keys)
            {
                if (used.Contains(key))
                {
                    continue;
                }
                int number;
                if (!int.TryParse(key, out number))
                {
                    number = 0;
                }
                if (!numbers.Add(number))
                {
                    throw new OfficeFallbackException("comment order");
                }
                unused.Add(new KeyValuePair<int, string>(number, key));
            }
            unused.Sort(delegate (KeyValuePair<int, string> a, KeyValuePair<int, string> b) { return a.Key.CompareTo(b.Key); });
            foreach (KeyValuePair<int, string> item in unused)
            {
                units.Add("文書[コメント]", commentById[item.Value]);
            }
        }

        // ヘッダー・フッターの部品 1 つ（元の順・名前・フッターか）
        private sealed class HeaderPart
        {
            public int Index;
            public string Name;
            public bool Footer;
        }

        // ヘッダー → フッター、名前（CurrentCulture の IgnoreCase。PowerShell の Sort-Object と同じ）、元の順
        private static int CompareHeaderParts(HeaderPart a, HeaderPart b)
        {
            if (a.Footer != b.Footer)
            {
                return a.Footer ? 1 : -1;
            }
            int byName = string.Compare(a.Name, b.Name, CultureInfo.CurrentCulture, CompareOptions.IgnoreCase);
            return byName != 0 ? byName : a.Index.CompareTo(b.Index);
        }

        // フッターの部品か（PowerShell の FullName -notmatch "/header"）
        private static bool IsFooterPart(string name)
        {
            return !Regex.IsMatch(name, "/header", RegexOptions.IgnoreCase, OfficeXml.RegexTimeout);
        }

        // ヘッダー・フッター（ヘッダー → フッター、名前の順。同じ行は 1 回）
        private static void AddHeaderFooter(OfficePackage package, OfficeUnits units)
        {
            List<string> parts = new List<string>();
            foreach (ZipArchiveEntry entry in package.Zip.Entries)
            {
                if (Regex.IsMatch(entry.FullName, "^word/(header|footer)\\d*\\.xml$", RegexOptions.IgnoreCase, OfficeXml.RegexTimeout))
                {
                    parts.Add(entry.FullName);
                }
            }
            // フッターかは部品ごとに 1 回だけ求める（並べ替えの比べのたびに正規表現を動かさない）
            List<HeaderPart> ordered = new List<HeaderPart>(parts.Count);
            for (int i = 0; i < parts.Count; i++)
            {
                HeaderPart part = new HeaderPart();
                part.Index = i;
                part.Name = parts[i];
                part.Footer = IsFooterPart(parts[i]);
                ordered.Add(part);
            }
            ordered.Sort(CompareHeaderParts);
            // 名前の比べが 0 になる組（大文字と小文字だけ違う名前など）は、並びが PowerShell の Sort-Object で決まるので、PowerShell の読み手で読み直す。
            // 並べた後なので、そういう組は必ず隣どうしになる（部品の数に比例する手間で見つかる）
            for (int i = 1; i < ordered.Count; i++)
            {
                if (ordered[i - 1].Footer == ordered[i].Footer &&
                    string.Compare(ordered[i - 1].Name, ordered[i].Name, CultureInfo.CurrentCulture, CompareOptions.IgnoreCase) == 0)
                {
                    throw new OfficeFallbackException("header order");
                }
            }
            HashSet<string> seen = new HashSet<string>(StringComparer.Ordinal);
            foreach (HeaderPart part in ordered)
            {
                foreach (OfficeLine line in OfficeXml.ReadLines(package.ReadEntry(part.Name), OfficeXml.NsWord, package.MaxDepth))
                {
                    if (seen.Add(line.Text))
                    {
                        units.Add("ヘッダー・フッター", line.Text);
                    }
                }
            }
        }
    }

    // PowerPoint の文書（readPptxUnitsFromZip とその仲間の写し）
    internal static class SlideReader
    {
        public static OfficeUnits Read(OfficePackage package)
        {
            OfficeUnits units = new OfficeUnits();
            List<string> footers = new List<string>();
            HashSet<string> seenFooters = new HashSet<string>(StringComparer.Ordinal);
            List<string> layoutParts = new List<string>();
            string presentationXml = package.ReadEntry("ppt/presentation.xml");
            if (presentationXml == null)
            {
                throw new OfficeFallbackException("no ppt/presentation.xml");
            }
            XmlDocument presentation = OfficeXml.Load(presentationXml, package.MaxDepth);
            Dictionary<string, OfficeRelation> presentationRels = package.ReadRelations("ppt/presentation.xml");

            int number = 0;
            foreach (XmlNode node in presentation.GetElementsByTagName("sldId", OfficeXml.NsPresent))
            {
                number++;
                OfficeRelation rel;
                if (!presentationRels.TryGetValue(((XmlElement)node).GetAttribute("id", OfficeXml.NsRel), out rel))
                {
                    continue;
                }
                string slideXml = package.ReadEntry(rel.Target);
                if (slideXml == null)
                {
                    continue;
                }
                string unitName = SlideName(number);
                if (Regex.IsMatch(slideXml, "^[\\s\\S]{0,2000}?<p:sld\\b[^>]*\\sshow=\"(0|false)\"", RegexOptions.IgnoreCase, OfficeXml.RegexTimeout))
                {
                    unitName += "（非表示）";
                }
                List<OfficeObject> objects = new List<OfficeObject>();
                units.Add(unitName, OfficeXml.Texts(OfficeXml.ReadLines(slideXml, OfficeXml.NsDrawing, "none", null, objects, false, package.MaxDepth)));
                foreach (OfficeObject value in objects)
                {
                    if (value.Kind == "embed")
                    {
                        throw new OfficeFallbackException("embed");
                    }
                }
                List<KeyValuePair<string, OfficeRelation>> slideRelList = package.ReadRelationList(rel.Target);
                Dictionary<string, OfficeRelation> slideRels = new Dictionary<string, OfficeRelation>(StringComparer.CurrentCultureIgnoreCase);
                foreach (KeyValuePair<string, OfficeRelation> pair in slideRelList)
                {
                    slideRels[pair.Key] = pair.Value;
                }
                AddLayoutPart(OnlyOne(slideRelList, "/slideLayout"), layoutParts);
                foreach (OfficeObject value in objects)
                {
                    string text = OfficeXml.ReadObjectText(package, slideRels, value);
                    if (text != "")
                    {
                        units.Add(unitName + "[図形]", text);
                    }
                }
                OfficeRelation comments = OnlyOne(slideRelList, "/comments");
                if (comments != null)
                {
                    string commentsXml = package.ReadEntry(comments.Target);
                    if (commentsXml != null)
                    {
                        units.Add(unitName + "[コメント]", ReadSlideComments(commentsXml, package.MaxDepth));
                    }
                }
                foreach (OfficeLine line in OfficeXml.ReadLines(slideXml, OfficeXml.NsDrawing, "none", new string[] { "ftr" }, null, false, package.MaxDepth))
                {
                    if (seenFooters.Add(line.Text))
                    {
                        footers.Add(line.Text);
                    }
                }
                OfficeRelation notes = OnlyOne(slideRelList, "/notesSlide");
                if (notes != null)
                {
                    string notesXml = package.ReadEntry(notes.Target);
                    if (notesXml != null)
                    {
                        units.Add(SlideName(number) + "_ノート", OfficeXml.Texts(OfficeXml.ReadLines(notesXml, OfficeXml.NsDrawing, package.MaxDepth)));
                    }
                }
            }

            if (footers.Count > 0)
            {
                units.Add("ヘッダー・フッター", footers);
            }
            ReadMasters(package, presentation, presentationRels, layoutParts, units);
            return units;
        }

        private static string SlideName(int number)
        {
            return string.Format(CultureInfo.InvariantCulture, "スライド{0:D3}", number);
        }

        // 種類が「…<suffix>」（-like "*<suffix>"）のリレーションシップ。無ければ null。
        // 2 つ以上あると、使う順が PowerShell の hashtable の並びで決まるので、PowerShell の読み手で読み直す
        private static OfficeRelation OnlyOne(List<KeyValuePair<string, OfficeRelation>> rels, string suffix)
        {
            OfficeRelation found = null;
            foreach (KeyValuePair<string, OfficeRelation> pair in rels)
            {
                if (!OfficeXml.IsAscii(pair.Value.Type))
                {
                    // -like の比べ方（WildcardPattern）を ASCII の外まで写さない
                    throw new OfficeFallbackException("relation type");
                }
                if (pair.Value.Type.EndsWith(suffix, StringComparison.OrdinalIgnoreCase))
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

        private static void AddLayoutPart(OfficeRelation layout, List<string> layoutParts)
        {
            if (layout != null && !layoutParts.Contains(layout.Target))
            {
                layoutParts.Add(layout.Target);
            }
        }

        // スライドのコメント（readSlideComments。旧形式の p:cm の p:text と、新形式の本文・返信）
        private static List<string> ReadSlideComments(string xml, int maxDepth)
        {
            List<string> texts = new List<string>();
            XmlDocument doc = OfficeXml.Load(xml, maxDepth);
            foreach (XmlNode cm in doc.GetElementsByTagName("*"))
            {
                if (!OfficeXml.Eq(cm.LocalName, "cm") || OfficeXml.IsInside(cm, "cm", null))
                {
                    continue;
                }
                if (OfficeXml.Eq(cm.NamespaceURI, OfficeXml.NsPresent))
                {
                    List<XmlNode> body = OfficeXml.Children(cm, "text");
                    string text = body.Count > 0 ? OfficeXml.NodeText(body[0]).Trim() : "";
                    if (text != "")
                    {
                        texts.Add(text);
                    }
                    continue;
                }
                List<XmlNode> bodies = OfficeXml.Children(cm, "txBody");
                foreach (XmlNode replyList in OfficeXml.Children(cm, "replyLst"))
                {
                    foreach (XmlNode reply in OfficeXml.Children(replyList, "reply"))
                    {
                        bodies.AddRange(OfficeXml.Children(reply, "txBody"));
                    }
                }
                foreach (XmlNode body in bodies)
                {
                    string text = string.Join(" ", OfficeXml.Texts(OfficeXml.ReadLines(body, OfficeXml.NsDrawing, maxDepth)));
                    if (text != "")
                    {
                        texts.Add(text);
                    }
                }
            }
            return texts;
        }

        // スライドマスター・レイアウト・ノートマスター（readPptxMasterUnits）
        private static void ReadMasters(OfficePackage package, XmlDocument presentation, Dictionary<string, OfficeRelation> presentationRels, List<string> layoutParts, OfficeUnits units)
        {
            List<string> masterLines = new List<string>();
            HashSet<string> seenMaster = new HashSet<string>(StringComparer.Ordinal);
            HashSet<string> donePart = new HashSet<string>(StringComparer.Ordinal);
            foreach (string layoutPart in layoutParts)
            {
                string masterPart = LayoutMasterPart(package, layoutPart);
                if (!string.IsNullOrEmpty(masterPart))
                {
                    ReadMasterPartLines(package, masterPart, donePart, seenMaster, masterLines);
                }
                ReadMasterPartLines(package, layoutPart, donePart, seenMaster, masterLines);
            }
            if (masterLines.Count > 0)
            {
                units.Add("スライドマスター", masterLines);
            }

            List<string> notesMasterLines = new List<string>();
            XmlNodeList notesMasterIds = presentation.GetElementsByTagName("notesMasterId", OfficeXml.NsPresent);
            if (notesMasterIds.Count > 0)
            {
                OfficeRelation notesMasterRel;
                if (presentationRels.TryGetValue(((XmlElement)notesMasterIds[0]).GetAttribute("id", OfficeXml.NsRel), out notesMasterRel))
                {
                    ReadMasterPartLines(package, notesMasterRel.Target, donePart, new HashSet<string>(StringComparer.Ordinal), notesMasterLines);
                }
            }
            if (notesMasterLines.Count > 0)
            {
                units.Add("ノートマスター", notesMasterLines);
            }
        }

        // レイアウトの親のスライドマスター（getPptxLayoutMasterPart）。読めなければ null
        private static string LayoutMasterPart(OfficePackage package, string layoutPart)
        {
            List<KeyValuePair<string, OfficeRelation>> rels;
            try
            {
                rels = package.ReadRelationList(layoutPart);
            }
            catch (XmlException)
            {
                return null;
            }
            catch (InvalidDataException)
            {
                return null;
            }
            OfficeRelation master = OnlyOne(rels, "/slideMaster");
            return master == null ? null : master.Target;
        }

        // マスター・レイアウトの部品 1 つの、プレースホルダー以外の行（readPptxMasterPartLines。壊れた部品は飛ばす）
        private static void ReadMasterPartLines(OfficePackage package, string partName, HashSet<string> done, HashSet<string> seen, List<string> lines)
        {
            if (!done.Add(partName))
            {
                return;
            }
            List<string> texts;
            try
            {
                string xml = package.ReadEntry(partName);
                if (xml == null)
                {
                    return;
                }
                texts = OfficeXml.Texts(OfficeXml.ReadLines(xml, OfficeXml.NsDrawing, "none", null, null, true, package.MaxDepth));
            }
            catch (XmlException)
            {
                return;
            }
            catch (InvalidDataException)
            {
                return;
            }
            foreach (string text in texts)
            {
                if (seen.Add(text))
                {
                    lines.Add(text);
                }
            }
        }
    }
}
