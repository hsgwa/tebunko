// .xlsx のセルの書式の再現（抽出の部品。まだどこからも呼ばない）。
//
// セルの生の値（シートの <v> の文字・文字のセルの中身）と書式（styles.xml の numFmtId と formatCode）と 1904 年起点かから、
// 今の取り込みと同じ字を作る。今の取り込みは Excel のテキスト保存（SaveAs の xlUnicodeText。Local の指定なし）で、
// 英語（米国）の規則の字になる（組み込みの 14 番は m/d/yyyy、5〜8 番は $#,##0_);($#,##0) など）。
// 頼みの Display を真にすると、画面の表示の字の型で作る（日本語の Excel のテキスト保存に Local:=True を付けた字。組み込みの 14 番は yyyy/m/d、
// 5〜8 番は "¥"#,##0;"¥"\-#,##0 など。答えは tests\testdata\xlsx_answers\local）。製品からは、まだ画面の表示の字の型では呼ばない。
//
// 書式の規則の正本はここだけにある（docs/design/structure/native.md「形式と定数の正本」の例外）。DLL が無いときの代わりは Excel（COM）で、
// 2 つの道の字が同じことは、試験ブックと Excel の答え（tests\testdata\xlsx_answers）を使う tests\tebunko\core\native_xlsx_format.Tests.ps1 の表で守る。
// 規則は Excel の答えから決めた。確かめていない部品（未知の [] の部品・[DBNum1]・[DBNum2] の日付・分子の大きい仮分数など）に当たったら、
// そのセルを「読めない」（Reasons に unsupported-format: と部品の名前）にして、字を作らない。呼ぶ側は、そのブックを Excel に回す。
//
// 口は「頼みの入れ物」を 1 つ受け取り、「答えの入れ物」を 1 つ返す（docs/design/structure/native.md「インターフェース」）。
// OS の地域の設定は読まない（システムの長い日付・時刻の形は頼みで受け取る）。静的な変数に書かない（書式の解析の覚えは呼び出しごとに作る）。スレッドを作らない。
using System;
using System.Collections.Generic;
using System.Globalization;
using System.Text;
using System.Text.RegularExpressions;

namespace Tebunko.Native
{
    // 書式の再現の頼み。Values・IsText・FormatIds・FormatCodes は同じ長さで、同じ添字が同じセル
    public sealed class XlsxFormatRequest
    {
        // 口の版（NativeInfo.Contract と同じ値）
        public int Contract;
        // ブックが 1904 年起点か（workbook.xml の workbookPr の date1904）
        public bool Date1904;
        // システムの長い日付（[$-F800]）と時刻（[$-F400]）の形を、Excel の書式コードで（例 yyyy"年"m"月"d"日"・h:mm:ss）。
        // 空なら、その書式のセルは読めないにする
        public string LongDateCode;
        public string LongTimeCode;
        // セルの生の値（数値はシートの <v> の文字のまま。文字はセルの中身）
        public string[] Values;
        // 文字のセルか（共有文字列・inlineStr・数式の文字の結果）。偽なら数値のセル
        public bool[] IsText;
        // セルの numFmtId（cellXfs の numFmtId）
        public int[] FormatIds;
        // styles.xml の numFmts にあるその番号の formatCode。無ければ null か空（組み込みの書式）
        public string[] FormatCodes;
        // 画面の表示の字の型で作るか（日本語の Excel のテキスト保存に Local:=True を付けた字。日付・通貨などが日本語の規則になる）。
        // 偽なら今の字の型（テキスト保存の英語（米国）の規則）
        public bool Display;
    }

    // 書式の再現の答え。頼みと同じ添字
    public sealed class XlsxFormatResult
    {
        // セルの字。読めないセルは null
        public string[] Texts;
        // 読めない理由（unsupported-format: と部品の名前、または例外の型と文言）。読めたセルは null
        public string[] Reasons;
    }

    public static class XlsxFormatter
    {
        public static XlsxFormatResult Format(XlsxFormatRequest request)
        {
            if (request == null)
            {
                throw new ArgumentNullException("request");
            }
            if (request.Contract != NativeInfo.Contract)
            {
                throw new ArgumentException("口の版が違います（頼み " + request.Contract + "・DLL " + NativeInfo.Contract + "）。", "request");
            }
            if (request.Values == null || request.IsText == null || request.FormatIds == null || request.FormatCodes == null)
            {
                throw new ArgumentException("書式の再現の頼みに、値・文字か・書式の番号・書式コードのどれかがありません。", "request");
            }
            int count = request.Values.Length;
            if (request.IsText.Length != count || request.FormatIds.Length != count || request.FormatCodes.Length != count)
            {
                throw new ArgumentException("書式の再現の頼みの、値・文字か・書式の番号・書式コードの数がそろっていません。", "request");
            }
            XlsxNumberFormat engine = new XlsxNumberFormat(request.Date1904, request.LongDateCode, request.LongTimeCode, request.Display);
            XlsxFormatResult result = new XlsxFormatResult();
            result.Texts = new string[count];
            result.Reasons = new string[count];
            for (int i = 0; i < count; i++)
            {
                try
                {
                    string code = engine.ResolveCode(request.FormatIds[i], request.FormatCodes[i]);
                    string value = request.Values[i] ?? "";
                    result.Texts[i] = request.IsText[i] ? engine.FormatText(value, code) : engine.FormatNumberCell(value, code);
                }
                catch (XlsxFormatUnsupportedException e)
                {
                    result.Reasons[i] = "unsupported-format: " + e.Part;
                }
                catch (Exception e)
                {
                    result.Reasons[i] = e.GetType().Name + ": " + e.Message;
                }
            }
            return result;
        }
    }

    // 確かめていない部品に当たった印（部品の名前を持つ）
    internal sealed class XlsxFormatUnsupportedException : Exception
    {
        public readonly string Part;

        public XlsxFormatUnsupportedException(string part, string message) : base(message)
        {
            Part = part;
        }
    }

    internal enum FormatTokenKind
    {
        Literal, Digit, Point, Comma, Percent, Exponent, Slash, At, Date, AmPm, Elapsed, General, Fill, Skip, Condition, Locale, DbNum
    }

    // 書式コードの部品 1 つ
    internal sealed class FormatToken
    {
        public readonly FormatTokenKind Kind;
        // 部品の文字（Literal は出す文字、Digit は 0・#・?、Date は小文字にした連なり、Exponent は E か e と符号、Locale は LCID など）
        public readonly string Text;
        // 条件（[<0] など）の比べ方と境目
        public string Op;
        public double Bound;
        // " で囲まず \ も付けずに書いた 1 文字の Literal か（日付の区切りの b・B は暦の指定）
        public bool Bare;

        public FormatToken(FormatTokenKind kind, string text)
        {
            Kind = kind;
            Text = text;
        }
    }

    // 書式コードの区切り（; で分けた 1 つ）
    internal sealed class FormatSection
    {
        // 区切りの書式コードの文字（; で分けたまま）
        public string Code;
        public List<FormatToken> Tokens;
        public bool IsDate;
        public FormatToken Cond;
        public bool HasAt;
    }

    // 日付・時刻の部品
    internal sealed class DateParts
    {
        public double Days;
        public int Hour;
        public int Minute;
        public int Second;
        public long Sub;
        public double TotalSeconds;
        public int Year;
        public int Month;
        public int Day;
        public int Dow;
        public DateTime Date;
    }

    // 書式の再現の本体（呼び出しごとに作る。解析した書式コードを覚えるのは、このオブジェクトの中だけ）。
    // 字の型は 2 つ。今の取り込みの字（テキスト保存の英語（米国）の規則。組み込みの書式の表は SaveBuiltinCode、日本語の組み込みの書式コードは
    // 英語の定義に読み替える）と、画面の表示の字（組み込みの書式の表は DisplayBuiltinCode、書式コードは書いてあるまま、" で囲んだ ¥ もそのまま）
    internal sealed class XlsxNumberFormat
    {
        const int HashFill = 255;
        const string KanjiDigits1 = "〇一二三四五六七八九";
        const string KanjiDigits2 = "〇壱弐参四伍六七八九";
        const string KanjiDigits3 = "０１２３４５６７８９";
        const string MonthsShort = "JanFebMarAprMayJunJulAugSepOctNovDec";
        const string MonthsLong = "January,February,March,April,May,June,July,August,September,October,November,December";
        const string DaysShort = "SunMonTueWedThuFriSat";
        const string DaysLong = "Sunday,Monday,Tuesday,Wednesday,Thursday,Friday,Saturday";
        const string DaysJa = "日月火水木金土";
        const string EraLetters = "RHSTM";
        const string EraShort = "令平昭大明";
        const string EraLong = "令和平成昭和大正明治";
        const string CondPattern = @"^(<=|>=|<>|<|>|=)\s*(-?[0-9.]+(?:[eE][+-]?\d+)?)$";
        // (?i) の大文字と小文字の比べは、地域の設定に依らない形（RegexOptions.CultureInvariant）で使う（tr-TR では I と i が対にならない）
        const string ColorPattern = @"^(?i)(black|blue|cyan|green|magenta|red|white|yellow|color\s*\d+)$";
        const string DbNumPattern = @"^(?i)dbnum\d$";

        readonly bool date1904;
        readonly string longDateCode;
        readonly string longTimeCode;
        // 画面の表示の字の型か（偽なら今の字の型）
        readonly bool display;
        readonly CultureInfo inv = CultureInfo.InvariantCulture;
        readonly Dictionary<string, FormatSection[]> parsed = new Dictionary<string, FormatSection[]>(StringComparer.Ordinal);
        readonly Dictionary<string, int> japaneseBuiltin;

        public XlsxNumberFormat(bool date1904, string longDateCode, string longTimeCode, bool display)
        {
            this.date1904 = date1904;
            this.longDateCode = longDateCode;
            this.longTimeCode = longTimeCode;
            this.display = display;
            japaneseBuiltin = NewJapaneseBuiltinTable();
        }

        // 正規表現の時間切れ（docs/design/structure/native.md「C# に置くもの」）
        static TimeSpan RegexTimeout
        {
            get { return TimeSpan.FromSeconds(5); }
        }

        // ---------------------------------------------------------------- 書式コードを決める

        // セルの書式コード。styles.xml の formatCode があればそれ（今の字の型では、日本語の組み込みの書式と同じ文字なら、その組み込みの
        // 英語の定義。画面の表示の字の型では、書いてあるまま）、無ければ組み込みの書式の表から引く。表に無い番号は読めない
        public string ResolveCode(int id, string code)
        {
            if (!string.IsNullOrEmpty(code))
            {
                // " で囲んだ \ は ¥ と同じに引く（"\"#,##0;"\"-#,##0 は 5 番）
                int japaneseId;
                if (!display && japaneseBuiltin.TryGetValue(code.Replace("\"\\\"", "\"¥\""), out japaneseId))
                {
                    return SaveBuiltinCode(japaneseId);
                }
                return code;
            }
            string builtin = display ? DisplayBuiltinCode(id) : SaveBuiltinCode(id);
            if (builtin == null)
            {
                throw new XlsxFormatUnsupportedException("builtin:" + id, "組み込みの書式 " + id + " は表に無い");
            }
            return builtin;
        }

        // テキスト保存（英語（米国）の規則）での組み込みの書式。日本語の 27〜36 番・50〜58 番は、日付の部品が月・日・年の順になる
        static string SaveBuiltinCode(int id)
        {
            switch (id)
            {
                case 0: return "General";
                case 1: return "0";
                case 2: return "0.00";
                case 3: return "#,##0";
                case 4: return "#,##0.00";
                case 5: return "$#,##0_);($#,##0)";
                case 6: return "$#,##0_);[Red]($#,##0)";
                case 7: return "$#,##0.00_);($#,##0.00)";
                case 8: return "$#,##0.00_);[Red]($#,##0.00)";
                case 9: return "0%";
                case 10: return "0.00%";
                case 11: return "0.00E+00";
                case 12: return "# ?/?";
                case 13: return "# ??/??";
                case 14: return "m/d/yyyy";
                case 15: return "d-mmm-yy";
                case 16: return "d-mmm";
                case 17: return "mmm-yy";
                case 18: return "h:mm AM/PM";
                case 19: return "h:mm:ss AM/PM";
                case 20: return "h:mm";
                case 21: return "h:mm:ss";
                case 22: return "m/d/yyyy h:mm";
                case 27: case 36: case 50: case 57: return "[$-411]m.d.ge";
                case 28: case 29: case 51: case 54: case 58: return "[$-411]m\"月\"d\"日\"ggge\"年\"";
                case 30: return "m/d/yy";
                case 31: return "m\"月\"d\"日\"yyyy\"年\"";
                case 32: return "h\"時\"mm\"分\"";
                case 33: return "h\"時\"mm\"分\"ss\"秒\"";
                case 34: case 52: case 55: return "yyyy\"年\"m\"月\"";
                case 35: case 53: case 56: return "m\"月\"d\"日\"";
                case 37: return "#,##0_);(#,##0)";
                case 38: return "#,##0_);[Red](#,##0)";
                case 39: return "#,##0.00_);(#,##0.00)";
                case 40: return "#,##0.00_);[Red](#,##0.00)";
                case 41: return "_(* #,##0_);_(* \\(#,##0\\);_(* \"-\"_);_(@_)";
                case 42: return "_(\"$\"* #,##0_);_(\"$\"* \\(#,##0\\);_(\"$\"* \"-\"_);_(@_)";
                case 43: return "_(* #,##0.00_);_(* \\(#,##0.00\\);_(* \"-\"??_);_(@_)";
                case 44: return "_(\"$\"* #,##0.00_);_(\"$\"* \\(#,##0.00\\);_(\"$\"* \"-\"??_);_(@_)";
                case 45: return "mm:ss";
                case 46: return "[h]:mm:ss";
                case 47: return "mm:ss.0";
                case 48: return "##0.0E+0";
                case 49: return "@";
                default: return null;
            }
        }

        // 画面の表示（日本語の Excel。テキスト保存の Local:=True と同じ）での組み込みの書式。日本語の Excel が組み込みの書式を numFmts に
        // 書くときの書式コード（下の表）と同じ定義。ここに無い番号は、今の字の型と同じ
        static string DisplayBuiltinCode(int id)
        {
            switch (id)
            {
                case 5: return "\"¥\"#,##0;\"¥\"\\-#,##0";
                case 6: return "\"¥\"#,##0;[Red]\"¥\"\\-#,##0";
                case 7: return "\"¥\"#,##0.00;\"¥\"\\-#,##0.00";
                case 8: return "\"¥\"#,##0.00;[Red]\"¥\"\\-#,##0.00";
                case 14: return "yyyy/m/d";
                case 22: return "yyyy/m/d h:mm";
                case 27: case 36: case 50: case 57: return "[$-411]ge.m.d";
                case 28: case 29: case 51: case 54: case 58: return "[$-411]ggge\"年\"m\"月\"d\"日\"";
                case 31: return "yyyy\"年\"m\"月\"d\"日\"";
                case 34: case 52: case 55: return "yyyy\"年\"m\"月\"";
                case 35: case 53: case 56: return "m\"月\"d\"日\"";
                case 37: return "#,##0;-#,##0";
                case 38: return "#,##0;[Red]-#,##0";
                case 39: return "#,##0.00;-#,##0.00";
                case 40: return "#,##0.00;[Red]-#,##0.00";
                case 41: return "_ * #,##0_ ;_ * \\-#,##0_ ;_ * \"-\"_ ;_ @_ ";
                case 42: return "_ \"¥\"* #,##0_ ;_ \"¥\"* \\-#,##0_ ;_ \"¥\"* \"-\"_ ;_ @_ ";
                case 43: return "_ * #,##0.00_ ;_ * \\-#,##0.00_ ;_ * \"-\"??_ ;_ @_ ";
                case 44: return "_ \"¥\"* #,##0.00_ ;_ \"¥\"* \\-#,##0.00_ ;_ \"¥\"* \"-\"??_ ;_ @_ ";
                default: return SaveBuiltinCode(id);
            }
        }

        // 日本語の Excel が組み込みの書式を numFmts に書くときの書式コード → 組み込みの番号（大文字と小文字を区別しない）。
        // ユーザー定義の書式コードがこれと同じ文字なら、その組み込みの書式として出る（例 #,##0;[Red]-#,##0 は 38 番の (1)）
        static Dictionary<string, int> NewJapaneseBuiltinTable()
        {
            Dictionary<string, int> table = new Dictionary<string, int>(StringComparer.OrdinalIgnoreCase);
            table.Add("yyyy/m/d", 14);
            table.Add("yyyy/m/d h:mm", 22);
            table.Add("\"¥\"#,##0;\"¥\"\\-#,##0", 5);
            table.Add("\"¥\"#,##0;[Red]\"¥\"\\-#,##0", 6);
            table.Add("\"¥\"#,##0.00;\"¥\"\\-#,##0.00", 7);
            table.Add("\"¥\"#,##0.00;[Red]\"¥\"\\-#,##0.00", 8);
            table.Add("\"¥\"#,##0;\"¥\"-#,##0", 5);
            table.Add("\"¥\"#,##0;[Red]\"¥\"-#,##0", 6);
            table.Add("\"¥\"#,##0.00;\"¥\"-#,##0.00", 7);
            table.Add("\"¥\"#,##0.00;[Red]\"¥\"-#,##0.00", 8);
            table.Add("_ * #,##0_ ;_ * -#,##0_ ;_ * \"-\"_ ;_ @_ ", 41);
            table.Add("_ \"¥\"* #,##0_ ;_ \"¥\"* -#,##0_ ;_ \"¥\"* \"-\"_ ;_ @_ ", 42);
            table.Add("_ * #,##0.00_ ;_ * -#,##0.00_ ;_ * \"-\"??_ ;_ @_ ", 43);
            table.Add("_ \"¥\"* #,##0.00_ ;_ \"¥\"* -#,##0.00_ ;_ \"¥\"* \"-\"??_ ;_ @_ ", 44);
            table.Add("#,##0;\\-#,##0", 37);
            table.Add("#,##0;[Red]\\-#,##0", 38);
            table.Add("#,##0.00;\\-#,##0.00", 39);
            table.Add("#,##0.00;[Red]\\-#,##0.00", 40);
            table.Add("#,##0;-#,##0", 37);
            table.Add("#,##0;[Red]-#,##0", 38);
            table.Add("#,##0.00;-#,##0.00", 39);
            table.Add("#,##0.00;[Red]-#,##0.00", 40);
            table.Add("_ * #,##0_ ;_ * \\-#,##0_ ;_ * \"-\"_ ;_ @_ ", 41);
            table.Add("_ \"¥\"* #,##0_ ;_ \"¥\"* \\-#,##0_ ;_ \"¥\"* \"-\"_ ;_ @_ ", 42);
            table.Add("_ * #,##0.00_ ;_ * \\-#,##0.00_ ;_ * \"-\"??_ ;_ @_ ", 43);
            table.Add("_ \"¥\"* #,##0.00_ ;_ \"¥\"* \\-#,##0.00_ ;_ \"¥\"* \"-\"??_ ;_ @_ ", 44);
            table.Add("[$-411]ge.m.d", 27);
            table.Add("[$-411]ggge\"年\"m\"月\"d\"日\"", 28);
            table.Add("yyyy\"年\"m\"月\"d\"日\"", 31);
            table.Add("h\"時\"mm\"分\"", 32);
            table.Add("h\"時\"mm\"分\"ss\"秒\"", 33);
            table.Add("yyyy\"年\"m\"月\"", 34);
            table.Add("m\"月\"d\"日\"", 35);
            return table;
        }

        // ---------------------------------------------------------------- 書式コードの解析

        static List<string> SplitSections(string code)
        {
            List<string> sections = new List<string>();
            StringBuilder sb = new StringBuilder();
            int i = 0;
            while (i < code.Length)
            {
                char c = code[i];
                if (c == '"' || c == '[')
                {
                    int j = code.IndexOf(c == '"' ? '"' : ']', c == '"' ? i + 1 : i);
                    if (j < 0)
                    {
                        j = code.Length - 1;
                    }
                    sb.Append(code, i, j - i + 1);
                    i = j + 1;
                    continue;
                }
                if (c == '\\' || c == '_' || c == '*')
                {
                    sb.Append(code, i, Math.Min(2, code.Length - i));
                    i += 2;
                    continue;
                }
                if (c == ';')
                {
                    sections.Add(sb.ToString());
                    sb.Clear();
                    i++;
                    continue;
                }
                sb.Append(c);
                i++;
            }
            sections.Add(sb.ToString());
            return sections;
        }

        static bool StartsWithIgnoreCase(string s, int i, string word)
        {
            return s.Length - i >= word.Length && string.Compare(s, i, word, 0, word.Length, StringComparison.OrdinalIgnoreCase) == 0;
        }

        List<FormatToken> Tokenize(string s)
        {
            List<FormatToken> tokens = new List<FormatToken>();
            int i = 0;
            int n = s.Length;
            while (i < n)
            {
                char c = s[i];
                int next = TokenizeQuotedOrEscaped(s, i, tokens);
                if (next < 0)
                {
                    next = TokenizeBracket(s, i, tokens);
                }
                // 数の部品を日付の部品より先に見る（E+・E- は指数で、日付の e（和暦の年）ではない）
                if (next < 0)
                {
                    next = TokenizeSymbol(s, i, tokens);
                }
                if (next < 0)
                {
                    next = TokenizeWord(s, i, tokens);
                }
                if (next < 0)
                {
                    FormatToken literal = new FormatToken(FormatTokenKind.Literal, c.ToString());
                    literal.Bare = true;
                    tokens.Add(literal);
                    next = i + 1;
                }
                i = next;
            }
            return tokens;
        }

        // "…"・\x・_x・*x。当たらなければ -1
        int TokenizeQuotedOrEscaped(string s, int i, List<FormatToken> tokens)
        {
            int n = s.Length;
            char c = s[i];
            if (c == '"')
            {
                int j = s.IndexOf('"', i + 1);
                if (j < 0)
                {
                    j = n;
                }
                string quoted = s.Substring(i + 1, j - i - 1);
                // 今の字（テキスト保存）では、" で囲んだ ¥（U+00A5）だけが $ になる（¥・\¥・[$¥-411]・全角の ￥ はそのまま）。
                // 画面の表示の字では、そのまま ¥。" で囲んだ \ 1 文字も ¥ と同じ（"\"0 は $0・¥0。"\\" や "a\" はそのまま）
                if (quoted == "¥" || quoted == "\\")
                {
                    quoted = display ? "¥" : "$";
                }
                tokens.Add(new FormatToken(FormatTokenKind.Literal, quoted));
                return j + 1;
            }
            if (c == '\\')
            {
                if (i + 1 < n)
                {
                    tokens.Add(new FormatToken(FormatTokenKind.Literal, s[i + 1].ToString()));
                }
                return i + 2;
            }
            if (c == '_' || c == '*')
            {
                tokens.Add(new FormatToken(c == '_' ? FormatTokenKind.Skip : FormatTokenKind.Fill, i + 1 < n ? s[i + 1].ToString() : ""));
                return i + 2;
            }
            return -1;
        }

        // [] の部品（経過時間・条件・記号と LCID・色・漢数字）。当たらなければ -1。知らない部品は読めない
        static int TokenizeBracket(string s, int i, List<FormatToken> tokens)
        {
            if (s[i] != '[')
            {
                return -1;
            }
            int j = s.IndexOf(']', i);
            if (j < 0)
            {
                j = s.Length - 1;
            }
            string inner = s.Substring(i + 1, j - i - 1);
            string lower = inner.ToLowerInvariant();
            if (inner.Length > 0 && IsAllSame(lower, "hms"))
            {
                tokens.Add(new FormatToken(FormatTokenKind.Elapsed, lower));
                return j + 1;
            }
            Match m = Regex.Match(inner, CondPattern, RegexOptions.None, RegexTimeout);
            if (m.Success)
            {
                FormatToken cond = new FormatToken(FormatTokenKind.Condition, null);
                cond.Op = m.Groups[1].Value;
                cond.Bound = ParseBound(m.Groups[2].Value);
                tokens.Add(cond);
                return j + 1;
            }
            if (inner.StartsWith("$", StringComparison.Ordinal))
            {
                int dash = inner.IndexOf('-');
                string symbol = dash >= 0 ? inner.Substring(1, dash - 1) : inner.Substring(1);
                string lcid = dash >= 0 ? inner.Substring(dash + 1) : "";
                if (symbol != "")
                {
                    tokens.Add(new FormatToken(FormatTokenKind.Literal, symbol));
                }
                tokens.Add(new FormatToken(FormatTokenKind.Locale, lcid.ToUpperInvariant()));
                return j + 1;
            }
            if (Regex.IsMatch(inner, ColorPattern, RegexOptions.CultureInvariant, RegexTimeout))
            {
                return j + 1;
            }
            if (Regex.IsMatch(inner, DbNumPattern, RegexOptions.CultureInvariant, RegexTimeout))
            {
                tokens.Add(new FormatToken(FormatTokenKind.DbNum, inner));
                return j + 1;
            }
            throw new XlsxFormatUnsupportedException("bracket", "未知の [] 部品: [" + inner + "]");
        }

        // 条件の境目。Excel は有効数字 16 桁目から後ろを切り捨てる（[>123456789012345678] は 123456789012345000、
        // [>0.1234567890123459] は 0.123456789012345）。書式コードの字のまま切り捨ててから数にする（0.3 を 0.29999… にしない）
        static double ParseBound(string text)
        {
            int ePos = text.IndexOfAny(new char[] { 'e', 'E' });
            string mantissa = ePos >= 0 ? text.Substring(0, ePos) : text;
            StringBuilder sb = new StringBuilder();
            int significant = 0;
            foreach (char ch in mantissa)
            {
                if (ch >= '0' && ch <= '9')
                {
                    if (significant > 0 || ch != '0') significant++;
                    sb.Append(significant > 15 ? '0' : ch);
                }
                else
                {
                    sb.Append(ch);
                }
            }
            if (ePos >= 0) sb.Append(text, ePos, text.Length - ePos);
            return double.Parse(sb.ToString(), NumberStyles.Float, CultureInfo.InvariantCulture);
        }

        // General・AM/PM・A/P と、日付の部品の連なり（y m d h s g e a r）。当たらなければ -1
        static int TokenizeWord(string s, int i, List<FormatToken> tokens)
        {
            if (StartsWithIgnoreCase(s, i, "general"))
            {
                tokens.Add(new FormatToken(FormatTokenKind.General, null));
                return i + 7;
            }
            if (StartsWithIgnoreCase(s, i, "am/pm"))
            {
                tokens.Add(new FormatToken(FormatTokenKind.AmPm, s.Substring(i, 5)));
                return i + 5;
            }
            if (StartsWithIgnoreCase(s, i, "a/p"))
            {
                tokens.Add(new FormatToken(FormatTokenKind.AmPm, s.Substring(i, 3)));
                return i + 3;
            }
            char lower = char.ToLowerInvariant(s[i]);
            // r は和暦の年（r は 2 桁の年、rr 以上は元号と 2 桁の年）
            if ("ymdhsgear".IndexOf(lower) < 0)
            {
                return -1;
            }
            int j = i;
            while (j < s.Length && char.ToLowerInvariant(s[j]) == lower)
            {
                j++;
            }
            string run = s.Substring(i, j - i).ToLowerInvariant();
            if (lower == 'a' && run.Length < 3)
            {
                tokens.Add(new FormatToken(FormatTokenKind.Literal, s.Substring(i, j - i)));
                return j;
            }
            if (lower == 'e' && tokens.Count > 0 && tokens[tokens.Count - 1].Kind == FormatTokenKind.Digit)
            {
                throw new XlsxFormatUnsupportedException("exp", "E の後に符号が無い");
            }
            tokens.Add(new FormatToken(FormatTokenKind.Date, run));
            return j;
        }

        // 数の部品（0 # ? . , % E+ / @）。当たらなければ -1
        static int TokenizeSymbol(string s, int i, List<FormatToken> tokens)
        {
            char c = s[i];
            switch (c)
            {
                case '0':
                case '#':
                case '?':
                    tokens.Add(new FormatToken(FormatTokenKind.Digit, c.ToString()));
                    return i + 1;
                case '.':
                    tokens.Add(new FormatToken(FormatTokenKind.Point, null));
                    return i + 1;
                case ',':
                    tokens.Add(new FormatToken(FormatTokenKind.Comma, null));
                    return i + 1;
                case '%':
                    tokens.Add(new FormatToken(FormatTokenKind.Percent, null));
                    return i + 1;
                case '/':
                    tokens.Add(new FormatToken(FormatTokenKind.Slash, null));
                    return i + 1;
                case '@':
                    tokens.Add(new FormatToken(FormatTokenKind.At, null));
                    return i + 1;
            }
            if ((c == 'E' || c == 'e') && i + 1 < s.Length && (s[i + 1] == '+' || s[i + 1] == '-'))
            {
                // E と e は書いたまま出す（0.00e+00 は 3.14e+00）
                tokens.Add(new FormatToken(FormatTokenKind.Exponent, s.Substring(i, 2)));
                return i + 2;
            }
            return -1;
        }

        static bool IsAllSame(string s, string allowed)
        {
            char first = s[0];
            if (allowed.IndexOf(first) < 0)
            {
                return false;
            }
            foreach (char ch in s)
            {
                if (ch != first)
                {
                    return false;
                }
            }
            return true;
        }

        FormatSection[] ParseFormat(string code)
        {
            FormatSection[] known;
            if (parsed.TryGetValue(code, out known))
            {
                return known;
            }
            List<FormatSection> list = new List<FormatSection>();
            foreach (string part in SplitSections(code))
            {
                List<FormatToken> tokens = ReplaceSystemFormat(Tokenize(part));
                FormatSection section = new FormatSection();
                section.Code = part;
                section.Tokens = tokens;
                foreach (FormatToken t in tokens)
                {
                    if (t.Kind == FormatTokenKind.Condition)
                    {
                        section.Cond = t;
                    }
                    if (t.Kind == FormatTokenKind.At)
                    {
                        section.HasAt = true;
                    }
                    // 午前午後だけの区切り（[$-409]A/P は AM・PM）も時刻
                    if (t.Kind == FormatTokenKind.Date || t.Kind == FormatTokenKind.Elapsed || t.Kind == FormatTokenKind.AmPm)
                    {
                        section.IsDate = true;
                    }
                }
                list.Add(section);
            }
            InheritFirstLocale(list);
            foreach (FormatSection section in list)
            {
                if (section.IsDate) CheckDateLocale(section.Tokens);
                else CheckNumberLocale(section.Tokens);
            }
            FormatSection[] sections = list.ToArray();
            parsed[code] = sections;
            return sections;
        }

        // 日付の区切りの言語は、1 つ目の区切りの言語の指定（[$-409] など）で決まる。2 つ目より後ろの日付の区切りは、自分の指定を捨てて
        // 1 つ目の指定を使う（1904 年起点の [$-409]aaa;aaa の負の値は Fri、aaa;[$-409]aaa と [$-411]aaa;[$-409]aaa は 土）
        static void InheritFirstLocale(List<FormatSection> list)
        {
            FormatToken first = list[0].Tokens.Find(t => t.Kind == FormatTokenKind.Locale && t.Text != "");
            for (int i = 1; i < list.Count; i++)
            {
                if (!list[i].IsDate) continue;
                List<FormatToken> tokens = list[i].Tokens.FindAll(t => t.Kind != FormatTokenKind.Locale || t.Text == "");
                if (first != null) tokens.Insert(0, new FormatToken(FormatTokenKind.Locale, first.Text));
                list[i].Tokens = tokens;
            }
        }

        // 日付の部品がある区切りの [$-xxx] の言語は、日本語（411）・英語（米国）（409）・指定なしだけを読む。暦の指定（B1・B2）と仏暦の年（b）があれば読まない。
        // 日本語の区切りの曜日・月の名前は日本語で出す（FormatDate。試験ブック locale_names で確かめた）。
        // ほかの言語（例 [$-407] のドイツ語）は曜日・月の名前がその言語で出るので、英語の名前を返さずに読めないにする
        static void CheckDateLocale(List<FormatToken> tokens)
        {
            foreach (FormatToken t in tokens)
            {
                if (t.Kind == FormatTokenKind.Locale && t.Text != "411" && t.Text != "409" && t.Text != "")
                {
                    throw new XlsxFormatUnsupportedException("locale:" + t.Text, "日付の書式の言語 " + t.Text + " は確かめていない");
                }
            }
            // 暦の指定（B1・B2。B2 はヒジュラ暦）と仏暦の年（b・bb・bbbb）は、テキスト保存では西暦、画面の表示ではその暦になる。
            // " で囲まず \ も付けない b・B が日付の区切りにあれば読まない
            foreach (FormatToken t in tokens)
            {
                if (t.Kind == FormatTokenKind.Literal && t.Bare && (t.Text == "B" || t.Text == "b"))
                {
                    throw new XlsxFormatUnsupportedException("calendar", "暦の指定（B1・B2）か仏暦の年（b）");
                }
            }
        }

        // 数の区切りの [$-xxx] は、言語を見ない（[$-1010409]0・[$-ja-JP]0・[$-en-US]#,##0.00 はそのまま数）。読まないのは、
        // 数字の形を変える指定（LCID の上の 1 バイトが 2 以上。[$-2000000]0 はアラビア・インドの数字）と、
        // システムの日付・時刻の指定（[$-x-sysdate]0 は数を長い日付で出す）と、漢数字と日本語でない言語の指定（dbnumlocale）だけ
        static void CheckNumberLocale(List<FormatToken> tokens)
        {
            bool dbnum = tokens.Exists(t => t.Kind == FormatTokenKind.DbNum);
            foreach (FormatToken t in tokens)
            {
                if (t.Kind != FormatTokenKind.Locale) continue;
                // 漢数字（[DBNum1]〜[DBNum3]）は言語で字が変わる（[$-804] は中国語の漢数字、[$-409]・[$-1010411] は算用数字のまま）。
                // 日本語（411・ja-JP）と指定なしだけを読む
                if (dbnum && t.Text != "" && t.Text != "411" && t.Text != "JA-JP")
                {
                    throw new XlsxFormatUnsupportedException("dbnumlocale", "漢数字と日本語でない言語の指定 " + t.Text);
                }
                int lcid;
                bool shape = int.TryParse(t.Text, NumberStyles.AllowHexSpecifier, CultureInfo.InvariantCulture, out lcid) && ((uint)lcid >> 24) >= 2;
                if (shape || t.Text == "X-SYSDATE" || t.Text == "X-SYSTIME")
                {
                    throw new XlsxFormatUnsupportedException("locale:" + t.Text, "数の書式の言語 " + t.Text + " は数字の形か字を変える");
                }
            }
        }

        // システムの長い日付（[$-F800]）・時刻（[$-F400]）の区切りは、区切りごと頼みの形に置き換える
        List<FormatToken> ReplaceSystemFormat(List<FormatToken> tokens)
        {
            foreach (FormatToken t in tokens)
            {
                if (t.Kind != FormatTokenKind.Locale || (t.Text != "F800" && t.Text != "F400"))
                {
                    continue;
                }
                string system = t.Text == "F800" ? longDateCode : longTimeCode;
                if (string.IsNullOrEmpty(system))
                {
                    throw new XlsxFormatUnsupportedException("system:" + t.Text, "システムの長い日付・時刻の形を受け取っていない");
                }
                return Tokenize(system);
            }
            return tokens;
        }

        // PC の地域の設定の、.NET の日付と時刻の形（DateTimeFormatInfo の LongDatePattern・LongTimePattern）を、Excel の書式コードにする
        // （システムの長い日付 [$-F800]・時刻 [$-F400] の区切りを置き換える形。ブックの読み手 XlsxReader が、頼みの形から作る）。
        // 直すのは、日本語の地域の設定の形（yyyy'年'M'月'd'日'・H:mm:ss）で Excel の答えと突き合わせた部品だけ: 年（yy・yyyy）・月（M・MM）・
        // 日（d・dd）・24 時間の時（H・HH）・分（m・mm）・秒（s・ss）・'…' と "…" と \ で書いた文字・英字でない記号（文字は \ を付けてそのまま出す）。
        // ほかの部品（曜日・月名・午前午後・12 時間の時・年号・秒の小数・% など）があれば null を返す（その書式のセルは読めない。呼ぶ側は Excel に回す）。
        // Excel の m は前後の部品で月か分かが決まる（FindMinutes）ので、直した形を同じ決め方で読み、元の形の月（M）・分（m）と違えば null を返す
        public static string SystemCode(string pattern)
        {
            if (string.IsNullOrEmpty(pattern)) return null;
            StringBuilder code = new StringBuilder();
            List<FormatToken> tokens = new List<FormatToken>();
            List<bool> wantMinute = new List<bool>();
            int i = 0;
            while (i < pattern.Length)
            {
                char c = pattern[i];
                int end = i + 1;
                if (c == '\'' || c == '"')
                {
                    end = pattern.IndexOf(c, i + 1);
                    if (end < 0) return null;
                    AppendSystemLiteral(code, tokens, pattern.Substring(i + 1, end - i - 1));
                    i = end + 1;
                    continue;
                }
                if (c == '\\')
                {
                    if (i + 1 >= pattern.Length) return null;
                    AppendSystemLiteral(code, tokens, pattern.Substring(i + 1, 1));
                    i += 2;
                    continue;
                }
                while (end < pattern.Length && pattern[end] == c) end++;
                if (c == '%') return null;
                if (!char.IsLetter(c))
                {
                    AppendSystemLiteral(code, tokens, pattern.Substring(i, end - i));
                    i = end;
                    continue;
                }
                string part = SystemPart(c, end - i);
                if (part == null) return null;
                code.Append(part);
                tokens.Add(new FormatToken(FormatTokenKind.Date, part));
                if (part[0] == 'm') wantMinute.Add(c == 'm');
                i = end;
            }
            bool[] minute = FindMinutes(tokens);
            int k = 0;
            for (int j = 0; j < tokens.Count; j++)
            {
                if (tokens[j].Kind != FormatTokenKind.Date || tokens[j].Text[0] != 'm') continue;
                if (minute[j] != wantMinute[k]) return null;
                k++;
            }
            return code.ToString();
        }

        // .NET の日付と時刻の部品 1 つ（同じ文字の連なり）を Excel の部品にする。直せなければ null
        static string SystemPart(char c, int count)
        {
            if (c == 'y') return count == 2 ? "yy" : count == 4 ? "yyyy" : null;
            if (count > 2) return null;
            switch (c)
            {
                case 'M': case 'm': return new string('m', count);
                case 'd': return new string('d', count);
                case 'H': return new string('h', count);
                case 's': return new string('s', count);
                default: return null;
            }
        }

        // 文字を 1 文字ずつ \ を付けて出す（Excel の書式の記号として読ませない。" で囲む形は "¥" が $ になるので使わない）
        static void AppendSystemLiteral(StringBuilder code, List<FormatToken> tokens, string text)
        {
            foreach (char ch in text)
            {
                code.Append('\\').Append(ch);
            }
            tokens.Add(new FormatToken(FormatTokenKind.Literal, text));
        }

        // ---------------------------------------------------------------- 数の丸めと標準の書式

        // 有効数字 15 桁に丸める。17 桁の表現の 16・17 桁目が 50 以下なら切り捨て、51 以上なら切り上げる
        public static double RoundSignificant(double v)
        {
            if (v == 0 || double.IsNaN(v) || double.IsInfinity(v))
            {
                return v;
            }
            CultureInfo inv = CultureInfo.InvariantCulture;
            string g = Math.Abs(v).ToString("G17", inv);
            int ePos = g.IndexOf('E');
            string mantissa = ePos < 0 ? g : g.Substring(0, ePos);
            int dot = mantissa.IndexOf('.');
            string intPart = dot < 0 ? mantissa : mantissa.Substring(0, dot);
            string fracPart = dot < 0 ? "" : mantissa.Substring(dot + 1);
            string digits = intPart + fracPart;
            int exp10 = intPart.Length - 1 + (ePos < 0 ? 0 : int.Parse(g.Substring(ePos + 1), NumberStyles.AllowLeadingSign, inv));
            string trimmed = digits.TrimStart('0');
            exp10 -= digits.Length - trimmed.Length;
            string mant = trimmed.PadRight(17, '0').Substring(0, 17);
            decimal head = decimal.Parse(mant.Substring(0, 15), inv);
            int tail = int.Parse(mant.Substring(15, 2), inv);
            if (tail > 50)
            {
                head += 1;
            }
            int shift = exp10 - 14;
            double result;
            // double の最大の近く（1.7976931348623157E+308）は、丸めると double を超えるので、丸めない（Excel も 1.7977E+308 と出す）
            if (!double.TryParse(head.ToString(inv) + "E" + shift.ToString(inv), NumberStyles.Float, inv, out result) || double.IsInfinity(result))
            {
                return v;
            }
            return v < 0 ? -result : result;
        }

        // 有効数字 15 桁に丸めた値（負でない）を、指数を使わない 10 進の字にする。末尾の 0 と、整数なら小数点は付けない（1E-100 は 0.000…1）
        public static string PlainSignificant(double a)
        {
            if (a == 0)
            {
                return "0";
            }
            CultureInfo inv = CultureInfo.InvariantCulture;
            string e = RoundSignificant(a).ToString("E14", inv);
            int ePos = e.IndexOf('E');
            string digits = (e.Substring(0, 1) + e.Substring(2, ePos - 2)).TrimEnd('0');
            int exp = int.Parse(e.Substring(ePos + 1), NumberStyles.AllowLeadingSign, inv);
            if (exp < 0)
            {
                return "0." + new string('0', -exp - 1) + digits;
            }
            if (digits.Length <= exp + 1)
            {
                return digits + new string('0', exp + 1 - digits.Length);
            }
            return digits.Substring(0, exp + 1) + "." + digits.Substring(exp + 1);
        }

        // 標準（General）。11 文字（負なら 10 文字）に収める。丸めで値が変わらないなら固定の形、変わるなら、
        // 固定の形で出せる桁の数が指数の形の桁の数以上のときだけ固定の形にする
        public static string FormatGeneral(double v)
        {
            if (v == 0)
            {
                return "0";
            }
            CultureInfo inv = CultureInfo.InvariantCulture;
            bool neg = v < 0;
            double a = Math.Abs(v);
            int width = neg ? 10 : 11;
            double exp = Math.Floor(Math.Log10(a));
            double mant = a / Math.Pow(10, exp);
            int expDigits = Math.Abs(exp) >= 100 ? 3 : 2;
            int avail = Math.Max(width - (2 + expDigits) - 2, 0);
            double mr = Math.Round(mant, avail, MidpointRounding.AwayFromZero);
            if (mr >= 10)
            {
                mr = mr / 10;
                exp++;
            }
            string sci = mr.ToString("0." + new string('#', Math.Max(avail, 1)), inv) + "E" + (exp < 0 ? "-" : "+") + Math.Abs(exp).ToString(new string('0', expDigits), inv);
            string fixedText = null;
            if (a < 1e15)
            {
                int intLen = exp >= 0 ? (int)exp + 1 : 1;
                int decimals = Math.Min(Math.Max(width - intLen - 1, 0), 27);
                decimal da = (decimal)a;
                decimal r = Math.Round(da, decimals, MidpointRounding.AwayFromZero);
                string text = r.ToString("0." + new string('#', Math.Max(decimals, 1)), inv);
                bool exact = r == da;
                int leadZeros = exp < 0 ? -(int)exp - 1 : 0;
                int positions = intLen + decimals - (exp < 0 ? 1 + leadZeros : 0);
                if (text.Length <= width && r != 0 && (exact || positions >= avail + 1))
                {
                    fixedText = text;
                }
            }
            string result = fixedText ?? sci;
            return neg ? "-" + result : result;
        }

        // 標準の書式で、生の文字（<v>）がそのまま字になる数か。整数部に余計な 0 が無く、小数部の末尾が 0 でなく、11 文字以内
        // （11 文字以内なら有効数字は 15 桁以内で、丸めでも値が変わらないので、固定の形の規則でそのまま出る）
        static bool IsPlainGeneral(string v)
        {
            int n = v.Length;
            if (n == 0 || n > 11)
            {
                return false;
            }
            int i = 0;
            if (v[0] == '-')
            {
                if (n == 1)
                {
                    return false;
                }
                i = 1;
            }
            int intStart = i;
            while (i < n && v[i] >= '0' && v[i] <= '9')
            {
                i++;
            }
            int intLen = i - intStart;
            if (intLen == 0 || (intLen > 1 && v[intStart] == '0'))
            {
                return false;
            }
            if (i == n)
            {
                // "-0" は除く
                return !(intLen == 1 && v[intStart] == '0' && intStart == 1);
            }
            if (v[i] != '.')
            {
                return false;
            }
            i++;
            int fracStart = i;
            while (i < n && v[i] >= '0' && v[i] <= '9')
            {
                i++;
            }
            return i == n && i != fracStart && v[n - 1] != '0';
        }

        // ---------------------------------------------------------------- 日付と時刻

        static DateParts SerialToParts(double serial, bool date1904, int fracDigits)
        {
            double scale = Math.Pow(10, fracDigits);
            double ticks = Math.Round(serial * 86400 * scale, MidpointRounding.AwayFromZero);
            double dayUnits = 86400 * scale;
            double days = Math.Floor(ticks / dayUnits);
            double rest = ticks - days * dayUnits;
            double totalSec = Math.Floor(rest / scale);
            DateParts p = new DateParts();
            p.Days = days;
            p.Hour = (int)Math.Floor(totalSec / 3600);
            p.Minute = (int)Math.Floor((totalSec % 3600) / 60);
            p.Second = (int)(totalSec % 60);
            p.Sub = (long)(rest - totalSec * scale);
            p.TotalSeconds = days * 86400 + totalSec;
            DateTime d;
            // 9999 年 12 月 31 日を超える日（経過時間だけの区切りは日付を使わない）
            if (days > (date1904 ? 2957003 : 2958465))
            {
                p.Year = 0;
                p.Month = 1;
                p.Day = 1;
                p.Dow = 0;
                p.Date = DateTime.MaxValue;
                return p;
            }
            if (date1904)
            {
                d = new DateTime(1904, 1, 1).AddDays(days);
                p.Dow = (int)d.DayOfWeek;
            }
            else if (days == 60)
            {
                // 1900 年 2 月 29 日（Excel の 1900 年起点にだけある日）
                p.Year = 1900;
                p.Month = 2;
                p.Day = 29;
                p.Dow = 3;
                p.Date = new DateTime(1900, 2, 28);
                return p;
            }
            else if (days == 0)
            {
                p.Year = 1900;
                p.Month = 1;
                p.Day = 0;
                p.Dow = 6;
                p.Date = new DateTime(1899, 12, 31);
                return p;
            }
            else
            {
                d = days < 60 ? new DateTime(1899, 12, 31).AddDays(days) : new DateTime(1899, 12, 30).AddDays(days);
                p.Dow = (int)((days + 6) % 7);
            }
            p.Year = d.Year;
            p.Month = d.Month;
            p.Day = d.Day;
            p.Date = d;
            return p;
        }

        string Pad(long value, int width)
        {
            return value.ToString(new string('0', Math.Max(width, 1)), inv);
        }

        // 元号の番号（0 = 令和 … 4 = 明治）。明治より前は -1
        static int EraOf(DateTime date)
        {
            if (date >= new DateTime(2019, 5, 1)) return 0;
            if (date >= new DateTime(1989, 1, 8)) return 1;
            if (date >= new DateTime(1926, 12, 25)) return 2;
            if (date >= new DateTime(1912, 7, 30)) return 3;
            if (date >= new DateTime(1868, 1, 1)) return 4;
            return -1;
        }

        static int EraStartYear(int era)
        {
            switch (era)
            {
                case 0: return 2019;
                case 1: return 1989;
                case 2: return 1926;
                case 3: return 1912;
                default: return 1868;
            }
        }

        static int CountFractionDigits(List<FormatToken> tokens)
        {
            int frac = 0;
            for (int k = 0; k < tokens.Count; k++)
            {
                if (tokens[k].Kind != FormatTokenKind.Point)
                {
                    continue;
                }
                int cnt = 0;
                int j = k + 1;
                while (j < tokens.Count && tokens[j].Kind == FormatTokenKind.Digit && tokens[j].Text == "0")
                {
                    cnt++;
                    j++;
                }
                frac = Math.Max(frac, cnt);
            }
            return frac;
        }

        // m・mm が分か（前の日付の部品が時、または後ろが秒）
        static bool[] FindMinutes(List<FormatToken> tokens)
        {
            bool[] minute = new bool[tokens.Count];
            for (int k = 0; k < tokens.Count; k++)
            {
                FormatToken t = tokens[k];
                if (t.Kind != FormatTokenKind.Date || t.Text[0] != 'm' || t.Text.Length > 2)
                {
                    continue;
                }
                FormatToken prev = null;
                FormatToken next = null;
                for (int j = k - 1; j >= 0 && prev == null; j--)
                {
                    if (tokens[j].Kind == FormatTokenKind.Date || tokens[j].Kind == FormatTokenKind.Elapsed) prev = tokens[j];
                }
                for (int j = k + 1; j < tokens.Count && next == null; j++)
                {
                    if (tokens[j].Kind == FormatTokenKind.Date || tokens[j].Kind == FormatTokenKind.Elapsed) next = tokens[j];
                }
                minute[k] = (prev != null && prev.Text[0] == 'h') || (next != null && next.Text[0] == 's');
            }
            return minute;
        }

        string FormatDate(double v, List<FormatToken> tokens)
        {
            int frac = CountFractionDigits(tokens);
            DateParts p = SerialToParts(v, date1904, frac);
            bool hasAmPm = tokens.Exists(t => t.Kind == FormatTokenKind.AmPm);
            bool[] minute = FindMinutes(tokens);
            int era = EraOf(p.Date);
            // [$-411]（日本語）を指定した区切りは、月名・曜日・午前午後を日本語の名前で出す（mmm は 1、mmmm は 1月、ddd は 水、dddd は 水曜日、AM/PM は 午前）。
            // [$-409]（英語（米国））を指定した区切りは、aaa・aaaa の曜日を英語の名前で、午前午後を AM・PM で出し、和暦の年 r を西暦の 4 桁で出す
            bool japaneseNames = tokens.Exists(t => t.Kind == FormatTokenKind.Locale && t.Text == "411");
            bool englishNames = tokens.Exists(t => t.Kind == FormatTokenKind.Locale && t.Text == "409");
            StringBuilder sb = new StringBuilder();
            for (int k = 0; k < tokens.Count; k++)
            {
                FormatToken t = tokens[k];
                switch (t.Kind)
                {
                    case FormatTokenKind.Literal: sb.Append(t.Text); break;
                    case FormatTokenKind.Skip: sb.Append(' '); break;
                    case FormatTokenKind.Fill: case FormatTokenKind.Locale: case FormatTokenKind.Condition: break;
                    case FormatTokenKind.Point:
                        k = AppendDateFraction(sb, tokens, k, p, frac);
                        break;
                    case FormatTokenKind.Digit: throw new XlsxFormatUnsupportedException("datedigit", "日付の書式に数字の部品");
                    case FormatTokenKind.Comma: sb.Append(','); break;
                    case FormatTokenKind.Slash: sb.Append('/'); break;
                    case FormatTokenKind.AmPm:
                        bool pm = p.Hour >= 12;
                        // [$-411] の区切りは AM/PM・am/pm・A/P のどれも 午前・午後、[$-409] の区切りはどれも AM・PM
                        if (japaneseNames) sb.Append(pm ? "午後" : "午前");
                        else if (englishNames) sb.Append(pm ? "PM" : "AM");
                        else if (t.Text.Length == 5) sb.Append(pm ? t.Text.Substring(3, 2) : t.Text.Substring(0, 2));
                        else sb.Append(pm ? t.Text.Substring(2, 1) : t.Text.Substring(0, 1));
                        break;
                    case FormatTokenKind.Elapsed:
                        double val = t.Text[0] == 'h' ? Math.Floor(p.TotalSeconds / 3600) : t.Text[0] == 'm' ? Math.Floor(p.TotalSeconds / 60) : p.TotalSeconds;
                        if (val >= 7.9e27) throw new XlsxFormatUnsupportedException("elapsedlarge", "経過時間が大きすぎる");
                        sb.Append(((decimal)val).ToString(new string('0', t.Text.Length), inv));
                        break;
                    case FormatTokenKind.Date:
                        AppendDatePart(sb, t.Text, p, minute[k], hasAmPm, era, japaneseNames, englishNames);
                        break;
                    case FormatTokenKind.General: throw new XlsxFormatUnsupportedException("dategeneral", "日付の書式に General");
                    case FormatTokenKind.At: throw new XlsxFormatUnsupportedException("dateat", "日付の書式に @");
                    case FormatTokenKind.Percent: sb.Append('%'); break;
                    case FormatTokenKind.Exponent: throw new XlsxFormatUnsupportedException("dateexp", "日付の書式に E");
                }
            }
            return sb.ToString();
        }

        // 秒の小数（. の後ろの数字の部品）。読み進めた最後の添字を返す
        int AppendDateFraction(StringBuilder sb, List<FormatToken> tokens, int k, DateParts p, int frac)
        {
            int cnt = 0;
            int j = k + 1;
            while (j < tokens.Count && tokens[j].Kind == FormatTokenKind.Digit)
            {
                cnt++;
                j++;
            }
            sb.Append('.');
            if (cnt == 0)
            {
                return k;
            }
            sb.Append(Pad(p.Sub, frac).Substring(0, cnt));
            return j - 1;
        }

        void AppendDatePart(StringBuilder sb, string x, DateParts p, bool isMinute, bool hasAmPm, int era, bool japaneseNames, bool englishNames)
        {
            switch (x[0])
            {
                case 'y':
                    sb.Append(x.Length <= 2 ? Pad(p.Year % 100, 2) : Pad(p.Year, 4));
                    break;
                case 'm':
                    if (isMinute) sb.Append(Pad(p.Minute, x.Length));
                    else if (x.Length <= 2) sb.Append(Pad(p.Month, x.Length));
                    else if (japaneseNames) AppendJapaneseMonth(sb, x.Length, p.Month);
                    else if (x.Length == 3) sb.Append(MonthsShort, (p.Month - 1) * 3, 3);
                    else if (x.Length == 5) sb.Append(MonthsShort[(p.Month - 1) * 3]);
                    else sb.Append(MonthsLong.Split(',')[p.Month - 1]);
                    break;
                case 'd':
                    if (x.Length <= 2) sb.Append(Pad(p.Day, x.Length));
                    else if (japaneseNames) sb.Append(DaysJa[p.Dow]).Append(x.Length == 3 ? "" : "曜日");
                    else if (x.Length == 3) sb.Append(DaysShort, p.Dow * 3, 3);
                    else sb.Append(DaysLong.Split(',')[p.Dow]);
                    break;
                case 'h':
                    int h = p.Hour;
                    if (hasAmPm)
                    {
                        h = h % 12;
                        if (h == 0) h = 12;
                    }
                    sb.Append(Pad(h, Math.Min(x.Length, 2)));
                    break;
                case 's':
                    sb.Append(Pad(p.Second, Math.Min(x.Length, 2)));
                    break;
                case 'a':
                    if (englishNames) sb.Append(x.Length == 3 ? DaysShort.Substring(p.Dow * 3, 3) : DaysLong.Split(',')[p.Dow]);
                    else sb.Append(DaysJa[p.Dow]).Append(x.Length == 3 ? "" : "曜日");
                    break;
                case 'r':
                    AppendEraYear(sb, x.Length, p, era, englishNames);
                    break;
                case 'g':
                    // [$-409] の区切りでは元号を出さない（[$-409]ggge は 2019）
                    if (englishNames) break;
                    if (era < 0) throw new XlsxFormatUnsupportedException("era", "明治より前の和暦");
                    if (x.Length == 1) sb.Append(EraLetters[era]);
                    else if (x.Length == 2) sb.Append(EraShort[era]);
                    else sb.Append(EraLong, era * 2, 2);
                    break;
                case 'e':
                    // [$-409] の区切りでは西暦の 4 桁（e・ee のどちらも）
                    if (englishNames)
                    {
                        sb.Append(Pad(p.Year, 4));
                        break;
                    }
                    if (era < 0) throw new XlsxFormatUnsupportedException("era", "明治より前の和暦");
                    sb.Append(Pad(p.Year - EraStartYear(era) + 1, Math.Min(x.Length, 2)));
                    break;
            }
        }

        // 日本語の月名（[$-411]）。mmm は 12、mmmmm は月名の 1 文字目（12月 の 1）、mmmm と 6 文字以上は 12月
        void AppendJapaneseMonth(StringBuilder sb, int length, int month)
        {
            string number = month.ToString(inv);
            if (length == 3) sb.Append(number);
            else if (length == 5) sb.Append(number[0]);
            else sb.Append(number).Append("月");
        }

        // 和暦の年 r（2 桁の年。rr 以上は元号の名前と 2 桁の年: 令和07）。[$-409] の区切りでは西暦の 4 桁
        void AppendEraYear(StringBuilder sb, int length, DateParts p, int era, bool englishNames)
        {
            if (englishNames)
            {
                sb.Append(Pad(p.Year, 4));
                return;
            }
            if (era < 0) throw new XlsxFormatUnsupportedException("era", "明治より前の和暦");
            if (length >= 2) sb.Append(EraLong, era * 2, 2);
            sb.Append(Pad(p.Year - EraStartYear(era) + 1, 2));
        }

        // ---------------------------------------------------------------- 数

        static string RenderLiteral(FormatToken t)
        {
            switch (t.Kind)
            {
                case FormatTokenKind.Literal: return t.Text;
                case FormatTokenKind.Skip: return " ";
                case FormatTokenKind.Percent: return "%";
                case FormatTokenKind.Point: return ".";
                case FormatTokenKind.General: throw new XlsxFormatUnsupportedException("generalmix", "General と他の部品が混ざる");
                case FormatTokenKind.Date: throw new XlsxFormatUnsupportedException("datemix", "日付と数値の部品が混ざる");
                default: return "";
            }
        }

        static string PlaceFill(string x)
        {
            return x == "0" ? "0" : x == "?" ? " " : "";
        }

        // 数の書式（分数でないもの）の部品の位置と数
        sealed class NumberLayout
        {
            public int PointAt = -1;
            public int ExpAt = -1;
            public int SlashAt = -1;
            public int Percent;
            public int MantEnd;
            public int IntEnd;
            public int FirstIntDigit = -1;
            public int LastIntDigit = -1;
            public bool Grouping;
            public int ScaleCommas;
            public int IntPlaces;
            public List<string> FracPlaces = new List<string>();
        }

        static NumberLayout LayoutNumber(List<FormatToken> tokens)
        {
            NumberLayout l = new NumberLayout();
            for (int k = 0; k < tokens.Count; k++)
            {
                FormatToken t = tokens[k];
                if (t.Kind == FormatTokenKind.Point && l.PointAt < 0 && l.ExpAt < 0) l.PointAt = k;
                if (t.Kind == FormatTokenKind.Exponent && l.ExpAt < 0) l.ExpAt = k;
                if (t.Kind == FormatTokenKind.Slash) l.SlashAt = k;
                if (t.Kind == FormatTokenKind.Percent) l.Percent++;
            }
            l.MantEnd = l.ExpAt >= 0 ? l.ExpAt : tokens.Count;
            l.IntEnd = l.PointAt >= 0 ? l.PointAt : l.MantEnd;
            for (int k = 0; k < l.IntEnd; k++)
            {
                if (tokens[k].Kind != FormatTokenKind.Digit) continue;
                if (l.FirstIntDigit < 0) l.FirstIntDigit = k;
                l.LastIntDigit = k;
                l.IntPlaces++;
            }
            for (int k = 0; k < l.MantEnd; k++)
            {
                if (tokens[k].Kind != FormatTokenKind.Comma) continue;
                if (l.FirstIntDigit >= 0 && k > l.FirstIntDigit && k < l.LastIntDigit)
                {
                    l.Grouping = true;
                    continue;
                }
                // 数字か小数点の直後（間の , は数えない）で、後ろに数字の続かない , は千で割る（0,・0.0,・小数点の後ろの 0.,）
                int j = k - 1;
                while (j >= 0 && tokens[j].Kind == FormatTokenKind.Comma) j--;
                bool afterDigit = j >= 0 && (tokens[j].Kind == FormatTokenKind.Digit || tokens[j].Kind == FormatTokenKind.Point);
                if (afterDigit && (k + 1 >= l.MantEnd || tokens[k + 1].Kind != FormatTokenKind.Digit)) l.ScaleCommas++;
            }
            // 指数の形では , で千で割らない（0,E+0・0.,E+0 の 1234567 は 1E+6・1.E+6）
            if (l.ExpAt >= 0) l.ScaleCommas = 0;
            if (l.PointAt >= 0)
            {
                for (int k = l.PointAt + 1; k < l.MantEnd; k++)
                {
                    if (tokens[k].Kind == FormatTokenKind.Digit) l.FracPlaces.Add(tokens[k].Text);
                }
            }
            return l;
        }

        string RenderNumberTokens(double a, List<FormatToken> tokens)
        {
            NumberLayout l = LayoutNumber(tokens);
            if (l.SlashAt >= 0)
            {
                return RenderFraction(a, tokens, l.SlashAt);
            }
            double v = a * Math.Pow(100, l.Percent) / Math.Pow(1000, l.ScaleCommas);
            // 百分率で double を超えた値（9.99999999999999E+307 を 0% で）は # を 255 個（字にすれば 255 文字を超えるのと同じ）
            if (double.IsInfinity(v))
            {
                return new string('#', HashFill);
            }
            string expText = null;
            bool zeroFillInt = false;
            if (l.ExpAt >= 0)
            {
                expText = ScaleExponent(ref v, tokens, l, out zeroFillInt);
            }
            string text;
            if (v < 7.9e27) text = Math.Round((decimal)v, Math.Min(l.FracPlaces.Count, 28), MidpointRounding.AwayFromZero).ToString("F" + l.FracPlaces.Count, inv);
            else text = v.ToString("F" + l.FracPlaces.Count, inv);
            string[] parts = text.Split('.');
            string intDigits = parts[0].TrimStart('0');
            string fracDigits = parts.Length > 1 ? parts[1] : "";

            StringBuilder sb = new StringBuilder();
            AppendIntegerPart(sb, tokens, l, intDigits, zeroFillInt);
            if (l.PointAt >= 0)
            {
                AppendFractionPart(sb, tokens, l, fracDigits);
            }
            if (l.ExpAt >= 0)
            {
                sb.Append(tokens[l.ExpAt].Text[0]).Append(expText);
                for (int k = l.ExpAt + 1; k < tokens.Count; k++)
                {
                    if (tokens[k].Kind != FormatTokenKind.Digit) sb.Append(RenderLiteral(tokens[k]));
                }
            }
            return sb.ToString();
        }

        // 指数の形。v を仮数にして、指数の字（符号と桁）を返す。整数の桁が 2 つ以上なら、指数はその桁の数の倍数（##0.0E+0・00.00E+000）。
        // 仮数の丸めは字にするときと同じ（decimal で四捨五入）で見て、整数の桁からあふれたら指数を上げ直す（999.5 を 0.00E+00 で 1.00E+03）
        string ScaleExponent(ref double v, List<FormatToken> tokens, NumberLayout l, out bool zeroFillInt)
        {
            int e = 0;
            zeroFillInt = v == 0;
            if (!zeroFillInt)
            {
                for (int pass = 0; pass < 2; pass++)
                {
                    e = (int)Math.Floor(Math.Log10(v));
                    if (l.IntPlaces > 1) e = (int)(Math.Floor((double)e / l.IntPlaces) * l.IntPlaces);
                    // 整数の桁が無い形（.00E+00）は、仮数を 1 未満にする（1234.567 は .12E+04）
                    if (l.IntPlaces == 0) e++;
                    double m = v / Math.Pow(10, e);
                    double rounded = m < 7.9e27 ? (double)Math.Round((decimal)m, Math.Min(l.FracPlaces.Count, 28), MidpointRounding.AwayFromZero) : m;
                    if (rounded < (l.IntPlaces == 0 ? 1 : Math.Pow(10, Math.Max(l.IntPlaces, 1)))) break;
                    v = rounded * Math.Pow(10, e);
                }
            }
            v = v / Math.Pow(10, e);
            int expDigits = 0;
            for (int k = l.ExpAt + 1; k < tokens.Count; k++)
            {
                if (tokens[k].Kind == FormatTokenKind.Digit) expDigits++;
            }
            return (e < 0 ? "-" : tokens[l.ExpAt].Text[1] == '+' ? "+" : "") + Pad(Math.Abs(e), expDigits);
        }

        void AppendIntegerPart(StringBuilder sb, List<FormatToken> tokens, NumberLayout l, string intDigits, bool zeroFillInt)
        {
            string[] outs = new string[l.IntEnd];
            int di = intDigits.Length - 1;
            for (int k = l.IntEnd - 1; k >= 0; k--)
            {
                FormatToken t = tokens[k];
                if (t.Kind != FormatTokenKind.Digit) continue;
                string fill = zeroFillInt ? "0" : PlaceFill(t.Text);
                if (di < 0)
                {
                    outs[k] = fill;
                }
                else if (k == l.FirstIntDigit)
                {
                    outs[k] = intDigits.Substring(0, di + 1);
                    di = -1;
                }
                else
                {
                    outs[k] = intDigits[di].ToString();
                    di--;
                }
            }
            if (l.Grouping && l.FirstIntDigit >= 0)
            {
                for (int k = l.FirstIntDigit; k <= l.LastIntDigit; k++)
                {
                    if (tokens[k].Kind == FormatTokenKind.Literal) throw new XlsxFormatUnsupportedException("grouplit", "桁区切りと文字の部品が混ざる");
                }
            }
            for (int k = 0; k < l.IntEnd; k++)
            {
                FormatToken t = tokens[k];
                if (t.Kind != FormatTokenKind.Digit)
                {
                    sb.Append(RenderLiteral(t));
                    continue;
                }
                if (!l.Grouping || k != l.FirstIntDigit)
                {
                    sb.Append(outs[k]);
                    continue;
                }
                StringBuilder joined = new StringBuilder();
                for (int j = l.FirstIntDigit; j <= l.LastIntDigit; j++)
                {
                    if (tokens[j].Kind == FormatTokenKind.Digit) joined.Append(outs[j]);
                }
                string js = joined.ToString();
                string digitsOnly = js.TrimStart(' ');
                sb.Append(js, 0, js.Length - digitsOnly.Length);
                for (int q = 0; q < digitsOnly.Length; q++)
                {
                    if (q > 0 && (digitsOnly.Length - q) % 3 == 0) sb.Append(',');
                    sb.Append(digitsOnly[q]);
                }
                k = l.LastIntDigit;
            }
            // 整数の桁の無い形（.00・.0,）でも、整数の部分は出す（1234.567 を .00 で 1234.57。0.5 は .50）
            if (l.FirstIntDigit < 0) sb.Append(intDigits);
        }

        static void AppendFractionPart(StringBuilder sb, List<FormatToken> tokens, NumberLayout l, string fracDigits)
        {
            sb.Append('.');
            string[] fracOut = new string[l.FracPlaces.Count];
            bool trailing = true;
            for (int q = l.FracPlaces.Count - 1; q >= 0; q--)
            {
                char d = fracDigits[q];
                if (trailing && d == '0' && l.FracPlaces[q] != "0")
                {
                    fracOut[q] = l.FracPlaces[q] == "?" ? " " : "";
                }
                else
                {
                    trailing = false;
                    fracOut[q] = d.ToString();
                }
            }
            int qi = 0;
            for (int k = l.PointAt + 1; k < l.MantEnd; k++)
            {
                FormatToken t = tokens[k];
                if (t.Kind == FormatTokenKind.Digit)
                {
                    sb.Append(fracOut[qi]);
                    qi++;
                }
                else
                {
                    sb.Append(RenderLiteral(t));
                }
            }
        }

        static bool IsDigitText(string text, bool noLeadingZero)
        {
            // 正規表現の ^\d+$・^[1-9][0-9]*$ と同じ（\d は Unicode の数字も含む）
            if (string.IsNullOrEmpty(text)) return false;
            for (int i = 0; i < text.Length; i++)
            {
                char c = text[i];
                if (noLeadingZero)
                {
                    if (c < '0' || c > '9' || (i == 0 && c == '0')) return false;
                }
                else if (!char.IsDigit(c))
                {
                    return false;
                }
            }
            return true;
        }

        // 分数。連分数の近似分数のうち、分母が桁に収まる最後のものを使う
        string RenderFraction(double a, List<FormatToken> tokens, int slashAt)
        {
            int numStart = slashAt;
            while (numStart > 0 && tokens[numStart - 1].Kind == FormatTokenKind.Digit) numStart--;
            int denEnd = slashAt + 1;
            while (denEnd < tokens.Count && (tokens[denEnd].Kind == FormatTokenKind.Digit || (tokens[denEnd].Kind == FormatTokenKind.Literal && IsDigitText(tokens[denEnd].Text, false)))) denEnd++;
            List<string> numPlaces = new List<string>();
            for (int k = numStart; k < slashAt; k++) numPlaces.Add(tokens[k].Text);
            List<string> denPlaces = new List<string>();
            for (int k = slashAt + 1; k < denEnd; k++) denPlaces.Add(tokens[k].Text);
            int firstInt = -1;
            for (int k = 0; k < numStart && firstInt < 0; k++)
            {
                if (tokens[k].Kind == FormatTokenKind.Digit) firstInt = k;
            }
            string denJoined = string.Join("", denPlaces);
            long fixedDen = denPlaces.Count > 0 && IsDigitText(denJoined, true) ? long.Parse(denJoined, inv) : 0;
            if (numPlaces.Count == 0) throw new XlsxFormatUnsupportedException("fraction", "分子の桁が無い分数");
            // 分子・分母の桁の 0（# 0/00 など）は、埋め方を詰めていない（分母の 0 は前に埋まる）
            if (numPlaces.Contains("0") || (fixedDen == 0 && denPlaces.Contains("0"))) throw new XlsxFormatUnsupportedException("fractionzero", "分子か分母の桁に 0 がある分数");
            bool hasInt = firstInt >= 0;
            if (a >= 7.9e27) throw new XlsxFormatUnsupportedException("fractionlarge", "整数の部分が大きい分数");
            double whole = hasInt ? Math.Floor(RoundSignificant(a)) : 0;
            double frac = hasInt ? a - Math.Floor(a) : a;
            double bestN;
            double bestD;
            // 分母を決めた仮分数の大きい分子は、半分の近くかを見る前に回す（下の fractionlarge と同じ境目）
            if (!hasInt && fixedDen > 0 && Math.Round(frac * fixedDen) >= 20001) throw new XlsxFormatUnsupportedException("fractionlarge", "分子の大きい仮分数");
            NearestFraction(frac, fixedDen, denPlaces.Count, out bestN, out bestD);
            if (hasInt && bestN >= bestD)
            {
                whole += Math.Floor(bestN / bestD);
                bestN = bestN % bestD;
            }
            // 仮分数の分子が大きいと Excel は # で埋める。分母を決めた分数は 2 万まで、決めない分数は 10 万未満までを確かめた
            if (!hasInt && bestN >= (fixedDen > 0 ? 20001 : 100000)) throw new XlsxFormatUnsupportedException("fractionlarge", "分子の大きい仮分数");
            StringBuilder sb = new StringBuilder();
            bool showFraction = bestN != 0 || !hasInt;
            // 整数の部分の最後の桁より後ろ、分子より前の部品（# #/# の空白）は、整数と分子の区切り
            int intEnd = hasInt ? tokens.FindLastIndex(numStart - 1, numStart, t => t.Kind == FormatTokenKind.Digit) + 1 : numStart;
            bool intEmpty = AppendFractionInteger(sb, tokens.GetRange(0, intEnd), hasInt, whole, showFraction);
            List<FormatToken> separator = tokens.GetRange(intEnd, numStart - intEnd);
            // ? の桁があれば、出さない部分も空白で埋める（# ?/? の 0 は 0 と空白 4 つ）。無ければ埋めず、区切りも出さない（# #/# の 0 は 0）
            bool pads = numPlaces.Contains("?") || (fixedDen == 0 && denPlaces.Contains("?")) || tokens.GetRange(0, intEnd).Exists(t => t.Kind == FormatTokenKind.Digit && t.Text == "?");
            if (!showFraction)
            {
                if (pads)
                {
                    foreach (FormatToken t in separator) sb.Append(RenderLiteral(t));
                    sb.Append(' ', numPlaces.Count + 1 + denPlaces.Count);
                }
            }
            else
            {
                // 整数の部分が何も出さず、分子に ? が無ければ、区切りも出さない（# #/# の 0.5 は 1/2。# ?/# は  1/2）
                if (!intEmpty || numPlaces.Contains("?"))
                {
                    foreach (FormatToken t in separator) sb.Append(RenderLiteral(t));
                }
                sb.Append(PadFractionNumber(((long)bestN).ToString(inv), numPlaces, true)).Append('/');
                string dText = ((long)bestD).ToString(inv);
                sb.Append(fixedDen == 0 ? PadFractionNumber(dText, denPlaces, false) : dText);
            }
            for (int k = denEnd; k < tokens.Count; k++) sb.Append(RenderLiteral(tokens[k]));
            return sb.ToString();
        }

        // 分数の整数の部分（整数の最後の桁までの部品。整数が無ければ分子より前の文字）。整数の桁は数の書式の整数の部分と同じに埋め、
        // 桁区切りも付ける（00 ?/? で 05 1/2、0,000 ?/? で 0,005 1/2、?? ?/? で  5 1/2）。整数が 0 なら、分数を出すときは桁の埋めだけ
        // （# ?/? で  1/2、0 ?/? で 0 1/2）、分数を出さないとき（値が 0）は 0 を 1 桁出す（# ?/? で 0）。
        // 整数の桁が何も出さなかったか（整数が 0 で分数を出し、桁が # だけ）を返す
        bool AppendFractionInteger(StringBuilder sb, List<FormatToken> intTokens, bool hasInt, double whole, bool showFraction)
        {
            if (!hasInt)
            {
                foreach (FormatToken t in intTokens) sb.Append(RenderLiteral(t));
                return true;
            }
            if (intTokens.Exists(t => t.Kind == FormatTokenKind.Point || t.Kind == FormatTokenKind.Exponent))
            {
                throw new XlsxFormatUnsupportedException("fraction", "分数の整数の部分に小数点か指数");
            }
            NumberLayout l = LayoutNumber(intTokens);
            string intDigits = whole != 0 ? ((decimal)whole).ToString(inv) : showFraction ? "" : "0";
            AppendIntegerPart(sb, intTokens, l, intDigits, false);
            return intDigits == "" && !intTokens.Exists(t => t.Kind == FormatTokenKind.Digit && t.Text != "#");
        }

        static void NearestFraction(double frac, long fixedDen, int denDigits, out double bestN, out double bestD)
        {
            bestN = 0;
            bestD = 1;
            if (fixedDen > 0)
            {
                bestD = fixedDen;
                // 分子が半分の近くで、ちょうど半分ではないとき（2.675 を # ??/100 で 67.49999…）は、Excel の丸めの向きが値によって違う
                // （2 68/100・40.305 で 40 30/100）。ちょうど半分（0.125 を ?/4）は切り上げる
                double n = frac * fixedDen;
                double half = n - Math.Floor(n) - 0.5;
                if (half != 0 && Math.Abs(half) < 1e-9 * Math.Max(1, n)) throw new XlsxFormatUnsupportedException("fractionhalf", "分母を決めた分数の分子がちょうど半分の近く");
                bestN = Math.Round(n, MidpointRounding.AwayFromZero);
                return;
            }
            double maxD = Math.Pow(10, denDigits) - 1;
            double h0 = 0;
            double h1 = 1;
            double k0 = 1;
            double k1 = 0;
            double x = frac;
            for (int step = 0; step < 64; step++)
            {
                double ai = Math.Floor(x);
                double h2 = ai * h1 + h0;
                double k2 = ai * k1 + k0;
                if (k2 > maxD) break;
                bestN = h2;
                bestD = k2;
                h0 = h1;
                h1 = h2;
                k0 = k1;
                k1 = k2;
                double rest = x - ai;
                if (rest < 1e-12) break;
                x = 1 / rest;
            }
        }

        // 分子は前に、分母は後ろに、桁の部品の埋め（0 は 0、? は空白、# は無し）を足す
        static string PadFractionNumber(string text, List<string> places, bool before)
        {
            if (text.Length >= places.Count)
            {
                return text;
            }
            StringBuilder pad = new StringBuilder();
            if (before)
            {
                for (int q = 0; q < places.Count - text.Length; q++) pad.Append(PlaceFill(places[q]));
                return pad + text;
            }
            for (int q = text.Length; q < places.Count; q++) pad.Append(PlaceFill(places[q]));
            return text + pad;
        }

        // ---------------------------------------------------------------- 漢数字（[DBNum1]〜[DBNum3]）

        static string DigitsOf(int kind)
        {
            return kind == 1 ? KanjiDigits1 : kind == 2 ? KanjiDigits2 : KanjiDigits3;
        }

        static string MapDigits(string text, int kind)
        {
            string digits = DigitsOf(kind);
            StringBuilder sb = new StringBuilder();
            foreach (char ch in text)
            {
                if (ch >= '0' && ch <= '9') sb.Append(digits[ch - '0']);
                else sb.Append(ch);
            }
            return sb.ToString();
        }

        // 標準（General）の漢数字は位取り（千百十・万億兆。[DBNum2] は阡百拾・萬）で出す
        string KanjiPositional(double a, int kind)
        {
            string digits = DigitsOf(kind);
            string small = kind == 2 ? " 拾百阡" : " 十百千";
            string big = kind == 2 ? " 萬億兆京" : " 万億兆京";
            // 1 京（1E+16）以上は、Excel が位取りでなく桁を並べる（規則を詰めていない）
            if (a >= 1e16) throw new XlsxFormatUnsupportedException("dbnumlarge", "漢数字の位取りの数が大きい");
            string text = PlainSignificant(a);
            // とても小さい値も桁を並べる（1E-100 は 〇.〇…一）。並べた字が 255 文字を超えると、Excel は指数の形（1E-254）で出す（形を詰めていない）
            if (text.Length > 255) throw new XlsxFormatUnsupportedException("dbnumexp", "漢数字の標準が指数の形になる");
            string[] parts = text.Split('.');
            string ip = parts[0].TrimStart('0');
            StringBuilder sb = new StringBuilder();
            if (ip == "")
            {
                sb.Append(digits[0]);
            }
            else
            {
                int groups = (ip.Length + 3) / 4;
                ip = ip.PadLeft(groups * 4, '0');
                for (int g = 0; g < groups; g++)
                {
                    string chunk = ip.Substring(g * 4, 4);
                    if (chunk == "0000") continue;
                    for (int q = 0; q < 4; q++)
                    {
                        int d = chunk[q] - '0';
                        if (d == 0) continue;
                        int unit = 3 - q;
                        if (!(d == 1 && unit != 0 && kind != 2)) sb.Append(digits[d]);
                        if (unit != 0) sb.Append(small[unit]);
                    }
                    int bigUnit = groups - 1 - g;
                    if (bigUnit != 0) sb.Append(big[bigUnit]);
                }
            }
            if (parts.Length > 1)
            {
                sb.Append('.').Append(MapDigits(parts[1], kind));
            }
            return sb.ToString();
        }

        // ---------------------------------------------------------------- 区切りの選び方と全体

        string RenderSectionNumber(FormatSection section, double a)
        {
            List<FormatToken> tokens = section.Tokens;
            if (tokens.Count == 0)
            {
                return "";
            }
            int dbnum = 0;
            foreach (FormatToken t in tokens)
            {
                if (t.Kind == FormatTokenKind.DbNum) dbnum = int.Parse(t.Text.Substring(5), inv);
            }
            if (dbnum > 0)
            {
                return RenderDbNum(section, a, dbnum);
            }
            bool isGeneral = tokens.Exists(t => t.Kind == FormatTokenKind.General);
            // 小数点だけの区切り（. ・.,）も数の区切り
            bool hasDigit = tokens.Exists(t => t.Kind == FormatTokenKind.Digit || t.Kind == FormatTokenKind.Point);
            if (isGeneral || (!section.IsDate && !hasDigit))
            {
                StringBuilder sb = new StringBuilder();
                foreach (FormatToken t in tokens) sb.Append(t.Kind == FormatTokenKind.General ? FormatGeneral(a) : RenderLiteral(t));
                return sb.ToString();
            }
            if (section.IsDate)
            {
                return FormatDate(a, tokens);
            }
            return RenderNumberTokens(a, tokens);
        }

        string RenderDbNum(FormatSection section, double a, int dbnum)
        {
            if (dbnum > 3) throw new XlsxFormatUnsupportedException("dbnum", "[DBNum" + dbnum + "]");
            List<FormatToken> rest = section.Tokens.FindAll(t => t.Kind != FormatTokenKind.DbNum && t.Kind != FormatTokenKind.Locale);
            FormatSection plain = new FormatSection();
            plain.Tokens = rest;
            plain.IsDate = section.IsDate;
            plain.Cond = section.Cond;
            plain.HasAt = section.HasAt;
            if (rest.Count == 1 && rest[0].Kind == FormatTokenKind.General)
            {
                return KanjiPositional(a, dbnum);
            }
            if (section.IsDate)
            {
                // [DBNum1]・[DBNum2] の日付は、部品ごとに位取りと 1 文字ずつが混ざる（規則を詰めていない）
                if (dbnum != 3) throw new XlsxFormatUnsupportedException("dbnumdate", "[DBNum" + dbnum + "] の日付");
                // 日付は言語（[$-411]）を残す（午前・午後・曜日が日本語の名前になる。[DBNum3][$-411]h:mm AM/PM で ６:００ 午後）。
                // 日本語の月名（mmm の 3・mmmm の 3月）は全角の数字にならない（部品ごとに分ける規則を詰めていない）
                List<FormatToken> dateTokens = section.Tokens.FindAll(t => t.Kind != FormatTokenKind.DbNum);
                // 411 でない言語の日付（[DBNum3][$-409]mmm d ddd は Mar 15 Wed で、全角の数字にならない）は読まない
                if (dateTokens.Exists(t => t.Kind == FormatTokenKind.Locale && t.Text != "411" && t.Text != ""))
                {
                    throw new XlsxFormatUnsupportedException("dbnumdate", "[DBNum3] と 411 でない言語の日付");
                }
                bool japanese = dateTokens.Exists(t => t.Kind == FormatTokenKind.Locale && t.Text == "411");
                if (japanese && dateTokens.Exists(t => t.Kind == FormatTokenKind.Date && t.Text[0] == 'm' && t.Text.Length >= 3))
                {
                    throw new XlsxFormatUnsupportedException("dbnumdate", "[DBNum3] の日本語の月名");
                }
                FormatSection dated = new FormatSection();
                dated.Tokens = dateTokens;
                dated.IsDate = true;
                return MapDigits(RenderSectionNumber(dated, a), 3);
            }
            foreach (FormatToken t in rest)
            {
                if (t.Kind == FormatTokenKind.General || t.Kind == FormatTokenKind.Exponent || t.Kind == FormatTokenKind.Slash)
                {
                    throw new XlsxFormatUnsupportedException("dbnummix", "[DBNum] と標準・指数・分数");
                }
            }
            return MapDigits(RenderSectionNumber(plain, a), dbnum);
        }

        static bool TestCond(FormatToken c, double v)
        {
            switch (c.Op)
            {
                case "<": return v < c.Bound;
                case "<=": return v <= c.Bound;
                case ">": return v > c.Bound;
                case ">=": return v >= c.Bound;
                case "=": return v == c.Bound;
                case "<>": return v != c.Bound;
            }
            return false;
        }

        static bool IsElapsedOnly(FormatSection s)
        {
            int date = 0;
            int elapsed = 0;
            foreach (FormatToken t in s.Tokens)
            {
                if (t.Kind == FormatTokenKind.Date) date++;
                else if (t.Kind == FormatTokenKind.Elapsed) elapsed++;
            }
            return date == 0 && elapsed == 1;
        }

        // 秒（秒の小数があればその桁）に丸めた日が、9999 年 12 月 31 日（1900 年起点は 2958465 日、1904 年起点は 2957003 日）を超えるか
        // （yyyy/m/d h:mm の 2958465.999995 は丸めると次の日なので #）。丸め方は SerialToParts と同じ
        bool BeyondLastDay(FormatSection s, double a)
        {
            double scale = Math.Pow(10, CountFractionDigits(s.Tokens));
            double ticks = Math.Round(a * 86400 * scale, MidpointRounding.AwayFromZero);
            return Math.Floor(ticks / (86400 * scale)) > (date1904 ? 2957003 : 2958465);
        }

        // 区切り 1 つで字にする。signed なら負号を付ける。255 文字を超える字は # を 255 個（1E+300 を 0.000 で。負号も数える）。
        // 漢数字の標準（[DBNum1]General）は、桁を並べた字が 255 文字までなら、負号が付いて 256 文字になっても出す
        string WithSign(FormatSection s, double v, bool signed)
        {
            string text = SignedText(s, v, signed);
            return text.Length > 255 && !IsDbNumGeneral(s) ? new string('#', HashFill) : text;
        }

        static bool IsDbNumGeneral(FormatSection s)
        {
            if (!s.Tokens.Exists(t => t.Kind == FormatTokenKind.DbNum)) return false;
            List<FormatToken> rest = s.Tokens.FindAll(t => t.Kind != FormatTokenKind.DbNum && t.Kind != FormatTokenKind.Locale);
            return rest.Count == 1 && rest[0].Kind == FormatTokenKind.General;
        }

        // 区切り 1 つの字と負号。数字の部品のある区切りは、丸めて 0 と同じ字になったら負号を付けない。数字の部品の無い区切り（"文字"）は、
        // 負の値なら必ず付ける（-文字）
        string SignedText(FormatSection s, double v, bool signed)
        {
            double a = Math.Abs(v);
            bool elapsedOnly = s.IsDate && IsElapsedOnly(s);
            bool hasPoint = s.Tokens.Exists(t => t.Kind == FormatTokenKind.Point);
            // 日付・時刻と、秒の小数のある経過時間（[ss].00）は、丸めた日が 9999 年 12 月 31 日を超えたら # を 255 個
            // （経過時間だけで秒の小数の無い区切り（[s]）は、日付を使わないので超えても字にする）
            if (s.IsDate && (!elapsedOnly || hasPoint) && BeyondLastDay(s, a)) return new string('#', HashFill);
            if (s.IsDate && !elapsedOnly)
            {
                // 1900 年起点の負の値は # を 255 個。1904 年起点の負の値は、負号と絶対値の日付（負の区切り（2 つ目）で出すときは、
                // 負号を付けない。[h]:mm;[Red]-[h]:mm は区切りに書いた - だけで -12:00）
                if (v < 0 && !date1904) return new string('#', HashFill);
                string dt = RenderSectionNumber(s, a);
                return v < 0 && signed ? "-" + dt : dt;
            }
            if (elapsedOnly && signed)
            {
                // 経過時間だけの区切り（[h]・[ss] など）の負の値は、丸めて 0 でも負号を付ける（[h] で -0）。
                // 秒の小数がある区切り（[ss].00）は、1900 年起点なら # を 255 個（1904 年起点は負号を付ける）
                if (!date1904 && hasPoint) return new string('#', HashFill);
                return "-" + RenderSectionNumber(s, a);
            }
            string text = RenderSectionNumber(s, a);
            if (!signed)
            {
                return text;
            }
            if (!s.IsDate && !s.Tokens.Exists(t => t.Kind == FormatTokenKind.Digit || t.Kind == FormatTokenKind.Point || t.Kind == FormatTokenKind.General))
            {
                return "-" + text;
            }
            int slash = s.Tokens.FindIndex(t => t.Kind == FormatTokenKind.Slash);
            if (slash >= 0)
            {
                // 分数は、整数の部品があれば丸めて 0 でも負号を付ける
                int j = slash - 1;
                while (j >= 0 && s.Tokens[j].Kind == FormatTokenKind.Digit) j--;
                bool hasInt = false;
                for (int q = 0; q <= j; q++)
                {
                    if (s.Tokens[q].Kind == FormatTokenKind.Digit) hasInt = true;
                }
                if (hasInt) return "-" + text;
            }
            return text == RenderSectionNumber(s, 0) ? text : "-" + text;
        }

        public string FormatNumber(double v, string code)
        {
            FormatSection[] sections = ParseFormat(code);
            bool raw = false;
            bool hasCond = false;
            foreach (FormatSection s in sections)
            {
                if (s.IsDate || s.Tokens.Exists(t => t.Kind == FormatTokenKind.Slash)) raw = true;
                if (s.Cond != null) hasCond = true;
            }
            // 日付・時刻と分数は、丸める前の値で計算する。条件（[=1] など）は、丸める前の値で比べる（1.0000000000000002 は [=1] に合わない）
            double value = raw ? v : RoundSignificant(v);
            return hasCond ? FormatWithConditions(sections, v, value) : FormatBySign(sections, value);
        }

        // 正・負・0 の区切りを選んで字にする。@ のある区切り（文字の区切り）は、2 つ目・3 つ目にあっても数には使わない
        // （yyyy/m/d;@ の負の値は 1 つ目の区切りで # になる。0;@ の負の値は -1）
        string FormatBySign(FormatSection[] sections, double v)
        {
            int count = sections.Length;
            if (count == 1 && sections[0].HasAt)
            {
                // 文字の書式の数は標準の字。負号は 11 文字の幅の外（-84322.36781）
                return v < 0 ? "-" + FormatGeneral(-v) : FormatGeneral(v);
            }
            if (count >= 4) count = 3;
            if (count >= 3 && sections[2].HasAt) count = 2;
            if (count == 2 && sections[1].HasAt) count = 1;
            FormatSection sec = sections[0];
            if (v < 0 && count >= 2) sec = sections[1];
            if (v == 0 && count >= 3) sec = sections[2];
            return WithSign(sec, v, v < 0 && count < 2);
        }

        // 条件付きの書式（[<0] など）: 丸める前の値 raw で、条件の合う最初の区切りを使い、無ければ条件の無い区切り（ほかの値の区切り）を使う。
        // 字は丸めた値 v で作る
        string FormatWithConditions(FormatSection[] sections, double raw, double v)
        {
            int limit = Math.Min(sections.Length, 3);
            // 条件と @ のある区切りが混ざると、区切りの選び方が変わる（[<0]0;@ の -5 は -5、5 は #。規則を詰めていない）
            for (int q = 0; q < limit; q++)
            {
                if (sections[q].HasAt) throw new XlsxFormatUnsupportedException("condat", "条件付きの書式の 3 つ目までの区切りに @ がある");
            }
            // ほかの値の区切りは、条件の区切りの後ろに 1 つだけ読む（[cond]a;b・[cond]a;[cond]b;c）。2 つ以上ある形（[=-1]"x";"neg"0;"other"0）は、
            // Excel が 2 つ目を負の値・3 つ目をそのほかに使い分けたり、2 つ目だけを使ったりする（規則を詰めていない）
            int rest = -1;
            for (int q = 0; q < limit; q++)
            {
                if (sections[q].Cond != null) continue;
                if (rest >= 0 || q != limit - 1) throw new XlsxFormatUnsupportedException("condrest", "条件の無い区切りが 2 つ以上か、条件の区切りより前にある");
                rest = q;
            }
            FormatSection chosen = SelectByCondition(sections, limit, rest, raw);
            bool signed = v < 0 && ShowsMinus(sections, chosen, limit);
            // 負号を付ける区切りで、絶対値が丸めて 0 と同じ字になるときは、Excel は絶対値で区切りを選び直し、負号を付けない
            // （[<=0]"▲"0;0 の -0.4 は 0、[>=0]"a"0;[<-10]"b"0;"c"0 の -0.4 は a0。合う区切りが無ければ回す）
            if (signed && !chosen.IsDate && chosen.Tokens.Exists(t => t.Kind == FormatTokenKind.Digit) &&
                RenderSectionNumber(chosen, -v) == RenderSectionNumber(chosen, 0))
            {
                return WithSign(SelectByCondition(sections, limit, rest, -raw), -v, false);
            }
            return WithSign(chosen, v, signed);
        }

        // 条件の合う最初の区切り（3 つ目まで）。無ければほかの値の区切り。それも無ければ読まない
        static FormatSection SelectByCondition(FormatSection[] sections, int limit, int rest, double raw)
        {
            for (int q = 0; q < limit; q++)
            {
                if (sections[q].Cond != null && TestCond(sections[q].Cond, raw)) return sections[q];
            }
            if (rest < 0) throw new XlsxFormatUnsupportedException("condnone", "どの条件にも合わない");
            return sections[rest];
        }

        // 条件付きの書式で、負の値に負号を付けるか。負の値だけに合う区切りでは付けない（[<0]"負" で 負、[<=-1]0 で 1）。
        // 0 以上の値にも合う区切り（[<=0]・[<1]・[>-1]）では付ける（[<=0]"以下" で -以下、[>-1]0.0 で -0.5）。
        // ほかの値の区切りは、2 つ目なら、1 つ目の条件が = でなく境目が 0 以下のときは付けず（[>0]0;-0 の -1 は -1、[<-5]0;0 の -1 は 1、
        // [>-1]0.0;0 の -1 は 1）、そのほか（[>5]・[=1]・[=-1]）は付ける。3 つ目なら必ず付ける（[>=0]"a"0;[<-10]"b"0;"c"0 の -5 は -c5）
        static bool ShowsMinus(FormatSection[] sections, FormatSection chosen, int limit)
        {
            if (chosen.Cond != null)
            {
                return !OnlyNegative(chosen.Cond);
            }
            if (limit == 3)
            {
                return true;
            }
            FormatToken first = sections[0].Cond;
            return !(first.Op != "=" && first.Bound <= 0);
        }

        // 条件が負の値だけに合うか（[<0]・[<=-1]・[=-1]）
        static bool OnlyNegative(FormatToken c)
        {
            switch (c.Op)
            {
                case "<": return c.Bound <= 0;
                case "<=": case "=": return c.Bound < 0;
                default: return false;
            }
        }

        // 文字のセルに使う区切り（無ければ null）。区切りが 3 つまでの書式で、@ が最後の区切りだけにあればそれを使う。
        // @ が最後でない区切りにある形（"x"@;0・0;"<"@">";0。Excel はこの形の書式のブックを開かない）と、条件付きの書式の @（[<0]0;@）は、
        // 確かめていないので読まない
        static FormatSection TextSection(FormatSection[] sections)
        {
            if (sections.Length >= 4)
            {
                return sections[3];
            }
            FormatSection last = sections[sections.Length - 1];
            for (int q = 0; q < sections.Length - 1; q++)
            {
                if (sections[q].HasAt) throw new XlsxFormatUnsupportedException("atsection", "@ が最後でない区切りにある");
            }
            if (!last.HasAt)
            {
                return null;
            }
            if (sections.Length > 1 && Array.Exists(sections, s => s.Cond != null))
            {
                throw new XlsxFormatUnsupportedException("condat", "条件付きの書式の @ の区切り");
            }
            return last;
        }

        // 数値のセル。標準の書式で生の文字がそのまま字になるときは、書式を通さない
        public string FormatNumberCell(string raw, string code)
        {
            if (string.Equals(code, "General", StringComparison.OrdinalIgnoreCase) && IsPlainGeneral(raw))
            {
                return raw;
            }
            double v = double.Parse(raw, NumberStyles.Float, inv);
            // 非正規化数（4.9E-324 など、2.2250738585072014E-308 より 0 に近い値）は、Excel では 0（負号も付かない）
            return FormatNumber(IsZero(v) ? 0 : v, code);
        }

        // 0 か、0 と同じに扱う非正規化数か
        public static bool IsZero(double v)
        {
            return Math.Abs(v) < 2.2250738585072014E-308;
        }

        // 値が、和暦の年（e・r）のある日付の区切りで、和暦の年 1 になるか（元年の書式で Excel が 元年 と出しうる値。ge.m.d の R1 も含めて広めに見る）
        public bool RendersEraYearOne(string raw, string code)
        {
            double v = Math.Abs(double.Parse(raw, NumberStyles.Float, inv));
            if (IsZero(v) || v >= (date1904 ? 2957004 : 2958466))
            {
                return false;
            }
            foreach (FormatSection s in ParseFormat(code))
            {
                if (!s.IsDate || !s.Tokens.Exists(t => t.Kind == FormatTokenKind.Date && (t.Text[0] == 'e' || t.Text[0] == 'r'))) continue;
                DateParts p = SerialToParts(v, date1904, 0);
                int era = EraOf(p.Date);
                if (era >= 0 && p.Year == EraStartYear(era)) return true;
            }
            return false;
        }

        // ゼロを表示しないシートでも 0 を出す書式か。区切りが 3 つ以上あるもの（0.00;-0.00;"ゼロ" は ゼロ、0;-0;0 は 0、
        // 条件付きの [>0]0;[<0]-0;"z" と [=0]"z";[>0]0;-0 は z）。条件の無い書式の 3 つ目に @ があれば空（0;-0;@）。
        // 区切りが 2 つまで（0;-0・[=0]"零";0）と標準は空。条件付きの書式の 3 つ目の @（Excel は #）は、書式の再現が回す（condat）
        public bool HasZeroSection(string code)
        {
            FormatSection[] sections = ParseFormat(code);
            if (sections.Length < 3)
            {
                return false;
            }
            foreach (FormatSection s in sections)
            {
                if (s.Cond != null) return true;
            }
            return !sections[2].HasAt;
        }

        // 文字のセル（真偽のセルも TRUE・FALSE の文字として）。文字の区切りの書式で出す。文字の区切りは、区切りが 4 つ以上なら 4 つ目、
        // 3 つまでなら @ のある最後の区切り（yyyy/m/d;@・0;"<"@">"・0;-0;@ の 2 つ目・3 つ目。日本語の日付と時刻の既定の書式はこの形）。
        // 文字の区切りが無ければそのまま
        public string FormatText(string text, string code)
        {
            FormatSection[] sections = ParseFormat(code);
            FormatSection ts = TextSection(sections);
            if (ts == null)
            {
                return text;
            }
            // 文字の区切りが @ だけなら、長さによらずそのまま（0;-0;;@ も）
            if (ts.Code == "@")
            {
                return text;
            }
            StringBuilder sb = new StringBuilder();
            foreach (FormatToken t in ts.Tokens)
            {
                switch (t.Kind)
                {
                    case FormatTokenKind.At: case FormatTokenKind.General: sb.Append(text); break;
                    case FormatTokenKind.Literal: case FormatTokenKind.Digit: sb.Append(t.Text); break;
                    case FormatTokenKind.Skip: sb.Append(' '); break;
                    case FormatTokenKind.Fill: case FormatTokenKind.Locale: case FormatTokenKind.Condition: case FormatTokenKind.DbNum: break;
                    case FormatTokenKind.Point: sb.Append('.'); break;
                    case FormatTokenKind.Comma: sb.Append(','); break;
                    case FormatTokenKind.Percent: sb.Append('%'); break;
                    case FormatTokenKind.Slash: sb.Append('/'); break;
                    default: throw new XlsxFormatUnsupportedException("textpart", "文字の区切りに未対応の部品: " + t.Kind);
                }
            }
            // ほかの文字の区切り（色の付いた [Red]@ も）は、255 文字を超えたら # を 255 個（数と同じ。埋めの * は数えない）
            return sb.Length > 255 ? new string('#', HashFill) : sb.ToString();
        }
    }
}
