// PoC: .xlsx を Excel なしで読み、テキスト保存（xlUnicodeText）＋ formatTsv と同じ本文を作る（C# 版）。
// PowerShell 版（xlsx_cells.ps1・number_format.ps1・xlsx_tsv.ps1）を移したもの。規則の説明は PowerShell 版と README.md。
// Windows PowerShell 5.1 の Add-Type（.NET Framework の C# 5 のコンパイラ）でコンパイルできる書き方だけを使う。
using System;
using System.Collections.Concurrent;
using System.Collections.Generic;
using System.Globalization;
using System.IO;
using System.IO.Compression;
using System.Text;
using System.Text.RegularExpressions;
using System.Threading.Tasks;
using System.Xml;

namespace PocXlsx {

public class Unsupported : Exception {
    public string Part;
    public Unsupported(string part, string message) : base(message) { Part = part; }
}

public class Token {
    public string K;   // lit digit point comma pct exp slash at date ampm elapsed general fill skip cond locale dbnum
    public string X;
    public string Op;
    public double V;
    public Token(string k, string x) { K = k; X = x; }
}

public class Section {
    public List<Token> Tokens;
    public bool IsDate;
    public Token Cond;
    public bool HasAt;
}

public class Cell {
    public int Row, Col, S;
    public string T, V, Inline, Vm;
    public bool F;
}

public class SheetInfo {
    public List<Cell> Cells = new List<Cell>();
    public bool ShowZeros = true;
    public bool ShowFormulas = false;
    public bool HasHeaderFooter = false;   // ヘッダー・フッターの文字がある（図形などの読み手を呼ぶ必要がある）
}

public class Styles {
    public Dictionary<int, string> NumFmts = new Dictionary<int, string>();
    public List<int> CellXfNumFmt = new List<int>();
    public Dictionary<int, string> CodeCache = new Dictionary<int, string>();
}

public class SheetRef {
    public string Name, State, Part, Type;
}

public class BookResult {
    public List<SheetResult> Sheets = new List<SheetResult>();
    // 図形・コメント・ヘッダー/フッター・グラフシートのどれかがある（製品の readXlsxObjectUnits を呼ぶ必要がある）
    public bool NeedsObjectReader;
}

public class SheetResult {
    public string Name;
    public string Text;                         // formatTsv 後の本文
    public List<string> UnsupportedParts = new List<string>();
}

public static class Format {
    static readonly CultureInfo Inv = CultureInfo.InvariantCulture;
    public const int HashFill = 255;

    // true なら画面の表示（日本語の Excel の表示）の形、false ならテキスト保存（英語（米国）の規則）の形で出す
    public static bool Display = false;

    // 画面の表示での組み込みの書式（日本語の Excel の NumberFormatLocal を書式コードの形にしたもの）
    static readonly Dictionary<int, string> BuiltinDisplay = new Dictionary<int, string> {
        {0, "General"}, {1, "0"}, {2, "0.00"}, {3, "#,##0"}, {4, "#,##0.00"},
        {5, "¥#,##0;¥\\-#,##0"}, {6, "¥#,##0;[Red]¥\\-#,##0"}, {7, "¥#,##0.00;¥\\-#,##0.00"}, {8, "¥#,##0.00;[Red]¥\\-#,##0.00"},
        {9, "0%"}, {10, "0.00%"}, {11, "0.00E+00"}, {12, "# ?/?"}, {13, "# ??/??"},
        {14, "yyyy/m/d"}, {15, "d-mmm-yy"}, {16, "d-mmm"}, {17, "mmm-yy"}, {18, "h:mm AM/PM"}, {19, "h:mm:ss AM/PM"},
        {20, "h:mm"}, {21, "h:mm:ss"}, {22, "yyyy/m/d h:mm"},
        {27, "[$-411]ge.m.d"}, {28, "[$-411]ggge\"年\"m\"月\"d\"日\""}, {29, "[$-411]ggge\"年\"m\"月\"d\"日\""}, {30, "m/d/yy"},
        {31, "yyyy\"年\"m\"月\"d\"日\""}, {32, "h\"時\"mm\"分\""}, {33, "h\"時\"mm\"分\"ss\"秒\""}, {34, "yyyy\"年\"m\"月\""}, {35, "m\"月\"d\"日\""}, {36, "[$-411]ge.m.d"},
        {37, "#,##0;\\-#,##0"}, {38, "#,##0;[Red]\\-#,##0"}, {39, "#,##0.00;\\-#,##0.00"}, {40, "#,##0.00;[Red]\\-#,##0.00"},
        {41, "_ * #,##0_ ;_ * \\-#,##0_ ;_ * \"-\"_ ;_ @_ "}, {42, "_ ¥* #,##0_ ;_ ¥* \\-#,##0_ ;_ ¥* \"-\"_ ;_ @_ "},
        {43, "_ * #,##0.00_ ;_ * \\-#,##0.00_ ;_ * \"-\"??_ ;_ @_ "}, {44, "_ ¥* #,##0.00_ ;_ ¥* \\-#,##0.00_ ;_ ¥* \"-\"??_ ;_ @_ "},
        {45, "mm:ss"}, {46, "[h]:mm:ss"}, {47, "mm:ss.0"}, {48, "##0.0E+0"}, {49, "@"},
        {50, "[$-411]ge.m.d"}, {51, "[$-411]ggge\"年\"m\"月\"d\"日\""}, {52, "yyyy\"年\"m\"月\""}, {53, "m\"月\"d\"日\""}, {54, "[$-411]ggge\"年\"m\"月\"d\"日\""},
        {55, "yyyy\"年\"m\"月\""}, {56, "m\"月\"d\"日\""}, {57, "[$-411]ge.m.d"}, {58, "[$-411]ggge\"年\"m\"月\"d\"日\""}
    };

    static readonly Dictionary<int, string> Builtin = new Dictionary<int, string> {
        {0, "General"}, {1, "0"}, {2, "0.00"}, {3, "#,##0"}, {4, "#,##0.00"},
        {5, "$#,##0_);($#,##0)"}, {6, "$#,##0_);[Red]($#,##0)"}, {7, "$#,##0.00_);($#,##0.00)"}, {8, "$#,##0.00_);[Red]($#,##0.00)"},
        {9, "0%"}, {10, "0.00%"}, {11, "0.00E+00"}, {12, "# ?/?"}, {13, "# ??/??"},
        {14, "m/d/yyyy"}, {15, "d-mmm-yy"}, {16, "d-mmm"}, {17, "mmm-yy"}, {18, "h:mm AM/PM"}, {19, "h:mm:ss AM/PM"},
        {20, "h:mm"}, {21, "h:mm:ss"}, {22, "m/d/yyyy h:mm"},
        {37, "#,##0_);(#,##0)"}, {38, "#,##0_);[Red](#,##0)"}, {39, "#,##0.00_);(#,##0.00)"}, {40, "#,##0.00_);[Red](#,##0.00)"},
        {41, "_(* #,##0_);_(* \\(#,##0\\);_(* \"-\"_);_(@_)"}, {42, "_(\"$\"* #,##0_);_(\"$\"* \\(#,##0\\);_(\"$\"* \"-\"_);_(@_)"},
        {43, "_(* #,##0.00_);_(* \\(#,##0.00\\);_(* \"-\"??_);_(@_)"}, {44, "_(\"$\"* #,##0.00_);_(\"$\"* \\(#,##0.00\\);_(\"$\"* \"-\"??_);_(@_)"},
        {45, "mm:ss"}, {46, "[h]:mm:ss"}, {47, "mm:ss.0"}, {48, "##0.0E+0"}, {49, "@"},
        {27, "[$-411]m.d.ge"}, {28, "[$-411]m\"月\"d\"日\"ggge\"年\""}, {29, "[$-411]m\"月\"d\"日\"ggge\"年\""}, {30, "m/d/yy"},
        {31, "m\"月\"d\"日\"yyyy\"年\""}, {32, "h\"時\"mm\"分\""}, {33, "h\"時\"mm\"分\"ss\"秒\""}, {34, "yyyy\"年\"m\"月\""}, {35, "m\"月\"d\"日\""}, {36, "[$-411]m.d.ge"},
        {50, "[$-411]m.d.ge"}, {51, "[$-411]m\"月\"d\"日\"ggge\"年\""}, {52, "yyyy\"年\"m\"月\""}, {53, "m\"月\"d\"日\""}, {54, "[$-411]m\"月\"d\"日\"ggge\"年\""},
        {55, "yyyy\"年\"m\"月\""}, {56, "m\"月\"d\"日\""}, {57, "[$-411]m.d.ge"}, {58, "[$-411]m\"月\"d\"日\"ggge\"年\""}
    };

    // PowerShell のハッシュ表と同じく、大文字・小文字を区別しない
    static readonly Dictionary<string, int> JaBuiltinCodes = new Dictionary<string, int>(StringComparer.OrdinalIgnoreCase) {
        {"yyyy/m/d", 14}, {"yyyy/m/d h:mm", 22},
        {"\"¥\"#,##0;\"¥\"\\-#,##0", 5}, {"\"¥\"#,##0;[Red]\"¥\"\\-#,##0", 6}, {"\"¥\"#,##0.00;\"¥\"\\-#,##0.00", 7}, {"\"¥\"#,##0.00;[Red]\"¥\"\\-#,##0.00", 8},
        {"#,##0;\\-#,##0", 37}, {"#,##0;[Red]\\-#,##0", 38}, {"#,##0.00;\\-#,##0.00", 39}, {"#,##0.00;[Red]\\-#,##0.00", 40},
        {"#,##0;-#,##0", 37}, {"#,##0;[Red]-#,##0", 38}, {"#,##0.00;-#,##0.00", 39}, {"#,##0.00;[Red]-#,##0.00", 40},
        {"_ * #,##0_ ;_ * \\-#,##0_ ;_ * \"-\"_ ;_ @_ ", 41}, {"_ \"¥\"* #,##0_ ;_ \"¥\"* \\-#,##0_ ;_ \"¥\"* \"-\"_ ;_ @_ ", 42},
        {"_ * #,##0.00_ ;_ * \\-#,##0.00_ ;_ * \"-\"??_ ;_ @_ ", 43}, {"_ \"¥\"* #,##0.00_ ;_ \"¥\"* \\-#,##0.00_ ;_ \"¥\"* \"-\"??_ ;_ @_ ", 44},
        {"[$-411]ge.m.d", 27}, {"[$-411]ggge\"年\"m\"月\"d\"日\"", 28}, {"yyyy\"年\"m\"月\"d\"日\"", 31}, {"h\"時\"mm\"分\"", 32}, {"h\"時\"mm\"分\"ss\"秒\"", 33},
        {"yyyy\"年\"m\"月\"", 34}, {"m\"月\"d\"日\"", 35}
    };

    static readonly DateTime[] EraStart = { new DateTime(2019, 5, 1), new DateTime(1989, 1, 8), new DateTime(1926, 12, 25), new DateTime(1912, 7, 30), new DateTime(1868, 1, 1) };
    static readonly string[] EraG = { "R", "H", "S", "T", "M" };
    static readonly string[] EraGG = { "令", "平", "昭", "大", "明" };
    static readonly string[] EraGGG = { "令和", "平成", "昭和", "大正", "明治" };
    static readonly string[] MonthsShort = { "Jan", "Feb", "Mar", "Apr", "May", "Jun", "Jul", "Aug", "Sep", "Oct", "Nov", "Dec" };
    static readonly string[] MonthsLong = { "January", "February", "March", "April", "May", "June", "July", "August", "September", "October", "November", "December" };
    static readonly string[] DaysShort = { "Sun", "Mon", "Tue", "Wed", "Thu", "Fri", "Sat" };
    static readonly string[] DaysLong = { "Sunday", "Monday", "Tuesday", "Wednesday", "Thursday", "Friday", "Saturday" };
    static readonly string[] DaysJa = { "日", "月", "火", "水", "木", "金", "土" };
    static readonly string[][] KanjiDigits = {
        null,
        new [] { "〇", "一", "二", "三", "四", "五", "六", "七", "八", "九" },
        new [] { "〇", "壱", "弐", "参", "四", "伍", "六", "七", "八", "九" },
        new [] { "０", "１", "２", "３", "４", "５", "６", "７", "８", "９" }
    };

    static readonly ConcurrentDictionary<string, Section[]> Cache = new ConcurrentDictionary<string, Section[]>();
    static readonly Regex EscapeRegex = new Regex("_x([0-9A-Fa-f]{4})_", RegexOptions.Compiled);
    static readonly Regex CondRegex = new Regex(@"^(<=|>=|<>|<|>|=)\s*(-?[0-9.]+(?:[eE][+-]?\d+)?)$", RegexOptions.Compiled);
    static readonly Regex ColorRegex = new Regex(@"^(?i)(black|blue|cyan|green|magenta|red|white|yellow|color\s*\d+)$", RegexOptions.Compiled);
    static readonly Regex G17Regex = new Regex(@"^(\d+)(?:\.(\d+))?(?:E([+-]\d+))?$", RegexOptions.Compiled);

    public static string DecodeEscapes(string text) {
        if (text == null || text.IndexOf("_x", StringComparison.Ordinal) < 0) return text;
        return EscapeRegex.Replace(text, m => ((char)Convert.ToInt32(m.Groups[1].Value, 16)).ToString());
    }

    public static string GetFormatCode(Styles styles, int styleIndex) {
        string known;
        if (styles.CodeCache.TryGetValue(styleIndex, out known)) return known;
        known = GetFormatCodeUncached(styles, styleIndex);
        styles.CodeCache[styleIndex] = known;
        return known;
    }

    static string GetFormatCodeUncached(Styles styles, int styleIndex) {
        int id = 0;
        if (styleIndex >= 0 && styleIndex < styles.CellXfNumFmt.Count) id = styles.CellXfNumFmt[styleIndex];
        string code;
        if (styles.NumFmts.TryGetValue(id, out code)) {
            int jaId;
            if (!Display && JaBuiltinCodes.TryGetValue(code, out jaId)) return Builtin[jaId];
            return code;
        }
        if ((Display ? BuiltinDisplay : Builtin).TryGetValue(id, out code)) return code;
        throw new Unsupported("builtin:" + id, "組み込みの書式 " + id + " は表に無い");
    }

    static List<string> SplitSections(string code) {
        var sections = new List<string>();
        var sb = new StringBuilder();
        int i = 0;
        while (i < code.Length) {
            char c = code[i];
            if (c == '"') {
                int j = code.IndexOf('"', i + 1); if (j < 0) j = code.Length - 1;
                sb.Append(code, i, j - i + 1); i = j + 1; continue;
            }
            if (c == '\\' || c == '_' || c == '*') { sb.Append(code, i, Math.Min(2, code.Length - i)); i += 2; continue; }
            if (c == '[') {
                int j = code.IndexOf(']', i); if (j < 0) j = code.Length - 1;
                sb.Append(code, i, j - i + 1); i = j + 1; continue;
            }
            if (c == ';') { sections.Add(sb.ToString()); sb.Clear(); i++; continue; }
            sb.Append(c); i++;
        }
        sections.Add(sb.ToString());
        return sections;
    }

    static bool StartsWithIgnoreCase(string s, int i, string word) {
        return s.Length - i >= word.Length && string.Compare(s, i, word, 0, word.Length, StringComparison.OrdinalIgnoreCase) == 0;
    }

    static List<Token> Tokenize(string s) {
        var tokens = new List<Token>();
        int i = 0, n = s.Length;
        while (i < n) {
            char c = s[i];
            if (c == '"') {
                int j = s.IndexOf('"', i + 1); if (j < 0) j = n;
                string quoted = s.Substring(i + 1, j - i - 1);
                if (!Display && quoted == "¥") quoted = "$";
                tokens.Add(new Token("lit", quoted)); i = j + 1; continue;
            }
            if (c == '\\') { if (i + 1 < n) tokens.Add(new Token("lit", s[i + 1].ToString())); i += 2; continue; }
            if (c == '_') { tokens.Add(new Token("skip", i + 1 < n ? s[i + 1].ToString() : "")); i += 2; continue; }
            if (c == '*') { tokens.Add(new Token("fill", i + 1 < n ? s[i + 1].ToString() : "")); i += 2; continue; }
            if (c == '[') {
                int j = s.IndexOf(']', i); if (j < 0) j = n - 1;
                string inner = s.Substring(i + 1, j - i - 1);
                i = j + 1;
                if (inner.Length > 0 && IsAllSame(inner.ToLowerInvariant(), "hms")) { tokens.Add(new Token("elapsed", inner.ToLowerInvariant())); continue; }
                Match m = CondRegex.Match(inner);
                if (m.Success) { var t = new Token("cond", null); t.Op = m.Groups[1].Value; t.V = double.Parse(m.Groups[2].Value, Inv); tokens.Add(t); continue; }
                if (inner.StartsWith("$")) {
                    int dash = inner.IndexOf('-');
                    string sym = dash >= 0 ? inner.Substring(1, dash - 1) : inner.Substring(1);
                    string lcid = dash >= 0 ? inner.Substring(dash + 1) : "";
                    if (sym != "") tokens.Add(new Token("lit", sym));
                    tokens.Add(new Token("locale", lcid.ToUpperInvariant()));
                    continue;
                }
                if (ColorRegex.IsMatch(inner)) continue;
                if (Regex.IsMatch(inner, @"^(?i)dbnum\d$")) { tokens.Add(new Token("dbnum", inner)); continue; }
                throw new Unsupported("bracket", "未知の [] 部品: [" + inner + "]");
            }
            if (StartsWithIgnoreCase(s, i, "general")) { tokens.Add(new Token("general", null)); i += 7; continue; }
            if (StartsWithIgnoreCase(s, i, "am/pm")) { tokens.Add(new Token("ampm", s.Substring(i, 5))); i += 5; continue; }
            if (StartsWithIgnoreCase(s, i, "a/p")) { tokens.Add(new Token("ampm", s.Substring(i, 3))); i += 3; continue; }
            if (c == '0' || c == '#' || c == '?') { tokens.Add(new Token("digit", c.ToString())); i++; continue; }
            if (c == '.') { tokens.Add(new Token("point", null)); i++; continue; }
            if (c == ',') { tokens.Add(new Token("comma", null)); i++; continue; }
            if (c == '%') { tokens.Add(new Token("pct", null)); i++; continue; }
            if ((c == 'E' || c == 'e') && i + 1 < n && (s[i + 1] == '+' || s[i + 1] == '-')) { tokens.Add(new Token("exp", s[i + 1].ToString())); i += 2; continue; }
            if (c == '/') { tokens.Add(new Token("slash", null)); i++; continue; }
            if (c == '@') { tokens.Add(new Token("at", null)); i++; continue; }
            char lower = char.ToLowerInvariant(c);
            if ("ymdhsgea".IndexOf(lower) >= 0) {
                int j = i;
                while (j < n && char.ToLowerInvariant(s[j]) == lower) j++;
                string run = s.Substring(i, j - i).ToLowerInvariant();
                if (lower == 'a' && run.Length < 3) { tokens.Add(new Token("lit", s.Substring(i, j - i))); i = j; continue; }
                if (lower == 'e' && tokens.Count > 0 && tokens[tokens.Count - 1].K == "digit") throw new Unsupported("exp", "E の後に符号が無い");
                tokens.Add(new Token("date", run)); i = j; continue;
            }
            tokens.Add(new Token("lit", c.ToString())); i++;
        }
        return tokens;
    }

    static bool IsAllSame(string s, string allowed) {
        char first = s[0];
        if (allowed.IndexOf(first) < 0) return false;
        foreach (char ch in s) if (ch != first) return false;
        return true;
    }

    static Section[] ParseFormat(string code) {
        Section[] cached;
        string cacheKey = (Display ? "D:" : "S:") + code;
        if (Cache.TryGetValue(cacheKey, out cached)) return cached;
        var list = new List<Section>();
        foreach (string s in SplitSections(code)) {
            var tokens = Tokenize(s);
            foreach (var t in tokens) {
                if (t.K == "locale" && t.X == "F800") { tokens = Tokenize("yyyy\"年\"m\"月\"d\"日\""); break; }
                if (t.K == "locale" && t.X == "F400") { tokens = Tokenize("h:mm:ss"); break; }
            }
            var sec = new Section { Tokens = tokens };
            foreach (var t in tokens) {
                if (t.K == "cond") sec.Cond = t;
                if (t.K == "at") sec.HasAt = true;
                if (t.K == "date" || t.K == "elapsed") sec.IsDate = true;
            }
            list.Add(sec);
        }
        var arr = list.ToArray();
        Cache[cacheKey] = arr;
        return arr;
    }

    public static double RoundSignificant(double v) {
        if (v == 0 || double.IsNaN(v) || double.IsInfinity(v)) return v;
        string g = Math.Abs(v).ToString("G17", Inv);
        Match m = G17Regex.Match(g);
        if (!m.Success) return v;
        string digits = m.Groups[1].Value + m.Groups[2].Value;
        int exp10 = m.Groups[1].Value.Length - 1 + (m.Groups[3].Success ? int.Parse(m.Groups[3].Value, Inv) : 0);
        string trimmed = digits.TrimStart('0');
        exp10 -= digits.Length - trimmed.Length;
        string mant = trimmed.PadRight(17, '0').Substring(0, 17);
        decimal head = decimal.Parse(mant.Substring(0, 15), Inv);
        int tail = int.Parse(mant.Substring(15, 2), Inv);
        if (tail > 50) head += 1;
        int shift = exp10 - 14;
        double result = double.Parse(head.ToString(Inv) + "E" + shift.ToString(Inv), NumberStyles.Float, Inv);
        return v < 0 ? -result : result;
    }

    static string Hashes(int n) { return new string('#', n); }

    public static string FormatGeneral(double v) {
        if (v == 0) return "0";
        bool neg = v < 0;
        double a = Math.Abs(v);
        int width = neg ? 10 : 11;
        double exp = Math.Floor(Math.Log10(a));
        double mant = a / Math.Pow(10, exp);
        int expDigits = Math.Abs(exp) >= 100 ? 3 : 2;
        int avail = width - (2 + expDigits) - 2;
        if (avail < 0) avail = 0;
        double mr = Math.Round(mant, avail, MidpointRounding.AwayFromZero);
        if (mr >= 10) { mr = mr / 10; exp++; }
        string mantFmt = "0." + new string('#', Math.Max(avail, 1));
        string sci = mr.ToString(mantFmt, Inv) + "E" + (exp < 0 ? "-" : "+") + Math.Abs(exp).ToString(new string('0', expDigits), Inv);
        string fixedText = null;
        if (a < 1e15) {
            int intLen = exp >= 0 ? (int)exp + 1 : 1;
            int decimals = width - intLen - 1;
            if (decimals < 0) decimals = 0;
            if (decimals > 27) decimals = 27;
            decimal da = (decimal)a;
            decimal r = Math.Round(da, decimals, MidpointRounding.AwayFromZero);
            string text = r.ToString("0." + new string('#', Math.Max(decimals, 1)), Inv);
            bool exact = r == da;
            int leadZeros = exp < 0 ? -(int)exp - 1 : 0;
            int positions = intLen + decimals - (exp < 0 ? 1 + leadZeros : 0);
            if (text.Length <= width && r != 0 && (exact || positions >= avail + 1)) fixedText = text;
        }
        string result = fixedText != null ? fixedText : sci;
        return neg ? "-" + result : result;
    }

    class DateParts {
        public double Days; public int Hour, Minute, Second; public long Sub; public double TotalSeconds;
        public int Year, Month, Day, Dow; public DateTime Date;
    }

    static DateParts SerialToParts(double serial, bool date1904, int fracDigits) {
        double scale = Math.Pow(10, fracDigits);
        double ticks = Math.Round(serial * 86400 * scale, MidpointRounding.AwayFromZero);
        double dayUnits = 86400 * scale;
        double days = Math.Floor(ticks / dayUnits);
        double rest = ticks - days * dayUnits;
        double totalSec = Math.Floor(rest / scale);
        double sub = rest - totalSec * scale;
        var p = new DateParts {
            Days = days, Hour = (int)Math.Floor(totalSec / 3600), Minute = (int)Math.Floor((totalSec % 3600) / 60),
            Second = (int)(totalSec % 60), Sub = (long)sub, TotalSeconds = days * 86400 + totalSec
        };
        if (days > 2958465) { p.Year = 0; p.Month = 1; p.Day = 1; p.Dow = 0; p.Date = DateTime.MaxValue; }
        else if (date1904) { var d = new DateTime(1904, 1, 1).AddDays(days); p.Year = d.Year; p.Month = d.Month; p.Day = d.Day; p.Dow = (int)d.DayOfWeek; p.Date = d; }
        else if (days == 60) { p.Year = 1900; p.Month = 2; p.Day = 29; p.Dow = 3; p.Date = new DateTime(1900, 2, 28); }
        else if (days == 0) { p.Year = 1900; p.Month = 1; p.Day = 0; p.Dow = 6; p.Date = new DateTime(1899, 12, 31); }
        else {
            var d = days < 60 ? new DateTime(1899, 12, 31).AddDays(days) : new DateTime(1899, 12, 30).AddDays(days);
            p.Year = d.Year; p.Month = d.Month; p.Day = d.Day; p.Dow = (int)((days + 6) % 7); p.Date = d;
        }
        return p;
    }

    static string Pad(long value, int width) { return value.ToString(new string('0', Math.Max(width, 1)), Inv); }

    static string FormatDate(double v, List<Token> tokens, bool date1904) {
        int frac = 0;
        for (int k = 0; k < tokens.Count; k++) {
            if (tokens[k].K != "point") continue;
            int cnt = 0, j = k + 1;
            while (j < tokens.Count && tokens[j].K == "digit" && tokens[j].X == "0") { cnt++; j++; }
            if (cnt > frac) frac = cnt;
        }
        var p = SerialToParts(v, date1904, frac);
        bool hasAmPm = false;
        foreach (var t in tokens) if (t.K == "ampm") hasAmPm = true;
        var minute = new bool[tokens.Count];
        for (int k = 0; k < tokens.Count; k++) {
            var t = tokens[k];
            if (t.K != "date" || t.X[0] != 'm') continue;
            Token prev = null, next = null;
            for (int j = k - 1; j >= 0; j--) if (tokens[j].K == "date" || tokens[j].K == "elapsed") { prev = tokens[j]; break; }
            for (int j = k + 1; j < tokens.Count; j++) if (tokens[j].K == "date" || tokens[j].K == "elapsed") { next = tokens[j]; break; }
            minute[k] = t.X.Length <= 2 && ((prev != null && prev.X[0] == 'h') || (next != null && next.X[0] == 's'));
        }
        int era = -1;
        for (int e = 0; e < EraStart.Length; e++) if (p.Date >= EraStart[e]) { era = e; break; }
        var sb = new StringBuilder();
        for (int k = 0; k < tokens.Count; k++) {
            var t = tokens[k];
            switch (t.K) {
                case "lit": sb.Append(t.X); break;
                case "skip": sb.Append(' '); break;
                case "fill": case "locale": case "cond": break;
                case "point": {
                    int cnt = 0, j = k + 1;
                    while (j < tokens.Count && tokens[j].K == "digit") { cnt++; j++; }
                    if (cnt > 0) { sb.Append('.').Append(Pad(p.Sub, frac).Substring(0, cnt)); k = j - 1; }
                    else sb.Append('.');
                    break;
                }
                case "digit": throw new Unsupported("datedigit", "日付の書式に数字の部品");
                case "comma": sb.Append(','); break;
                case "slash": sb.Append('/'); break;
                case "ampm": {
                    bool pm = p.Hour >= 12;
                    if (t.X.Length == 5) sb.Append(pm ? t.X.Substring(3, 2) : t.X.Substring(0, 2));
                    else sb.Append(pm ? t.X.Substring(2, 1) : t.X.Substring(0, 1));
                    break;
                }
                case "elapsed": {
                    double val = t.X[0] == 'h' ? Math.Floor(p.TotalSeconds / 3600) : t.X[0] == 'm' ? Math.Floor(p.TotalSeconds / 60) : p.TotalSeconds;
                    sb.Append(((decimal)val).ToString(new string('0', t.X.Length), Inv));
                    break;
                }
                case "date": {
                    string x = t.X;
                    switch (x[0]) {
                        case 'y': sb.Append(x.Length <= 2 ? Pad(p.Year % 100, 2) : Pad(p.Year, 4)); break;
                        case 'm':
                            if (minute[k]) sb.Append(Pad(p.Minute, x.Length));
                            else if (x.Length <= 2) sb.Append(Pad(p.Month, x.Length));
                            else if (x.Length == 3) sb.Append(MonthsShort[p.Month - 1]);
                            else if (x.Length == 5) sb.Append(MonthsShort[p.Month - 1].Substring(0, 1));
                            else sb.Append(MonthsLong[p.Month - 1]);
                            break;
                        case 'd':
                            if (x.Length <= 2) sb.Append(Pad(p.Day, x.Length));
                            else if (x.Length == 3) sb.Append(DaysShort[p.Dow]);
                            else sb.Append(DaysLong[p.Dow]);
                            break;
                        case 'h': {
                            int h = p.Hour;
                            if (hasAmPm) { h = h % 12; if (h == 0) h = 12; }
                            sb.Append(Pad(h, Math.Min(x.Length, 2)));
                            break;
                        }
                        case 's': sb.Append(Pad(p.Second, Math.Min(x.Length, 2))); break;
                        case 'a': sb.Append(x.Length == 3 ? DaysJa[p.Dow] : DaysJa[p.Dow] + "曜日"); break;
                        case 'g':
                            if (era < 0) throw new Unsupported("era", "明治より前の和暦");
                            sb.Append(x.Length == 1 ? EraG[era] : x.Length == 2 ? EraGG[era] : EraGGG[era]);
                            break;
                        case 'e':
                            if (era < 0) throw new Unsupported("era", "明治より前の和暦");
                            sb.Append(Pad(p.Year - EraStart[era].Year + 1, Math.Min(x.Length, 2)));
                            break;
                    }
                    break;
                }
                case "general": throw new Unsupported("dategeneral", "日付の書式に General");
                case "at": throw new Unsupported("dateat", "日付の書式に @");
                case "pct": sb.Append('%'); break;
                case "exp": throw new Unsupported("dateexp", "日付の書式に E");
            }
        }
        return sb.ToString();
    }

    static string RenderLiteral(Token t) {
        switch (t.K) {
            case "lit": return t.X;
            case "skip": return " ";
            case "pct": return "%";
            case "point": return ".";
            case "general": throw new Unsupported("generalmix", "General と他の部品が混ざる");
            case "date": throw new Unsupported("datemix", "日付と数値の部品が混ざる");
            default: return "";
        }
    }

    static string PlaceFill(string x) { return x == "0" ? "0" : x == "?" ? " " : ""; }

    static string RenderNumberTokens(double a, List<Token> tokens) {
        int pointAt = -1, expAt = -1, slashAt = -1, pct = 0;
        for (int k = 0; k < tokens.Count; k++) {
            var t = tokens[k];
            if (t.K == "point" && pointAt < 0 && expAt < 0) pointAt = k;
            if (t.K == "exp" && expAt < 0) expAt = k;
            if (t.K == "slash") slashAt = k;
            if (t.K == "pct") pct++;
        }
        if (slashAt >= 0) return RenderFraction(a, tokens, slashAt);
        int mantEnd = expAt >= 0 ? expAt : tokens.Count;
        int intEnd = pointAt >= 0 ? pointAt : mantEnd;
        int firstIntDigit = -1, lastIntDigit = -1;
        for (int k = 0; k < intEnd; k++) if (tokens[k].K == "digit") { if (firstIntDigit < 0) firstIntDigit = k; lastIntDigit = k; }
        bool grouping = false; int scaleCommas = 0;
        for (int k = 0; k < mantEnd; k++) {
            if (tokens[k].K != "comma") continue;
            if (k > firstIntDigit && k < lastIntDigit && firstIntDigit >= 0) { grouping = true; continue; }
            int j = k - 1;
            while (j >= 0 && tokens[j].K == "comma") j--;
            if (j >= 0 && tokens[j].K == "digit" && (k + 1 >= mantEnd || tokens[k + 1].K != "digit")) scaleCommas++;
        }
        var fracPlaces = new List<string>();
        if (pointAt >= 0) for (int k = pointAt + 1; k < mantEnd; k++) if (tokens[k].K == "digit") fracPlaces.Add(tokens[k].X);
        int intPlaces = 0;
        for (int k = 0; k < intEnd; k++) if (tokens[k].K == "digit") intPlaces++;

        double v = a * Math.Pow(100, pct) / Math.Pow(1000, scaleCommas);
        string expText = null;
        bool zeroFillInt = false;
        if (expAt >= 0) {
            int e = 0;
            bool hasHash = false;
            for (int k = 0; k < intEnd; k++) if (tokens[k].K == "digit" && tokens[k].X == "#") hasHash = true;
            if (v == 0) zeroFillInt = true;
            else {
                for (int pass = 0; pass < 2; pass++) {
                    e = (int)Math.Floor(Math.Log10(v));
                    if (intPlaces > 1 && hasHash) e = (int)(Math.Floor((double)e / intPlaces) * intPlaces);
                    else if (intPlaces > 1) e = e - (intPlaces - 1);
                    double m = v / Math.Pow(10, e);
                    double rounded = Math.Round(m, fracPlaces.Count, MidpointRounding.AwayFromZero);
                    double limit = hasHash ? Math.Pow(10, intPlaces) : Math.Pow(10, Math.Max(intPlaces, 1));
                    if (rounded < limit) break;
                    v = rounded * Math.Pow(10, e);
                }
            }
            v = v / Math.Pow(10, e);
            int expDigits = 0;
            for (int k = expAt + 1; k < tokens.Count; k++) if (tokens[k].K == "digit") expDigits++;
            expText = (e < 0 ? "-" : tokens[expAt].X == "+" ? "+" : "") + Pad(Math.Abs(e), expDigits);
        }
        string text;
        if (v < 7.9e27) text = Math.Round((decimal)v, Math.Min(fracPlaces.Count, 28), MidpointRounding.AwayFromZero).ToString("F" + fracPlaces.Count, Inv);
        else text = v.ToString("F" + fracPlaces.Count, Inv);
        string[] parts = text.Split('.');
        string intDigits = parts[0].TrimStart('0');
        string fracDigits = parts.Length > 1 ? parts[1] : "";

        var sb = new StringBuilder();
        var outs = new string[intEnd];
        int di = intDigits.Length - 1;
        for (int k = intEnd - 1; k >= 0; k--) {
            var t = tokens[k];
            if (t.K != "digit") continue;
            string fill = zeroFillInt ? "0" : PlaceFill(t.X);
            if (k == firstIntDigit) { if (di >= 0) { outs[k] = intDigits.Substring(0, di + 1); di = -1; } else outs[k] = fill; }
            else { if (di >= 0) { outs[k] = intDigits[di].ToString(); di--; } else outs[k] = fill; }
        }
        bool hasLitInside = false;
        for (int k = firstIntDigit; k >= 0 && k <= lastIntDigit; k++) if (tokens[k].K == "lit") hasLitInside = true;
        if (grouping && hasLitInside) throw new Unsupported("grouplit", "桁区切りと文字の部品が混ざる");
        for (int k = 0; k < intEnd; k++) {
            var t = tokens[k];
            if (t.K == "digit") {
                if (grouping && k == firstIntDigit) {
                    var joined = new StringBuilder();
                    for (int j = firstIntDigit; j <= lastIntDigit; j++) if (tokens[j].K == "digit") joined.Append(outs[j]);
                    string js = joined.ToString();
                    string digitsOnly = js.TrimStart(' ');
                    sb.Append(js, 0, js.Length - digitsOnly.Length);
                    for (int q = 0; q < digitsOnly.Length; q++) {
                        if (q > 0 && (digitsOnly.Length - q) % 3 == 0) sb.Append(',');
                        sb.Append(digitsOnly[q]);
                    }
                    k = lastIntDigit;
                    continue;
                }
                sb.Append(outs[k]);
            } else sb.Append(RenderLiteral(t));
        }
        if (pointAt >= 0) {
            sb.Append('.');
            var fracOut = new string[fracPlaces.Count];
            bool trailing = true;
            for (int q = fracPlaces.Count - 1; q >= 0; q--) {
                char d = fracDigits[q];
                if (trailing && d == '0' && fracPlaces[q] != "0") fracOut[q] = fracPlaces[q] == "?" ? " " : "";
                else { trailing = false; fracOut[q] = d.ToString(); }
            }
            int qi = 0;
            for (int k = pointAt + 1; k < mantEnd; k++) {
                var t = tokens[k];
                if (t.K == "digit") { sb.Append(fracOut[qi]); qi++; } else sb.Append(RenderLiteral(t));
            }
        }
        if (expAt >= 0) {
            sb.Append('E').Append(expText);
            for (int k = expAt + 1; k < tokens.Count; k++) if (tokens[k].K != "digit") sb.Append(RenderLiteral(tokens[k]));
        }
        return sb.ToString();
    }

    static string RenderFraction(double a, List<Token> tokens, int slashAt) {
        int numStart = slashAt;
        while (numStart > 0 && tokens[numStart - 1].K == "digit") numStart--;
        int denEnd = slashAt + 1;
        while (denEnd < tokens.Count && (tokens[denEnd].K == "digit" || (tokens[denEnd].K == "lit" && Regex.IsMatch(tokens[denEnd].X, @"^\d+$")))) denEnd++;
        var numPlaces = new List<string>();
        for (int k = numStart; k < slashAt; k++) numPlaces.Add(tokens[k].X);
        var denPlaces = new List<string>();
        for (int k = slashAt + 1; k < denEnd; k++) denPlaces.Add(tokens[k].X);
        int firstInt = -1;
        for (int k = 0; k < numStart; k++) if (tokens[k].K == "digit") { firstInt = k; break; }
        string denJoined = string.Join("", denPlaces);
        long fixedDen = 0;
        if (denPlaces.Count > 0 && Regex.IsMatch(denJoined, "^[1-9][0-9]*$")) fixedDen = long.Parse(denJoined, Inv);
        if (numPlaces.Count == 0) throw new Unsupported("fraction", "分子の桁が無い分数");
        bool hasInt = firstInt >= 0;
        if (a >= 7.9e27) throw new Unsupported("fractionlarge", "整数の部分が大きい分数");
        double whole = hasInt ? Math.Floor(RoundSignificant(a)) : 0;
        double frac = hasInt ? a - Math.Floor(a) : a;
        double bestN = 0, bestD = 1;
        if (fixedDen > 0) { bestD = fixedDen; bestN = Math.Round(frac * fixedDen, MidpointRounding.AwayFromZero); }
        else {
            double maxD = Math.Pow(10, denPlaces.Count) - 1;
            double h0 = 0, h1 = 1, k0 = 1, k1 = 0, x = frac;
            for (int step = 0; step < 64; step++) {
                double ai = Math.Floor(x);
                double h2 = ai * h1 + h0, k2 = ai * k1 + k0;
                if (k2 > maxD) break;
                bestN = h2; bestD = k2;
                h0 = h1; h1 = h2; k0 = k1; k1 = k2;
                double rest = x - ai;
                if (rest < 1e-12) break;
                x = 1 / rest;
            }
        }
        if (hasInt && bestN >= bestD) { whole += Math.Floor(bestN / bestD); bestN = bestN % bestD; }
        if (!hasInt && bestN >= 100000) throw new Unsupported("fractionlarge", "分子の大きい仮分数");
        var sb = new StringBuilder();
        int fracWidth = numPlaces.Count + 1 + denPlaces.Count;
        bool showFraction = bestN != 0 || !hasInt;
        for (int k = 0; k < numStart; k++) {
            var t = tokens[k];
            if (t.K == "digit") {
                if (k == firstInt) sb.Append(whole != 0 ? ((decimal)whole).ToString(Inv) : !showFraction ? "0" : PlaceFill(t.X));
            } else sb.Append(RenderLiteral(t));
        }
        if (!showFraction) sb.Append(' ', fracWidth);
        else {
            string nText = ((long)bestN).ToString(Inv);
            if (nText.Length < numPlaces.Count) {
                var pad = new StringBuilder();
                for (int q = 0; q < numPlaces.Count - nText.Length; q++) pad.Append(PlaceFill(numPlaces[q]));
                nText = pad + nText;
            }
            string dText = ((long)bestD).ToString(Inv);
            if (fixedDen == 0 && dText.Length < denPlaces.Count) {
                var pad = new StringBuilder();
                for (int q = dText.Length; q < denPlaces.Count; q++) pad.Append(PlaceFill(denPlaces[q]));
                dText = dText + pad;
            }
            sb.Append(nText).Append('/').Append(dText);
        }
        for (int k = denEnd; k < tokens.Count; k++) sb.Append(RenderLiteral(tokens[k]));
        return sb.ToString();
    }

    static string MapDigits(string text, int kind) {
        var sb = new StringBuilder();
        foreach (char ch in text) { if (ch >= '0' && ch <= '9') sb.Append(KanjiDigits[kind][ch - '0']); else sb.Append(ch); }
        return sb.ToString();
    }

    static string KanjiPositional(double a, int kind) {
        string[] digits = KanjiDigits[kind];
        string[] small = kind == 2 ? new[] { "", "拾", "百", "阡" } : new[] { "", "十", "百", "千" };
        string[] big = kind == 2 ? new[] { "", "萬", "億", "兆", "京" } : new[] { "", "万", "億", "兆", "京" };
        string text = ((decimal)RoundSignificant(a)).ToString(Inv);
        string[] parts = text.Split('.');
        string ip = parts[0].TrimStart('0');
        var sb = new StringBuilder();
        if (ip == "") sb.Append(digits[0]);
        else {
            int groups = (ip.Length + 3) / 4;
            ip = ip.PadLeft(groups * 4, '0');
            for (int g = 0; g < groups; g++) {
                string chunk = ip.Substring(g * 4, 4);
                if (chunk == "0000") continue;
                for (int q = 0; q < 4; q++) {
                    int d = chunk[q] - '0';
                    if (d == 0) continue;
                    string unit = small[3 - q];
                    if (!(d == 1 && unit != "" && kind != 2)) sb.Append(digits[d]);
                    sb.Append(unit);
                }
                sb.Append(big[groups - 1 - g]);
            }
        }
        if (parts.Length > 1) sb.Append('.').Append(MapDigits(parts[1], kind));
        return sb.ToString();
    }

    static string RenderSectionNumber(Section section, double a, bool date1904) {
        var tokens = section.Tokens;
        if (tokens.Count == 0) return "";
        int dbnum = 0;
        foreach (var t in tokens) if (t.K == "dbnum") dbnum = int.Parse(t.X.Substring(5), Inv);
        if (dbnum > 0) {
            if (dbnum > 3) throw new Unsupported("dbnum", "[DBNum" + dbnum + "]");
            var rest = tokens.FindAll(t => t.K != "dbnum" && t.K != "locale");
            var plain = new Section { Tokens = rest, IsDate = section.IsDate, Cond = section.Cond, HasAt = section.HasAt };
            if (rest.Count == 1 && rest[0].K == "general") return KanjiPositional(a, dbnum);
            if (section.IsDate) {
                if (dbnum != 3) throw new Unsupported("dbnumdate", "[DBNum" + dbnum + "] の日付");
                return MapDigits(RenderSectionNumber(plain, a, date1904), 3);
            }
            foreach (var t in rest) if (t.K == "general" || t.K == "exp" || t.K == "slash") throw new Unsupported("dbnummix", "[DBNum] と標準・指数・分数");
            return MapDigits(RenderSectionNumber(plain, a, date1904), dbnum);
        }
        bool isGeneral = false, hasDigit = false;
        foreach (var t in tokens) { if (t.K == "general") isGeneral = true; if (t.K == "digit") hasDigit = true; }
        if (isGeneral) {
            var sb = new StringBuilder();
            foreach (var t in tokens) sb.Append(t.K == "general" ? FormatGeneral(a) : RenderLiteral(t));
            return sb.ToString();
        }
        if (section.IsDate) return FormatDate(a, tokens, date1904);
        if (!hasDigit) {
            var sb = new StringBuilder();
            foreach (var t in tokens) sb.Append(RenderLiteral(t));
            return sb.ToString();
        }
        return RenderNumberTokens(a, tokens);
    }

    static bool TestCond(Token c, double v) {
        switch (c.Op) {
            case "<": return v < c.V; case "<=": return v <= c.V; case ">": return v > c.V;
            case ">=": return v >= c.V; case "=": return v == c.V; case "<>": return v != c.V;
        }
        return false;
    }

    static bool IsElapsedOnly(Section s) {
        int date = 0, elapsed = 0;
        foreach (var t in s.Tokens) { if (t.K == "date") date++; else if (t.K == "elapsed") elapsed++; }
        return date == 0 && elapsed == 1;
    }

    static string WithSign(Section s, double v, bool signed, bool date1904) {
        double a = Math.Abs(v);
        if (s.IsDate && !IsElapsedOnly(s)) {
            if (a >= 2958466 || (v < 0 && !date1904)) return Hashes(HashFill);
            string dt = RenderSectionNumber(s, a, date1904);
            return v < 0 ? "-" + dt : dt;
        }
        string text = RenderSectionNumber(s, a, date1904);
        if (!signed) return text;
        int slash = s.Tokens.FindIndex(t => t.K == "slash");
        if (slash >= 0) {
            int j = slash - 1;
            while (j >= 0 && s.Tokens[j].K == "digit") j--;
            bool hasInt = false;
            for (int q = 0; q <= j; q++) if (s.Tokens[q].K == "digit") hasInt = true;
            if (!hasInt && text == RenderSectionNumber(s, 0, date1904)) return text;
            return "-" + text;
        }
        if (text == RenderSectionNumber(s, 0, date1904)) return text;
        return "-" + text;
    }

    public static string FormatNumber(double v, string code, bool date1904) {
        var sections = ParseFormat(code);
        bool raw = false;
        foreach (var s in sections) { if (s.IsDate) raw = true; foreach (var t in s.Tokens) if (t.K == "slash") raw = true; }
        if (!raw) v = RoundSignificant(v);
        bool hasCond = false;
        foreach (var s in sections) if (s.Cond != null) hasCond = true;
        if (hasCond) {
            Section chosen = null;
            int limit = Math.Min(sections.Length, 3);
            for (int q = 0; q < limit; q++) if (sections[q].Cond != null && TestCond(sections[q].Cond, v)) { chosen = sections[q]; break; }
            if (chosen == null) for (int q = 0; q < limit; q++) if (sections[q].Cond == null) { chosen = sections[q]; break; }
            if (chosen == null) throw new Unsupported("condnone", "どの条件にも合わない");
            bool signed = v < 0;
            if (chosen.Cond != null && (chosen.Cond.Op == "<" || chosen.Cond.Op == "<=") && chosen.Cond.V <= 0) signed = false;
            return WithSign(chosen, v, signed, date1904);
        }
        int count = sections.Length;
        if (count == 1 && sections[0].HasAt) return FormatGeneral(v);
        if (count >= 4) count = 3;
        if (count >= 3 && sections[2].HasAt) count = 2;
        Section sec = sections[0];
        if (v < 0 && count >= 2) sec = sections[1];
        if (v == 0 && count >= 3) sec = sections[2];
        return WithSign(sec, v, v < 0 && count < 2, date1904);
    }

    public static string FormatText(string text, string code) {
        var sections = ParseFormat(code);
        Section ts = null;
        if (sections.Length >= 4) ts = sections[3];
        else if (sections.Length == 1 && sections[0].HasAt) ts = sections[0];
        else {
            foreach (var s in sections) if (s.HasAt) throw new Unsupported("atsection", "@ が 4 つ目以外の区切りにある");
            return text;
        }
        var sb = new StringBuilder();
        foreach (var t in ts.Tokens) {
            switch (t.K) {
                case "at": case "general": sb.Append(text); break;
                case "lit": case "digit": sb.Append(t.X); break;
                case "skip": sb.Append(' '); break;
                case "fill": case "locale": case "cond": case "dbnum": break;
                case "point": sb.Append('.'); break;
                case "comma": sb.Append(','); break;
                case "pct": sb.Append('%'); break;
                case "slash": sb.Append('/'); break;
                default: throw new Unsupported("textpart", "文字の区切りに未対応の部品: " + t.K);
            }
        }
        return sb.ToString();
    }

    // 書式コードが文字をそのまま出すか（文字の区切りが無い）
    static readonly ConcurrentDictionary<string, bool> TextAsIsCache = new ConcurrentDictionary<string, bool>();
    static bool TextAsIs(string code) {
        bool known;
        if (TextAsIsCache.TryGetValue(code, out known)) return known;
        var sections = ParseFormat(code);
        bool asIs = sections.Length < 4 && !(sections.Length == 1 && sections[0].HasAt);
        if (asIs) foreach (var s in sections) if (s.HasAt) asIs = false;
        TextAsIsCache[code] = asIs;
        return asIs;
    }

    // 標準の書式で、生の文字（<v>）がそのまま表示になる数か。整数部に余計な 0 が無く、小数部の末尾が 0 でなく、11 文字以内
    // （11 文字以内なら有効数字は 15 桁以内で、丸めでも値が変わらないので、固定の形の規則でそのまま出る）
    static bool IsPlainGeneral(string v) {
        int n = v.Length;
        if (n == 0 || n > 11) return false;
        int i = 0;
        if (v[0] == '-') { if (n == 1) return false; i = 1; }
        int intStart = i;
        while (i < n && v[i] >= '0' && v[i] <= '9') i++;
        int intLen = i - intStart;
        if (intLen == 0) return false;
        if (intLen > 1 && v[intStart] == '0') return false;
        if (i == n) return !(intLen == 1 && v[intStart] == '0' && intStart == 1);   // "-0" は除く
        if (v[i] != '.') return false;
        i++;
        int fracStart = i;
        while (i < n && v[i] >= '0' && v[i] <= '9') i++;
        if (i != n || i == fracStart) return false;
        if (v[n - 1] == '0') return false;
        return true;
    }

    // セル 1 つの表示の文字。値が無ければ null
    public static string FormatCell(Cell c, Styles styles, string[] sst, bool date1904, SheetInfo info) {
        if (!string.IsNullOrEmpty(c.Vm)) throw new Unsupported("vm", "値のメタデータ（データ型・セル内の画像）");
        string t = c.T;
        if (t == "s") {
            string sc = GetFormatCode(styles, c.S);
            string st = DecodeEscapes(sst[int.Parse(c.V, Inv)]);
            return TextAsIs(sc) ? st : FormatText(st, sc);
        }
        if (t == "inlineStr") return FormatText(DecodeEscapes(c.Inline), GetFormatCode(styles, c.S));
        if (t == "str") {
            if (c.V == null) throw new Unsupported("nocache", "数式の結果が無い");
            return FormatText(DecodeEscapes(c.V), GetFormatCode(styles, c.S));
        }
        if (t == "b") return c.V == "1" ? "TRUE" : "FALSE";
        if (t == "e") return c.V;
        if (t == "d") throw new Unsupported("tdate", "t=d のセル");
        if (string.IsNullOrEmpty(c.V)) {
            if (c.F) throw new Unsupported("nocache", "数式の結果が無い");
            return null;
        }
        if (info.ShowFormulas) throw new Unsupported("showformulas", "数式を表示するシート");
        double v = double.Parse(c.V, NumberStyles.Float, Inv);
        if (v == 0 && !info.ShowZeros) return "";
        string nc = GetFormatCode(styles, c.S);
        if (!info.ShowFormulas && string.Equals(nc, "General", StringComparison.OrdinalIgnoreCase) && IsPlainGeneral(c.V)) return c.V;
        return FormatNumber(v, nc, date1904);
    }
}

public static class Bench {
    // ブックを $threads 本で並列に読む（速さを測るためだけ）
    public static void Run(string[] files, int threads) {
        Parallel.ForEach(files, new ParallelOptions { MaxDegreeOfParallelism = threads }, f => { Reader.ExportBook(f); });
    }
}

public static class Reader {
    // true ならシートと共有文字列をバイト列のまま走査する（XlsxScan.cs）。走査できない形なら XmlReader に戻す
    public static bool UseScan = true;
    public static int ScanFallbacks = 0;
    const string NsMain = "http://schemas.openxmlformats.org/spreadsheetml/2006/main";
    static readonly CultureInfo Inv = CultureInfo.InvariantCulture;

    static XmlReader NewReader(Stream s) {
        return XmlReader.Create(s, new XmlReaderSettings { DtdProcessing = DtdProcessing.Prohibit, IgnoreComments = true });
    }

    static ZipArchiveEntry GetEntry(ZipArchive zip, string name) {
        name = name.TrimStart('/');
        var e = zip.GetEntry(name);
        if (e != null) return e;
        foreach (var x in zip.Entries) if (string.Equals(x.FullName, name, StringComparison.OrdinalIgnoreCase)) return x;
        return null;
    }

    static string ReadText(ZipArchive zip, string name) {
        var e = GetEntry(zip, name);
        if (e == null) return null;
        using (var r = new StreamReader(e.Open(), Encoding.UTF8, true)) return r.ReadToEnd();
    }

    static string Resolve(string baseDir, string target) {
        if (target.StartsWith("/")) return target.TrimStart('/');
        var parts = new List<string>();
        foreach (var p in (baseDir.TrimEnd('/') + "/" + target).Split('/')) {
            if (p == "" || p == ".") continue;
            if (p == "..") { if (parts.Count > 0) parts.RemoveAt(parts.Count - 1); continue; }
            parts.Add(p);
        }
        return string.Join("/", parts);
    }

    static Dictionary<string, string[]> ReadRels(ZipArchive zip, string part) {
        int slash = part.LastIndexOf('/');
        string dir = slash >= 0 ? part.Substring(0, slash) : "";
        string file = part.Substring(slash + 1);
        string relsName = dir != "" ? dir + "/_rels/" + file + ".rels" : "_rels/" + file + ".rels";
        var rels = new Dictionary<string, string[]>();
        string xml = ReadText(zip, relsName);
        if (xml == null) return rels;
        var doc = new XmlDocument { XmlResolver = null };
        doc.LoadXml(xml);
        foreach (XmlNode n in doc.DocumentElement.ChildNodes) {
            var el = n as XmlElement;
            if (el == null || el.LocalName != "Relationship") continue;
            string target = el.GetAttribute("TargetMode") == "External" ? el.GetAttribute("Target") : Resolve(dir, el.GetAttribute("Target"));
            rels[el.GetAttribute("Id")] = new[] { el.GetAttribute("Type"), target };
        }
        return rels;
    }

    static string TrimUnpreserved(string text, bool preserve) {
        return preserve ? text : text.Trim(' ', '\t', '\r', '\n');
    }

    static bool IsText(XmlNodeType t) {
        return t == XmlNodeType.Text || t == XmlNodeType.SignificantWhitespace || t == XmlNodeType.Whitespace || t == XmlNodeType.CDATA;
    }

    public static string[] ReadSharedStrings(ZipArchive zip, string part) {
        var list = new List<string>();
        var e = part == null ? null : GetEntry(zip, part);
        if (e == null) return list.ToArray();
        if (UseScan) { var fast = Scan.SharedStrings(Scan.ReadAll(e)); if (fast != null) return fast; ScanFallbacks++; }
        using (var s = e.Open())
        using (var r = NewReader(s)) {
            var sb = new StringBuilder(); var tb = new StringBuilder();
            bool inT = false, inPh = false, preserve = false;
            while (r.Read()) {
                var nt = r.NodeType;
                if (nt == XmlNodeType.Element) {
                    string n = r.LocalName;
                    if (n == "si") { sb.Clear(); if (r.IsEmptyElement) list.Add(""); }
                    else if (n == "rPh") inPh = !r.IsEmptyElement;
                    else if (n == "t") { inT = !r.IsEmptyElement; preserve = r.GetAttribute("xml:space") == "preserve"; tb.Clear(); }
                } else if (nt == XmlNodeType.EndElement) {
                    string n = r.LocalName;
                    if (n == "si") list.Add(sb.ToString());
                    else if (n == "rPh") inPh = false;
                    else if (n == "t") { if (!inPh) sb.Append(TrimUnpreserved(tb.ToString(), preserve)); inT = false; }
                } else if (inT && !inPh && IsText(nt)) tb.Append(r.Value);
            }
        }
        return list.ToArray();
    }

    public static Styles ReadStyles(ZipArchive zip, string part) {
        var st = new Styles();
        string xml = part == null ? null : ReadText(zip, part);
        if (xml == null) return st;
        var doc = new XmlDocument { XmlResolver = null };
        doc.LoadXml(xml);
        var ns = new XmlNamespaceManager(doc.NameTable);
        ns.AddNamespace("m", NsMain);
        foreach (XmlElement f in doc.SelectNodes("/m:styleSheet/m:numFmts/m:numFmt", ns)) st.NumFmts[int.Parse(f.GetAttribute("numFmtId"), Inv)] = f.GetAttribute("formatCode");
        foreach (XmlElement xf in doc.SelectNodes("/m:styleSheet/m:cellXfs/m:xf", ns)) {
            string id = xf.GetAttribute("numFmtId");
            st.CellXfNumFmt.Add(id != "" ? int.Parse(id, Inv) : 0);
        }
        return st;
    }

    static void ParseRef(string r, out int row, out int col) {
        col = 0; int i = 0;
        while (i < r.Length && char.IsLetter(r[i])) { col = col * 26 + (char.ToUpperInvariant(r[i]) - 64); i++; }
        row = int.Parse(r.Substring(i), Inv);
    }

    public static SheetInfo ReadSheet(ZipArchive zip, string part) {
        var info = new SheetInfo();
        var e = GetEntry(zip, part);
        if (e == null) return info;
        if (UseScan) { var fast = Scan.Sheet(Scan.ReadAll(e)); if (fast != null) return fast; ScanFallbacks++; }
        using (var s = e.Open())
        using (var r = NewReader(s)) {
            int row = 0, col = 0;
            Cell cur = null;
            bool inV = false, inIs = false, inT = false, inPh = false, tPreserve = false, hasV = false;
            var vb = new StringBuilder(); var ib = new StringBuilder(); var tb = new StringBuilder();
            while (r.Read()) {
                var nt = r.NodeType;
                if (nt == XmlNodeType.Element) {
                    bool empty = r.IsEmptyElement;
                    switch (r.LocalName) {
                        case "row": { string ra = r.GetAttribute("r"); row = ra != null ? int.Parse(ra, Inv) : row + 1; col = 0; break; }
                        case "c": {
                            string ra = r.GetAttribute("r");
                            if (ra != null) ParseRef(ra, out row, out col); else col++;
                            string sa = r.GetAttribute("s");
                            cur = new Cell { Row = row, Col = col, T = r.GetAttribute("t"), S = sa != null ? int.Parse(sa, Inv) : 0, Vm = r.GetAttribute("vm") };
                            vb.Clear(); ib.Clear(); hasV = false;
                            if (empty) { info.Cells.Add(cur); cur = null; }
                            break;
                        }
                        case "v": inV = !empty; hasV = true; break;
                        case "f": if (cur != null) cur.F = true; break;
                        case "is": inIs = !empty; break;
                        case "rPh": inPh = !empty; break;
                        case "t": inT = !empty; tPreserve = r.GetAttribute("xml:space") == "preserve"; tb.Clear(); break;
                        case "oddHeader": case "oddFooter": case "evenHeader": case "evenFooter": case "firstHeader": case "firstFooter":
                            if (!empty) info.HasHeaderFooter = true;
                            break;
                        case "sheetView": {
                            string z = r.GetAttribute("showZeros"); if (z == "0" || z == "false") info.ShowZeros = false;
                            string f = r.GetAttribute("showFormulas"); if (f == "1" || f == "true") info.ShowFormulas = true;
                            break;
                        }
                    }
                } else if (nt == XmlNodeType.EndElement) {
                    switch (r.LocalName) {
                        case "v": inV = false; break;
                        case "is": inIs = false; break;
                        case "rPh": inPh = false; break;
                        case "t": if (inIs && !inPh) ib.Append(TrimUnpreserved(tb.ToString(), tPreserve)); inT = false; break;
                        case "c":
                            if (cur != null) {
                                if (vb.Length > 0 || cur.T != null) cur.V = vb.ToString();
                                if (cur.T == "str" && !hasV) cur.V = null;
                                if (cur.T == "inlineStr") cur.Inline = ib.ToString();
                                info.Cells.Add(cur); cur = null;
                            }
                            break;
                    }
                } else if (IsText(nt)) {
                    if (inV) vb.Append(r.Value);
                    else if (inIs && inT && !inPh) tb.Append(r.Value);
                }
            }
        }
        return info;
    }

    // インデックスのセル内改行の代わりの文字（U+2028。text.ps1 の cellNewLine）
    static readonly string CellNewLine = ((char)0x2028).ToString();

    static string QuoteField(string text) {
        if (text.IndexOfAny(new[] { '"', '\t', '\r', '\n', ',' }) >= 0) return "\"" + text.Replace("\"", "\"\"") + "\"";
        return text;
    }

    // formatTsv（text.ps1）のうち、自前の本文に効く部分: セル内改行を U+2028 にし、行末のタブと末尾の空行を落とす
    static string FormatTsvLike(List<string> lines) {
        for (int i = 0; i < lines.Count; i++) lines[i] = lines[i].TrimEnd('\t');
        while (lines.Count > 0 && lines[lines.Count - 1].Trim() == "") lines.RemoveAt(lines.Count - 1);
        return string.Join("\r\n", lines);
    }

    public static List<SheetResult> ExportBook(string path) {
        return Export(path).Sheets;
    }

    public static BookResult Export(string path) {
        var book = new BookResult();
        var results = book.Sheets;
        using (var fs = new FileStream(path, FileMode.Open, FileAccess.Read, FileShare.ReadWrite | FileShare.Delete))
        using (var zip = new ZipArchive(fs, ZipArchiveMode.Read, false)) {
            string wbPart = "xl/workbook.xml";
            foreach (var rel in ReadRels(zip, "").Values) if (rel[0].EndsWith("/officeDocument")) wbPart = rel[1];
            string wbXml = ReadText(zip, wbPart);
            if (wbXml == null) throw new Unsupported("noworkbook", "workbook part が無い");
            var doc = new XmlDocument { XmlResolver = null };
            doc.LoadXml(wbXml);
            if (doc.DocumentElement.NamespaceURI != NsMain) throw new Unsupported("strict", "Strict OOXML");
            var ns = new XmlNamespaceManager(doc.NameTable);
            ns.AddNamespace("m", NsMain);
            bool date1904 = false;
            var pr = doc.SelectSingleNode("/m:workbook/m:workbookPr", ns) as XmlElement;
            if (pr != null) { string d = pr.GetAttribute("date1904"); date1904 = d == "1" || d == "true"; }
            var rels = ReadRels(zip, wbPart);
            string stylesPart = null, sstPart = null;
            foreach (var rel in rels.Values) {
                if (rel[0].EndsWith("/styles")) stylesPart = rel[1];
                if (rel[0].EndsWith("/sharedStrings")) sstPart = rel[1];
            }
            var styles = ReadStyles(zip, stylesPart);
            string[] sst = null;
            foreach (XmlElement s in doc.SelectNodes("/m:workbook/m:sheets/m:sheet", ns)) {
                string state = s.GetAttribute("state");
                if (state == "hidden" || state == "veryHidden") continue;
                string rid = null;
                foreach (XmlAttribute a in s.Attributes) if (a.LocalName == "id") rid = a.Value;
                string[] rel;
                if (rid == null || !rels.TryGetValue(rid, out rel)) continue;
                if (rel[0].EndsWith("/chartsheet")) { book.NeedsObjectReader = true; continue; }
                if (!rel[0].EndsWith("/worksheet")) continue;
                foreach (var sr in ReadRels(zip, rel[1]).Values) {
                    if (sr[0].EndsWith("/drawing") || sr[0].EndsWith("/comments") || sr[0].EndsWith("/threadedComment")) book.NeedsObjectReader = true;
                }
                if (sst == null) sst = ReadSharedStrings(zip, sstPart);
                var result = new SheetResult { Name = Format.DecodeEscapes(s.GetAttribute("name")) };
                var info = ReadSheet(zip, rel[1]);
                if (info.HasHeaderFooter) book.NeedsObjectReader = true;
                var rowNums = new List<int>();
                var rowCells = new List<List<KeyValuePair<int, string>>>();
                bool ordered = true;
                foreach (var c in info.Cells) {
                    string text;
                    try { text = Format.FormatCell(c, styles, sst, date1904, info); }
                    catch (Unsupported ex) { text = "«未対応:" + ex.Part + "»"; result.UnsupportedParts.Add(ex.Part); }
                    catch (Exception ex) { text = "«未対応:error»"; result.UnsupportedParts.Add("error:" + ex.Message); }
                    if (text == null) continue;
                    int last = rowNums.Count - 1;
                    if (last < 0 || rowNums[last] != c.Row) {
                        if (last >= 0 && rowNums[last] > c.Row) ordered = false;
                        rowNums.Add(c.Row); rowCells.Add(new List<KeyValuePair<int, string>>());
                        last++;
                    }
                    var rc = rowCells[last];
                    if (rc.Count > 0 && rc[rc.Count - 1].Key >= c.Col) ordered = false;
                    rc.Add(new KeyValuePair<int, string>(c.Col, text));
                }
                var lines = new List<string>();
                var rows = new List<KeyValuePair<int, List<KeyValuePair<int, string>>>>();
                if (ordered) { for (int q = 0; q < rowNums.Count; q++) rows.Add(new KeyValuePair<int, List<KeyValuePair<int, string>>>(rowNums[q], rowCells[q])); }
                else {
                    // 順が乱れたファイル: 同じ位置は後のセルを使い、行・列の順に並べる
                    var sorted = new SortedDictionary<int, SortedDictionary<int, string>>();
                    for (int q = 0; q < rowNums.Count; q++) {
                        SortedDictionary<int, string> sr;
                        if (!sorted.TryGetValue(rowNums[q], out sr)) { sr = new SortedDictionary<int, string>(); sorted[rowNums[q]] = sr; }
                        foreach (var cv in rowCells[q]) sr[cv.Key] = cv.Value;
                    }
                    foreach (var kv in sorted) rows.Add(new KeyValuePair<int, List<KeyValuePair<int, string>>>(kv.Key, new List<KeyValuePair<int, string>>(kv.Value)));
                }
                foreach (var kv in rows) {
                    while (lines.Count < kv.Key - 1) lines.Add("");
                    var sb = new StringBuilder();
                    int col = 1;
                    foreach (var cv in kv.Value) {
                        while (col < cv.Key) { sb.Append('\t'); col++; }
                        sb.Append(QuoteField(cv.Value).Replace("\r\n", CellNewLine).Replace("\r", CellNewLine).Replace("\n", CellNewLine));
                    }
                    lines.Add(sb.ToString());
                }
                result.Text = FormatTsvLike(lines);
                results.Add(result);
            }
        }
        return book;
    }
}
}
