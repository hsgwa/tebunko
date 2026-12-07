// 照合のうち、候補の行だけを本文インデックスの途中から読む道（MatchRequest.Range があるとき。docs/design/search/speed.md「候補の行だけを読む」）。
//
// gram 索引の 記録まで の区画を引いた答え（GramQuery の RecordRange。候補の記録・記録の表の点・場所の表）を手がかりに、
// 候補の記録の手前の点（記録 Interval × k の行の頭）へ Seek し、候補の行まで読み進めて、その行だけを 1 行ずつの照合（MatchLine）にかける。
// 場所と行番号は場所の表から引く（場所の中の行番号 = 開始行 ＋（記録の番号 − 場所の始まりの記録））。
// 全体を照合したとき（Matcher.cs の Run）と同じ結果になることは tests\tebunko\search\native_match_range.Tests.ps1 の表のテストで守る:
//   ・当たる行は必ず候補の記録に入っている（索引は広めに候補を出す）。候補の行だけを 1 行ずつ照合すると、全体の照合と同じ行が当たる
//   ・lines の照合は、全体ではメタ情報の行（頭が RS）の中の一致を捨てるので、ここでも捨てる（filter・scan は捨てない。全体の照合と同じ）
//   ・版は 1 行目だけで確かめる（版の行が 1 行目でない所にもある文書は、索引が表なしにする。GramBuilder.cs）
// 読むファイルは読むだけ（共有モード ReadWrite|Delete）。読む前と後で更新日時か大きさが索引と違う・BOM が UTF-16LE でない・
// 点が行の頭を指さない・候補の行の前でファイルが終わるときは、読んだ分を捨てて RangeFailed を返す（呼ぶ側が全体を読んで照合し直す）。
// 文字は、全体を読むとき（StreamReader・UTF-16LE）と同じ Decoder で戻す（不正なサロゲートの置き換え・最後の半端なバイトの扱いが同じになる）。
using System;
using System.IO;
using System.Text;
using System.Text.RegularExpressions;

namespace Tebunko.Native
{
    internal sealed partial class MatchRun
    {
        public MatchResult RunRange()
        {
            MatchResult result = new MatchResult();
            bool done;
            bool timedOut = false;
            try
            {
                done = MatchRange(request.Range, ref timedOut);
            }
            catch (IOException)
            {
                done = false;
            }
            catch (UnauthorizedAccessException)
            {
                done = false;
            }
            if (!done)
            {
                // 読んだ分は捨てる（件数は頼みのまま返す）
                result.RangeFailed = true;
                result.Hits = new Hit[0];
                result.Counting = request.Counting;
                result.Total = request.Total;
                result.LineTick = request.LineTick;
                return result;
            }
            result.Matched = true;
            result.TimedOut = timedOut;
            result.Hits = hits.ToArray();
            result.Counting = counting;
            result.Total = total;
            result.LineTick = lineTick;
            result.Stopped = halt;
            result.LimitReached = limitReached;
            return result;
        }

        // 候補の行を読んで照合する。読めなかった（呼ぶ側が全体を読み直す）ときは false
        bool MatchRange(RecordRange range, ref bool timedOut)
        {
            if (!SameFile())
            {
                return false;
            }
            using (FileStream stream = new FileStream(request.Path, FileMode.Open, FileAccess.Read, FileShare.ReadWrite | FileShare.Delete, 1, FileOptions.RandomAccess))
            {
                if (stream.Length != request.Size)
                {
                    return false;
                }
                RangeLineReader reader = new RangeLineReader(stream);
                if (!reader.StartsWithUnicodeBom())
                {
                    return false;
                }
                // 版は 1 行目（記録 0）だけで確かめる。読めない版の文書は、全体を読む照合が飛ばす（Skipped）ので、そちらに任せる
                string first = reader.ReadLine();
                if (first == null || !ContentPlaces.IsReadableVersionLine(first, names))
                {
                    return false;
                }
                try
                {
                    if (!MatchRecords(range, reader, first))
                    {
                        return false;
                    }
                }
                catch (RegexMatchTimeoutException)
                {
                    // 1 行ずつの照合の時間切れは、それまでに作った行を付けて返す（全体の照合の 1 行ずつの照合と同じ）
                    timedOut = true;
                }
            }
            return SameFile();
        }

        // 候補の記録を順に読み、場所の中の行だけを照合する。点が行の頭を指さない・候補の行の前でファイルが終わるときは false
        bool MatchRecords(RecordRange range, RangeLineReader reader, string first)
        {
            int interval = range.Interval;
            int current = 1;            // 次に読む記録の番号（1 行目は読んである）
            int p = 0;                  // 今の場所（range の場所の番号）
            int built = -1;             // place を作った場所の番号
            ContentPlace place = null;
            bool isTextBook = false;
            bool lines = scanMode == "lines";
            foreach (int record in range.Records)
            {
                string line = record == 0 ? first : ReadRecord(range, reader, interval, record, ref current);
                if (line == null)
                {
                    return false;
                }
                while (p < range.PlaceStarts.Length && range.PlaceEnds[p] <= record)
                {
                    p++;
                }
                if (p >= range.PlaceStarts.Length || record < range.PlaceStarts[p])
                {
                    continue;
                }
                if (built != p)
                {
                    place = ContentPlaces.FromSpanText(range.PlaceTexts[p], names);
                    isTextBook = place != null && names.Kind(place.Book) == "テキスト";
                    built = p;
                }
                // 開いてよい名前でない元のファイルの場所・除く場所・（lines の照合の）メタ情報の行はヒットにしない
                if (place == null || IsSkipped(place) || (lines && line.Length > 0 && line[0] == names.Mark))
                {
                    continue;
                }
                int step = MatchLine(place, place.FirstLine + (record - range.PlaceStarts[p]), line, isTextBook);
                if (step != LineNext)
                {
                    break;
                }
            }
            return true;
        }

        // 記録 record の行を読む。手前の点が今の位置より先なら、その点へ飛ぶ。読めないときは null
        static string ReadRecord(RecordRange range, RangeLineReader reader, int interval, int record, ref int current)
        {
            int k = record / interval;
            if (k >= range.Points.Length || record < current)
            {
                return null;
            }
            if ((long)k * interval > current)
            {
                if (!reader.SeekLine(range.Points[k]))
                {
                    return null;
                }
                current = k * interval;
            }
            while (current < record)
            {
                if (!reader.SkipLine())
                {
                    return null;
                }
                current++;
            }
            current++;
            return reader.ReadLine();
        }

        // 読むファイルの更新日時と大きさが、索引に載っていたもの（頼みの Ticks・Size）と同じか
        bool SameFile()
        {
            FileInfo info = new FileInfo(request.Path);
            return info.Exists && info.Length == request.Size && info.LastWriteTimeUtc.Ticks == request.Ticks;
        }
    }

    // 本文インデックスのファイル（UTF-16LE）を、文字の位置へ飛びながら LF で分けた行で読む
    internal sealed class RangeLineReader
    {
        // 1 回に読むバイトの数（候補の行の手前の点から読み進める量に合わせて小さめにする）
        const int ByteChunk = 8192;

        readonly Stream stream;
        // 全体を読むとき（StreamReader に Encoding.Unicode）と同じ戻し方。最後まで流し出さない（StreamReader も流し出さない）
        readonly Decoder decoder = Encoding.Unicode.GetDecoder();
        readonly byte[] bytes = new byte[ByteChunk];
        char[] chars = new char[ByteChunk];
        int length;
        int at;
        bool end;

        public RangeLineReader(Stream stream)
        {
            this.stream = stream;
        }

        // 頭が UTF-16LE の BOM（FF FE）で、UTF-32LE の BOM（FF FE 00 00）でないか（StreamReader の見分けと同じ）。読み終えたら文字の位置 0 にいる
        public bool StartsWithUnicodeBom()
        {
            byte[] head = new byte[4];
            stream.Seek(0, SeekOrigin.Begin);
            int got = 0;
            while (got < head.Length)
            {
                int read = stream.Read(head, got, head.Length - got);
                if (read <= 0)
                {
                    break;
                }
                got += read;
            }
            if (got < 2 || head[0] != 0xFF || head[1] != 0xFE || (got == 4 && head[2] == 0 && head[3] == 0))
            {
                return false;
            }
            SeekChar(0);
            return true;
        }

        // 行の頭の文字の位置 point へ飛ぶ。頭でない点（前の文字が LF でない）なら false
        public bool SeekLine(int point)
        {
            if (point <= 0)
            {
                SeekChar(0);
                return point == 0;
            }
            SeekChar(point - 1);
            if (!Ensure() || chars[at] != '\n')
            {
                return false;
            }
            at++;
            return true;
        }

        void SeekChar(long position)
        {
            stream.Seek(2 + 2 * position, SeekOrigin.Begin);
            decoder.Reset();
            length = 0;
            at = 0;
            end = false;
        }

        // 次の行（LF を含まない）。ファイルの終わりで読む文字が無ければ null
        public string ReadLine()
        {
            int searched = at;
            while (true)
            {
                int lf = Array.IndexOf(chars, '\n', searched, length - searched);
                if (lf >= 0)
                {
                    string line = new string(chars, at, lf - at);
                    at = lf + 1;
                    return line;
                }
                int scanned = length - at;
                if (!Fill(true))
                {
                    if (at >= length)
                    {
                        return null;
                    }
                    string last = new string(chars, at, length - at);
                    at = length;
                    return last;
                }
                searched = at + scanned;
            }
        }

        // 次の行を、文字列を作らずに読み飛ばす。ファイルの終わりで読む文字が無ければ false
        public bool SkipLine()
        {
            bool any = false;
            while (true)
            {
                int lf = Array.IndexOf(chars, '\n', at, length - at);
                if (lf >= 0)
                {
                    at = lf + 1;
                    return true;
                }
                any = any || at < length;
                at = length;
                if (!Fill(false))
                {
                    return any;
                }
            }
        }

        // 少なくとも 1 文字あるようにする。ファイルの終わりなら false
        bool Ensure()
        {
            while (at >= length)
            {
                if (!Fill(false))
                {
                    return false;
                }
            }
            return true;
        }

        // 読み足す（keep が偽なら、読んだ所までを捨てる）。ファイルの終わりなら false
        bool Fill(bool keep)
        {
            if (end)
            {
                return false;
            }
            int kept = keep ? length - at : 0;
            if (kept > 0 && at > 0)
            {
                Array.Copy(chars, at, chars, 0, kept);
            }
            length = kept;
            at = 0;
            if (length + ByteChunk / 2 + 2 > chars.Length)
            {
                Array.Resize(ref chars, Math.Max(chars.Length * 2, length + ByteChunk / 2 + 2));
            }
            int got = stream.Read(bytes, 0, ByteChunk);
            if (got <= 0)
            {
                end = true;
                return false;
            }
            length += decoder.GetChars(bytes, 0, got, chars, length);
            return true;
        }
    }
}
