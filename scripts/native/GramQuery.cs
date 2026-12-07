// gram 索引の 記録まで の区画を引き、同じ記録（行）に絞りの条件の 2-gram が全部ある文書と、その記録の番号を返す
// （T4 索引の問い合わせ。docs/design/index-data/gram-index.md「記録の一覧（RECL）」「絞りの条件」）。
//
// 口は 1 つ（Query）。「頼みの入れ物」を 1 つ受け取り、「答えの入れ物」を 1 つ返す（docs/design/structure/native.md「インターフェース」）。
// 区画は、呼ぶ側（PowerShell の検索の司令）が開いて渡したストリームを読むだけ（閉じるのも呼ぶ側）。ファイルを開かない・書かない。
// 区画の中の部分の場所（見出しから求めたもの）は、形の正本（scripts\tebunko\index\gram_index.ps1）を持つ PowerShell が頼みで渡す。
// 返すのは候補まで。当たりかどうかは照合（T5）が本文を読んで決める（索引が広めに候補を出しても、結果は欠けず、増えもしない）。
// 記録の一覧が決まりに合わない（gram-index.md「読めないときの扱い」）ときは Done = false を返し、呼ぶ側が文書の一覧だけで絞る（安全側）。
// 記録の表と場所の表があれば、候補の文書ごとに、候補の行だけを本文の途中から読む道しるべ（RecordRange）も返す（照合 Matcher が使う）。
using System;
using System.Collections.Generic;
using System.IO;
using System.IO.Compression;
using System.Text;

namespace Tebunko.Native
{
    // 区画 1 つを引く頼み
    public sealed class GramQueryRequest
    {
        // 口の版（NativeInfo.Contract と同じ値）
        public int Contract;
        // 区画のファイル（呼ぶ側が開いて渡し、閉じるのも呼ぶ側。読むだけ）
        public Stream Segment;
        // 見出しの文書の数・2-gram の数
        public int FileCount;
        public int GramCount;
        // 部分の中の場所（ファイルの頭からのバイトの位置）: 文書の表の記録の数（int32 × 文書の数）・辞書の 2-gram の値・
        // 辞書の文書の一覧の始まり・文書の一覧・記録の一覧（RECL）とその長さ
        public long RecordsPos;
        public long GramsPos;
        public long OffsetsPos;
        public long PostingsPos;
        public long RecordListPos;
        public long RecordListLength;
        // 記録の表（RECT）と場所の表（PLAC）の場所と長さ。負の場所は、無い（または前に読めなかった）ので、候補の行だけを読む道しるべを返さない
        public long RecordTablePos = -1;
        public long RecordTableLength;
        public long PlaceTablePos = -1;
        public long PlaceTableLength;
        // 絞りの条件の節ごとの 2-gram（どの節も、集まりを全部含む記録だけが節を満たす。全部の節を満たす記録が候補）
        public uint[][] Clauses;
        // 記録の一覧の塊の始まりを全部確かめるか（区画を初めて引くとき。確かめた区画は、呼ぶ側が覚えて次から false で渡す）。
        // 記録の表と場所の表の文書ごとの始まりの表全部も、このとき確かめる
        public bool CheckStarts;
    }

    // 候補の行だけを本文インデックスの途中から読む道しるべ（文書 1 つ分。照合の頼み MatchRequest.Range に渡す）。
    // 形は docs/design/index-data/gram-index.md「記録の表（RECT）」「場所の表（PLAC）」
    public sealed class RecordRange
    {
        // 候補の記録の番号（昇順。どの場所にも入らない記録は除いてある）
        public int[] Records;
        // 記録の表の点の間隔と、文書の点（記録 Interval × k の行の頭の、BOM の後の文字の位置）
        public int Interval;
        public int[] Points;
        // 候補の記録を含む場所だけの、始まりの記録・終わりの記録（含まない）・場所の文字（場所の順）
        public int[] PlaceStarts;
        public int[] PlaceEnds;
        public string[] PlaceTexts;
    }

    // 区画 1 つを引いた答え
    public sealed class GramQueryResult
    {
        // 記録の一覧を読めたか（false のときは、ほかの項目を使わず、文書の一覧だけで絞る）と、読めなかった理由
        public bool Done;
        public string Reason;
        // 候補の文書の番号（昇順。文書の表の並びの番号）
        public int[] Documents;
        // Documents と同じ並びの、候補の記録の番号（昇順）。null は、その文書の全部の記録が候補（2-gram が全部よく出る 2-gram のとき）
        public int[][] Records;
        // 候補の記録の数の合計（全部の記録が候補の文書は、その文書の記録の数）
        public long RecordCount;
        // Documents と同じ並びの、候補の行だけを途中から読む道しるべ。null は、その文書を頭から全部読む
        // （全部の記録が候補・記録の表が無い（表なしの文書・表の無い区画）・その文書の表が決まりに合わない）
        public RecordRange[] Ranges;
        // 記録の表か場所の表の、文書ごとの始まりの表が決まりに合わない（CheckStarts のときだけ確かめる）。
        // 呼ぶ側は覚えて、次から表の場所を渡さない（その区画の文書は頭から全部読む。記録の一覧で絞るのはそのまま）
        public bool TablesUnreadable;
    }

    public static class GramQuery
    {
        public static GramQueryResult Query(GramQueryRequest request)
        {
            if (request == null)
            {
                throw new ArgumentNullException("request");
            }
            if (request.Contract != NativeInfo.Contract)
            {
                throw new ArgumentException("口の版が違います（頼み " + request.Contract + "・DLL " + NativeInfo.Contract + "）。", "request");
            }
            if (request.Segment == null || request.Clauses == null || request.FileCount < 0 || request.GramCount < 0)
            {
                throw new ArgumentException("頼みの項目が足りません。", "request");
            }
            GramQueryWork work = new GramQueryWork(request);
            try
            {
                return work.Run();
            }
            catch (InvalidDataException e)
            {
                // 記録の一覧が決まりに合わない（壊れている）。文書の一覧だけで絞る
                return Unreadable(e.Message);
            }
            catch (OverflowException e)
            {
                // 壊れた値で計算があふれた。壊れた区画として扱い、呼ぶ側に覚えさせる（例外で返すと、検索のたびにやり直す）
                return Unreadable(e.Message);
            }
            catch (OutOfMemoryException e)
            {
                // 壊れた値で大きな配列を作ろうとした（確保の前に長さを確かめるので、ふつうは起きない）。上と同じ
                return Unreadable(e.Message);
            }
        }

        static GramQueryResult Unreadable(string reason)
        {
            GramQueryResult result = new GramQueryResult();
            result.Done = false;
            result.Reason = reason;
            return result;
        }
    }

    sealed class GramQueryWork
    {
        // 記録の一覧の塊の縮め方（gram-index.md「記録の一覧（RECL）」）
        const byte BlockRaw = 0;
        const byte BlockDeflate = 1;
        // Deflate で戻した長さが、縮めた長さの何倍までありうるか（Deflate の決まりの上限）
        const long DeflateMaxRatio = 1032;

        readonly GramQueryRequest request;
        readonly Stream stream;

        public GramQueryWork(GramQueryRequest request)
        {
            this.request = request;
            stream = request.Segment;
        }

        public GramQueryResult Run()
        {
            GramQueryResult result = new GramQueryResult();
            result.Done = true;
            result.Documents = new int[0];
            result.Records = new int[0][];
            result.Ranges = new RecordRange[0];

            // 全部の節の 2-gram（同じ記録が全部の節を満たす = 全部の節の 2-gram を全部含む）
            List<uint> grams = new List<uint>();
            foreach (uint[] clause in request.Clauses)
            {
                if (clause == null || clause.Length == 0)
                {
                    throw new ArgumentException("節に 2-gram がありません。", "request");
                }
                foreach (uint gram in clause)
                {
                    if (!grams.Contains(gram))
                    {
                        grams.Add(gram);
                    }
                }
            }
            if (grams.Count == 0)
            {
                throw new ArgumentException("節がありません。", "request");
            }

            // 記録の一覧の頭と、区画を初めて引くときは塊の始まりの表全部を、候補が無いと分かって返すより前に確かめる
            // （Done = true を返した区画は、呼ぶ側が確かめ済みとして覚え、次からは確かめない）
            int g = request.GramCount;
            if (request.RecordListLength < 16L + 8L * g)
            {
                throw new InvalidDataException("記録の一覧が短すぎます。");
            }
            int[] head = ReadInts(request.RecordListPos, 2);
            if (head[1] < 0 || head[1] > g)
            {
                throw new InvalidDataException("よく出る 2-gram の数が合いません。");
            }
            long blocksPos = request.RecordListPos + 16L + 8L * g;
            long blocksLength = ReadLongs(request.RecordListPos + 8L + 8L * g, 1)[0];
            if (blocksLength < 0 || 16L + 8L * g + blocksLength != request.RecordListLength)
            {
                throw new InvalidDataException("記録の一覧の長さが塊の始まりと合いません。");
            }
            if (request.CheckStarts)
            {
                CheckStarts(g, head[1], blocksLength);
            }
            GramRangeReader tables = HasTables() ? new GramRangeReader(request, stream) : null;
            if (tables != null && request.CheckStarts)
            {
                try
                {
                    tables.CheckAll();
                }
                catch (InvalidDataException)
                {
                    // 表だけが壊れている。記録の一覧で絞るのはそのままにし、この区画の文書は頭から全部読む
                    result.TablesUnreadable = true;
                    tables = null;
                }
            }

            // 辞書で引き、文書の一覧の行を読む。載っていない 2-gram があれば候補は無い
            int[] numbers = new int[grams.Count];
            int[][] rows = new int[grams.Count][];
            for (int i = 0; i < grams.Count; i++)
            {
                numbers[i] = FindGram(grams[i]);
                if (numbers[i] < 0)
                {
                    return result;
                }
                int[] pair = ReadInts(request.OffsetsPos + 4L * numbers[i], 2);
                // 1 つの 2-gram の行に、同じ文書は 1 回だけ載る（行の長さは文書の数を超えない）
                if (pair[0] < 0 || pair[1] < pair[0] || (long)pair[1] - pair[0] > request.FileCount)
                {
                    throw new InvalidDataException("辞書の文書の一覧の始まりが合いません。");
                }
                rows[i] = ReadInts(request.PostingsPos + 4L * pair[0], pair[1] - pair[0]);
            }

            // 文書まで の絞り（全部の 2-gram を含む文書）
            HashSet<int> documents = new HashSet<int>(rows[0]);
            for (int i = 1; i < rows.Length && documents.Count > 0; i++)
            {
                documents.IntersectWith(rows[i]);
            }
            if (documents.Count == 0)
            {
                return result;
            }

            int[] recordCounts = ReadInts(request.RecordsPos, request.FileCount);

            // 文書ごとの候補の記録（まだ記録で絞っていない文書は null）
            Dictionary<int, int[]> candidates = new Dictionary<int, int[]>();
            foreach (int document in documents)
            {
                if (document < 0 || document >= request.FileCount)
                {
                    throw new InvalidDataException("文書の一覧の番号が文書の数を超えています。");
                }
                if (recordCounts[document] < 0)
                {
                    throw new InvalidDataException("記録まで の区画の文書の記録の数がありません。");
                }
                candidates.Add(document, null);
            }

            // 塊の小さい 2-gram から引く（候補の文書が無くなれば、それ以上読まない）
            long[] starts = new long[grams.Count];
            long[] lengths = new long[grams.Count];
            int[] order = new int[grams.Count];
            for (int i = 0; i < grams.Count; i++)
            {
                long[] pair = ReadLongs(request.RecordListPos + 8L + 8L * numbers[i], 2);
                if (pair[0] < 0 || pair[1] < pair[0] || pair[1] > blocksLength)
                {
                    throw new InvalidDataException("記録の一覧の塊の始まりが合いません。");
                }
                starts[i] = pair[0];
                lengths[i] = pair[1] - pair[0];
                order[i] = i;
            }
            Array.Sort((long[])lengths.Clone(), order);
            foreach (int i in order)
            {
                if (candidates.Count == 0)
                {
                    break;
                }
                // 長さ 0 の塊は、よく出る 2-gram（記録で絞らず、文書の一覧に載った文書の全部の記録を候補にする）
                if (lengths[i] == 0)
                {
                    continue;
                }
                if (lengths[i] > int.MaxValue)
                {
                    throw new InvalidDataException("記録の一覧の塊が大きすぎます。");
                }
                byte[] content = Expand(ReadBytes(blocksPos + starts[i], (int)lengths[i]));
                Narrow(content, rows[i], recordCounts, candidates);
            }

            List<int> found = new List<int>(candidates.Keys);
            found.Sort();
            result.Documents = found.ToArray();
            result.Records = new int[found.Count][];
            result.Ranges = new RecordRange[found.Count];
            long total = 0;
            for (int k = 0; k < found.Count; k++)
            {
                int[] records = candidates[found[k]];
                result.Records[k] = records;
                total += records == null ? recordCounts[found[k]] : records.Length;
                if (tables != null && records != null)
                {
                    result.Ranges[k] = tables.Read(found[k], records, recordCounts[found[k]]);
                }
            }
            result.RecordCount = total;
            return result;
        }

        bool HasTables()
        {
            return request.RecordTablePos >= 0 && request.PlaceTablePos >= 0;
        }

        // 塊の中身（文書の一覧の行の順に、文書ごとの項目）を読み、候補の文書の記録を、この 2-gram を含む記録との積にする。
        // 積が空になった文書は候補から外す。候補でない文書の項目は戻さずに飛ばす
        void Narrow(byte[] content, int[] row, int[] recordCounts, Dictionary<int, int[]> candidates)
        {
            int position = 0;
            List<int> records = new List<int>();
            foreach (int document in row)
            {
                if (position >= content.Length)
                {
                    throw new InvalidDataException("記録の一覧の項目の数が文書の一覧と合いません。");
                }
                long length = ReadVarint(content, ref position);
                if (length > content.Length - position)
                {
                    throw new InvalidDataException("記録の一覧の項目が塊の外に出ています。");
                }
                int end = position + (int)length;
                int[] current;
                if (!candidates.TryGetValue(document, out current))
                {
                    position = end;
                    continue;
                }
                records.Clear();
                long previous = -1;
                while (position < end)
                {
                    long record = previous + 1 + ReadVarint(content, ref position);
                    if (position > end || record >= recordCounts[document])
                    {
                        throw new InvalidDataException("記録の番号が文書の記録の数を超えています。");
                    }
                    records.Add((int)record);
                    previous = record;
                }
                int[] next = current == null ? records.ToArray() : Intersect(current, records);
                if (next.Length == 0)
                {
                    candidates.Remove(document);
                }
                else
                {
                    candidates[document] = next;
                }
            }
            if (position != content.Length)
            {
                throw new InvalidDataException("記録の一覧の項目の数が文書の一覧と合いません。");
            }
        }

        // 昇順の 2 つの並びの積（昇順）
        static int[] Intersect(int[] left, List<int> right)
        {
            List<int> both = new List<int>();
            int i = 0;
            int j = 0;
            while (i < left.Length && j < right.Count)
            {
                if (left[i] == right[j])
                {
                    both.Add(left[i]);
                    i++;
                    j++;
                }
                else if (left[i] < right[j])
                {
                    i++;
                }
                else
                {
                    j++;
                }
            }
            return both.ToArray();
        }

        // 塊の始まりが 0 から減らずに並び、長さ 0 の塊の数がよく出る 2-gram の数と同じか
        void CheckStarts(int g, int frequent, long blocksLength)
        {
            long[] all = ReadLongs(request.RecordListPos + 8L, g + 1);
            if (all[0] != 0 || all[g] != blocksLength)
            {
                throw new InvalidDataException("記録の一覧の塊の始まりが 0 から始まっていません。");
            }
            int empty = 0;
            for (int t = 0; t < g; t++)
            {
                if (all[t + 1] < all[t])
                {
                    throw new InvalidDataException("記録の一覧の塊の始まりが減っています。");
                }
                if (all[t + 1] == all[t])
                {
                    empty++;
                }
            }
            if (empty != frequent)
            {
                throw new InvalidDataException("長さ 0 の塊の数がよく出る 2-gram の数と違います。");
            }
        }

        // 塊を戻す（頭の 1 バイトが縮め方。00 そのまま・01 Deflate）
        static byte[] Expand(byte[] block)
        {
            if (block[0] == BlockRaw)
            {
                byte[] raw = new byte[block.Length - 1];
                Buffer.BlockCopy(block, 1, raw, 0, raw.Length);
                return raw;
            }
            if (block[0] != BlockDeflate)
            {
                throw new InvalidDataException("記録の一覧の塊の縮め方を知りません。");
            }
            int position = 1;
            long length = ReadVarint(block, ref position);
            // Deflate は 1 バイトから最大 1032 バイトまでしか戻らない。名乗る長さがそれを超えれば、確保する前に壊れていると分かる
            if (length > (long)(block.Length - position) * DeflateMaxRatio)
            {
                throw new InvalidDataException("記録の一覧の塊の中身の長さが縮めた長さと合いません。");
            }
            byte[] content = new byte[length];
            using (MemoryStream source = new MemoryStream(block, position, block.Length - position))
            using (DeflateStream deflate = new DeflateStream(source, CompressionMode.Decompress))
            {
                int done = 0;
                while (done < content.Length)
                {
                    int read = deflate.Read(content, done, content.Length - done);
                    if (read <= 0)
                    {
                        throw new InvalidDataException("記録の一覧の塊を戻した長さが合いません。");
                    }
                    done += read;
                }
                if (deflate.ReadByte() >= 0)
                {
                    throw new InvalidDataException("記録の一覧の塊を戻した長さが合いません。");
                }
            }
            return content;
        }

        // 符号無しの LEB128（5 バイトまで。値は 2 の 31 乗未満）
        static long ReadVarint(byte[] bytes, ref int position)
        {
            long value = 0;
            for (int shift = 0; shift < 35; shift += 7)
            {
                if (position >= bytes.Length)
                {
                    throw new InvalidDataException("可変長の符号が途中で終わっています。");
                }
                byte b = bytes[position++];
                value |= (long)(b & 0x7F) << shift;
                if ((b & 0x80) == 0)
                {
                    if (value > int.MaxValue)
                    {
                        throw new InvalidDataException("可変長の符号の値が大きすぎます。");
                    }
                    return value;
                }
            }
            throw new InvalidDataException("可変長の符号が長すぎます。");
        }

        // 辞書（2-gram の値の昇順）を二分探索し、番号を返す（無ければ -1）。辞書は読み込まず、位置を指して 4 バイトずつ読む
        int FindGram(uint gram)
        {
            int low = 0;
            int high = request.GramCount - 1;
            byte[] four = new byte[4];
            while (low <= high)
            {
                int middle = low + ((high - low) >> 1);
                ReadInto(request.GramsPos + 4L * middle, four, 4);
                uint found = BitConverter.ToUInt32(four, 0);
                if (found == gram)
                {
                    return middle;
                }
                if (found < gram)
                {
                    low = middle + 1;
                }
                else
                {
                    high = middle - 1;
                }
            }
            return -1;
        }

        // 区画の外を指す数・位置は、配列を確保する前に壊れた区画として扱う（壊れた値で大きな配列を作らない）
        int[] ReadInts(long position, int count)
        {
            byte[] bytes = ReadBytes(position, 4L * count);
            int[] values = new int[count];
            Buffer.BlockCopy(bytes, 0, values, 0, bytes.Length);
            return values;
        }

        long[] ReadLongs(long position, int count)
        {
            byte[] bytes = ReadBytes(position, 8L * count);
            long[] values = new long[count];
            Buffer.BlockCopy(bytes, 0, values, 0, bytes.Length);
            return values;
        }

        byte[] ReadBytes(long position, long count)
        {
            CheckInside(position, count);
            byte[] buffer = new byte[count];
            ReadInto(position, buffer, (int)count);
            return buffer;
        }

        void CheckInside(long position, long count)
        {
            if (position < 0 || count < 0 || count > int.MaxValue || count > stream.Length - position)
            {
                throw new InvalidDataException("区画のファイルの外を読もうとしました。");
            }
        }

        // 区画の position から count バイト読む（区画の外・途中で終わるときは、壊れた区画として扱う）
        void ReadInto(long position, byte[] buffer, int count)
        {
            CheckInside(position, count);
            stream.Seek(position, SeekOrigin.Begin);
            int done = 0;
            while (done < count)
            {
                int read = stream.Read(buffer, done, count - done);
                if (read <= 0)
                {
                    throw new InvalidDataException("区画のファイルが途中で終わっています。");
                }
                done += read;
            }
        }
    }

    // 記録の表（RECT）と場所の表（PLAC）を読み、候補の文書の、候補の行だけを途中から読む道しるべ（RecordRange）を作る
    // （docs/design/index-data/gram-index.md「記録の表（RECT）」「場所の表（PLAC）」「読めないときの扱い」）。
    // 文書ごとの始まりの表全部は、区画を初めて引くときだけ確かめる（CheckAll）。文書ごとの点と場所は、引くたびにその文書の分だけ確かめ、
    // 合わなければその文書は道しるべを返さない（頭から全部読む。候補が広くなるだけで、結果は変わらない）
    sealed class GramRangeReader
    {
        readonly GramQueryRequest request;
        readonly Stream stream;
        readonly long files;

        public GramRangeReader(GramQueryRequest request, Stream stream)
        {
            this.request = request;
            this.stream = stream;
            files = request.FileCount;
        }

        // 2 つの表の長さと、文書ごとの始まりの表（0 から始まり減らない）を確かめる。合わなければ InvalidDataException
        public void CheckAll()
        {
            if (request.RecordTableLength < 8 + 4 * files || request.PlaceTableLength < 4 * (files + 1))
            {
                throw new InvalidDataException("記録の表か場所の表が短すぎます。");
            }
            if (ReadInts(request.RecordTablePos, 1)[0] <= 0)
            {
                throw new InvalidDataException("記録の表の点の間隔が正の数ではありません。");
            }
            int[] points = ReadStarts(request.RecordTablePos + 4);
            if (8 + 4 * files + 4L * points[files] != request.RecordTableLength)
            {
                throw new InvalidDataException("記録の表の長さが点の数と合いません。");
            }
            int[] places = ReadStarts(request.PlaceTablePos);
            if (4 * (files + 1) + 16L * places[files] > request.PlaceTableLength)
            {
                throw new InvalidDataException("場所の表の長さが場所の数と合いません。");
            }
        }

        int[] ReadStarts(long position)
        {
            int[] starts = ReadInts(position, (int)files + 1);
            if (starts[0] != 0)
            {
                throw new InvalidDataException("表の始まりが 0 から始まっていません。");
            }
            for (int d = 0; d < files; d++)
            {
                if (starts[d + 1] < starts[d])
                {
                    throw new InvalidDataException("表の始まりが減っています。");
                }
            }
            return starts;
        }

        // 文書 document の候補の記録 records（昇順）の道しるべ。記録の数は count。表なしの文書・表が決まりに合わない文書は null
        public RecordRange Read(int document, int[] records, int count)
        {
            try
            {
                int interval = ReadInts(request.RecordTablePos, 1)[0];
                int[] points = ReadPoints(document, interval, count);
                if (points == null)
                {
                    return null;
                }
                RecordRange range = new RecordRange();
                range.Interval = interval;
                range.Points = points;
                SelectPlaces(range, ReadPlaces(document, count), records);
                return range;
            }
            catch (InvalidDataException)
            {
                return null;
            }
            catch (OverflowException)
            {
                return null;
            }
        }

        // 文書の点（数は 切り上げ(記録の数 / 間隔)。0 は表なしで null）。頭の点は 0 で、点は増え続ける
        int[] ReadPoints(int document, int interval, int count)
        {
            if (interval <= 0)
            {
                throw new InvalidDataException("記録の表の点の間隔が正の数ではありません。");
            }
            int[] starts = ReadInts(request.RecordTablePos + 4 + 4L * document, 2);
            long tableEnd = request.RecordTablePos + request.RecordTableLength;
            long pointsPos = request.RecordTablePos + 8 + 4 * files;
            if (starts[0] < 0 || starts[1] < starts[0] || pointsPos + 4L * starts[1] > tableEnd)
            {
                throw new InvalidDataException("記録の表の文書の点の始まりが合いません。");
            }
            int number = starts[1] - starts[0];
            if (number == 0)
            {
                return null;
            }
            if (number != ((long)count + interval - 1) / interval)
            {
                throw new InvalidDataException("記録の表の点の数が記録の数と合いません。");
            }
            int[] points = ReadInts(pointsPos + 4L * starts[0], number);
            for (int k = 0; k < number; k++)
            {
                if (k == 0 ? points[0] != 0 : points[k] <= points[k - 1])
                {
                    throw new InvalidDataException("記録の表の点の文字の位置が合いません。");
                }
            }
            return points;
        }

        // 文書の場所（始まりの記録・終わりの記録・文字の始まり・文字の長さを 4 つずつ）。記録の範囲が減らず記録の数の中にあり、文字が文字の並びの中にあるか確かめる
        int[] ReadPlaces(int document, int count)
        {
            int[] starts = ReadInts(request.PlaceTablePos + 4L * document, 2);
            int total = ReadInts(request.PlaceTablePos + 4 * files, 1)[0];
            long entriesPos = request.PlaceTablePos + 4 * (files + 1);
            long textLength = request.PlaceTableLength - 4 * (files + 1) - 16L * total;
            if (starts[0] < 0 || starts[1] < starts[0] || starts[1] > total || textLength < 0)
            {
                throw new InvalidDataException("場所の表の文書の場所の始まりが合いません。");
            }
            int[] places = ReadInts(entriesPos + 16L * starts[0], 4 * (starts[1] - starts[0]));
            int previous = 0;
            for (int k = 0; k < places.Length; k += 4)
            {
                if (places[k] < previous || places[k + 1] < places[k] || places[k + 1] > count ||
                    places[k + 2] < 0 || places[k + 3] < 0 || (long)places[k + 2] + places[k + 3] > textLength)
                {
                    throw new InvalidDataException("場所の表の場所の範囲が合いません。");
                }
                previous = places[k + 1];
            }
            return places;
        }

        // 候補の記録を含む場所だけを残し、どの場所にも入らない候補の記録（照合がヒットにしない行）を除く
        void SelectPlaces(RecordRange range, int[] places, int[] records)
        {
            List<int> kept = new List<int>();
            List<int> starts = new List<int>();
            List<int> ends = new List<int>();
            List<string> texts = new List<string>();
            long textsPos = request.PlaceTablePos + 4 * (files + 1) + 16L * ReadInts(request.PlaceTablePos + 4 * files, 1)[0];
            int r = 0;
            for (int k = 0; k < places.Length && r < records.Length; k += 4)
            {
                while (r < records.Length && records[r] < places[k])
                {
                    r++;
                }
                int before = kept.Count;
                while (r < records.Length && records[r] < places[k + 1])
                {
                    kept.Add(records[r]);
                    r++;
                }
                if (kept.Count > before)
                {
                    starts.Add(places[k]);
                    ends.Add(places[k + 1]);
                    texts.Add(Encoding.UTF8.GetString(ReadBytes(textsPos + places[k + 2], places[k + 3])));
                }
            }
            range.Records = kept.ToArray();
            range.PlaceStarts = starts.ToArray();
            range.PlaceEnds = ends.ToArray();
            range.PlaceTexts = texts.ToArray();
        }

        int[] ReadInts(long position, int count)
        {
            byte[] bytes = ReadBytes(position, 4L * count);
            int[] values = new int[count];
            Buffer.BlockCopy(bytes, 0, values, 0, bytes.Length);
            return values;
        }

        // 区画の position から count バイト（区画の外・途中で終わるときは InvalidDataException）
        byte[] ReadBytes(long position, long count)
        {
            if (position < 0 || count < 0 || count > int.MaxValue || count > stream.Length - position)
            {
                throw new InvalidDataException("区画のファイルの外を読もうとしました。");
            }
            byte[] buffer = new byte[count];
            stream.Seek(position, SeekOrigin.Begin);
            int done = 0;
            while (done < count)
            {
                int read = stream.Read(buffer, done, (int)count - done);
                if (read <= 0)
                {
                    throw new InvalidDataException("区画のファイルが途中で終わっています。");
                }
                done += read;
            }
            return buffer;
        }
    }
}
