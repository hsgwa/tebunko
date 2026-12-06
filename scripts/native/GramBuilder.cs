// gram 索引の 記録まで の区画を作る（T3 索引の作成。docs/design/index-data/gram-index.md「区画の形」「記録まで の区画の部分」）。
//
// 2 つの口に分ける。どちらも「頼みの入れ物」を 1 つ受け取り、「答えの入れ物」を 1 つ返す（docs/design/structure/native.md「インターフェース」）。
//   Scan  … 本文インデックスのファイルの並びを読み、ファイルごとの 2-gram（文書の一覧に載せるもの。PowerShell の getFileGramValues と同じ値）と、
//            2-gram ごとの記録（行）の番号の並びを作る。記録の番号の並びは、呼ぶ側が開いて渡した一時ファイル（Run）に書く
//            （区画 1 つ分の記録の一覧を全部メモリに持たないため。作るときのメモリのピークを抑える）。
//   Write … Scan の答えを区画 1 つ分まとめて、呼ぶ側が開いて渡した区画の一時ファイル（Output）に、文書の表・辞書・文書の一覧・記録の一覧を書く。
//            見出しと末尾の印は、形の正本（scripts\tebunko\index\gram_index.ps1）を持つ PowerShell が書く。
// 文書の表（記録の数を除く）・辞書・文書の一覧は、同じファイルから PowerShell（gram_index_store.ps1 の writeGramSegment）が作るものと
// バイト単位で同じにする（並べ方も同じ Array.Sort を使う）。同じことは tests\tebunko\index\gram_native.Tests.ps1 の表のテストで守る。
// よく出る 2-gram の千分率・メタ情報の行の印・読むファイルの大きさの上限は、PowerShell の判断層の値を頼みで受け取る（写しを持たない）。
// ファイルは読むだけ。書くのは、呼ぶ側が開いて渡したストリーム（一時ファイル）だけ。静的な変数に書かない。スレッドを作らない。
using System;
using System.Collections.Generic;
using System.IO;
using System.IO.Compression;
using System.Text;

namespace Tebunko.Native
{
    // 2-gram を数える頼み（本文インデックスのファイルの並び 1 つ分）
    public sealed class GramScanRequest
    {
        // 口の版（NativeInfo.Contract と同じ値）
        public int Contract;
        // 本文インデックスのファイル（長いパスの形のまま渡す）と、数えたときの更新日時（UTC の Ticks）・大きさ。同じ並び
        public string[] Paths;
        public long[] Ticks;
        public long[] Sizes;
        // 読むファイルの大きさの上限（contentIndexSearchMaxBytes。超えるファイルは数えない）
        public long MaxBytes;
        // メタ情報の行の頭の印（contentIndexMark。1 文字）
        public string Mark;
        // 記録の番号の並びを書く一時ファイル（呼ぶ側が開いて渡し、閉じるのも呼ぶ側。今の位置から足していく）
        public Stream Run;
    }

    // 2-gram を数えた答え（どれも頼みの Paths と同じ並び）
    public sealed class GramScanResult
    {
        // 数えたか（読めない・大きすぎる・読む前と後で更新日時か大きさが違うときは false。区画に載せず、必ず照合する）
        public bool[] Done;
        // 文書の一覧に載せる 2-gram（重なり無し・昇順。PowerShell の getFileGramValues と同じ値）
        public uint[][] Grams;
        // Grams と同じ並びの、その 2-gram を含む記録の数（行の境目をまたぐ所だけに出る 2-gram は 0）
        public int[][] Counts;
        // 記録の数（LF で分けた行の数）
        public int[] Records;
        // Run の中の、そのファイルの記録の番号の並びの場所と長さ（バイト）
        public long[] RunOffsets;
        public long[] RunLengths;
    }

    // 区画を書く頼み（区画 1 つ分。ファイルの並びは相対パスの大文字と小文字を区別しない昇順）
    public sealed class GramWriteRequest
    {
        // 口の版（NativeInfo.Contract と同じ値）
        public int Contract;
        // 区画の一時ファイル（呼ぶ側が開いて渡し、閉じるのも呼ぶ側）。今の位置（見出しの長さの後ろ）から書く
        public Stream Output;
        // 文書の表: 更新日時・大きさ・相対パス（UTF-8。改行区切り。PowerShell が作って渡す）
        public long[] Ticks;
        public long[] Sizes;
        public byte[] Names;
        // Scan の答えのうち、区画に載せるファイルの分（同じ並び）
        public uint[][] Grams;
        public int[][] Counts;
        public int[] Records;
        // 記録の番号の並びがある一時ファイルと、その中の場所・長さ（ファイルごと）
        public string[] RunPaths;
        public long[] RunOffsets;
        public long[] RunLengths;
        // よく出る 2-gram の千分率（gramFrequentPermille）
        public int Permille;
    }

    // 区画を書いた答え（部分の長さは、PowerShell が見出しを作るときに、自分の計算と合うかを確かめる）
    public sealed class GramWriteResult
    {
        public int GramCount;
        public long PostingCount;
        public long DocumentsLength;
        public long DictionaryLength;
        public long DocumentListLength;
        public long RecordListLength;
        // よく出る 2-gram の数（記録の一覧を持たない 2-gram）
        public int Frequent;
    }

    public static class GramBuilder
    {
        public static GramScanResult Scan(GramScanRequest request)
        {
            CheckContract(request == null ? 0 : request.Contract, request);
            if (request.Paths == null || request.Ticks == null || request.Sizes == null || request.Run == null ||
                request.Ticks.Length != request.Paths.Length || request.Sizes.Length != request.Paths.Length ||
                request.Mark == null || request.Mark.Length != 1)
            {
                throw new ArgumentException("頼みの項目が足りないか、並びの長さが合いません。", "request");
            }
            return new GramScanWork(request).Run();
        }

        public static GramWriteResult Write(GramWriteRequest request)
        {
            CheckContract(request == null ? 0 : request.Contract, request);
            return new GramWriteWork(request).Run();
        }

        static void CheckContract(int contract, object request)
        {
            if (request == null)
            {
                throw new ArgumentNullException("request");
            }
            if (contract != NativeInfo.Contract)
            {
                throw new ArgumentException("口の版が違います（頼み " + contract + "・DLL " + NativeInfo.Contract + "）。", "request");
            }
        }
    }

    // 伸びるバイトの並び（可変長の符号を書くため）
    sealed class GramBytes
    {
        public byte[] Data;
        public int Length;

        // capacity: 初めに取るバイトの数（足りなくなったら倍に伸ばす）
        public GramBytes(int capacity)
        {
            Data = new byte[capacity];
        }

        public void Clear()
        {
            Length = 0;
        }

        public void Add(byte value)
        {
            if (Length == Data.Length)
            {
                Grow(Length + 1);
            }
            Data[Length++] = value;
        }

        public void AddRange(byte[] source, int offset, int count)
        {
            if (Length + count > Data.Length)
            {
                Grow(Length + count);
            }
            Buffer.BlockCopy(source, offset, Data, Length, count);
            Length += count;
        }

        // 符号無しの LEB128（下位の 7 ビットずつ。続きがあれば最上位のビットを 1 にする。いちばん短い形）
        public void AddVarint(long value)
        {
            ulong rest = (ulong)value;
            while (rest >= 0x80)
            {
                Add((byte)(rest | 0x80));
                rest >>= 7;
            }
            Add((byte)rest);
        }

        void Grow(int need)
        {
            int size = Data.Length * 2;
            while (size < need)
            {
                size *= 2;
            }
            byte[] next = new byte[size];
            Buffer.BlockCopy(Data, 0, next, 0, Length);
            Data = next;
        }

        public static int VarintLength(long value)
        {
            int length = 1;
            ulong rest = (ulong)value;
            while (rest >= 0x80)
            {
                rest >>= 7;
                length++;
            }
            return length;
        }
    }

    // ファイル 1 つの、2-gram ごとの記録の番号の並びを作る入れ物（同じ頼みの中で使い回す）
    sealed class GramRecordTable
    {
        // 2-gram ごとの記録の番号の並びの、初めの大きさと、次のファイルで使い回してよい大きさの上限（バイト）
        const int SlotInitialBytes = 8;
        const int SlotReuseMaxBytes = 4096;

        readonly Dictionary<uint, int> slots = new Dictionary<uint, int>();
        uint[] grams = new uint[1024];
        int[] last = new int[1024];
        int[] counts = new int[1024];
        GramBytes[] lists = new GramBytes[1024];
        int used;

        public int Used
        {
            get { return used; }
        }

        public void Clear()
        {
            slots.Clear();
            used = 0;
        }

        // 記録 record に 2-gram gram が出た（記録は昇順に来る。同じ記録に何回出ても 1 つ）
        public void Add(uint gram, int record)
        {
            int slot;
            if (!slots.TryGetValue(gram, out slot))
            {
                slot = NewSlot(gram);
                slots.Add(gram, slot);
            }
            int previous = last[slot];
            if (previous == record)
            {
                return;
            }
            // 前との差 − 1（1 つ目は前を -1 とみなすので番号そのもの）
            lists[slot].AddVarint((long)record - previous - 1);
            last[slot] = record;
            counts[slot]++;
        }

        int NewSlot(uint gram)
        {
            if (used == grams.Length)
            {
                int size = used * 2;
                Array.Resize(ref grams, size);
                Array.Resize(ref last, size);
                Array.Resize(ref counts, size);
                Array.Resize(ref lists, size);
            }
            int slot = used++;
            grams[slot] = gram;
            last[slot] = -1;
            counts[slot] = 0;
            // 2-gram ごとの並びは小さく始める（異なる 2-gram が多いファイルでメモリを食わない）。前のファイルで大きく伸びた入れ物は使い回さない
            if (lists[slot] == null || lists[slot].Data.Length > SlotReuseMaxBytes)
            {
                lists[slot] = new GramBytes(SlotInitialBytes);
            }
            lists[slot].Clear();
            return slot;
        }

        public bool TryGet(uint gram, out int slot)
        {
            return slots.TryGetValue(gram, out slot);
        }

        public uint GramAt(int slot)
        {
            return grams[slot];
        }

        public int CountAt(int slot)
        {
            return counts[slot];
        }

        public GramBytes ListAt(int slot)
        {
            return lists[slot];
        }
    }

    sealed class GramScanWork
    {
        readonly GramScanRequest request;
        readonly GramRecordTable table = new GramRecordTable();
        readonly HashSet<uint> crossing = new HashSet<uint>();
        readonly GramBytes run = new GramBytes(1 << 16);

        public GramScanWork(GramScanRequest request)
        {
            this.request = request;
        }

        public GramScanResult Run()
        {
            int n = request.Paths.Length;
            GramScanResult result = new GramScanResult
            {
                Done = new bool[n],
                Grams = new uint[n][],
                Counts = new int[n][],
                Records = new int[n],
                RunOffsets = new long[n],
                RunLengths = new long[n]
            };
            for (int i = 0; i < n; i++)
            {
                string lower = ReadLower(request.Paths[i], request.Ticks[i], request.Sizes[i]);
                if (lower == null)
                {
                    continue;
                }
                result.Records[i] = CountGrams(lower, request.Mark[0]);
                uint[] grams;
                int[] counts;
                MakeDocumentGrams(out grams, out counts);
                result.Grams[i] = grams;
                result.Counts[i] = counts;
                result.RunOffsets[i] = request.Run.Position;
                result.RunLengths[i] = WriteRun(grams, counts);
                result.Done[i] = true;
            }
            return result;
        }

        // ファイルを読み、小文字にした中身を返す。PowerShell の getFileGramValues と同じく、大きすぎる・読めない・読む前と後で
        // 更新日時か大きさが数えたときと違うときは null（区画に載せず、必ず照合する）
        static string ReadLower(string path, long ticks, long size, long maxBytes)
        {
            if (size > maxBytes)
            {
                return null;
            }
            try
            {
                if (!SameFile(path, ticks, size))
                {
                    return null;
                }
                string text;
                // readContentIndexText と同じ読み方（共有モード ReadWrite|Delete・UTF-16LE・BOM で文字コードを決める）
                using (FileStream stream = new FileStream(path, FileMode.Open, FileAccess.Read, FileShare.ReadWrite | FileShare.Delete))
                using (StreamReader reader = new StreamReader(stream, Encoding.Unicode, true))
                {
                    text = reader.ReadToEnd();
                }
                if (!SameFile(path, ticks, size))
                {
                    return null;
                }
                // 文字のそろえ方 lower-invariant-v1 の N2（全体に ToLowerInvariant。長さは変わらない）。メタ情報の行を除く前に小文字にしても、
                // 除いた後のつなぎ目は必ず LF の直後か頭なので、サロゲートペアの組み方が変わらず、同じ結果になる
                return text.ToLowerInvariant();
            }
            catch (IOException)
            {
                return null;
            }
            catch (UnauthorizedAccessException)
            {
                return null;
            }
            catch (ArgumentException)
            {
                return null;
            }
            catch (NotSupportedException)
            {
                return null;
            }
        }

        string ReadLower(string path, long ticks, long size)
        {
            return ReadLower(path, ticks, size, request.MaxBytes);
        }

        static bool SameFile(string path, long ticks, long size)
        {
            FileInfo info = new FileInfo(path);
            return info.Length == size && info.LastWriteTimeUtc.Ticks == ticks;
        }

        // 記録（LF で分けた行）ごとに 2-gram を数え、記録の数を返す。
        //   記録の 2-gram: メタ情報の行（頭が mark）でない行の、行の中で隣り合う 2 文字（table）
        //   文書の 2-gram: メタ情報の行を除いた中身（getContentIndexBodyText）の隣り合う 2 文字の全部。行の中の組は table と同じなので、
        //                  ここでは LF をまたぐ組（行の終わりと LF・LF と次の行の頭）だけを crossing に足す
        int CountGrams(string lower, char mark)
        {
            table.Clear();
            crossing.Clear();
            int length = lower.Length;
            int record = 0;
            int position = 0;
            // メタ情報の行を除いた中身で、1 つ前の文字（LF をまたぐ組を作るため。まだ無ければ -1）
            int previous = -1;
            while (position < length)
            {
                int lf = lower.IndexOf('\n', position);
                int end = lf < 0 ? length : lf;
                if (lower[position] != mark)
                {
                    if (previous >= 0 && end > position)
                    {
                        crossing.Add((uint)previous | ((uint)lower[position] << 16));
                    }
                    for (int p = position; p + 1 < end; p++)
                    {
                        table.Add((uint)lower[p] | ((uint)lower[p + 1] << 16), record);
                    }
                    if (end > position)
                    {
                        previous = lower[end - 1];
                    }
                    if (lf >= 0)
                    {
                        if (previous >= 0)
                        {
                            crossing.Add((uint)previous | ((uint)'\n' << 16));
                        }
                        previous = '\n';
                    }
                }
                record++;
                if (lf < 0)
                {
                    break;
                }
                position = lf + 1;
            }
            return record;
        }

        // 文書の 2-gram（重なり無し・昇順）と、同じ並びの記録の数を作る
        void MakeDocumentGrams(out uint[] grams, out int[] counts)
        {
            int used = table.Used;
            uint[] all = new uint[used + crossing.Count];
            for (int s = 0; s < used; s++)
            {
                all[s] = table.GramAt(s);
            }
            // LF をまたぐ組は、行の中の組（LF を含まない）と重ならない
            crossing.CopyTo(all, used);
            Array.Sort(all);
            grams = all;
            counts = new int[all.Length];
            for (int j = 0; j < all.Length; j++)
            {
                int slot;
                if (table.TryGet(all[j], out slot))
                {
                    counts[j] = table.CountAt(slot);
                }
            }
        }

        // 記録を持つ 2-gram の、記録の番号の並びを、2-gram の昇順に「可変長の符号でバイトの数 L・L バイトの並び」で Run に書く。書いた長さを返す
        long WriteRun(uint[] grams, int[] counts)
        {
            long written = 0;
            run.Clear();
            for (int j = 0; j < grams.Length; j++)
            {
                if (counts[j] == 0)
                {
                    continue;
                }
                int slot;
                table.TryGet(grams[j], out slot);
                GramBytes list = table.ListAt(slot);
                run.AddVarint(list.Length);
                run.AddRange(list.Data, 0, list.Length);
                if (run.Length >= 1 << 20)
                {
                    request.Run.Write(run.Data, 0, run.Length);
                    written += run.Length;
                    run.Clear();
                }
            }
            request.Run.Write(run.Data, 0, run.Length);
            written += run.Length;
            run.Clear();
            return written;
        }
    }

    // 1 つのファイルの記録の番号の並び（Run の中の場所と長さ）を、頭から順に読む
    sealed class GramRunReader
    {
        readonly Stream stream;
        readonly byte[] buffer;
        long next;
        long left;
        int position;
        int filled;

        public GramRunReader(Stream stream, long offset, long length, int bufferBytes)
        {
            this.stream = stream;
            next = offset;
            left = length;
            buffer = new byte[(int)Math.Max(16, Math.Min(bufferBytes, Math.Max(length, 1)))];
        }

        public byte ReadByte()
        {
            if (position == filled)
            {
                Fill();
            }
            return buffer[position++];
        }

        public long ReadVarint()
        {
            long value = 0;
            int shift = 0;
            while (true)
            {
                byte b = ReadByte();
                value |= (long)(b & 0x7F) << shift;
                if ((b & 0x80) == 0)
                {
                    return value;
                }
                shift += 7;
                if (shift > 35)
                {
                    throw new InvalidDataException("記録の番号の並びの可変長の符号が長すぎます。");
                }
            }
        }

        // count バイトを target の後ろに写す（target が null なら読み飛ばす）
        public void Copy(long count, GramBytes target)
        {
            while (count > 0)
            {
                if (position == filled)
                {
                    Fill();
                }
                int take = (int)Math.Min(count, filled - position);
                if (target != null)
                {
                    target.AddRange(buffer, position, take);
                }
                position += take;
                count -= take;
            }
        }

        void Fill()
        {
            if (left <= 0)
            {
                throw new InvalidDataException("記録の番号の並びが途中で終わっています。");
            }
            int want = (int)Math.Min(buffer.Length, left);
            stream.Seek(next, SeekOrigin.Begin);
            int done = 0;
            while (done < want)
            {
                int read = stream.Read(buffer, done, want - done);
                if (read <= 0)
                {
                    throw new InvalidDataException("記録の番号の並びのファイルが途中で終わっています。");
                }
                done += read;
            }
            next += want;
            left -= want;
            position = 0;
            filled = want;
        }
    }

    sealed class GramWriteWork
    {
        // 記録の番号の並びを読むときの、ファイルごとの先読みの合計（作るときのメモリを抑える）と、1 つの上限
        const int RunBufferTotal = 32 << 20;
        const int RunBufferMax = 256 << 10;
        // 記録の一覧の塊を Deflate で縮めてみる、中身の長さの下限（gram-index.md「記録の一覧（RECL）」）
        const int DeflateMinBytes = 64;
        const byte BlockRaw = 0;
        const byte BlockDeflate = 1;

        readonly GramWriteRequest request;
        readonly byte[] chunk = new byte[1 << 20];

        public GramWriteWork(GramWriteRequest request)
        {
            this.request = request;
        }

        public GramWriteResult Run()
        {
            int n = CheckRequest();
            Stream output = request.Output;
            GramWriteResult result = new GramWriteResult();

            // 辞書と文書の一覧（PowerShell の newGramPostings と同じ。並べ方も同じ Array.Sort で、同じ 2-gram の中の文書の順も同じになる）
            long total = 0;
            for (int i = 0; i < n; i++)
            {
                total += request.Grams[i].Length;
            }
            if (total > int.MaxValue)
            {
                throw new ArgumentException("区画 1 つの組の数が多すぎます。", "request");
            }
            uint[] keys = new uint[total];
            int[] owners = new int[total];
            int at = 0;
            for (int i = 0; i < n; i++)
            {
                uint[] grams = request.Grams[i];
                Array.Copy(grams, 0, keys, at, grams.Length);
                for (int j = 0; j < grams.Length; j++)
                {
                    owners[at + j] = i;
                }
                at += grams.Length;
            }
            Array.Sort(keys, owners);
            int gramCount = 0;
            for (int k = 0; k < keys.Length; k++)
            {
                if (k == 0 || keys[k] != keys[k - 1])
                {
                    gramCount++;
                }
            }
            uint[] dictionary = new uint[gramCount];
            int[] offsets = new int[gramCount + 1];
            int group = -1;
            for (int k = 0; k < keys.Length; k++)
            {
                if (k == 0 || keys[k] != keys[k - 1])
                {
                    group++;
                    dictionary[group] = keys[k];
                    offsets[group] = k;
                }
            }
            offsets[gramCount] = (int)total;
            keys = null;

            // 文書の表・辞書・文書の一覧
            long start = output.Position;
            WriteLongs(output, request.Ticks);
            WriteLongs(output, request.Sizes);
            WriteInts(output, request.Records, request.Records.Length);
            output.Write(request.Names, 0, request.Names.Length);
            result.DocumentsLength = output.Position - start;
            start = output.Position;
            WriteUInts(output, dictionary);
            WriteInts(output, offsets, offsets.Length);
            result.DictionaryLength = output.Position - start;
            start = output.Position;
            WriteInts(output, owners, owners.Length);
            result.DocumentListLength = output.Position - start;

            bool[] frequent = PickFrequent(dictionary, out result.Frequent);
            start = output.Position;
            WriteRecordList(output, dictionary, offsets, owners, frequent, result.Frequent);
            result.RecordListLength = output.Position - start;
            result.GramCount = gramCount;
            result.PostingCount = total;
            return result;
        }

        int CheckRequest()
        {
            GramWriteRequest r = request;
            if (r.Output == null || r.Grams == null || r.Ticks == null || r.Sizes == null || r.Names == null || r.Counts == null ||
                r.Records == null || r.RunPaths == null || r.RunOffsets == null || r.RunLengths == null)
            {
                throw new ArgumentException("頼みの項目が足りません。", "request");
            }
            int n = r.Grams.Length;
            if (r.Ticks.Length != n || r.Sizes.Length != n || r.Counts.Length != n || r.Records.Length != n ||
                r.RunPaths.Length != n || r.RunOffsets.Length != n || r.RunLengths.Length != n || r.Permille < 0 || r.Permille > 1000)
            {
                throw new ArgumentException("頼みの並びの長さか千分率が合いません。", "request");
            }
            for (int i = 0; i < n; i++)
            {
                if (r.Grams[i] == null || r.Counts[i] == null || r.Counts[i].Length != r.Grams[i].Length || r.Records[i] < 0)
                {
                    throw new ArgumentException("ファイル " + i + " の 2-gram と記録の数が合いません。", "request");
                }
            }
            return n;
        }

        // よく出る 2-gram を決める（gram-index.md「よく出る 2-gram」）。c(g) = 全部の文書で g を含む記録の数の合計。
        // K = 切り上げ(G × 千分率 / 1000) 個を、c(g) の大きい順・同じなら値の小さい順に取る（K 個ちょうど）
        bool[] PickFrequent(uint[] dictionary, out int k)
        {
            int g = dictionary.Length;
            long[] counts = new long[g];
            for (int i = 0; i < request.Grams.Length; i++)
            {
                uint[] grams = request.Grams[i];
                int[] c = request.Counts[i];
                int low = 0;
                for (int j = 0; j < grams.Length; j++)
                {
                    int found = Array.BinarySearch(dictionary, low, g - low, grams[j]);
                    if (found < 0)
                    {
                        throw new InvalidOperationException("文書の 2-gram が辞書にありません。");
                    }
                    counts[found] += c[j];
                    low = found + 1;
                }
            }
            k = g == 0 ? 0 : (int)(((long)g * request.Permille + 999) / 1000);
            // 鍵 = (uint の最大 − 数) を上位、値を下位に入れた 64 ビット。昇順に並べると、数の大きい順・同じなら値の小さい順になる（値は重ならない）
            ulong[] order = new ulong[g];
            int[] index = new int[g];
            for (int t = 0; t < g; t++)
            {
                ulong count = (ulong)Math.Min(counts[t], (long)uint.MaxValue);
                order[t] = ((uint.MaxValue - count) << 32) | dictionary[t];
                index[t] = t;
            }
            Array.Sort(order, index);
            bool[] frequent = new bool[g];
            for (int t = 0; t < k; t++)
            {
                frequent[index[t]] = true;
            }
            return frequent;
        }

        // 記録の一覧（RECL）: 千分率・K・塊の始まり（int64 × (G + 1)）・塊の並び。塊の始まりは、塊を書き終えてから書き直す
        void WriteRecordList(Stream output, uint[] dictionary, int[] offsets, int[] owners, bool[] frequent, int k)
        {
            int g = dictionary.Length;
            int n = request.Grams.Length;
            WriteInts(output, new int[] { request.Permille, k }, 2);
            long startsAt = output.Position;
            long[] starts = new long[g + 1];
            WriteLongs(output, starts);

            Dictionary<string, Stream> runs = new Dictionary<string, Stream>(StringComparer.OrdinalIgnoreCase);
            try
            {
                GramRunReader[] readers = new GramRunReader[n];
                int bufferBytes = (int)Math.Max(4096, Math.Min(RunBufferMax, RunBufferTotal / Math.Max(1, n)));
                for (int i = 0; i < n; i++)
                {
                    Stream stream;
                    string path = request.RunPaths[i];
                    if (!runs.TryGetValue(path, out stream))
                    {
                        stream = new FileStream(path, FileMode.Open, FileAccess.Read, FileShare.ReadWrite | FileShare.Delete, 4096);
                        runs.Add(path, stream);
                    }
                    readers[i] = new GramRunReader(stream, request.RunOffsets[i], request.RunLengths[i], bufferBytes);
                }
                int[] cursor = new int[n];
                GramBytes raw = new GramBytes(4096);
                MemoryStream packed = new MemoryStream();
                long written = 0;
                for (int t = 0; t < g; t++)
                {
                    raw.Clear();
                    for (int p = offsets[t]; p < offsets[t + 1]; p++)
                    {
                        int doc = owners[p];
                        int j = cursor[doc]++;
                        if (request.Grams[doc][j] != dictionary[t])
                        {
                            throw new InvalidOperationException("記録の番号の並びの順が辞書と合いません。");
                        }
                        if (request.Counts[doc][j] == 0)
                        {
                            raw.Add(0);
                            continue;
                        }
                        long length = readers[doc].ReadVarint();
                        if (frequent[t])
                        {
                            readers[doc].Copy(length, null);
                            continue;
                        }
                        raw.AddVarint(length);
                        readers[doc].Copy(length, raw);
                    }
                    if (!frequent[t])
                    {
                        written += WriteBlock(output, raw, packed);
                    }
                    starts[t + 1] = written;
                }
            }
            finally
            {
                foreach (Stream stream in runs.Values)
                {
                    stream.Dispose();
                }
            }
            long end = output.Position;
            output.Seek(startsAt, SeekOrigin.Begin);
            WriteLongs(output, starts);
            output.Seek(end, SeekOrigin.Begin);
        }

        // 塊を 1 つ書き、書いた長さを返す。頭の 1 バイトが縮め方（00 そのまま・01 Deflate）。中身が 64 バイト以上で、
        // Deflate にした方が（中身の長さの符号を含めて）短いときだけ 01 にする
        long WriteBlock(Stream output, GramBytes raw, MemoryStream packed)
        {
            if (raw.Length >= DeflateMinBytes)
            {
                packed.SetLength(0);
                using (DeflateStream deflate = new DeflateStream(packed, CompressionLevel.Optimal, true))
                {
                    deflate.Write(raw.Data, 0, raw.Length);
                }
                int head = GramBytes.VarintLength(raw.Length);
                if (head + packed.Length < raw.Length)
                {
                    GramBytes prefix = new GramBytes(16);
                    prefix.Add(BlockDeflate);
                    prefix.AddVarint(raw.Length);
                    output.Write(prefix.Data, 0, prefix.Length);
                    output.Write(packed.GetBuffer(), 0, (int)packed.Length);
                    return prefix.Length + packed.Length;
                }
            }
            output.WriteByte(BlockRaw);
            output.Write(raw.Data, 0, raw.Length);
            return 1 + raw.Length;
        }

        void WriteLongs(Stream output, long[] values)
        {
            WriteArray(output, values, values.Length, 8);
        }

        void WriteInts(Stream output, int[] values, int count)
        {
            WriteArray(output, values, count, 4);
        }

        void WriteUInts(Stream output, uint[] values)
        {
            WriteArray(output, values, values.Length, 4);
        }

        // 数の配列をリトルエンディアンのまま（Buffer.BlockCopy）1 MB ずつ書く
        void WriteArray(Stream output, Array values, int count, int elementBytes)
        {
            long bytes = (long)count * elementBytes;
            long done = 0;
            while (done < bytes)
            {
                int take = (int)Math.Min(chunk.Length, bytes - done);
                Buffer.BlockCopy(values, (int)done, chunk, 0, take);
                output.Write(chunk, 0, take);
                done += take;
            }
        }
    }
}
