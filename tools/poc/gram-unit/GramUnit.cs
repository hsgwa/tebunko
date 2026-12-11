// 試作（PoC）: 2-gram 索引の単位（文書まで・行まで・文字の位置まで）と、大きさを減らす手を比べるための索引の作成と検索。
// 製品のコードではない（製品に写すときは作り直す）。C# 5 の範囲で書く（Windows PowerShell 5.1 の Add-Type でコンパイルする）。
//
// 形（1 つのファイル。リトルエンディアン）:
//   ヘッダー（128 バイト）・文書の表・粗い辞書（128 個ごとの 2-gram）・辞書（16 バイト × (2-gram の数 + 1)）・
//   文書の一覧（int32 の固定幅）・記録の一覧（行の番号か文字の位置。差分と可変長の符号）・記録の表（K 行ごとの点）・場所の表（メタ情報の行）
// 辞書の 1 件: 2-gram の値 u32・文書の一覧の始まり u32（int32 の単位）・記録の一覧の始まり u64（下位 56 ビット。上位 8 ビットは印）
//   印 1 = 記録の一覧を持たない（文書まで）・印 2 = Deflate で縮めた
// 記録の一覧（2-gram ごと）: 文書の一覧の順に、可変長の符号の「バイト数」と、その文書の番号の並び。
//   番号の並び: 範囲なし = 前との差 - 1 を可変長の符号で。範囲あり = (差 - 1) * 2 + (続きがあるか)、続きがあれば (続きの数 - 2)
//   Deflate の印があれば、2-gram 1 つ分の並び全体を縮め、先頭に元の長さ（可変長の符号）を置く
using System;
using System.Collections.Generic;
using System.Diagnostics;
using System.IO;
using System.IO.Compression;
using System.Text;
using System.Text.RegularExpressions;
using System.Threading;

namespace TebunkoPoc
{
    public sealed class ByteBuf
    {
        public byte[] Data = new byte[256];
        public int Length;

        public void Clear() { Length = 0; }

        void Grow(int need)
        {
            if (Length + need <= Data.Length) return;
            int size = Data.Length * 2;
            while (size < Length + need) size *= 2;
            Array.Resize(ref Data, size);
        }

        public void Add(byte b) { Grow(1); Data[Length++] = b; }

        public void AddVar(ulong v)
        {
            Grow(10);
            while (v >= 0x80) { Data[Length++] = (byte)(v | 0x80); v >>= 7; }
            Data[Length++] = (byte)v;
        }

        public void AddBytes(byte[] b, int offset, int count)
        {
            Grow(count);
            Buffer.BlockCopy(b, offset, Data, Length, count);
            Length += count;
        }

        public void AddU32(uint v) { Grow(4); Data[Length++] = (byte)v; Data[Length++] = (byte)(v >> 8); Data[Length++] = (byte)(v >> 16); Data[Length++] = (byte)(v >> 24); }
    }

    public static class Var
    {
        public static ulong Read(byte[] b, ref int pos)
        {
            ulong v = 0; int shift = 0;
            while (true)
            {
                byte x = b[pos++];
                v |= (ulong)(x & 0x7F) << shift;
                if (x < 0x80) return v;
                shift += 7;
            }
        }

        public static ulong Read(Stream s)
        {
            ulong v = 0; int shift = 0;
            while (true)
            {
                int x = s.ReadByte();
                if (x < 0) throw new EndOfStreamException();
                v |= (ulong)(x & 0x7F) << shift;
                if (x < 0x80) return v;
                shift += 7;
            }
        }
    }

    // 文書の中身を 1 回読んで分けたもの
    public sealed class ParsedDoc
    {
        public string Text;          // BOM の後の全体（そろえる前）
        public string Lower;         // ToLowerInvariant（長さは同じ）
        public List<int> LineStarts = new List<int>();   // 記録（メタ情報でない行）の始まりの文字の位置
        public List<int> LineEnds = new List<int>();     // 記録の終わり（CR・LF を含まない）
        public List<int> LinePlace = new List<int>();    // 記録の場所の番号
        public List<int> LineNo = new List<int>();       // 場所の中での行番号（1 から）
        public List<string> Places = new List<string>(); // 場所ごとのメタ情報の行（RS を除き LF でつなぐ）

        public static ParsedDoc Parse(string path)
        {
            byte[] bytes = File.ReadAllBytes(path);
            if (bytes.Length < 2 || bytes[0] != 0xFF || bytes[1] != 0xFE) throw new InvalidDataException("BOM が無い: " + path);
            ParsedDoc d = new ParsedDoc();
            d.Text = Encoding.Unicode.GetString(bytes, 2, bytes.Length - 2);
            d.Lower = d.Text.ToLowerInvariant();
            string t = d.Text;
            int n = t.Length;
            int pos = 0;
            int place = -1;
            int lineNo = 0;
            bool lastMeta = false;
            StringBuilder meta = null;
            while (pos < n)
            {
                int lf = t.IndexOf('\n', pos);
                int next = lf < 0 ? n : lf + 1;
                int end = lf < 0 ? n : lf;
                if (end > pos && t[end - 1] == '\r') end--;
                if (t[pos] == '\u001E')
                {
                    if (!lastMeta)
                    {
                        if (meta != null) d.Places.Add(meta.ToString());
                        meta = new StringBuilder();
                        place++;
                        lineNo = 0;
                    }
                    if (meta.Length > 0) meta.Append('\n');
                    meta.Append(t, pos + 1, end - pos - 1);
                    lastMeta = true;
                }
                else
                {
                    if (place < 0) { place = 0; meta = new StringBuilder(); }
                    lineNo++;
                    d.LineStarts.Add(pos);
                    d.LineEnds.Add(end);
                    d.LinePlace.Add(place);
                    d.LineNo.Add(lineNo);
                    lastMeta = false;
                }
                pos = next;
            }
            if (meta != null) d.Places.Add(meta.ToString());
            return d;
        }
    }

    // 作成の結果（PowerShell が JSON にする）
    public sealed class BuildStats
    {
        public int Docs;
        public long BodyBytes;
        public long Records;
        public long Chars;
        public long Grams;
        public long DocPairs;
        public long Postings;
        public double ScanSeconds;
        public double MergeSeconds;
        public double TableSeconds;
        public long RunBytes;
        public List<FormStats> Forms = new List<FormStats>();
    }

    public sealed class FormStats
    {
        public string Name;
        public string Path;
        public double EncodeSeconds;
        public double WriteSeconds;
        public long TotalBytes;
        public long HeaderBytes;
        public long DocTableBytes;
        public long SparseBytes;
        public long DictBytes;
        public long DocListBytes;
        public long RecListBytes;
        public long RecordTableBytes;
        public long PlaceTableBytes;
        public long DocOnlyGrams;
        public long DeflatedGrams;
    }

    // 作る形の指定
    public sealed class FormSpec
    {
        public string Name;
        public bool DocOnly;          // 文書まで（記録の一覧・記録の表・場所の表を持たない）
        public double FrequentPercent; // よく出る 2-gram の上位何 % を文書までにするか（0 はしない）
        public bool Ranges;
        public bool Deflate;
        public long FrequentThreshold; // 作成の中で決める（記録の数がこれ以上なら文書まで）

        public FormSpec(string name, bool docOnly, double frequentPercent, bool ranges, bool deflate)
        {
            Name = name; DocOnly = docOnly; FrequentPercent = frequentPercent; Ranges = ranges; Deflate = deflate;
        }
    }

    sealed class FormWriter
    {
        public FormSpec Spec;
        public FormStats Stats = new FormStats();
        public string Path;
        public FileStream Dict, DocList, RecList;
        public BufferedStream DictB, DocListB, RecListB;
        public long DocListCount;  // int32 の単位
        public long RecPos;
        public ByteBuf Raw = new ByteBuf();
        public ByteBuf One = new ByteBuf();
        public List<uint> Sparse = new List<uint>();
        public long Entries;
        public Stopwatch Watch = new Stopwatch();
        public byte[] Tmp8 = new byte[16];
    }

    public static class Builder
    {
        public const int Magic = 0x31555047; // "GPU1"
        public const int Checkpoint = 32;     // 記録の表の点の間隔（記録の数）
        public const int SparseStep = 128;

        // docs: 本文インデックスのファイルの絶対パス（検索の順）。relPaths: 文書の表に書く名前
        // positions: false = 記録（行）の番号・true = 文字の位置
        public static BuildStats Build(string[] docs, string[] relPaths, bool positions, FormSpec[] forms, string tempDir, int threads)
        {
            BuildStats stats = new BuildStats();
            stats.Docs = docs.Length;
            Directory.CreateDirectory(tempDir);
            int n = docs.Length;
            long[] runOffset = new long[n];
            int[] runLength = new int[n];
            int[] runFile = new int[n];
            long[] ticks = new long[n];
            long[] sizes = new long[n];
            int[] recordCounts = new int[n];
            byte[][] recordTables = new byte[n][];
            byte[][] placeTables = new byte[n][];
            Dictionary<uint, long>[] counts = new Dictionary<uint, long>[threads];
            string[] runPaths = new string[threads];
            long[] statRecords = new long[threads];
            long[] statChars = new long[threads];
            long[] statPostings = new long[threads];
            long[] statBody = new long[threads];
            int nextDoc = -1;
            Exception failure = null;

            Stopwatch watch = Stopwatch.StartNew();
            Thread[] workers = new Thread[threads];
            for (int w = 0; w < threads; w++)
            {
                int self = w;
                runPaths[w] = System.IO.Path.Combine(tempDir, "run" + w + ".bin");
                counts[w] = new Dictionary<uint, long>();
                workers[w] = new Thread(delegate ()
                {
                    try
                    {
                        using (FileStream run = new FileStream(runPaths[self], FileMode.Create, FileAccess.Write, FileShare.Read, 1 << 20))
                        {
                            ByteBuf buf = new ByteBuf();
                            while (true)
                            {
                                int i = Interlocked.Increment(ref nextDoc);
                                if (i >= n || failure != null) break;
                                FileInfo info = new FileInfo(docs[i]);
                                ticks[i] = info.LastWriteTimeUtc.Ticks;
                                sizes[i] = info.Length;
                                statBody[self] += info.Length;
                                ParsedDoc d = ParsedDoc.Parse(docs[i]);
                                recordCounts[i] = d.LineStarts.Count;
                                statRecords[self] += d.LineStarts.Count;
                                statChars[self] += d.Text.Length;
                                recordTables[i] = MakeRecordTable(d);
                                placeTables[i] = MakePlaceTable(d);
                                buf.Clear();
                                statPostings[self] += MakeRun(d, positions, buf, counts[self]);
                                runFile[i] = self;
                                runOffset[i] = run.Position;
                                runLength[i] = buf.Length;
                                run.Write(buf.Data, 0, buf.Length);
                            }
                        }
                    }
                    catch (Exception e) { failure = e; }
                });
                workers[w].Start();
            }
            foreach (Thread t in workers) t.Join();
            if (failure != null) throw new Exception("作成に失敗しました: " + failure.Message, failure);
            stats.ScanSeconds = watch.Elapsed.TotalSeconds;
            for (int w = 0; w < threads; w++)
            {
                stats.Records += statRecords[w]; stats.Chars += statChars[w]; stats.Postings += statPostings[w]; stats.BodyBytes += statBody[w];
                stats.RunBytes += new FileInfo(runPaths[w]).Length;
            }

            // 2-gram ごとの記録の数（よく出る 2-gram の線を決める）
            Dictionary<uint, long> total = counts[0];
            for (int w = 1; w < threads; w++)
            {
                foreach (KeyValuePair<uint, long> kv in counts[w])
                {
                    long c; total.TryGetValue(kv.Key, out c); total[kv.Key] = c + kv.Value;
                }
                counts[w] = null;
            }
            stats.Grams = total.Count;
            long[] sorted = new long[total.Count];
            int si = 0;
            foreach (long c in total.Values) sorted[si++] = c;
            Array.Sort(sorted);
            Array.Reverse(sorted);
            foreach (FormSpec f in forms)
            {
                f.FrequentThreshold = long.MaxValue;
                if (f.FrequentPercent > 0 && sorted.Length > 0)
                {
                    int rank = (int)Math.Ceiling(sorted.Length * f.FrequentPercent / 100.0);
                    if (rank < 1) rank = 1;
                    if (rank > sorted.Length) rank = sorted.Length;
                    f.FrequentThreshold = sorted[rank - 1];
                }
            }
            total = null;

            // 書き手
            FormWriter[] writers = new FormWriter[forms.Length];
            for (int k = 0; k < forms.Length; k++)
            {
                FormWriter fw = new FormWriter();
                fw.Spec = forms[k];
                fw.Path = System.IO.Path.Combine(tempDir, forms[k].Name);
                fw.Dict = new FileStream(fw.Path + ".dict", FileMode.Create); fw.DictB = new BufferedStream(fw.Dict, 1 << 20);
                fw.DocList = new FileStream(fw.Path + ".doc", FileMode.Create); fw.DocListB = new BufferedStream(fw.DocList, 1 << 20);
                fw.RecList = new FileStream(fw.Path + ".rec", FileMode.Create); fw.RecListB = new BufferedStream(fw.RecList, 1 << 20);
                fw.Stats.Name = forms[k].Name;
                writers[k] = fw;
            }

            // 文書ごとの並び（2-gram の昇順）を、2-gram・文書の順にまとめる
            watch.Restart();
            RunCursor[] cursors = new RunCursor[n];
            for (int i = 0; i < n; i++) cursors[i] = new RunCursor(runPaths[runFile[i]], runOffset[i], runLength[i], i);
            Heap heap = new Heap(n);
            for (int i = 0; i < n; i++) if (cursors[i].Next()) heap.Push(cursors[i]);
            List<int> gramDocs = new List<int>();
            List<int[]> gramValues = new List<int[]>();
            List<int> gramCounts = new List<int>();
            long docPairs = 0;
            while (heap.Count > 0)
            {
                uint gram = heap.Peek().Gram;
                gramDocs.Clear(); gramValues.Clear(); gramCounts.Clear();
                long gramTotal = 0;
                while (heap.Count > 0 && heap.Peek().Gram == gram)
                {
                    RunCursor c = heap.Pop();
                    gramDocs.Add(c.Doc);
                    gramValues.Add(c.TakeValues());
                    gramCounts.Add(c.Count);
                    gramTotal += c.Count;
                    if (c.Next()) heap.Push(c);
                }
                docPairs += gramDocs.Count;
                foreach (FormWriter fw in writers) WriteGram(fw, gram, gramDocs, gramValues, gramCounts, gramTotal);
            }
            foreach (RunCursor c in cursors) c.Dispose();
            stats.DocPairs = docPairs;
            stats.MergeSeconds = watch.Elapsed.TotalSeconds;

            // 仕上げ
            foreach (FormWriter fw in writers)
            {
                Stopwatch ws = Stopwatch.StartNew();
                Finish(fw, relPaths, ticks, sizes, recordCounts, recordTables, placeTables);
                fw.Stats.WriteSeconds = ws.Elapsed.TotalSeconds;
                fw.Stats.EncodeSeconds = fw.Watch.Elapsed.TotalSeconds;
                stats.Forms.Add(fw.Stats);
            }
            for (int w = 0; w < threads; w++) File.Delete(runPaths[w]);
            return stats;
        }

        // 記録の表: Checkpoint 個ごとに、文字の位置・場所の番号・場所の中の行番号（u32 × 3）
        static byte[] MakeRecordTable(ParsedDoc d)
        {
            ByteBuf b = new ByteBuf();
            for (int r = 0; r < d.LineStarts.Count; r += Checkpoint)
            {
                b.AddU32((uint)d.LineStarts[r]); b.AddU32((uint)d.LinePlace[r]); b.AddU32((uint)d.LineNo[r]);
            }
            byte[] a = new byte[b.Length];
            Buffer.BlockCopy(b.Data, 0, a, 0, b.Length);
            return a;
        }

        // 場所の表: 場所の数（u32）・各場所の終わりの位置（u32）・UTF-8 の中身
        static byte[] MakePlaceTable(ParsedDoc d)
        {
            ByteBuf b = new ByteBuf();
            byte[][] parts = new byte[d.Places.Count][];
            for (int p = 0; p < d.Places.Count; p++) parts[p] = Encoding.UTF8.GetBytes(d.Places[p]);
            b.AddU32((uint)parts.Length);
            uint end = 0;
            foreach (byte[] x in parts) { end += (uint)x.Length; b.AddU32(end); }
            foreach (byte[] x in parts) b.AddBytes(x, 0, x.Length);
            byte[] a = new byte[b.Length];
            Buffer.BlockCopy(b.Data, 0, a, 0, b.Length);
            return a;
        }

        // 文書 1 つの並び: (2-gram, 値) を昇順にし、2-gram ごとに「2-gram u32・数・値の差（可変長）」を書く
        static long MakeRun(ParsedDoc d, bool positions, ByteBuf buf, Dictionary<uint, long> counts)
        {
            string s = d.Lower;
            long size = 0;
            for (int r = 0; r < d.LineStarts.Count; r++) { int len = d.LineEnds[r] - d.LineStarts[r]; if (len > 1) size += len - 1; }
            ulong[] pairs = new ulong[size];
            int k = 0;
            for (int r = 0; r < d.LineStarts.Count; r++)
            {
                int end = d.LineEnds[r];
                for (int p = d.LineStarts[r]; p + 1 < end; p++)
                {
                    uint g = (uint)s[p] | ((uint)s[p + 1] << 16);
                    pairs[k++] = ((ulong)g << 32) | (uint)(positions ? p : r);
                }
            }
            Array.Sort(pairs, 0, k);
            long postings = 0;
            int i = 0;
            while (i < k)
            {
                uint g = (uint)(pairs[i] >> 32);
                int j = i;
                // 重なりを除いた数を数える
                int count = 0; long prev = -1;
                while (j < k && (uint)(pairs[j] >> 32) == g)
                {
                    long v = (long)(uint)pairs[j];
                    if (v != prev) { count++; prev = v; }
                    j++;
                }
                buf.AddU32(g);
                buf.AddVar((ulong)count);
                prev = -1;
                for (int x = i; x < j; x++)
                {
                    long v = (long)(uint)pairs[x];
                    if (v == prev) continue;
                    buf.AddVar((ulong)(v - prev - 1));
                    prev = v;
                }
                long c; counts.TryGetValue(g, out c); counts[g] = c + count;
                postings += count;
                i = j;
            }
            return postings;
        }

        static void WriteU32(Stream s, byte[] tmp, uint v)
        {
            tmp[0] = (byte)v; tmp[1] = (byte)(v >> 8); tmp[2] = (byte)(v >> 16); tmp[3] = (byte)(v >> 24);
            s.Write(tmp, 0, 4);
        }

        static void WriteU64(Stream s, byte[] tmp, ulong v)
        {
            for (int i = 0; i < 8; i++) tmp[i] = (byte)(v >> (8 * i));
            s.Write(tmp, 0, 8);
        }

        static void WriteGram(FormWriter fw, uint gram, List<int> docs, List<int[]> values, List<int> counts, long gramTotal)
        {
            fw.Watch.Start();
            FormSpec spec = fw.Spec;
            bool docOnly = spec.DocOnly || gramTotal >= spec.FrequentThreshold;
            if (fw.Entries % SparseStep == 0) fw.Sparse.Add(gram);
            fw.Entries++;
            ulong flags = 0;
            long recStart = fw.RecPos;
            if (!docOnly)
            {
                ByteBuf raw = fw.Raw; raw.Clear();
                ByteBuf one = fw.One;
                for (int d = 0; d < docs.Count; d++)
                {
                    one.Clear();
                    Encode(one, values[d], counts[d], spec.Ranges);
                    raw.AddVar((ulong)one.Length);
                    raw.AddBytes(one.Data, 0, one.Length);
                }
                if (spec.Deflate && raw.Length >= 64)
                {
                    MemoryStream ms = new MemoryStream();
                    using (DeflateStream z = new DeflateStream(ms, CompressionLevel.Optimal, true)) z.Write(raw.Data, 0, raw.Length);
                    ByteBuf head = new ByteBuf(); head.AddVar((ulong)raw.Length);
                    if (head.Length + ms.Length < raw.Length)
                    {
                        flags |= 2;
                        fw.RecListB.Write(head.Data, 0, head.Length);
                        fw.RecListB.Write(ms.GetBuffer(), 0, (int)ms.Length);
                        fw.RecPos += head.Length + ms.Length;
                        fw.Stats.DeflatedGrams++;
                    }
                }
                if ((flags & 2) == 0)
                {
                    fw.RecListB.Write(raw.Data, 0, raw.Length);
                    fw.RecPos += raw.Length;
                }
            }
            else
            {
                flags |= 1;
                fw.Stats.DocOnlyGrams++;
            }
            WriteU32(fw.DictB, fw.Tmp8, gram);
            WriteU32(fw.DictB, fw.Tmp8, (uint)fw.DocListCount);
            WriteU64(fw.DictB, fw.Tmp8, ((ulong)recStart) | (flags << 56));
            foreach (int d in docs) WriteU32(fw.DocListB, fw.Tmp8, (uint)d);
            fw.DocListCount += docs.Count;
            fw.Watch.Stop();
        }

        static void Encode(ByteBuf b, int[] v, int n, bool ranges)
        {
            long prev = -1;
            if (!ranges)
            {
                for (int i = 0; i < n; i++) { b.AddVar((ulong)(v[i] - prev - 1)); prev = v[i]; }
                return;
            }
            int x = 0;
            while (x < n)
            {
                int y = x;
                while (y + 1 < n && v[y + 1] == v[y] + 1) y++;
                long gap = v[x] - prev - 1;
                int run = y - x + 1;
                if (run >= 2) { b.AddVar((ulong)(gap * 2 + 1)); b.AddVar((ulong)(run - 2)); }
                else b.AddVar((ulong)(gap * 2));
                prev = v[y];
                x = y + 1;
            }
        }

        static void Finish(FormWriter fw, string[] relPaths, long[] ticks, long[] sizes, int[] recordCounts, byte[][] recordTables, byte[][] placeTables)
        {
            // 終わりの印の辞書の 1 件
            WriteU32(fw.DictB, fw.Tmp8, 0xFFFFFFFF);
            WriteU32(fw.DictB, fw.Tmp8, (uint)fw.DocListCount);
            WriteU64(fw.DictB, fw.Tmp8, (ulong)fw.RecPos);
            fw.DictB.Flush(); fw.DocListB.Flush(); fw.RecListB.Flush();
            bool docOnly = fw.Spec.DocOnly;
            int n = relPaths.Length;

            // 文書の表: 名前の長さ u16・名前 UTF-8・更新日時 i64・大きさ i64・記録の数 u32・記録の表の位置 u64・点の数 u32・場所の表の位置 u64・長さ u32
            ByteBuf docTable = new ByteBuf();
            long recTablePos = 0, placeTablePos = 0;
            for (int i = 0; i < n; i++)
            {
                byte[] name = Encoding.UTF8.GetBytes(relPaths[i]);
                docTable.Add((byte)name.Length); docTable.Add((byte)(name.Length >> 8));
                docTable.AddBytes(name, 0, name.Length);
                AddU64(docTable, (ulong)ticks[i]); AddU64(docTable, (ulong)sizes[i]);
                docTable.AddU32((uint)recordCounts[i]);
                int rtLen = docOnly ? 0 : recordTables[i].Length;
                int ptLen = docOnly ? 0 : placeTables[i].Length;
                AddU64(docTable, (ulong)recTablePos); docTable.AddU32((uint)(rtLen / 12));
                AddU64(docTable, (ulong)placeTablePos); docTable.AddU32((uint)ptLen);
                recTablePos += rtLen; placeTablePos += ptLen;
            }
            ByteBuf sparse = new ByteBuf();
            foreach (uint g in fw.Sparse) sparse.AddU32(g);

            long headerLen = 128;
            long docTableOff = headerLen;
            long sparseOff = docTableOff + docTable.Length;
            long dictOff = sparseOff + sparse.Length;
            long docListOff = dictOff + fw.Dict.Length;
            long recListOff = docListOff + fw.DocList.Length;
            long recTableOff = recListOff + fw.RecList.Length;
            long placeTableOff = recTableOff + recTablePos;
            long endOff = placeTableOff + placeTablePos;

            string outPath = fw.Path + ".pgu";
            using (FileStream o = new FileStream(outPath, FileMode.Create, FileAccess.Write, FileShare.None, 1 << 20))
            {
                ByteBuf h = new ByteBuf();
                h.AddU32((uint)Magic); h.AddU32(1); h.AddU32((uint)n); h.AddU32((uint)fw.Entries);
                h.AddU32((uint)SparseStep); h.AddU32((uint)Checkpoint); h.AddU32(docOnly ? 1u : 0u); h.AddU32(fw.Spec.Ranges ? 1u : 0u);
                AddU64(h, (ulong)docTableOff); AddU64(h, (ulong)sparseOff); AddU64(h, (ulong)dictOff); AddU64(h, (ulong)docListOff);
                AddU64(h, (ulong)recListOff); AddU64(h, (ulong)recTableOff); AddU64(h, (ulong)placeTableOff); AddU64(h, (ulong)endOff);
                while (h.Length < headerLen) h.Add(0);
                o.Write(h.Data, 0, h.Length);
                o.Write(docTable.Data, 0, docTable.Length);
                o.Write(sparse.Data, 0, sparse.Length);
                foreach (FileStream part in new FileStream[] { fw.Dict, fw.DocList, fw.RecList })
                {
                    part.Position = 0;
                    part.CopyTo(o, 1 << 20);
                }
                if (!docOnly)
                {
                    for (int i = 0; i < n; i++) o.Write(recordTables[i], 0, recordTables[i].Length);
                    for (int i = 0; i < n; i++) o.Write(placeTables[i], 0, placeTables[i].Length);
                }
            }
            fw.Stats.Path = outPath;
            fw.Stats.HeaderBytes = headerLen;
            fw.Stats.DocTableBytes = docTable.Length;
            fw.Stats.SparseBytes = sparse.Length;
            fw.Stats.DictBytes = fw.Dict.Length;
            fw.Stats.DocListBytes = fw.DocList.Length;
            fw.Stats.RecListBytes = fw.RecList.Length;
            fw.Stats.RecordTableBytes = recTablePos;
            fw.Stats.PlaceTableBytes = placeTablePos;
            fw.Stats.TotalBytes = endOff;
            foreach (FileStream part in new FileStream[] { fw.Dict, fw.DocList, fw.RecList })
            {
                string p = part.Name;
                part.Dispose();
                File.Delete(p);
            }
        }

        static void AddU64(ByteBuf b, ulong v) { for (int i = 0; i < 8; i++) b.Add((byte)(v >> (8 * i))); }
    }

    sealed class RunCursor : IDisposable
    {
        FileStream file;
        BufferedStream s;
        long end;
        long pos;
        public int Doc;
        public uint Gram;
        public int Count;
        int[] values = new int[16];
        byte[] b4 = new byte[4];

        public RunCursor(string path, long offset, int length, int doc)
        {
            file = new FileStream(path, FileMode.Open, FileAccess.Read, FileShare.Read, 1);
            file.Position = offset;
            s = new BufferedStream(file, 1 << 16);
            pos = offset; end = offset + length; Doc = doc;
        }

        public bool Next()
        {
            if (pos >= end) return false;
            ReadExact(b4, 4);
            Gram = BitConverter.ToUInt32(b4, 0);
            int count = (int)ReadVar();
            if (values.Length < count) values = new int[Math.Max(count, values.Length * 2)];
            long prev = -1;
            for (int i = 0; i < count; i++) { prev = prev + 1 + (long)ReadVar(); values[i] = (int)prev; }
            Count = count;
            return true;
        }

        public int[] TakeValues()
        {
            int[] a = new int[Count];
            Array.Copy(values, a, Count);
            return a;
        }

        void ReadExact(byte[] b, int n)
        {
            int got = 0;
            while (got < n) { int r = s.Read(b, got, n - got); if (r <= 0) throw new EndOfStreamException(); got += r; }
            pos += n;
        }

        ulong ReadVar()
        {
            ulong v = 0; int shift = 0;
            while (true)
            {
                int x = s.ReadByte(); pos++;
                if (x < 0) throw new EndOfStreamException();
                v |= (ulong)(x & 0x7F) << shift;
                if (x < 0x80) return v;
                shift += 7;
            }
        }

        public void Dispose() { s.Dispose(); }
    }

    sealed class Heap
    {
        RunCursor[] a;
        public int Count;
        public Heap(int capacity) { a = new RunCursor[capacity]; }
        static bool Less(RunCursor x, RunCursor y) { return x.Gram < y.Gram || (x.Gram == y.Gram && x.Doc < y.Doc); }
        public RunCursor Peek() { return a[0]; }
        public void Push(RunCursor c)
        {
            int i = Count++;
            a[i] = c;
            while (i > 0) { int p = (i - 1) / 2; if (!Less(a[i], a[p])) break; RunCursor t = a[i]; a[i] = a[p]; a[p] = t; i = p; }
        }
        public RunCursor Pop()
        {
            RunCursor top = a[0];
            a[0] = a[--Count]; a[Count] = null;
            int i = 0;
            while (true)
            {
                int l = i * 2 + 1, r = l + 1, m = i;
                if (l < Count && Less(a[l], a[m])) m = l;
                if (r < Count && Less(a[r], a[m])) m = r;
                if (m == i) break;
                RunCursor t = a[i]; a[i] = a[m]; a[m] = t; i = m;
            }
            return top;
        }
    }

    // ---------------------------------------------------------------- 検索

    public sealed class Hit
    {
        public int Doc;
        public string Place;
        public int LineNo;
        public string Line;
    }

    public sealed class SearchStats
    {
        public string Form;
        public double EnumMs;
        public double OpenMs;
        public double DictMs;
        public double DocListMs;
        public double RecListMs;
        public double BodyMs;
        public double FirstHitMs;
        public double PageMs;
        public double TableMs;     // 表がそろうまで（上限 + 1 件目か、候補を全部見終えた）
        public double TotalMs;
        public long IndexBytes;
        public long BodyBytes;
        public int Docs;
        public int CandidateDocs;
        public long CandidateRecords;   // 行まで: 候補の行・文字の位置まで: 候補の位置（行にまとめる前）
        public long ReadRecords;        // 本文から読んだ候補の行（位置は行にまとめた後）
        public int Hits;
        public int HitDocs;
        public bool Truncated;
        public int Grams;
        public int RecordGrams;         // 記録の一覧を使った 2-gram の数（文書までの 2-gram を除く）
        public bool Narrowed;
        public int StaleDocs;
        public string Note;
        public List<Hit> HitList;
    }

    sealed class CountingStream
    {
        public FileStream S;
        public long Bytes;
        public CountingStream(string path)
        {
            S = new FileStream(path, FileMode.Open, FileAccess.Read, FileShare.ReadWrite | FileShare.Delete, 1, FileOptions.RandomAccess);
        }
        public byte[] Read(long offset, int count)
        {
            byte[] b = new byte[count];
            S.Position = offset;
            int got = 0;
            while (got < count) { int r = S.Read(b, got, count - got); if (r <= 0) throw new EndOfStreamException(); got += r; }
            Bytes += count;
            return b;
        }
    }

    public sealed class DocInfo
    {
        public string RelPath;
        public long Ticks;
        public long Size;
        public int Records;
        public long RecTablePos;
        public int Points;
        public long PlaceTablePos;
        public int PlaceTableLen;
    }

    sealed class GramEntry
    {
        public uint Gram;
        public int Offset;   // 文字の位置まで: 部分の中の位置
        public int Part;     // 空白で区切った部分の番号
        public long DocStart;
        public int DocCount;
        public long RecStart;
        public long RecLen;
        public int Flags;
    }

    public sealed class Searcher
    {
        public const int Threads = 4;

        // indexPath: .pgu。contentRoot: 本文インデックスの置き場（相対パスの元）。form: A（文書まで）・B（行まで）・C（文字の位置まで）
        // gramText: 2-gram を作る文字列（製品の getGramSearchText）。pattern・isRegex: 照合
        public static SearchStats Run(string indexPath, string contentRoot, string form, string gramText, string pattern, bool isRegex, int limit, int pageHits, bool keepHits)
        {
            SearchStats st = new SearchStats();
            st.Form = form;
            Stopwatch all = Stopwatch.StartNew();
            Stopwatch step = Stopwatch.StartNew();

            // 列挙（今の製品と同じく、置き場の本文インデックスを全部数え、更新日時と大きさを索引と比べる）
            Dictionary<string, FileInfo> found = new Dictionary<string, FileInfo>(StringComparer.OrdinalIgnoreCase);
            DirectoryInfo root = new DirectoryInfo(contentRoot);
            foreach (FileInfo f in root.EnumerateFiles("content_index.*.tsv", SearchOption.AllDirectories))
            {
                found[f.FullName.Substring(root.FullName.TrimEnd('\\').Length + 1)] = f;
            }
            st.EnumMs = step.Elapsed.TotalMilliseconds; step.Restart();

            CountingStream idx = new CountingStream(indexPath);
            try
            {
                byte[] h = idx.Read(0, 128);
                if (BitConverter.ToInt32(h, 0) != Builder.Magic) throw new InvalidDataException("索引の印が違う");
                int docCount = BitConverter.ToInt32(h, 8);
                int gramCount = BitConverter.ToInt32(h, 12);
                int sparseStep = BitConverter.ToInt32(h, 16);
                int checkpoint = BitConverter.ToInt32(h, 20);
                bool docOnlyIndex = BitConverter.ToInt32(h, 24) != 0;
                bool ranges = BitConverter.ToInt32(h, 28) != 0;
                long docTableOff = BitConverter.ToInt64(h, 32), sparseOff = BitConverter.ToInt64(h, 40), dictOff = BitConverter.ToInt64(h, 48), docListOff = BitConverter.ToInt64(h, 56);
                long recListOff = BitConverter.ToInt64(h, 64), recTableOff = BitConverter.ToInt64(h, 72), placeTableOff = BitConverter.ToInt64(h, 80);
                byte[] dt = idx.Read(docTableOff, (int)(sparseOff - docTableOff));
                DocInfo[] docs = new DocInfo[docCount];
                int p = 0;
                for (int i = 0; i < docCount; i++)
                {
                    DocInfo d = new DocInfo();
                    int nl = dt[p] | (dt[p + 1] << 8); p += 2;
                    d.RelPath = Encoding.UTF8.GetString(dt, p, nl); p += nl;
                    d.Ticks = BitConverter.ToInt64(dt, p); p += 8;
                    d.Size = BitConverter.ToInt64(dt, p); p += 8;
                    d.Records = BitConverter.ToInt32(dt, p); p += 4;
                    d.RecTablePos = BitConverter.ToInt64(dt, p); p += 8;
                    d.Points = BitConverter.ToInt32(dt, p); p += 4;
                    d.PlaceTablePos = BitConverter.ToInt64(dt, p); p += 8;
                    d.PlaceTableLen = BitConverter.ToInt32(dt, p); p += 4;
                    docs[i] = d;
                }
                st.Docs = docCount;
                // 古い文書（更新日時か大きさが違う・置き場に無い）は数えるだけ（試作のデータには無い前提。あれば記録する）
                foreach (DocInfo d in docs)
                {
                    FileInfo f;
                    if (!found.TryGetValue(d.RelPath, out f) || f.LastWriteTimeUtc.Ticks != d.Ticks || f.Length != d.Size) st.StaleDocs++;
                }
                if (found.Count != docCount) st.StaleDocs += Math.Abs(found.Count - docCount);
                byte[] sp = idx.Read(sparseOff, (int)(dictOff - sparseOff));
                uint[] sparse = new uint[sp.Length / 4];
                Buffer.BlockCopy(sp, 0, sparse, 0, sp.Length);
                st.OpenMs = step.Elapsed.TotalMilliseconds; step.Restart();

                // 2-gram（製品の getSearchGramValues と同じ: 空白で区切り、部分の中の隣り合う 2 文字・重なりを除く・16 個に間引く）
                List<GramEntry> grams = MakeGrams(gramText);
                st.Grams = grams.Count;
                List<GramEntry> found2 = new List<GramEntry>();
                bool none = false;
                foreach (GramEntry g in grams)
                {
                    if (!Lookup(idx, g, sparse, sparseStep, gramCount, dictOff)) { none = true; break; }
                }
                st.DictMs = step.Elapsed.TotalMilliseconds; step.Restart();

                Regex regex = new Regex(isRegex ? pattern : Regex.Escape(pattern), RegexOptions.IgnoreCase | RegexOptions.CultureInvariant);
                List<int> candDocs = new List<int>();
                Dictionary<int, int[]> candValues = null;  // 文書 → 候補の記録か位置（null なら文書の全部）
                if (grams.Count == 0)
                {
                    st.Narrowed = false;
                    for (int i = 0; i < docCount; i++) candDocs.Add(i);
                }
                else if (!none)
                {
                    st.Narrowed = true;
                    grams.Sort(delegate (GramEntry x, GramEntry y) { return x.DocCount.CompareTo(y.DocCount); });
                    int[] cur = null;
                    foreach (GramEntry g in grams)
                    {
                        byte[] b = idx.Read(docListOff + g.DocStart * 4, g.DocCount * 4);
                        int[] list = new int[g.DocCount];
                        Buffer.BlockCopy(b, 0, list, 0, b.Length);
                        cur = cur == null ? list : Intersect(cur, cur.Length, list, list.Length);
                        if (cur.Length == 0) break;
                    }
                    candDocs.AddRange(cur);
                }
                st.DocListMs = step.Elapsed.TotalMilliseconds; step.Restart();

                if (form != "A" && !docOnlyIndex && st.Narrowed && candDocs.Count > 0)
                {
                    candValues = new Dictionary<int, int[]>();
                    HashSet<int> want = new HashSet<int>(candDocs);
                    bool positional = form == "C";
                    List<GramEntry> recGrams = new List<GramEntry>();
                    // 文字の位置まで: 位置をそろえられるのは同じ部分の中だけなので、最初の部分の 2-gram で交わりを取る（ほかの部分は文書まで）
                    int firstPart = int.MaxValue;
                    foreach (GramEntry g in grams) if ((g.Flags & 1) == 0 && g.Part < firstPart) firstPart = g.Part;
                    foreach (GramEntry g in grams) if ((g.Flags & 1) == 0 && (!positional || g.Part == firstPart)) recGrams.Add(g);
                    st.RecordGrams = recGrams.Count;
                    if (recGrams.Count > 0)
                    {
                        // 記録の一覧が小さい順に交わりを取る（大きさは RecLen で見る）
                        recGrams.Sort(delegate (GramEntry x, GramEntry y) { return x.RecLen.CompareTo(y.RecLen); });
                        bool first = true;
                        foreach (GramEntry g in recGrams)
                        {
                            byte[] raw = idx.Read(recListOff + g.RecStart, (int)g.RecLen);
                            int rp = 0;
                            if ((g.Flags & 2) != 0)
                            {
                                int rawLen = (int)Var.Read(raw, ref rp);
                                byte[] plain = new byte[rawLen];
                                using (DeflateStream z = new DeflateStream(new MemoryStream(raw, rp, raw.Length - rp), CompressionMode.Decompress))
                                {
                                    int got = 0;
                                    while (got < rawLen) { int r = z.Read(plain, got, rawLen - got); if (r <= 0) break; got += r; }
                                }
                                raw = plain; rp = 0;
                            }
                            byte[] docList = idx.Read(docListOff + g.DocStart * 4, g.DocCount * 4);
                            Dictionary<int, int[]> next = new Dictionary<int, int[]>();
                            for (int k = 0; k < g.DocCount; k++)
                            {
                                int doc = BitConverter.ToInt32(docList, k * 4);
                                int len = (int)Var.Read(raw, ref rp);
                                if (!want.Contains(doc) || (!first && !candValues.ContainsKey(doc))) { rp += len; continue; }
                                int[] vals = Decode(raw, ref rp, len, ranges);
                                if (positional) { for (int q = 0; q < vals.Length; q++) vals[q] -= g.Offset; }
                                if (first) next[doc] = vals;
                                else
                                {
                                    int[] prev = candValues[doc];
                                    int[] inter = Intersect(prev, prev.Length, vals, vals.Length);
                                    if (inter.Length > 0) next[doc] = inter;
                                }
                            }
                            candValues = next;
                            first = false;
                            if (candValues.Count == 0) break;
                        }
                        candDocs.RemoveAll(delegate (int d) { return !candValues.ContainsKey(d); });
                        foreach (int[] v in candValues.Values) st.CandidateRecords += v.Length;
                    }
                    else
                    {
                        candValues = null; // どの 2-gram も文書まで: 候補の文書を全部読む
                    }
                }
                st.RecListMs = step.Elapsed.TotalMilliseconds; step.Restart();
                st.CandidateDocs = candDocs.Count;

                // 本文を読んで照合する（4 つのスレッド。文書は検索の順に取り、結果は順に並べる）
                BodyRun body = new BodyRun();
                body.St = st; body.Docs = docs; body.CandDocs = candDocs; body.CandValues = candValues; body.Regex = regex;
                body.ContentRoot = root.FullName.TrimEnd('\\'); body.Idx = idx; body.RecTableOff = recTableOff; body.PlaceTableOff = placeTableOff;
                body.Checkpoint = checkpoint; body.Positional = form == "C"; body.Limit = limit; body.PageHits = pageHits; body.All = all;
                body.Run();
                st.BodyMs = step.Elapsed.TotalMilliseconds;
                st.TableMs = all.Elapsed.TotalMilliseconds;
                if (keepHits) st.HitList = body.Result;
                st.IndexBytes = idx.Bytes;
            }
            finally
            {
                idx.S.Dispose();
            }
            st.TotalMs = all.Elapsed.TotalMilliseconds;
            return st;
        }

        static List<GramEntry> MakeGrams(string text)
        {
            List<GramEntry> list = new List<GramEntry>();
            HashSet<uint> seen = new HashSet<uint>();
            string lower = (text ?? "").ToLowerInvariant();
            string[] parts = Regex.Split(lower, "[\\s\\u2028]+");
            int partNo = -1;
            foreach (string part in parts)
            {
                if (part.Length >= 2) partNo++;
                for (int i = 0; i + 1 < part.Length; i++)
                {
                    uint g = (uint)part[i] | ((uint)part[i + 1] << 16);
                    if (!seen.Add(g)) continue;
                    GramEntry e = new GramEntry(); e.Gram = g; e.Offset = i; e.Part = partNo;
                    list.Add(e);
                }
            }
            if (list.Count > 16)
            {
                List<GramEntry> pick = new List<GramEntry>();
                int n = list.Count;
                for (int k = 0; k < 16; k++) pick.Add(list[(int)Math.Round(k * (n - 1) / 15.0)]);
                list = pick;
            }
            return list;
        }

        static bool Lookup(CountingStream idx, GramEntry g, uint[] sparse, int step, int gramCount, long dictOff)
        {
            // 粗い辞書で塊を選び、塊（step 件と次の 1 件）を読んで探す
            int lo = 0, hi = sparse.Length - 1, blk = -1;
            while (lo <= hi) { int mid = (lo + hi) >> 1; if (sparse[mid] <= g.Gram) { blk = mid; lo = mid + 1; } else hi = mid - 1; }
            if (blk < 0) return false;
            int first = blk * step;
            int count = Math.Min(step + 1, gramCount + 1 - first);
            byte[] b = idx.Read(dictOff + (long)first * 16, count * 16);
            for (int i = 0; i + 1 < count; i++)
            {
                uint v = BitConverter.ToUInt32(b, i * 16);
                if (v == g.Gram)
                {
                    g.DocStart = BitConverter.ToUInt32(b, i * 16 + 4);
                    ulong rec = BitConverter.ToUInt64(b, i * 16 + 8);
                    g.DocCount = (int)(BitConverter.ToUInt32(b, i * 16 + 20) - g.DocStart);
                    g.RecStart = (long)(rec & 0x00FFFFFFFFFFFFFFUL);
                    g.Flags = (int)(rec >> 56);
                    g.RecLen = (long)(BitConverter.ToUInt64(b, i * 16 + 24) & 0x00FFFFFFFFFFFFFFUL) - g.RecStart;
                    return true;
                }
                if (v > g.Gram) return false;
            }
            return false;
        }

        static int[] Decode(byte[] b, ref int pos, int len, bool ranges)
        {
            int end = pos + len;
            List<int> v = new List<int>();
            long prev = -1;
            while (pos < end)
            {
                ulong x = Var.Read(b, ref pos);
                if (!ranges) { prev = prev + 1 + (long)x; v.Add((int)prev); continue; }
                long gap = (long)(x >> 1);
                prev = prev + 1 + gap; v.Add((int)prev);
                if ((x & 1) != 0)
                {
                    long run = (long)Var.Read(b, ref pos) + 2;
                    for (long r = 1; r < run; r++) { prev++; v.Add((int)prev); }
                }
            }
            return v.ToArray();
        }

        public static int[] Intersect(int[] a, int na, int[] b, int nb)
        {
            List<int> r = new List<int>(Math.Min(na, nb));
            int i = 0, j = 0;
            while (i < na && j < nb)
            {
                if (a[i] < b[j]) i++;
                else if (a[i] > b[j]) j++;
                else { r.Add(a[i]); i++; j++; }
            }
            return r.ToArray();
        }
    }

    sealed class BodyRun
    {
        public SearchStats St;
        public DocInfo[] Docs;
        public List<int> CandDocs;
        public Dictionary<int, int[]> CandValues;
        public Regex Regex;
        public string ContentRoot;
        public CountingStream Idx;
        public long RecTableOff, PlaceTableOff;
        public int Checkpoint;
        public bool Positional;
        public int Limit, PageHits;
        public Stopwatch All;
        public List<Hit> Result = new List<Hit>();

        List<Hit>[] perDoc;
        bool[] done;
        int next = -1;
        int prefix;
        int prefixHits;
        volatile bool stop;
        long bodyBytes;
        long readRecords;
        readonly object gate = new object();
        Exception failure;

        public void Run()
        {
            int n = CandDocs.Count;
            perDoc = new List<Hit>[n];
            done = new bool[n];
            St.FirstHitMs = -1; St.PageMs = -1;
            Thread[] ts = new Thread[Searcher.Threads];
            for (int t = 0; t < ts.Length; t++)
            {
                ts[t] = new Thread(Work);
                ts[t].Start();
            }
            foreach (Thread t in ts) t.Join();
            if (failure != null) throw new Exception("照合に失敗しました: " + failure.Message, failure);
            HashSet<int> hitDocs = new HashSet<int>();
            for (int i = 0; i < prefix; i++)
            {
                foreach (Hit h in perDoc[i])
                {
                    if (Result.Count > Limit) break;
                    Result.Add(h);
                    hitDocs.Add(h.Doc);
                }
            }
            St.Truncated = Result.Count > Limit;
            if (St.Truncated) Result.RemoveAt(Result.Count - 1);
            St.Hits = Result.Count;
            St.HitDocs = hitDocs.Count;
            St.BodyBytes = bodyBytes;
            St.ReadRecords = readRecords;
        }

        void Work()
        {
            try
            {
                while (!stop)
                {
                    int i = Interlocked.Increment(ref next);
                    if (i >= CandDocs.Count) break;
                    List<Hit> hits = SearchDoc(CandDocs[i]);
                    lock (gate)
                    {
                        perDoc[i] = hits;
                        done[i] = true;
                        while (prefix < done.Length && done[prefix])
                        {
                            prefixHits += perDoc[prefix].Count;
                            prefix++;
                            if (St.FirstHitMs < 0 && prefixHits >= 1) St.FirstHitMs = All.Elapsed.TotalMilliseconds;
                            if (St.PageMs < 0 && prefixHits >= PageHits) St.PageMs = All.Elapsed.TotalMilliseconds;
                            if (prefixHits > Limit) { stop = true; break; }
                        }
                    }
                }
            }
            catch (Exception e) { failure = e; stop = true; }
        }

        List<Hit> SearchDoc(int doc)
        {
            DocInfo d = Docs[doc];
            string path = ContentRoot + "\\" + d.RelPath;
            int[] vals = null;
            if (CandValues != null) CandValues.TryGetValue(doc, out vals);
            if (vals == null) return WholeDoc(doc, path);
            return Partial(doc, d, path, vals);
        }

        // 文書の全部を読む（今の製品と同じく、全文に照合してから行と場所を求める）
        List<Hit> WholeDoc(int doc, string path)
        {
            List<Hit> hits = new List<Hit>();
            string text;
            using (FileStream fs = new FileStream(path, FileMode.Open, FileAccess.Read, FileShare.ReadWrite | FileShare.Delete, 1 << 16))
            using (StreamReader r = new StreamReader(fs, Encoding.Unicode, true))
            {
                text = r.ReadToEnd();
                Interlocked.Add(ref bodyBytes, fs.Length);
            }
            int length = text.Length;
            Match m = Regex.Match(text);
            int place = -1; string placeName = null; int lineNo = 0; int counted = 0; bool lastMeta = false;
            while (m.Success && !stop)
            {
                int index = m.Index;
                if (index >= length) break;
                int lineStart = index == 0 ? 0 : text.LastIndexOf('\n', index - 1) + 1;
                int lineEnd = text.IndexOf('\n', index);
                if (lineEnd < 0) lineEnd = length;
                if (text[lineStart] == '\u001E')
                {
                    if (lineEnd >= length) break;
                    m = Regex.Match(text, lineEnd + 1);
                    continue;
                }
                // 場所と行番号: 前に数えた所から行の先頭まで進める
                while (counted < lineStart)
                {
                    int lf = text.IndexOf('\n', counted);
                    int e = lf < 0 ? length : lf;
                    if (text[counted] == '\u001E')
                    {
                        if (!lastMeta) { place++; lineNo = 0; placeName = null; }
                        if (placeName == null) placeName = text.Substring(counted + 1, Math.Max(0, e - counted - 1)).TrimEnd('\r');
                        lastMeta = true;
                    }
                    else { lineNo++; lastMeta = false; }
                    counted = lf < 0 ? length : lf + 1;
                }
                int end = lineEnd > lineStart && text[lineEnd - 1] == '\r' ? lineEnd - 1 : lineEnd;
                Hit h = new Hit(); h.Doc = doc; h.Place = placeName; h.LineNo = lineNo + 1; h.Line = text.Substring(lineStart, end - lineStart);
                hits.Add(h);
                Interlocked.Increment(ref readRecords);
                if (lineEnd >= length) break;
                m = Regex.Match(text, lineEnd + 1);
            }
            return hits;
        }

        // 候補の行（か位置）だけを、記録の表の点から読む
        List<Hit> Partial(int doc, DocInfo d, string path, int[] vals)
        {
            List<Hit> hits = new List<Hit>();
            byte[] rt = Idx2Read(RecTableOff + d.RecTablePos, d.Points * 12);
            uint[] pointPos = new uint[d.Points]; uint[] pointPlace = new uint[d.Points]; uint[] pointLine = new uint[d.Points];
            for (int i = 0; i < d.Points; i++) { pointPos[i] = BitConverter.ToUInt32(rt, i * 12); pointPlace[i] = BitConverter.ToUInt32(rt, i * 12 + 4); pointLine[i] = BitConverter.ToUInt32(rt, i * 12 + 8); }
            string[] places = null;
            using (FileStream fs = new FileStream(path, FileMode.Open, FileAccess.Read, FileShare.ReadWrite | FileShare.Delete, 1, FileOptions.RandomAccess))
            {
                LineCursor cur = new LineCursor(fs);
                int lastRecord = -1;
                foreach (int v in vals)
                {
                    if (stop) break;
                    // 行の番号と、そこへ行くための点
                    int point;
                    if (Positional)
                    {
                        if (v < 0) continue;
                        point = UpperBound(pointPos, (uint)v) - 1;
                        if (point < 0) continue;
                    }
                    else point = v / Checkpoint;
                    // 読みの位置が、点から目当ての行までの間にあれば、そのまま読み進める（同じ塊の中の候補）
                    bool here = Positional ? cur.Contains(v) : (cur.Valid && cur.Line != null && cur.Record == v);
                    bool ahead = cur.Valid && (Positional
                        ? cur.NextCharPos >= pointPos[point] && cur.NextCharPos <= v
                        : cur.NextRecordNo >= point * Checkpoint && cur.NextRecordNo <= v);
                    if (!here && !ahead)
                    {
                        cur.Seek(pointPos[point], point * Checkpoint, (int)pointPlace[point], (int)pointLine[point]);
                    }
                    // 目当ての行まで進める
                    bool ok = Positional ? cur.AdvanceToPos(v) : cur.AdvanceToRecord(v);
                    if (!ok) continue;
                    if (cur.Record == lastRecord) continue; // 同じ行の 2 つ目の位置
                    lastRecord = cur.Record;
                    Interlocked.Increment(ref readRecords);
                    string line = cur.Line;
                    if (Regex.IsMatch(line))
                    {
                        if (places == null) places = ReadPlaces(d);
                        Hit h = new Hit(); h.Doc = doc; h.Place = cur.Place < places.Length ? FirstLine(places[cur.Place]) : null; h.LineNo = cur.LineNo; h.Line = line;
                        hits.Add(h);
                    }
                }
                Interlocked.Add(ref bodyBytes, cur.BytesRead);
            }
            return hits;
        }

        static string FirstLine(string s) { int i = s.IndexOf('\n'); return i < 0 ? s : s.Substring(0, i); }

        static int UpperBound(uint[] a, uint v)
        {
            int lo = 0, hi = a.Length;
            while (lo < hi) { int mid = (lo + hi) >> 1; if (a[mid] <= v) lo = mid + 1; else hi = mid; }
            return lo;
        }

        byte[] Idx2Read(long offset, int count)
        {
            lock (Idx) { return Idx.Read(offset, count); }
        }

        string[] ReadPlaces(DocInfo d)
        {
            byte[] b = Idx2Read(PlaceTableOff + d.PlaceTablePos, d.PlaceTableLen);
            int n = BitConverter.ToInt32(b, 0);
            string[] r = new string[n];
            int start = 4 + 4 * n;
            int prev = 0;
            for (int i = 0; i < n; i++)
            {
                int end = BitConverter.ToInt32(b, 4 + 4 * i);
                r[i] = Encoding.UTF8.GetString(b, start + prev, end - prev);
                prev = end;
            }
            return r;
        }
    }

    // 本文インデックスのファイルを、点から 1 行ずつ読む（UTF-16LE。BOM の後の文字の位置で Seek する）
    sealed class LineCursor
    {
        FileStream fs;
        byte[] bytes = new byte[16384];
        char[] chars = new char[8192];
        int have;      // chars の有効な数
        int at;        // chars の中の読みの位置
        long bufCharPos; // chars[0] の文字の位置
        public long BytesRead;
        public bool Valid;
        public int Record = -1;   // 今の行（Line）の記録の番号
        public int CharPos;  // 今の行の始まりの文字の位置
        public int Place;
        public int LineNo;
        public string Line;
        bool lastMeta;
        int nextRecord;
        int nextPlace;
        int nextLineNo;

        public LineCursor(FileStream f) { fs = f; }

        public int NextRecordNo { get { return nextRecord; } }
        public long NextCharPos { get { return bufCharPos + at; } }
        public bool Contains(int pos) { return Valid && Line != null && CharPos <= pos && pos < CharPos + Line.Length; }

        public void Seek(uint charPos, int record, int place, int lineNo)
        {
            fs.Position = 2 + (long)charPos * 2;
            bufCharPos = charPos; have = 0; at = 0;
            Valid = true;
            nextRecord = record; nextPlace = place; nextLineNo = lineNo;
            lastMeta = false;
            Record = -1; CharPos = -1; Line = null;
        }

        bool Fill()
        {
            if (at < have) return true;
            bufCharPos += have; have = 0; at = 0;
            int r = fs.Read(bytes, 0, bytes.Length);
            if (r <= 0) return false;
            if ((r & 1) != 0) { int r2 = fs.Read(bytes, r, 1); if (r2 > 0) r += r2; }
            BytesRead += r;
            have = Encoding.Unicode.GetChars(bytes, 0, r & ~1, chars, 0);
            return true;
        }

        // 次の行を読む（メタ情報の行は場所を進めて飛ばす）。記録が無くなれば false
        bool NextRecord()
        {
            StringBuilder sb = new StringBuilder();
            while (true)
            {
                if (!Fill()) { Valid = false; return false; }
                sb.Length = 0;
                long start = bufCharPos + at;
                bool ended = false;
                while (!ended)
                {
                    if (!Fill()) break;
                    int i = Array.IndexOf(chars, '\n', at, have - at);
                    if (i < 0) { sb.Append(chars, at, have - at); at = have; }
                    else { sb.Append(chars, at, i - at); at = i + 1; ended = true; }
                }
                if (sb.Length > 0 && sb[sb.Length - 1] == '\r') sb.Length--;
                if (sb.Length > 0 && sb[0] == '\u001E')
                {
                    if (!lastMeta) { nextPlace++; nextLineNo = 1; }
                    lastMeta = true;
                    if (!ended) { Valid = false; return false; }
                    continue;
                }
                lastMeta = false;
                Record = nextRecord++;
                Place = nextPlace;
                LineNo = nextLineNo++;
                CharPos = (int)start;
                Line = sb.ToString();
                return true;
            }
        }

        public bool AdvanceToRecord(int target)
        {
            if (Record == target && Line != null) return true;
            while (Valid)
            {
                if (!NextRecord()) return false;
                if (Record == target) return true;
                if (Record > target) return false;
            }
            return false;
        }

        public bool AdvanceToPos(int pos)
        {
            if (Line != null && CharPos <= pos && pos < CharPos + Line.Length) return true;
            while (Valid)
            {
                if (!NextRecord()) return false;
                if (CharPos <= pos && pos < CharPos + Line.Length) return true;
                if (CharPos > pos) return false;
            }
            return false;
        }
    }
}
