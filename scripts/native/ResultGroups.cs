// 検索のヒットを、元のファイルの見出しに分ける部品（T7 結果の表の見出し分け。docs/design/structure/native.md「結果の表の見出し分け（T7）」）。
//
// 画面の結果の取り込み（scripts\tebunko\ui\search\search_session.ps1 の pumpSearch）が、受け渡しの列（Queue）に届いたヒットを、
// 見出し（FileGroup）の Runs（場所ごとのまとまり）に貯める繰り返しを受け持つ。見出しの中身と並びは、PowerShell の繰り返しと同じになる
// （tests\tebunko\ui\search\native_result_groups.Tests.ps1 が、同じヒットを両方の道に流して確かめる）。
//   ・受け持つのは、照合の部品（Matcher）が返すヒット（Hit）だけ。ほかの形（ファイル名検索のヒット・PowerShell の道の照合のヒットなど）が来たら、
//     取り出さずに NeedsScript で返し、残りは PowerShell の繰り返しが取り出す
//   ・1 回に取り出す数は頼みの Limit まで。時間で区切るのは、続けて呼ぶ PowerShell の側
//   ・開いている見出しに足したら、そこで返す（Expanded）。行を作るのは PowerShell
//   ・ファイルの種類・場所の表記の決まりは PowerShell が持つ。頼みの覚え（Kinds・Places）に無い拡張子・場所が来たら、取り出さずに
//     UnknownKind・UnknownPlace で返す。PowerShell が覚えに足して、もう一度呼ぶ（C# から呼び返さない）
// 画面の部品（コントロール）には触らない。呼ぶのは画面のスレッドだけ（取り出す側は 1 つ）。
using System;
using System.Collections;
using System.Collections.Concurrent;
using System.Collections.Generic;
using System.ComponentModel;
using System.Globalization;
using System.Text.RegularExpressions;

namespace Tebunko.Native
{
    // 結果の表の見出し。項目とメソッドの名前・意味は、PowerShell の class FileGroup（scripts\tebunko\ui\search\result_types.ps1）と同じ（説明はそちらに置く）。
    // 表（WPF）のバインドはプロパティだけを読むので、ほかの入れ物と違って、プロパティと変更の知らせを持つ
    public sealed class FileGroup : INotifyPropertyChanged
    {
        private readonly HashSet<string> locations = new HashSet<string>();
        private readonly List<string> labels = new List<string>();

        public event PropertyChangedEventHandler PropertyChanged;

        public FileGroup()
        {
            IsFileHeader = true;
            Runs = new List<object>();
            RunStarts = new List<int>();
            Rows = new List<object>();
            ShownRows = new List<object>();
        }

        public bool IsFileHeader { get; set; }
        public int Order { get; set; }
        public string Book { get; set; }
        public string RelDir { get; set; }
        public string FullPath { get; set; }
        public string BookDisplay { get; set; }
        public string RelDirDisplay { get; set; }
        public string FullPathDisplay { get; set; }
        public string AppKind { get; set; }
        public string LocationText { get; set; }
        public string LocationPrefix { get; set; }
        public bool IsExpanded { get; set; }
        public int ShownCount { get; set; }
        public bool IngestFailed { get; set; }
        public List<object> Runs { get; set; }
        public List<int> RunStarts { get; set; }
        public int HitCount { get; set; }
        public int RowRun { get; set; }
        public List<object> Rows { get; set; }
        public List<object> ShownRows { get; set; }
        public bool InView { get; set; }
        public int DisplayedCount { get; set; }
        public int RowLimit { get; set; }
        public int[] HitOrder { get; set; }
        public object SortValue { get; set; }
        public object MoreRow { get; set; }
        public bool MoreInView { get; set; }
        public bool IsMoreRow { get; set; }

        public void Raise(string name)
        {
            PropertyChangedEventHandler handler = PropertyChanged;
            if (handler != null)
            {
                handler(this, new PropertyChangedEventArgs(name));
            }
        }

        public bool AddLocation(string location)
        {
            return locations.Add(location ?? "");
        }

        internal bool HasLocation(string location)
        {
            return locations.Contains(location);
        }

        public bool AddLabel(string label)
        {
            if (labels.Contains(label))
            {
                return false;
            }
            labels.Add(label);
            return true;
        }

        public string[] GetLocations()
        {
            return labels.ToArray();
        }

        public void SetLocationText(string text, string prefix)
        {
            LocationPrefix = prefix;
            LocationText = text;
            Raise("LocationPrefix");
            Raise("LocationText");
        }

        public void SetExpanded(bool value)
        {
            if (IsExpanded == value)
            {
                return;
            }
            IsExpanded = value;
            Raise("IsExpanded");
        }

        public void SetCount(int count)
        {
            if (ShownCount == count)
            {
                return;
            }
            ShownCount = count;
            Raise("ShownCount");
        }
    }

    // 頼み。検索ごとに 1 つ作り、続けて渡す（Kinds・Places は、その検索の間の覚え）
    public sealed class ResultGroupRequest
    {
        public int Contract;
        // 受け渡しの列と、画面が持つ見出しの一覧（元のファイルのフルパス → 見出し・見つかった順・まだ表に反映していない見出し）。見出しはここに足す
        public ConcurrentQueue<object> Queue;
        public Dictionary<string, object> Groups;
        public List<object> Order;
        public HashSet<object> Dirty;
        // 1 回に取り出すヒットの数の上限
        public int Limit;
        // 新しい見出しを開いておくかと、そのときに付ける行の上限
        public bool ExpandNew;
        public int ExpandRowLimit;
        // 画面に出す文字列で置き換える文字（正規表現）と、置き換え後の文字
        public string DisplayControlPattern;
        public string DisplayReplacement;
        // 場所が 2 か所以上のときの要約（{0} = 最初の場所、{1} = 残りの数）と、件数の前に付ける形（{0} = 要約）
        public string LocationsFormat;
        public string PrefixFormat;
        // 拡張子（最後の . から後ろ）→ 種類と、種類|場所 → 場所の表記。呼ぶ側が足す
        public Dictionary<string, string> Kinds = new Dictionary<string, string>(StringComparer.OrdinalIgnoreCase);
        public Dictionary<string, string> Places = new Dictionary<string, string>(StringComparer.OrdinalIgnoreCase);
    }

    public sealed class ResultGroupAnswer
    {
        // 取り出したヒットの数
        public int Taken;
        // 列の先頭が、この部品の受け持たない形（取り出していない）
        public bool NeedsScript;
        // 覚えに無い拡張子・場所の鍵（取り出していない。無ければ null）と、そのファイル名・種類・場所
        public string UnknownKind;
        public string UnknownPlace;
        public string Book;
        public string Kind;
        public string Location;
        // 開いている見出しに足した（呼ぶ側が行を作る）。無ければ null
        public FileGroup Expanded;
    }

    public static class ResultGrouper
    {
        public static ResultGroupAnswer Group(ResultGroupRequest request)
        {
            if (request.Contract != NativeInfo.Contract)
            {
                throw new ArgumentException("口の版が違います。");
            }
            return new ResultGroupRun(request).Run();
        }
    }

    // 1 回の呼び出しの間の状態
    internal sealed class ResultGroupRun
    {
        private readonly ResultGroupRequest request;
        private readonly Regex displayControl;
        private readonly ResultGroupAnswer answer = new ResultGroupAnswer();

        public ResultGroupRun(ResultGroupRequest request)
        {
            this.request = request;
            displayControl = new Regex(request.DisplayControlPattern);
        }

        public ResultGroupAnswer Run()
        {
            object item;
            while (answer.Taken < request.Limit && answer.Expanded == null && request.Queue.TryPeek(out item))
            {
                Hit hit = item as Hit;
                // 行番号が 0 で場所の無いヒットは、ファイル名のヒット（まとまりに足す項目が違う）
                if (hit == null || (hit.LineNumber == 0 && string.IsNullOrEmpty(hit.Location)))
                {
                    answer.NeedsScript = true;
                    break;
                }
                if (!Add(hit))
                {
                    break;
                }
                request.Queue.TryDequeue(out item);
                answer.Taken++;
            }
            return answer;
        }

        // ヒットを見出しに足す。覚えに無いもの・受け持たないものがあれば、何も変えずに false
        private bool Add(Hit hit)
        {
            string book = hit.Book ?? "";
            string relDir = hit.RelDir ?? "";
            string location = hit.Location ?? "";
            string key = hit.Root + "\\" + relDir + "\\" + book;
            object found;
            FileGroup group = null;
            if (request.Groups.TryGetValue(key, out found))
            {
                group = found as FileGroup;
                if (group == null)
                {
                    answer.NeedsScript = true;
                    return false;
                }
            }
            string kind;
            string place = null;
            if (!FindKind(group, book, out kind) || ((group == null || !group.HasLocation(location)) && !FindPlace(book, kind, location, out place)))
            {
                return false;
            }
            if (group == null)
            {
                group = NewGroup(key, relDir, book, kind);
            }
            AddToRun(group, hit, location);
            group.HitCount++;
            if (group.AddLocation(location))
            {
                AddPlace(group, place);
            }
            request.Dirty.Add(group);
            if (group.IsExpanded)
            {
                answer.Expanded = group;
            }
            return true;
        }

        private bool FindKind(FileGroup group, string book, out string kind)
        {
            if (group != null)
            {
                kind = group.AppKind;
                return true;
            }
            int dot = book.LastIndexOf('.');
            string extension = dot < 0 ? "" : book.Substring(dot);
            if (request.Kinds.TryGetValue(extension, out kind))
            {
                return true;
            }
            answer.UnknownKind = extension;
            answer.Book = book;
            return false;
        }

        private bool FindPlace(string book, string kind, string location, out string place)
        {
            string key = kind + "|" + location;
            if (request.Places.TryGetValue(key, out place))
            {
                return true;
            }
            answer.UnknownPlace = key;
            answer.Book = book;
            answer.Kind = kind;
            answer.Location = location;
            return false;
        }

        // 見出しの最後のまとまりと同じ本文インデックスのファイル・同じ場所なら、そこに足す（分けたファイルの塊はまたがない）。違えば新しいまとまりにする
        private static void AddToRun(FileGroup group, Hit hit, string location)
        {
            Hashtable tail = group.Runs.Count > 0 ? group.Runs[group.Runs.Count - 1] as Hashtable : null;
            List<int> numbers = tail == null ? null : tail["LineNumbers"] as List<int>;
            List<string> lines = tail == null ? null : tail["Lines"] as List<string>;
            if (numbers == null || lines == null || !Same(tail["Location"], location) || !Same(tail["RelPath"], hit.RelPath))
            {
                numbers = new List<int>();
                lines = new List<string>();
                // まとまりの形は、PowerShell の繰り返しが作るもの（@{ … }。名前の大文字と小文字を区別しない）と同じ
                tail = new Hashtable(StringComparer.OrdinalIgnoreCase);
                tail["Root"] = hit.Root;
                tail["RelPath"] = hit.RelPath;
                tail["RelDir"] = hit.RelDir;
                tail["FileName"] = hit.FileName;
                tail["Book"] = hit.Book;
                tail["Location"] = hit.Location;
                tail["LineNumbers"] = numbers;
                tail["Lines"] = lines;
                group.RunStarts.Add(group.HitCount);
                group.Runs.Add(tail);
            }
            numbers.Add(hit.LineNumber);
            lines.Add(hit.Line);
        }

        private static bool Same(object value, string text)
        {
            return string.Equals(value == null ? "" : value.ToString(), text ?? "", StringComparison.Ordinal);
        }

        private string Display(string text)
        {
            return displayControl.Replace(text, request.DisplayReplacement);
        }

        private FileGroup NewGroup(string key, string relDir, string book, string kind)
        {
            FileGroup group = new FileGroup();
            group.Order = request.Order.Count;
            group.Book = book;
            group.RelDir = relDir;
            group.FullPath = key;
            group.BookDisplay = Display(book);
            group.RelDirDisplay = Display(relDir);
            group.FullPathDisplay = Display(key);
            group.AppKind = kind;
            group.IsExpanded = request.ExpandNew;
            if (request.ExpandNew)
            {
                group.RowLimit = request.ExpandRowLimit;
            }
            request.Groups[key] = group;
            request.Order.Add(group);
            return group;
        }

        // 見出しに、初めてヒットした場所の表記を足し、要約を作り直す（result_list.ps1 の addFileGroupLocation と同じ）
        private void AddPlace(FileGroup group, string place)
        {
            if (!group.AddLabel(place))
            {
                return;
            }
            string first = "";
            int count = 0;
            foreach (string label in group.GetLocations())
            {
                if (string.IsNullOrEmpty(label))
                {
                    continue;
                }
                if (count == 0)
                {
                    first = label;
                }
                count++;
            }
            string text = first;
            string prefix = "";
            if (count > 1)
            {
                text = string.Format(CultureInfo.InvariantCulture, request.LocationsFormat, first, count - 1);
                prefix = string.Format(CultureInfo.InvariantCulture, request.PrefixFormat, text);
            }
            group.SetLocationText(Display(text), Display(prefix));
        }
    }
}
