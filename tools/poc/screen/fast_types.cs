// PoC（画面の移し方を速くする形）: 結果の表の見出し（FileGroup）を C# の型にし、検索のヒットを見出しに分ける処理（pumpSearch の中の繰り返し）と、
// 見出しを表に足す処理（flushResults の閉じた見出しの分）を C# で行う。
// 写したツールの result_types.ps1 から PowerShell の class FileGroup を外し、その前にこれを Add-Type で読み込む（measure_screen.ps1 が写しにだけ行う）。
// メンバーの名前と型は PowerShell の class FileGroup と同じ（画面の XAML の Binding と、result_list.ps1 などの呼び出しがそのまま動く）。
// 製品に写すときは作り直す（C# 5 で書く。Windows PowerShell 5.1 の Add-Type の csc のため）。
using System;
using System.Collections;
using System.Collections.Generic;
using System.Collections.Concurrent;
using System.Collections.ObjectModel;
using System.ComponentModel;
using System.Diagnostics;
using System.Management.Automation;
using System.Text.RegularExpressions;

public class FileGroup : INotifyPropertyChanged
{
    public event PropertyChangedEventHandler PropertyChanged;
    public void Raise(string name)
    {
        var h = PropertyChanged;
        if (h != null) h(this, new PropertyChangedEventArgs(name));
    }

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
    public object MoreRow { get; set; }
    public bool MoreInView { get; set; }
    public bool IsMoreRow { get { return false; } }

    readonly HashSet<string> locations = new HashSet<string>();
    readonly List<string> labels = new List<string>();

    public bool AddLocation(string location) { return locations.Add(location ?? ""); }

    public bool AddLabel(string label)
    {
        if (labels.Contains(label)) return false;
        labels.Add(label);
        return true;
    }

    public string[] GetLocations() { return labels.ToArray(); }

    public void SetLocationText(string text)
    {
        LocationText = text;
        Raise("LocationText");
    }

    public void SetLocationText(string text, string prefix)
    {
        LocationPrefix = prefix;
        Raise("LocationPrefix");
        SetLocationText(text);
    }

    public void SetExpanded(bool value)
    {
        if (IsExpanded == value) return;
        IsExpanded = value;
        Raise("IsExpanded");
    }

    public void SetCount(int count)
    {
        if (ShownCount == count) return;
        ShownCount = count;
        Raise("ShownCount");
    }
}

public static class PocPump
{
    // formatDisplayText（shared\core\text.ps1）と同じ並び
    static readonly Regex displayControl = new Regex("[\\x00-\\x1F\\x7F-\\x9F\\u061C\\u200E\\u200F\\u202A-\\u202E\\u2066-\\u2069]");
    static readonly Dictionary<string, string> kindByExtension = new Dictionary<string, string>(StringComparer.OrdinalIgnoreCase);
    static readonly Dictionary<string, string> placeLabels = new Dictionary<string, string>(StringComparer.Ordinal);

    // 種類（getContentIndexFileKind）と場所の表記（getPlace の Place）は、知らない拡張子・場所のときだけ PowerShell に聞いて覚える
    public static ScriptBlock KindOf;   // { param ($book) getContentIndexFileKind $book }
    public static ScriptBlock PlaceOf;  // { param ($book, $location, $kind) (getPlace $book $location $kind).Place }

    public static string Display(string text)
    {
        return displayControl.Replace(text ?? "", "�");
    }

    static string Str(object value) { return value == null ? "" : value.ToString(); }

    static object Get(object item, string name)
    {
        var dict = item as IDictionary;
        if (dict != null) return dict[name];
        var pso = item as PSObject;
        if (pso != null)
        {
            var p = pso.Properties[name];
            return p == null ? null : p.Value;
        }
        return null;
    }

    static string Kind(string book)
    {
        string ext = System.IO.Path.GetExtension(book ?? "");
        string kind;
        if (!kindByExtension.TryGetValue(ext, out kind))
        {
            kind = "";
            foreach (var o in KindOf.Invoke(book)) { if (o != null) kind = Str(o.BaseObject); }
            kindByExtension[ext] = kind;
        }
        return kind;
    }

    static string Place(string book, string location, string kind)
    {
        string key = (kind == "Excel" ? "1|" : "0|") + location;
        string label;
        if (!placeLabels.TryGetValue(key, out label))
        {
            label = "";
            foreach (var o in PlaceOf.Invoke(book, location, kind)) { if (o != null) label = Str(o.BaseObject); }
            placeLabels[key] = label;
        }
        return label;
    }

    // describeFileLocations・getFileHeaderLocationPrefix（result_list_view.ps1）と同じ
    static string Describe(string[] labels)
    {
        string first = "";
        int count = 0;
        foreach (var l in labels) { if (!string.IsNullOrEmpty(l)) { if (count == 0) first = l; count++; } }
        if (count <= 1) return first;
        return first + " ほか " + (count - 1) + " か所";
    }

    static string Prefix(string[] labels)
    {
        int count = 0;
        foreach (var l in labels) { if (!string.IsNullOrEmpty(l)) count++; }
        if (count <= 1) return "";
        return Describe(labels) + " ・ ";
    }

    // pumpSearch の繰り返しと同じ（search_session.ps1）。budgetMs の間だけ Queue から取り、足したヒットの数を返す
    public static int Drain(ConcurrentQueue<object> queue, Dictionary<string, object> fileGroups, List<object> groupList, HashSet<object> dirty,
        int budgetMs, bool expandNew, int expandRowLimit)
    {
        var watch = Stopwatch.StartNew();
        int hits = 0;
        IDictionary last = null;
        FileGroup lastGroup = null;
        object raw;
        while (watch.ElapsedMilliseconds < budgetMs && queue.TryDequeue(out raw))
        {
            object item = raw;
            var pso = item as PSObject;
            if (pso != null && pso.BaseObject is Hashtable) item = pso.BaseObject;
            bool single = !(item is Hashtable);
            string location = Str(Get(item, "Location"));
            string book = Str(Get(item, "Book"));
            string relPath = Str(Get(item, "RelPath"));
            string relDir = Str(Get(item, "RelDir"));
            string root = Str(Get(item, "Root"));
            if (single && last != null && location == Str(last["Location"]) && book == Str(last["Book"]) && relPath == Str(last["RelPath"]) &&
                relDir == Str(last["RelDir"]) && root == Str(last["Root"]))
            {
                ((IList)last["LineNumbers"]).Add(Convert.ToInt32(Get(item, "LineNumber")));
                ((IList)last["Lines"]).Add(Str(Get(item, "Line")));
                lastGroup.HitCount++;
                hits++;
                continue;
            }
            string key = root + "\\" + relDir + "\\" + book;
            object found;
            FileGroup group;
            string kind = Kind(book);
            if (fileGroups.TryGetValue(key, out found))
            {
                group = (FileGroup)found;
            }
            else
            {
                group = new FileGroup();
                group.Order = groupList.Count;
                group.Book = book;
                group.RelDir = relDir;
                group.FullPath = key;
                group.BookDisplay = Display(book);
                group.RelDirDisplay = Display(relDir);
                group.FullPathDisplay = Display(key);
                group.AppKind = kind;
                group.IsExpanded = expandNew;
                if (expandNew) group.RowLimit = expandRowLimit;
                fileGroups[key] = group;
                groupList.Add(group);
            }
            IDictionary tail = group.Runs.Count > 0 ? group.Runs[group.Runs.Count - 1] as IDictionary : null;
            int rowCount;
            if (single && tail != null && Str(tail["Location"]) == location && Str(tail["RelPath"]) == relPath)
            {
                ((IList)tail["LineNumbers"]).Add(Convert.ToInt32(Get(item, "LineNumber")));
                ((IList)tail["Lines"]).Add(Str(Get(item, "Line")));
                rowCount = 1;
            }
            else
            {
                if (single)
                {
                    var t = new Hashtable(StringComparer.OrdinalIgnoreCase);
                    t["Root"] = Get(item, "Root"); t["RelPath"] = Get(item, "RelPath"); t["RelDir"] = Get(item, "RelDir");
                    t["FileName"] = Get(item, "FileName"); t["Book"] = Get(item, "Book"); t["Location"] = Get(item, "Location");
                    var numbers = new List<int>(); numbers.Add(Convert.ToInt32(Get(item, "LineNumber")));
                    var lines = new List<string>(); lines.Add(Str(Get(item, "Line")));
                    t["LineNumbers"] = numbers; t["Lines"] = lines;
                    tail = t;
                }
                else
                {
                    tail = (IDictionary)item;
                }
                rowCount = ((ICollection)tail["Lines"]).Count;
                group.RunStarts.Add(group.HitCount);
                group.Runs.Add(tail);
            }
            last = tail;
            lastGroup = group;
            group.HitCount += rowCount;
            if (group.AddLocation(location))
            {
                if (group.AddLabel(Place(book, location, kind)))
                {
                    var labels = group.GetLocations();
                    group.SetLocationText(Display(Describe(labels)), Display(Prefix(labels)));
                }
            }
            dirty.Add(group);
            hits += rowCount;
        }
        return hits;
    }

    // flushResults のうち、閉じた見出しの分（件数を直し、まだ表に無ければ末尾に足す）。開いた見出しは dirty に残し、PowerShell の flushResults に任せる。
    // 絞り込みが空のときだけ呼ぶ（呼ぶ側が確かめる）。表に足した数を返す
    public static int Flush(HashSet<object> dirty, ObservableCollection<object> items)
    {
        var rest = new List<object>();
        int added = 0;
        foreach (var o in dirty)
        {
            var group = (FileGroup)o;
            if (group.IsExpanded) { rest.Add(o); continue; }
            group.SetCount(group.HitCount);
            if (group.ShownCount == 0) continue;
            if (!group.InView)
            {
                items.Add(group);
                group.InView = true;
                group.DisplayedCount = 0;
                added++;
            }
        }
        dirty.Clear();
        foreach (var o in rest) dirty.Add(o);
        return added;
    }
}
