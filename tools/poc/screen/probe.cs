// PoC（画面の分の内訳）: 画面のスレッドの Dispatcher が、優先度ごとに仕事に使った時間を足し合わせる。
// 壁の時間から仕事の合計を引いた残りが、何もしていない時間（タイマーの待ちなど）。
// screen_hook.ps1 が Add-Type で読み込み、検索の 1 回目の pumpSearch で Start、総数の描画で Stop する。
using System;
using System.Collections.Generic;
using System.Diagnostics;
using System.Windows.Threading;

public static class PocDispatcherProbe
{
    static Dispatcher dispatcher;
    static bool running;
    static long startTicks;
    static long stopTicks;
    static int depth;
    static long opStart;
    static DispatcherPriority opPriority;
    static readonly Dictionary<DispatcherPriority, double> busy = new Dictionary<DispatcherPriority, double>();
    static readonly Dictionary<DispatcherPriority, int> count = new Dictionary<DispatcherPriority, int>();

    public static void Start(Dispatcher d)
    {
        if (dispatcher == null)
        {
            dispatcher = d;
            d.Hooks.OperationStarted += OnStarted;
            d.Hooks.OperationCompleted += OnCompleted;
            d.Hooks.OperationAborted += OnCompleted;
        }
        busy.Clear();
        count.Clear();
        depth = 0;
        startTicks = Stopwatch.GetTimestamp();
        running = true;
    }

    public static void Stop()
    {
        stopTicks = Stopwatch.GetTimestamp();
        running = false;
    }

    static void OnStarted(object sender, DispatcherHookEventArgs e)
    {
        if (!running) return;
        depth++;
        if (depth == 1)
        {
            opStart = Stopwatch.GetTimestamp();
            opPriority = e.Operation.Priority;
        }
    }

    static void OnCompleted(object sender, DispatcherHookEventArgs e)
    {
        if (!running || depth == 0) return;
        depth--;
        if (depth == 0)
        {
            double ms = (Stopwatch.GetTimestamp() - opStart) * 1000.0 / Stopwatch.Frequency;
            double v;
            busy.TryGetValue(opPriority, out v);
            busy[opPriority] = v + ms;
            int c;
            count.TryGetValue(opPriority, out c);
            count[opPriority] = c + 1;
        }
    }

    static double Get(DispatcherPriority p) { double v; busy.TryGetValue(p, out v); return v; }
    static int GetCount(DispatcherPriority p) { int v; count.TryGetValue(p, out v); return v; }

    // "壁ms=.. 仕事ms=.. 待ちms=.. 背景ms=.. 描画ms=.. 入力ms=.. そのほかms=.. 描画回数=.."
    public static string Report()
    {
        var inv = System.Globalization.CultureInfo.InvariantCulture;
        double wall = (stopTicks - startTicks) * 1000.0 / Stopwatch.Frequency;
        double total = 0;
        foreach (var v in busy.Values) total += v;
        double background = Get(DispatcherPriority.Background);
        double render = Get(DispatcherPriority.Render);
        double input = Get(DispatcherPriority.Input);
        double other = total - background - render - input;
        return string.Format(inv, "壁ms={0:0.0} 仕事ms={1:0.0} 待ちms={2:0.0} 背景ms={3:0.0} 描画ms={4:0.0} 入力ms={5:0.0} そのほかms={6:0.0} 描画回数={7}",
            wall, total, wall - total, background, render, input, other, GetCount(DispatcherPriority.Render));
    }
}
