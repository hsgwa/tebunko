// PoC: 取り込みの計測（tools/poc/ingest）で使う、時間の数え方の小さな道具。
//   ThreadCpuMs … 呼んだスレッドの CPU 時間（ミリ秒。カーネル + ユーザー）。司令のスレッドが実際に働いた時間を見るため
//   SystemTimes … 機械全体の CPU 時間（アイドル・カーネル・ユーザー。ミリ秒。カーネルはアイドルを含む）。並列の度合いを見るため
using System;
using System.Runtime.InteropServices;

namespace PocIngest {

public static class Clock {
    [DllImport("kernel32.dll")] static extern IntPtr GetCurrentThread();
    [DllImport("kernel32.dll", SetLastError = true)] static extern bool GetThreadTimes(IntPtr thread, out long creation, out long exit, out long kernel, out long user);
    [DllImport("kernel32.dll", SetLastError = true)] static extern bool GetSystemTimes(out long idle, out long kernel, out long user);

    public static double ThreadCpuMs() {
        long c, e, k, u;
        if (!GetThreadTimes(GetCurrentThread(), out c, out e, out k, out u)) return -1;
        return (k + u) / 10000.0;
    }

    // [アイドル, カーネル（アイドルを含む）, ユーザー]
    public static double[] SystemTimes() {
        long i, k, u;
        if (!GetSystemTimes(out i, out k, out u)) return new double[] { -1, -1, -1 };
        return new double[] { i / 10000.0, k / 10000.0, u / 10000.0 };
    }
}
}
