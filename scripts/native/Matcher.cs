// 照合（検索の作業 1 つ分）の口の形。
//
// 口は「頼みの入れ物」を 1 つ受け取り、「答えの入れ物」を 1 つ返す（docs/design/structure/native.md「インターフェース」）。
// 項目を足してもメソッドの形が変わらないようにするため。知らない項目は既定の値で動く。
// 中身（本文インデックスを読んで照合する処理）はまだ無い。照合を C# にするときに、項目と処理を足す。
using System;

namespace Tebunko.Native
{
    // 照合の頼み
    public sealed class MatchRequest
    {
        // 口の版（NativeInfo.Contract と同じ値）
        public int Contract;
        // 中止の印（要素 1 つ。0 以外で止める。状態層が立てる）
        public int[] Stop;
    }

    // 照合の答え
    public sealed class MatchResult
    {
        // 中止の印を見て止めたか
        public bool Stopped;
    }

    public static class Matcher
    {
        public static MatchResult Run(MatchRequest request)
        {
            if (request == null)
            {
                throw new ArgumentNullException("request");
            }
            if (request.Contract != NativeInfo.Contract)
            {
                throw new ArgumentException("口の版が違います（頼み " + request.Contract + "・DLL " + NativeInfo.Contract + "）。", "request");
            }
            throw new NotSupportedException("照合は、まだ C# の部品に入っていません。");
        }
    }
}
