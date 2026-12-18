// PoC: ビルドと読み込みの確かめに使う C# のソース（製品のコードではない）。
// build.ps1 が、このファイルと、メソッドを足して大きさをそろえるソース（生成）・版の印のソース（生成）をまとめて csc.exe でビルドする。
// 日本語のコメントを入れているのは、-codepage:65001 で読めることも確かめるため。
using System;
using System.Collections.Generic;

namespace TebunkoPoc
{
    public static class NativeCore
    {
        // 版の印（AssemblyInformationalVersion）を読み込んだ側から返す
        public static string Version()
        {
            object[] attributes = typeof(NativeCore).Assembly.GetCustomAttributes(typeof(System.Reflection.AssemblyInformationalVersionAttribute), false);
            if (attributes.Length == 0) return "";
            return ((System.Reflection.AssemblyInformationalVersionAttribute)attributes[0]).InformationalVersion;
        }

        // 本文の中の語の位置を、序数の比べで探す（照合の形の見本）
        public static int[] FindAll(string text, string word)
        {
            List<int> hits = new List<int>();
            if (string.IsNullOrEmpty(text) || string.IsNullOrEmpty(word)) return hits.ToArray();
            int start = 0;
            while (start <= text.Length - word.Length)
            {
                int found = text.IndexOf(word, start, StringComparison.Ordinal);
                if (found < 0) break;
                hits.Add(found);
                start = found + 1;
            }
            return hits.ToArray();
        }
    }
}
