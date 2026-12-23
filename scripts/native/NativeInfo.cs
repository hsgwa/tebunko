// tebunko.core.dll の口の版（C# の部品の入口）。
//
// C# の部品は、件数ぶん回る計算だけを受け持つ（docs/design/structure/native.md）。入力と出力は素の値と、ここで定義する入れ物だけで、
// 取り込み一覧・ジャーナル・ログ・設定・画面・レジストリ・ネットワークには触らない。状態（静的な変数への書き込み）も持たない。
//
// ビルドは scripts\native\build.ps1 が、Windows に入っている .NET Framework の csc.exe で行う（C# 5 の範囲で書く）。
// 版の情報（AssemblyInformationalVersion にソースの SHA-256）は、ビルドのときに build.ps1 が別のファイルで足す。
// DLL を使うかを決めて読み込むのは scripts\tebunko\core\native.ps1 の getNativeCore だけ。
namespace Tebunko.Native
{
    public static class NativeInfo
    {
        // 口の版。scripts\tebunko\core\native.ps1 の $script:nativeContract と同じ値のときだけ DLL を使う
        // （ソースのハッシュの印と二重の守り）。公開の型・メソッド・項目の意味を、前と互換の無い形に変えたら 1 つ上げる
        public static int Contract
        {
            get { return 11; }
        }
    }
}
