# PoC（ブランチ poc/hit-class だけ。マージしない）: 検索のヒットを、pscustomobject の代わりに C# のクラスにして、画面・出力・コピーが動くかを確かめる。
# 製品の決まり（scripts\ で Add-Type -TypeDefinition を使わない）に反するのは承知の上（tests\meta\safety.Tests.ps1 が落ちる）。
if (-not ('TebunkoPoc.Hit' -as [type])) {
    Add-Type -TypeDefinition @"
namespace TebunkoPoc
{
    public sealed class Hit
    {
        public string Root { get; set; }
        public string RelPath { get; set; }
        public string RelDir { get; set; }
        public string FileName { get; set; }
        public string Book { get; set; }
        public string Location { get; set; }
        public int LineNumber { get; set; }
        public string Line { get; set; }
    }
}
"@
}
