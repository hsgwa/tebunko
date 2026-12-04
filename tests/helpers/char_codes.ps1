# 名前を文字コードの並びにする（テストの比べ用）。
# Should -Be・-BeExactly・-Contain はカルチャの比べで、ソフトハイフン・ß と ss・NFC と NFD などだけが違う名前を同じとみなすため、
# 名前の順や取り違えを確かめるときは、この形にしてから比べる。

function convertToCharCodes {
    # 文字列（の並び）を「0061 00AD 0062」の形（並びは「|」でつなぐ）にする
    param (
        [AllowEmptyCollection()]
        [string[]]$texts
    )

    return (@($texts | ForEach-Object { (@($_.ToCharArray() | ForEach-Object { "{0:X4}" -f [int]$_ })) -join " " }) -join "|")
}
