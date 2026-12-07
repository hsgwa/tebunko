# テストの結果の XML（NUnit）を書く前に、XML 1.0 で使えない文字を見える形に置き換える（tests/run.ps1 が使う）。
# Pester は、テストの名前・-TestCases の値・失敗の文言をそのまま XML に書く。RS（U+001E）などの制御文字や、
# 対になっていないサロゲートが 1 文字でもあると、書く途中で例外になり、テストが全部通っても実行が失敗になる。
# 置き換えるのは結果の XML に書く文字列だけで、テストの合否と件数は変えない。

function protectXmlText {
    # XML 1.0 で使えない文字を \uXXXX（16 進 4 桁）に置き換えた文字列を返す。使える文字・対になったサロゲートはそのまま
    param (
        [string]$text
    )

    if ([string]::IsNullOrEmpty($text)) {
        return $text
    }
    $builder = New-Object System.Text.StringBuilder
    $changed = $false
    $i = 0
    while ($i -lt $text.Length) {
        $c = $text[$i]
        if ($i + 1 -lt $text.Length -and [System.Xml.XmlConvert]::IsXmlSurrogatePair($text[$i + 1], $c)) {
            [void]$builder.Append($c).Append($text[$i + 1])
            $i += 2
            continue
        }
        if ([System.Xml.XmlConvert]::IsXmlChar($c)) {
            [void]$builder.Append($c)
        } else {
            [void]$builder.Append(('\u{0:X4}' -f [int]$c))
            $changed = $true
        }
        $i++
    }
    if ($changed) { return $builder.ToString() }
    return $text
}

function protectResultItemForXml {
    # テストかブロック 1 つの、結果の XML に書く文字列（名前・-TestCases の値・失敗の文言と場所）を置き換える
    param (
        $item
    )

    foreach ($name in @("Name", "ExpandedName", "ExpandedPath")) {
        if ($item.$name -is [string]) { $item.$name = protectXmlText $item.$name }
    }
    $data = $item.PSObject.Properties["Data"]
    if ($null -ne $data -and $data.Value -is [System.Collections.IDictionary]) {
        foreach ($key in @($data.Value.Keys)) {
            $value = $data.Value[$key]
            if ($null -eq $value) { continue }
            # Pester は文字列でない値を [string] にして書く。置き換えが要るときだけ文字列にする
            $text = [string]$value
            $safe = protectXmlText $text
            if (-not [object]::ReferenceEquals($safe, $text)) { $data.Value[$key] = $safe }
        }
    }
    foreach ($record in @($item.ErrorRecord)) {
        if ($null -eq $record) { continue }
        foreach ($note in @("DisplayErrorMessage", "DisplayStackTrace")) {
            $property = $record.PSObject.Properties[$note]
            if ($null -ne $property -and $property.Value -is [string]) { $property.Value = protectXmlText $property.Value }
        }
    }
}

function protectResultForXml {
    # Invoke-Pester の結果（PassThru）の、すべてのブロックとテストを protectResultItemForXml にかける
    param (
        $result
    )

    $pending = New-Object System.Collections.Generic.Queue[object]
    foreach ($container in @($result.Containers)) {
        foreach ($block in @($container.Blocks)) { $pending.Enqueue($block) }
    }
    while ($pending.Count -gt 0) {
        $block = $pending.Dequeue()
        protectResultItemForXml $block
        foreach ($test in @($block.Tests)) { protectResultItemForXml $test }
        foreach ($child in @($block.Blocks)) { $pending.Enqueue($child) }
    }
}
