# 画面層の作りの決まりを構文木で数える部品（tools\gui_structure.ps1）のテスト。$TestDrive の小さな見本で、数えるものと数えないものを確かめる
BeforeAll {
    . "$PSScriptRoot\..\..\tools\gui_structure.ps1"

    # 見本の scripts フォルダを作って解析する（<相対パス> = <本文> の表から）
    function newSampleStructure {
        param (
            [hashtable]$files,
            [hashtable]$rootFileAreas = @{}
        )

        $root = Join-Path $TestDrive ([guid]::NewGuid().ToString("N"))
        foreach ($key in $files.Keys) {
            $path = Join-Path $root $key
            New-Item -ItemType Directory -Force -Path (Split-Path $path -Parent) | Out-Null
            [System.IO.File]::WriteAllText($path, $files[$key], (New-Object System.Text.UTF8Encoding($false)))
        }
        return newGuiStructure $root -rootFileAreas $rootFileAreas
    }

    # 見本の 1 つのファイルの事実（Path で引く）
    function fileOf {
        param ($structure, [string]$path)

        return @($structure.Files | Where-Object { $_.Path -eq $path })[0]
    }
}

Describe "ファイルの分け方（画面層・組み立て・領域）" -Tag Unit {
    BeforeAll {
        $script:structure = newSampleStructure @{
            "tebunko/gui.ps1"                 = '. "$PSScriptRoot\ui\gui_main.ps1"'
            "tebunko/ui/gui_main.ps1"         = 'function startGui { . ([WildcardPattern]::Escape("$TebunkoDir\ui\shell\screens.ps1")); . ([WildcardPattern]::Escape("$TebunkoDir\..\shared\ui\late.ps1")); function inner { . "$TebunkoDir\ui\search\bar.ps1" } }'
            "tebunko/ui/shell/screens.ps1"    = '. "$TebunkoDir\ui\search\bar.ps1"'
            "tebunko/ui/search/bar.ps1"       = 'function showBar { 1 }'
            "tebunko/ui/search/bar_view.ps1"  = 'function getBarView { 1 }'
            "tebunko/ui/index/index_types.ps1" = 'class Row { [string]$Name }'
            "tebunko/ui/extra.ps1"            = 'function extra { 1 }'
            "shared/ui/shell.ps1"             = 'function setStatus { 1 }'
            "shared/ui/late.ps1"              = '$late = 1'
            "shared/ui/types.ps1"             = 'class Base { }'
            "tebunko/core/paths.ps1"          = 'function getPath { 1 }'
        } @{ "gui_main.ps1" = "shell"; "gone.ps1" = "index" }
    }

    It "<path> は、画面層 = <screen>・組み立て = <assembly>・領域 = <area>" -TestCases @(
        @{ path = "tebunko/gui.ps1"; screen = $false; assembly = $true; area = "" }
        @{ path = "tebunko/ui/gui_main.ps1"; screen = $true; assembly = $false; area = "shell" }
        @{ path = "tebunko/ui/shell/screens.ps1"; screen = $true; assembly = $true; area = "shell" }
        @{ path = "shared/ui/late.ps1"; screen = $true; assembly = $true; area = "shell" }
        @{ path = "tebunko/ui/search/bar.ps1"; screen = $true; assembly = $false; area = "search" }
        @{ path = "tebunko/ui/search/bar_view.ps1"; screen = $false; assembly = $false; area = "search" }
        @{ path = "tebunko/ui/index/index_types.ps1"; screen = $false; assembly = $false; area = "index" }
        @{ path = "shared/ui/types.ps1"; screen = $false; assembly = $false; area = "shell" }
        @{ path = "tebunko/ui/extra.ps1"; screen = $true; assembly = $false; area = "?" }
        @{ path = "shared/ui/shell.ps1"; screen = $true; assembly = $false; area = "shell" }
        @{ path = "tebunko/core/paths.ps1"; screen = $false; assembly = $false; area = "" }
    ) {
        $file = fileOf $script:structure $path
        $file.InScreenLayer | Should -Be $screen
        $file.IsAssembly | Should -Be $assembly
        $file.Area | Should -Be $area
    }

    It "ui の直下のファイルと領域の表の食い違いを、両方の向きで返す" {
        @(findGuiRootFileAreaProblems $script:structure) | Should -Be @("tebunko/ui/extra.ps1（領域の表に無い）", "gone.ps1（表にあるが、ui の直下に無い）")
    }

    It "構文エラーのファイルがあると止まる" {
        { newSampleStructure @{ "tebunko/ui/bad.ps1" = 'function broken {' } } | Should -Throw "*構文エラー*tebunko/ui/bad.ps1*"
    }

    It "クラスの親の型が見つからないだけなら、止まらない" {
        { newSampleStructure @{ "tebunko/ui/row_types.ps1" = 'class Row : Missing { }' } } | Should -Not -Throw
    }
}

Describe "いちばん外側の文・組み立てのファイルに残るもの" -Tag Unit {
    BeforeAll {
        $script:structure = newSampleStructure @{
            "tebunko/ui/gui_main.ps1"        = 'function startGui { . "$TebunkoDir\ui\shell\wire.ps1" }'
            "tebunko/ui/shell/wire.ps1"      = '$script:closing = $false; function onClose { 1 }; $window.Add_Closing({ onClose }); $window.AddHandler($event, $handler)'
            "tebunko/ui/search/clean.ps1"    = 'function a { $x = 1 }; class B { }'
            "tebunko/ui/search/dirty.ps1"    = '$script:state = 1; function a { 1 }; $ui.Button.Add_Click({ a })'
            "tebunko/ui/search/dirty_view.ps1" = '$limit = 10'
        }
    }

    It "関数とクラスの定義でない文がある画面層のファイルだけを、文の数つきで返す（判断層・組み立てのファイルは返さない）" {
        @(findGuiTopLevelStatements $script:structure) | Should -Be @("tebunko/ui/search/dirty.ps1（2 文）")
    }

    It "組み立てのファイルに残る関数・`$script: の代入・イベントの登録を数える" {
        $left = @(findGuiAssemblyLeftovers $script:structure)
        $left.Count | Should -Be 1
        $left[0].Path | Should -Be "tebunko/ui/shell/wire.ps1"
        $left[0].Functions | Should -Be 1
        $left[0].States | Should -Be 1
        $left[0].Events | Should -Be 2
    }
}

Describe "関数とハンドラが読む修飾なしの変数" -Tag Unit {
    It "<name>" -TestCases @(
        @{ name = "ほかの関数のローカルを読むと返す"; expected = 'tebunko/ui/search/a.ps1:useIt $limit'
            code = 'function initIt { $limit = 5 }; function useIt { return $limit }' }
        @{ name = "いちばん外側のハンドラが、ほかの関数のローカルを読むと返す"; expected = 'tebunko/ui/search/a.ps1:ハンドラ（1 行目） $limit'
            code = '$ui.Button.Add_Click({ $limit }); function initIt { $limit = 5 }' }
        @{ name = "同じ関数の代入・引数・foreach の変数は返さない"; expected = ''
            code = 'function useIt { param ($given) $made = 1; foreach ($item in $given) { $item + $made } }' }
        @{ name = "関数の中のスクリプトブロックが、その関数のローカルを読むのは返さない"; expected = ''
            code = 'function useIt { $made = 1; $block = { $made }; & $block }' }
        @{ name = "自動変数・`$script: で作る名前・修飾付きの変数は返さない"; expected = ''
            code = 'function initIt { $script:state = 1 }; function useIt { $_; $args; $state; $script:other; $env:TEMP; $global:x }' }
        @{ name = "`$a.b = … は `$a を作らないので、ほかで作っていなければ返す"; expected = 'tebunko/ui/search/a.ps1:useIt $holder'
            code = 'function useIt { $holder.Value = 1 }' }
    ) {
        $structure = newSampleStructure @{ "tebunko/ui/search/a.ps1" = $code }
        (@(findGuiUnresolvedReads $structure) -join ", ") | Should -Be $expected
    }

    It "startGui の本体・組み立てのファイル・ほかのファイルのいちばん外側で作る名前は返さない（startGui の中の関数のローカルは返す）" {
        $structure = newSampleStructure @{
            "tebunko/ui/gui_main.ps1"     = 'function startGui { param ($TebunkoDir) $ui = @{}; . "$TebunkoDir\ui\shell\wire.ps1"; function inner { $hidden = 1 } }'
            "tebunko/ui/shell/wire.ps1"   = '$brush = 1'
            "tebunko/core/settings.ps1"   = 'param ($given) ${settingsFile} = "a"'
            "tebunko/ui/search/a.ps1"     = 'function useIt { $ui; $TebunkoDir; $brush; $settingsFile; $given; $hidden }'
        }
        @(findGuiUnresolvedReads $structure) | Should -Be @('tebunko/ui/search/a.ps1:useIt $hidden')
    }
}

Describe "`$script: の状態の持ち主" -Tag Unit {
    BeforeAll {
        $script:structure = newSampleStructure @{
            "tebunko/ui/search/owner.ps1" = '$script:hits = @(); function initOwnerState { $script:filter = "" }; function addHit { $script:hits += 1; $script:late = 1 }'
            "tebunko/ui/search/other.ps1" = 'function readHits { $script:hits.Count; $script:hits = @(); $script:filter; $script:late; $script:workspace = 1 }; $ui.Button.Add_Click({ $script:clicked = 1 })'
            "tebunko/ui/index/twice_a.ps1" = '$script:both = 1'
            "tebunko/ui/index/twice_b.ps1" = '$script:both = 2'
            "tebunko/ui/search/owner_view.ps1" = 'function getView { $script:hits }'
            "tebunko/core/paths.ps1"      = '$script:workspace = ""'
        }
    }

    It "持ち主（いちばん外側か init…State で作るファイル）でないファイルの参照を、名前とファイルごとに数える" {
        $refs = @(findGuiNonOwnerStateRefs $script:structure | ForEach-Object { "$($_.Name) <- $($_.Path): $($_.Count)（持ち主 $($_.Owner)）" })
        $refs | Should -Be @(
            "filter <- tebunko/ui/search/other.ps1: 1（持ち主 tebunko/ui/search/owner.ps1）"
            "hits <- tebunko/ui/search/other.ps1: 2（持ち主 tebunko/ui/search/owner.ps1）"
        )
    }

    It "持ち主のファイルが 2 つ以上ある状態を返す" {
        @(findGuiMultiOwnerStates $script:structure) | Should -Be @("both（tebunko/ui/index/twice_a.ps1・tebunko/ui/index/twice_b.ps1）")
    }

    It "関数・ハンドラの中で初めて作る状態を返す（持ち主がある名前と、画面層でないファイルが作る名前は返さない）" {
        @(findGuiFunctionCreatedStates $script:structure) | Should -Be @("clicked（tebunko/ui/search/other.ps1）", "late（tebunko/ui/search/owner.ps1）")
    }
}

Describe "領域をまたぐ呼び出し" -Tag Unit {
    BeforeAll {
        $script:structure = newSampleStructure @{
            "tebunko/ui/search/bar.ps1"        = 'function runSearch { isIndexing; setStatus "a"; getIndexView; showBar; localOnly }; function showBar { 1 }; function localOnly { 1 }'
            "tebunko/ui/index/list.ps1"        = 'function isIndexing { 1 }; function reload { runSearch; isIndexing }; function localOnly { 2 }'
            "tebunko/ui/index/list_view.ps1"   = 'function getIndexView { 1 }'
            "tebunko/ui/shell/status.ps1"      = 'function setStatus { 1 }; function tick { isIndexing }'
            "tebunko/ui/settings/settings.ps1" = 'class Holder { [void] runSearch() { } }; function apply { reload }'
        }
    }

    It "画面層の別の領域の関数を呼ぶ所を返す（同じ領域・判断層の関数・自分のファイルにもある名前・クラスのメソッドは数えない）" {
        $calls = @(findGuiCrossAreaCalls $script:structure | ForEach-Object { "$($_.FromArea)>$($_.ToArea) $($_.Function)" } | Sort-Object)
        $calls | Should -Be @("index>search runSearch", "search>index isIndexing", "search>shell setStatus", "settings>index reload", "shell>index isIndexing")
    }

    It "画面どうしの呼び出しは、枠（shell）が関わるものを除く" {
        $calls = @(findGuiScreenToScreenCalls $script:structure | ForEach-Object { "$($_.From) -> $($_.To)（$($_.Function)）" } | Sort-Object)
        $calls | Should -Be @(
            "tebunko/ui/index/list.ps1 -> tebunko/ui/search/bar.ps1（runSearch）"
            "tebunko/ui/search/bar.ps1 -> tebunko/ui/index/list.ps1（isIndexing）"
            "tebunko/ui/settings/settings.ps1 -> tebunko/ui/index/list.ps1（reload）"
        )
    }
}

Describe "`$ui の名前" -Tag Unit {
    BeforeAll {
        $files = @{
            "tebunko/ui/gui_main.ps1"      = 'function startGui { $ui = @{}; . "$TebunkoDir\ui\shell\regions.ps1" }'
            "tebunko/ui/shell/regions.ps1" = '$bannerNames = @("NoticeText"); $regions = @(@{ File = "a.xaml"; Slot = "Host"; Names = @("SearchButton", "Missing") }, @{ File = "b.xaml"; Prefix = "Index"; Names = $bannerNames }); foreach ($name in @("Host")) { $ui[$name] = $window.FindName($name) }'
            "tebunko/ui/search/bar.ps1"    = '$ui.Made = 1; $ui["Keyed"] = 2; $other = @{ Names = @("NotUi") }; function useIt { $ui.SearchButton.Add_Click({ }); $ui.IndexNoticeText; $ui.Host; $ui.Made; $ui.Keyed; $ui.Typo; $ui.NotUi; $ui.Keys; $ui.ContainsKey("x"); $list.ToArray() }'
        }
        $script:structure = newSampleStructure $files
        [System.IO.File]::WriteAllText((Join-Path $script:structure.Root "a.xaml"), '<Grid x:Name="Host"><Button x:Name="SearchButton" /><TextBlock x:Name="NoticeText" /></Grid>')
    }

    It "`$ui に入れる所が無い名前を返す（領域の表・Prefix・foreach の並び・直接の代入で入れた名前、hashtable の持ち物とメソッドは返さない）" {
        @(findGuiUnknownUiNames $script:structure) | Should -Be @("NotUi（tebunko/ui/search/bar.ps1）", "Typo（tebunko/ui/search/bar.ps1）")
    }

    It "FindName で入れる名前のうち、XAML に x:Name が無いものを返す（Prefix は外して比べ、直接の代入で入れた名前は見ない）" {
        @(findGuiUiNamesNotInXaml $script:structure) | Should -Be @("Missing")
    }
}
