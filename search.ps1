# 開いている Excel / Word から文字列を検索する（セル・本文・図形内の文字）
# 文書の変更・保存は行わない
# 保存時の文字コードは「UTF-8（BOM付き）」にすること（BOMなしだと文字化けする）
param(
    [string]$Keyword,
    [string]$Folder
)

$script:Warnings = New-Object System.Collections.Generic.List[string]

# MsoShapeType
$MSO_COMMENT = 4
$MSO_GROUP   = 6
$MSO_TEXT_TYPES = @(1, 2, 5, 17)   # オートシェイプ, 吹き出し, フリーフォーム, テキストボックス

function Test-Match([string]$Text, [string]$Key) {
    return $Text.IndexOf($Key, [StringComparison]::OrdinalIgnoreCase) -ge 0
}

function Get-Snippet([string]$Text, [string]$Key) {
    $t = ($Text -replace '[\x00-\x1F]+', ' ').Trim()
    $k = $Key.Trim()
    $i = $t.IndexOf($k, [StringComparison]::OrdinalIgnoreCase)
    if ($i -lt 0) { $i = 0 }
    $from = [Math]::Max(0, $i - 20)
    $to   = [Math]::Min($t.Length, $i + $k.Length + 20)
    $s = $t.Substring($from, $to - $from)
    if ($from -gt 0) { $s = '…' + $s }
    if ($to -lt $t.Length) { $s += '…' }
    return $s
}

function ConvertTo-Address([int]$Row, [int]$Col) {
    $name = ''
    while ($Col -gt 0) {
        $m = ($Col - 1) % 26
        $name = [string][char](65 + $m) + $name
        $Col = [int](($Col - 1 - $m) / 26)
    }
    return "$name$Row"
}

# 起動中の Office に接続する。起動していなければ $null
function Get-OfficeApp([string]$ProgId, [string]$ProcessName) {
    $procs = @(Get-Process -Name $ProcessName -ErrorAction SilentlyContinue)
    if ($procs.Count -eq 0) { return $null }
    if ($procs.Count -gt 1) {
        $script:Warnings.Add("$ProcessName が $($procs.Count) 個起動しています。検索できるのは接続できた1つだけです。")
    }
    try {
        return [Runtime.InteropServices.Marshal]::GetActiveObject($ProgId)
    } catch {
        $script:Warnings.Add("$ProcessName は起動中ですが接続できません: $($_.Exception.Message)")
        return $null
    }
}

function Add-ProtectedViewWarning($App, [string]$Label) {
    try {
        $n = $App.ProtectedViewWindows.Count
        if ($n -gt 0) {
            $script:Warnings.Add("$Label の保護ビューで開いているファイルが $n 件あります（検索対象外）。「編集を有効にする」を押すと検索できます。")
        }
    } catch { }
}

# ---------- Excel ----------
function Search-ExcelCells($Book, $Sheet, [string]$Key) {
    $used = $Sheet.UsedRange
    $r0 = $used.Row; $c0 = $used.Column
    $rows = $used.Rows.Count; $cols = $used.Columns.Count
    $values = $used.Value2              # 複数セルなら2次元配列、1セルなら単一の値
    $isArray = $values -is [Array]

    for ($c = 1; $c -le $cols; $c++) {
        # 列全体が「標準」書式なら、数値の表示文字列(.Text)の取得を省いて高速化する
        $general = ($used.Columns.Item($c).NumberFormat -eq 'General')
        for ($r = 1; $r -le $rows; $r++) {
            if ($isArray) { $v = $values[$r, $c] } else { $v = $values }
            if ($null -eq $v) { continue }
            $text = [string]$v
            $hit = Test-Match $text $Key
            if (-not $hit -and $v -isnot [string] -and (-not $general -or $v -isnot [double])) {
                # 日付・通貨・エラー値などは画面の表示どおりの文字列でも照合する
                $text = [string]$Sheet.Cells.Item($r0 + $r - 1, $c0 + $c - 1).Text
                $hit = Test-Match $text $Key
            }
            if ($hit) {
                [pscustomobject]@{
                    App = 'Excel'; File = $Book.Name; Kind = 'セル'
                    Place = "$($Sheet.Name)!$(ConvertTo-Address ($r0 + $r - 1) ($c0 + $c - 1))"
                    Text = Get-Snippet $text $Key
                    Sheet = $Sheet; Row = $r0 + $r - 1; Col = $c0 + $c - 1; Target = $null
                }
            }
        }
    }
}

function Search-ExcelShape($Book, $Sheet, $Shape, $Anchor, [string]$Key) {
    $type = $Shape.Type
    if ($type -eq $MSO_COMMENT) { return }
    if ($type -eq $MSO_GROUP) {
        # グループ内の図形の位置は、グループ全体の左上セルで代表させる
        foreach ($child in $Shape.GroupItems) {
            Search-ExcelShape $Book $Sheet $child $Anchor $Key
        }
        return
    }
    try {
        if (-not $Shape.TextFrame2.HasText) { return }
        $text = [string]$Shape.TextFrame2.TextRange.Text
    } catch {
        # 画像など文字を持てない図形は無視し、文字を持てる図形の失敗だけ知らせる
        if ($MSO_TEXT_TYPES -contains $type) {
            $script:Warnings.Add("図形の文字を読めませんでした: $($Book.Name) / $($Sheet.Name) / $($Shape.Name)")
        }
        return
    }
    if (Test-Match $text $Key) {
        $row = $Anchor.TopLeftCell.Row; $col = $Anchor.TopLeftCell.Column
        [pscustomobject]@{
            App = 'Excel'; File = $Book.Name; Kind = '図形'
            Place = "$($Sheet.Name)!$(ConvertTo-Address $row $col) [$($Shape.Name)]"
            Text = Get-Snippet $text $Key
            Sheet = $Sheet; Row = $row; Col = $col; Target = $Shape
        }
    }
}

function Search-Excel($App, [string]$Key) {
    Add-ProtectedViewWarning $App 'Excel'
    foreach ($book in $App.Workbooks) {
        foreach ($sheet in $book.Worksheets) {
            Write-Progress -Activity '検索中' -Status "$($book.Name) / $($sheet.Name)"
            try {
                Search-ExcelCells $book $sheet $Key
            } catch {
                $script:Warnings.Add("セルの検索に失敗: $($book.Name) / $($sheet.Name): $($_.Exception.Message)")
            }
            try {
                foreach ($shape in $sheet.Shapes) {
                    Search-ExcelShape $book $sheet $shape $shape $Key
                }
            } catch {
                $script:Warnings.Add("図形の検索に失敗: $($book.Name) / $($sheet.Name): $($_.Exception.Message)")
            }
        }
    }
}

# ---------- Word ----------
function Search-WordStory($Doc, $Story, [string]$Kind, [string]$Key) {
    $rng = $Story.Duplicate
    $find = $rng.Find
    $find.ClearFormatting()
    $find.Text = $Key.Replace('^', '^^')   # ^ は Word の特殊文字なのでエスケープ
    $find.Forward = $true
    $find.Wrap = 0                         # wdFindStop
    $find.Format = $false
    $find.MatchCase = $false
    $find.MatchWholeWord = $false
    $find.MatchWildcards = $false
    try { $find.MatchFuzzy = $false } catch { }   # あいまい検索(日)
    try { $find.MatchByte = $true } catch { }     # 全角と半角を区別（Excel側と揃える）

    $last = -1
    while ($find.Execute()) {
        if ($rng.Start -le $last) { break }       # 同じ場所を繰り返す場合の無限ループ防止
        $last = $rng.Start
        $page = ''
        try { $page = "$($rng.Information(3))ページ" } catch { }   # wdActiveEndPageNumber
        $context = [string]$rng.Paragraphs.Item(1).Range.Text
        [pscustomobject]@{
            App = 'Word'; File = $Doc.Name; Kind = $Kind; Place = $page
            Text = Get-Snippet $context $Key
            Sheet = $null; Row = 0; Col = 0; Target = $rng.Duplicate; Doc = $Doc
        }
        $rng.Collapse(0)                          # wdCollapseEnd
    }
}

function Search-Word($App, [string]$Key) {
    Add-ProtectedViewWarning $App 'Word'
    foreach ($doc in $App.Documents) {
        Write-Progress -Activity '検索中' -Status $doc.Name
        try {
            foreach ($first in $doc.StoryRanges) {
                $kind = switch ($first.StoryType) { 1 { '本文' } 5 { '図形' } default { $null } }
                if (-not $kind) { continue }
                $story = $first
                while ($null -ne $story) {
                    Search-WordStory $doc $story $kind $Key
                    $story = $story.NextStoryRange
                }
            }
        } catch {
            $script:Warnings.Add("検索に失敗: $($doc.Name): $($_.Exception.Message)")
        }
    }
}

# ---------- 移動 ----------
function Show-Hit($Hit, $Excel, $Word) {
    if ($Hit.App -eq 'Excel') {
        if ($Hit.Sheet.Visible -ne -1) {
            Write-Host 'シートが非表示のため移動できません。再表示してからやり直してください。' -ForegroundColor Yellow
            return
        }
        [void]$Excel.Goto($Hit.Sheet.Cells.Item($Hit.Row, $Hit.Col), $true)
        if ($null -ne $Hit.Target) {
            try { [void]$Hit.Target.Select() } catch { }   # 保護シート等で選択不可でもセルには移動済み
        }
        if ($Excel.ActiveWindow.WindowState -eq -4140) { $Excel.ActiveWindow.WindowState = -4143 }
        try { [void](New-Object -ComObject WScript.Shell).AppActivate($Excel.Caption) } catch { }
    } else {
        [void]$Hit.Doc.Activate()
        if ($Word.ActiveWindow.WindowState -eq 2) { $Word.ActiveWindow.WindowState = 0 }
        [void]$Hit.Target.Select()
        [void]$Word.Activate()
    }
}

# ---------- メイン ----------
function Invoke-Main([string]$Key, [string]$Dir) {
    if ($Dir) {
        Write-Host 'フォルダ検索はまだ実装していません。検索語だけを指定してください。' -ForegroundColor Yellow
        Write-Host '（検索語に空白を含む場合は "売上 報告" のように引用符で囲みます）'
        return
    }
    if (-not $Key) { $Key = Read-Host '検索語' }
    if ([string]::IsNullOrWhiteSpace($Key)) { return }

    $excel = Get-OfficeApp 'Excel.Application' 'EXCEL'
    $word  = Get-OfficeApp 'Word.Application' 'WINWORD'

    $hits = @(
        if ($null -ne $excel) { Search-Excel $excel $Key }
        if ($null -ne $word)  { Search-Word $word $Key }
    )
    Write-Progress -Activity '検索中' -Completed

    foreach ($w in $script:Warnings) { Write-Host "[注意] $w" -ForegroundColor Yellow }
    if ($null -eq $excel -and $null -eq $word) {
        Write-Host '検索できる Excel / Word が見つかりません。'
        return
    }
    Write-Host "「$Key」: $($hits.Count) 件"
    for ($i = 0; $i -lt $hits.Count; $i++) {
        $h = $hits[$i]
        Write-Host ("{0,4}  {1}  {2}  {3}" -f ($i + 1), $h.File, $h.Kind, $h.Place) -ForegroundColor Cyan
        Write-Host "      $($h.Text)"
    }

    while ($hits.Count -gt 0) {
        $in = Read-Host '移動する番号（Enterで終了）'
        if (-not $in) { return }
        $n = 0
        if (-not [int]::TryParse($in, [ref]$n) -or $n -lt 1 -or $n -gt $hits.Count) {
            Write-Host "1～$($hits.Count) の番号を入力してください。"
            continue
        }
        try {
            Show-Hit $hits[$n - 1] $excel $word
        } catch {
            Write-Host "移動できませんでした: $($_.Exception.Message)" -ForegroundColor Yellow
        }
    }
}

# テストで関数だけ読み込めるよう、ドットソース時は実行しない
if ($MyInvocation.InvocationName -ne '.') { Invoke-Main $Keyword $Folder }
