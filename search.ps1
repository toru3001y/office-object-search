# 開いている Excel / Word から文字列を検索する（セル・本文・図形内の文字）
# 結果は一覧表示し、リンク付きの表として新しい Excel ファイルにも保存する
# 検索した文書の変更・保存は行わない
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

# このツールが出力したファイルの名前（次回以降の検索対象から除外する）
$RESULT_NAME_PATTERN = '^検索結果_.*_\d{8}_\d{6}\.xlsx$'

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
                    Text = Get-Snippet $text $Key; FullText = $text
                    Folder = $Book.Path; FullName = $Book.FullName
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
            Text = Get-Snippet $text $Key; FullText = $text
            Folder = $Book.Path; FullName = $Book.FullName
            Sheet = $Sheet; Row = $row; Col = $col; Target = $Shape
        }
    }
}

function Search-Excel($App, [string]$Key) {
    Add-ProtectedViewWarning $App 'Excel'
    foreach ($book in $App.Workbooks) {
        if ($book.Name -match $RESULT_NAME_PATTERN) { continue }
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
            Text = Get-Snippet $context $Key; FullText = $context
            Folder = $Doc.Path; FullName = $Doc.FullName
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

# ---------- 結果の出力 ----------
function ConvertTo-CellText([string]$Text) {
    # 改行(段落・行区切り)は LF に揃え、それ以外の制御文字は除く
    $t = ($Text -replace '\r\n|\r|\x0B', "`n") -replace '[\x00-\x08\x0C-\x1F]', ''
    $t = $t.Trim()
    if ($t.Length -gt 32000) { $t = $t.Substring(0, 32000) + '…(以下略)' }   # セルの上限は 32,767 文字
    # 先頭の ' は「文字列として扱う」指定。= で始まる内容が数式になるのを防ぐ
    return "'" + $t
}

function Get-ResultFileName([string]$Key) {
    $safe = ($Key -replace '[\\/:*?"<>|\[\]\x00-\x1F]', '_').Trim()
    if ($safe.Length -gt 30) { $safe = $safe.Substring(0, 30) }
    return "検索結果_${safe}_$(Get-Date -Format 'yyyyMMdd_HHmmss').xlsx"
}

# 検索結果を新しいブックの表にまとめて保存する
function Export-Hits($Hits, [string]$Key, $App) {
    $missing = [Type]::Missing
    if ($null -eq $App) {
        # Word だけを検索したときは Excel を起動する
        $App = New-Object -ComObject Excel.Application
        $App.Visible = $true
        $App.UserControl = $true
    }
    $book = $App.Workbooks.Add()
    $sheet = $book.Worksheets.Item(1)
    $sheet.Name = '検索結果'

    $count = $Hits.Count
    $data = New-Object 'object[,]' ($count + 1), 5
    $headers = 'No.', 'ファイル', '種別', '場所（リンク）', '該当内容'
    for ($c = 0; $c -lt 5; $c++) { $data[0, $c] = $headers[$c] }
    for ($i = 0; $i -lt $count; $i++) {
        $h = $Hits[$i]
        $place = $h.Place
        if (-not $place) { $place = 'ファイルを開く' }
        $data[($i + 1), 0] = $i + 1
        $data[($i + 1), 1] = ConvertTo-CellText $h.File
        $data[($i + 1), 2] = $h.Kind
        $data[($i + 1), 3] = ConvertTo-CellText $place
        $data[($i + 1), 4] = ConvertTo-CellText $h.FullText
    }
    $range = $sheet.Range("A1:E$($count + 1)")
    $range.Value2 = $data

    # 1 = xlSrcRange, 1 = xlYes(見出しあり)
    [void]$sheet.ListObjects.Add(1, $range, $missing, 1)

    $noLink = 0
    for ($i = 0; $i -lt $count; $i++) {
        $h = $Hits[$i]
        if (-not $h.Folder) { $noLink++; continue }    # 未保存の文書には場所がない
        $sub = $missing
        if ($h.App -eq 'Excel') {
            $sub = "'" + $h.Sheet.Name.Replace("'", "''") + "'!" + (ConvertTo-Address $h.Row $h.Col)
        }
        try {
            [void]$sheet.Hyperlinks.Add($sheet.Cells.Item($i + 2, 4), $h.FullName, $sub, $missing, $missing)
        } catch { $noLink++ }
    }

    $widths = 6, 28, 8, 32, 80
    for ($c = 0; $c -lt 5; $c++) { $sheet.Columns.Item($c + 1).ColumnWidth = $widths[$c] }
    $range.WrapText = $true
    $range.VerticalAlignment = -4160                   # xlTop

    if ($noLink -gt 0) {
        Write-Host "[注意] $noLink 件はリンクを付けられませんでした（未保存の文書など）。" -ForegroundColor Yellow
    }

    # 保存先: 最初に見つかったファイルと同じ場所。保存できなければドキュメントフォルダ
    $name = Get-ResultFileName $Key
    $folders = @(@($Hits | Where-Object { $_.Folder } | Select-Object -First 1 | ForEach-Object { $_.Folder }) +
        [Environment]::GetFolderPath('MyDocuments'))
    foreach ($folder in $folders) {
        $sep = '\'
        if ($folder -match '^https?://') { $sep = '/' }  # OneDrive 上のファイルは URL になることがある
        $path = $folder.TrimEnd('\', '/') + $sep + $name
        try {
            [void]$book.SaveAs($path, 51)              # 51 = xlOpenXMLWorkbook(.xlsx)
            Write-Host "結果を保存しました: $path" -ForegroundColor Green
            return
        } catch {
            Write-Host "[注意] 保存できませんでした: $path ($($_.Exception.Message))" -ForegroundColor Yellow
        }
    }
    Write-Host '結果のブックは未保存のまま開いています。手動で保存してください。' -ForegroundColor Yellow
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

    if ($hits.Count -gt 0) {
        try {
            Export-Hits $hits $Key $excel
        } catch {
            Write-Host "[注意] 結果の Excel 出力に失敗しました: $($_.Exception.Message)" -ForegroundColor Yellow
        }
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
