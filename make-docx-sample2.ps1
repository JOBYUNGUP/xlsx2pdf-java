# 개발용: Word로 쪽 나눔·구역·머리글 시험 문서를 만듭니다 (samples\document2.docx)
# 사용법: powershell -ExecutionPolicy Bypass -File .\make-docx-sample2.ps1
# 내용: 첫 쪽·홀짝 머리글, 쪽 테두리, 여러 쪽에 걸친 표(제목 행 반복, 행 나눔, 표 안 표), 미주,
#       2단 구역(연속, 단 나누기), 로마 숫자 쪽 번호, 도형(둥근 사각형·타원·화살표)
$ErrorActionPreference = "Stop"
# COM 인수로 넘기는 경로는 반드시 [string]으로 (Join-Path 결과를 그대로 넘기면 Word가 멈춤)
[string]$out = Join-Path $PSScriptRoot "samples\document2.docx"

$w = New-Object -ComObject Word.Application
$w.Visible = $false
$w.DisplayAlerts = 0
try {
    $d = $w.Documents.Add()
    $s = $w.Selection
    function Para([string]$text) { $s.TypeText($text); $s.TypeParagraph() }
    function Style([int]$id) { $s.Style = $d.Styles.Item($id) }
    function LastTyped() { $d.Paragraphs.Item($d.Paragraphs.Count - 1).Range }
    function ToEnd() { $s.EndKey(6) | Out-Null }
    function AddField($range, [int]$type) { $range.Collapse(0); $d.Fields.Add($range, $type) | Out-Null }

    # 첫 쪽·홀짝 머리글, 쪽 테두리
    $d.PageSetup.OddAndEvenPagesHeaderFooter = -1
    $sec = $d.Sections.Item(1)
    $sec.PageSetup.DifferentFirstPageHeaderFooter = -1
    $sec.Headers.Item(2).Range.Text = "첫 쪽 머리글 (First page)"
    $sec.Headers.Item(1).Range.Text = "홀수 쪽 머리글"
    $sec.Headers.Item(1).Range.ParagraphFormat.Alignment = 2
    $sec.Headers.Item(3).Range.Text = "짝수 쪽 머리글"
    foreach ($k in 1, 3) {
        $f = $sec.Footers.Item($k).Range
        $f.Text = "- "
        AddField $f 33
        $f = $sec.Footers.Item($k).Range
        $f.Collapse(0); $f.InsertAfter(" -")
        $sec.Footers.Item($k).Range.ParagraphFormat.Alignment = 1
    }
    $sec.Borders.Enable = 1

    Style -63; Para "쪽 나눔 시험 (Pagination Test)"
    Write-Host "1. 긴 표"
    Style -2; Para "1. 여러 쪽에 걸친 표"
    Style -1
    Para "제목 행이 쪽마다 반복되고, 높은 행은 쪽 경계에서 나뉩니다."
    $n = 40
    $t = $d.Tables.Add($s.Range, $n, 3)
    $t.Borders.Enable = 1
    $t.Rows.Item(1).HeadingFormat = -1
    $t.Rows.Item(1).Shading.BackgroundPatternColor = 0xDDEBF7
    $t.Rows.Item(1).Range.Font.Bold = 1
    $t.Cell(1, 1).Range.Text = "번호"; $t.Cell(1, 2).Range.Text = "이름"; $t.Cell(1, 3).Range.Text = "설명"
    for ($r = 2; $r -le $n; $r++) {
        $t.Cell($r, 1).Range.Text = [string]($r - 1)
        $t.Cell($r, 2).Range.Text = "항목 $($r - 1)"
        $t.Cell($r, 3).Range.Text = "설명 문장 $($r - 1). 표의 셀 안에서 줄이 바뀌는지 확인합니다."
    }
    # 높은 행 (쪽 경계에서 나뉨)
    $tall = ""
    for ($k = 1; $k -le 14; $k++) { $tall += "높은 행의 $k 번째 문단입니다.`r" }
    $t.Cell(30, 3).Range.Text = $tall.TrimEnd("`r")
    # 표 안 표
    $inner = $t.Cell(8, 3).Range
    $inner.Text = ""
    $it = $d.Tables.Add($inner, 2, 2)
    $it.Borders.Enable = 1
    $it.Cell(1, 1).Range.Text = "안 1"; $it.Cell(1, 2).Range.Text = "안 2"
    $it.Cell(2, 1).Range.Text = "안 3"; $it.Cell(2, 2).Range.Text = "안 4"
    ToEnd
    $s.TypeParagraph()

    Write-Host "2. 미주"
    Style -2; Para "2. 미주와 문단 묶음"
    Style -1
    $s.TypeText("첫째 미주가 있는 문장")
    $en = $d.Endnotes.Add($d.Range([int]$s.Start, [int]$s.Start))
    $en.Range.Text = "첫째 미주 내용입니다."
    ToEnd
    $s.TypeText(", 둘째 미주")
    $en = $d.Endnotes.Add($d.Range([int]$s.Start, [int]$s.Start))
    $en.Range.Text = "둘째 미주 내용입니다. Endnote text."
    ToEnd
    $s.TypeText(" 입니다.")
    $s.TypeParagraph()
    for ($k = 1; $k -le 6; $k++) { Para ("문단 묶음 시험 문장입니다. 외톨이 줄 방지와 다음 문단과 함께 규칙을 확인합니다. " * 3) }

    # 2단 구역 (연속)
    Write-Host "3. 2단"
    $s.InsertBreak(3)
    $d.Sections.Item($d.Sections.Count).PageSetup.TextColumns.SetCount(2)
    Style -2; Para "3. 2단 구역"
    Style -1
    for ($k = 1; $k -le 4; $k++) { Para ("왼쪽 단부터 채워지는 2단 문장입니다. " * 4) }
    $s.InsertBreak(8)
    Para "단 나누기 뒤 오른쪽 단의 첫 문단입니다."
    Para ("오른쪽 단 문장입니다. " * 6)
    $s.InsertBreak(3)
    $d.Sections.Item($d.Sections.Count).PageSetup.TextColumns.SetCount(1)
    Para "다시 1단으로 돌아온 문단입니다."

    # 로마 숫자 쪽 번호 구역 + 도형
    Write-Host "4. 도형"
    $s.InsertBreak(2)
    $sec = $d.Sections.Item($d.Sections.Count)
    $pn = $sec.Footers.Item(1).PageNumbers
    $pn.NumberStyle = 2
    $pn.RestartNumberingAtSection = $true
    $pn.StartingNumber = 1
    Style -2; Para "4. 도형과 로마 숫자 쪽 번호"
    Style -1
    Para "아래에 둥근 사각형, 타원, 화살표 선이 있습니다."
    $anchor = LastTyped
    $r1 = $d.Shapes.AddShape(5, [single]72, [single]200, [single]160, [single]70, $anchor)
    $r1.Fill.ForeColor.RGB = 0xF2E6D9
    $r1.Line.ForeColor.RGB = 0x7F5F3F
    $r1.Line.Weight = 1.5
    $r1.TextFrame.TextRange.Text = "둥근 사각형"
    $r1.TextFrame.TextRange.Font.Color = 0
    $r1.WrapFormat.Type = 3
    $o1 = $d.Shapes.AddShape(9, [single]280, [single]200, [single]120, [single]70, $anchor)
    $o1.Fill.ForeColor.RGB = 0x9BDBC6
    $o1.Line.Visible = 0
    $o1.WrapFormat.Type = 3
    $l1 = $d.Shapes.AddLine([single]100, [single]300, [single]380, [single]330, $anchor)
    $l1.Line.EndArrowheadStyle = 2
    $l1.Line.Weight = 2
    $l1.Line.ForeColor.RGB = 0x0000C0
    $l1.WrapFormat.Type = 3
    ToEnd
    for ($k = 1; $k -le 3; $k++) { Para ("도형 뒤 본문 문장입니다. " * 5) }
    $d.Paragraphs.Last.Range.Delete() | Out-Null

    $d.SaveAs2($out, 16)
    $d.Close(0)
    "저장: $out"
} finally {
    try { $w.NormalTemplate.Saved = $true } catch { }
    $w.Quit()
}
