# 개발용: Word로 기능 종합 시험 문서를 만듭니다 (samples\document.docx)
# 사용법: powershell -ExecutionPolicy Bypass -File .\make-docx-sample.ps1
$ErrorActionPreference = "Stop"
Add-Type -AssemblyName System.Drawing
# COM 인수로 넘기는 경로는 반드시 [string]으로 (Join-Path 결과를 그대로 넘기면 Word가 멈춤)
[string]$out = Join-Path $PSScriptRoot "samples\document.docx"
[string]$png = Join-Path $env:TEMP "xlsx2pdf-docx.png"
$bmp = New-Object System.Drawing.Bitmap 320, 200
$g = [System.Drawing.Graphics]::FromImage($bmp)
$g.SmoothingMode = "AntiAlias"
$g.Clear([System.Drawing.Color]::FromArgb(255, 230, 240, 250))
$g.FillEllipse([System.Drawing.Brushes]::SteelBlue, 30, 30, 140, 140)
$g.FillRectangle([System.Drawing.Brushes]::Orange, 190, 60, 100, 100)
$g.Dispose()
$bmp.Save($png, [System.Drawing.Imaging.ImageFormat]::Png)
$bmp.Dispose()

$w = New-Object -ComObject Word.Application
$w.Visible = $false
$w.DisplayAlerts = 0
try {
    $d = $w.Documents.Add()
    $s = $w.Selection
    function Para([string]$text) { $s.TypeText($text); $s.TypeParagraph() }
    function Style([int]$id) { $s.Style = $d.Styles.Item($id) }
    # 방금 입력한 문단 (TypeParagraph 뒤 마지막 빈 문단의 바로 앞)
    function LastTyped() { $d.Paragraphs.Item($d.Paragraphs.Count - 1).Range }
    # 도형·각주를 넣으면 선택 위치가 옮겨지므로 문서 끝으로 되돌림
    function ToEnd() { $s.EndKey(6) | Out-Null }

    # 머리글·바닥글
    $sec = $d.Sections.Item(1)
    $sec.Headers.Item(1).Range.Text = "xlsx2pdf 문서 변환 시험 - 머리글"
    $f = $sec.Footers.Item(1).Range
    $f.Text = "쪽 "
    $f.Collapse(0)
    $d.Fields.Add($f, 33) | Out-Null
    $f = $sec.Footers.Item(1).Range
    $f.Collapse(0)
    $f.InsertAfter(" / ")
    $f.Collapse(0)
    $d.Fields.Add($f, 26) | Out-Null
    $sec.Footers.Item(1).Range.ParagraphFormat.Alignment = 1

    Style -63; Para "문서 변환 시험 (Document Test)"
    Write-Host "1. 글자 서식"
    Style -2; Para "1. 글자 서식"
    Style -1
    $s.TypeText("보통 글자, "); $s.Font.Bold = 1; $s.TypeText("굵게"); $s.Font.Bold = 0; $s.TypeText(", ")
    $s.Font.Italic = 1; $s.TypeText("기울임"); $s.Font.Italic = 0; $s.TypeText(", ")
    $s.Font.Underline = 1; $s.TypeText("밑줄"); $s.Font.Underline = 0; $s.TypeText(", ")
    $s.Font.StrikeThrough = 1; $s.TypeText("취소선"); $s.Font.StrikeThrough = 0; $s.TypeText(", ")
    $s.Font.Color = 255; $s.TypeText("빨간 글자"); $s.Font.Color = -16777216; $s.TypeText(", ")
    $s.TypeText("형광펜, H")
    $s.Font.Subscript = 1; $s.TypeText("2"); $s.Font.Subscript = 0; $s.TypeText("O, E=mc")
    $s.Font.Superscript = 1; $s.TypeText("2"); $s.Font.Superscript = 0; $s.TypeText(", ")
    $s.Font.Size = 16; $s.TypeText("큰 글자"); $s.Font.Size = 10; $s.TypeText(", ")
    $s.Font.Name = "바탕"; $s.TypeText("바탕 글꼴"); $s.Font.Name = "맑은 고딕"; $s.TypeText(", ")
    $s.Font.Name = "Arial"; $s.TypeText("Arial font"); $s.Font.Name = "맑은 고딕"
    $s.TypeParagraph()
    # 형광펜은 입력 뒤 찾아서 지정 (입력 중에 켜면 뒤 글자까지 이어짐)
    $hl = (LastTyped).Duplicate
    if ($hl.Find.Execute("형광펜")) { $hl.HighlightColorIndex = 7 }
    $s.ParagraphFormat.Alignment = 3
    Para ("양쪽 맞춤 문단입니다. 한글과 English가 섞인 긴 문장으로 줄바꿈과 양쪽 맞춤을 시험합니다. " * 4)
    $s.ParagraphFormat.Alignment = 1
    Para "가운데 맞춤 문단"
    $s.ParagraphFormat.Alignment = 2
    Para "오른쪽 맞춤 문단"
    $s.ParagraphFormat.Alignment = 0
    $s.ParagraphFormat.LeftIndent = 36; $s.ParagraphFormat.FirstLineIndent = 18
    Para ("들여쓰기 문단: 왼쪽 36pt, 첫 줄 18pt를 더 들여 씁니다. " * 3)
    $s.ParagraphFormat.LeftIndent = 0; $s.ParagraphFormat.FirstLineIndent = 0
    $s.TypeText("자세한 내용은 ")
    $r = $s.Range
    $d.Hyperlinks.Add($r, "https://example.com/", "", "", "홈페이지") | Out-Null
    $s.TypeText("를 참고하세요. 각주가 있는 문장")
    $fn = $d.Footnotes.Add($d.Range([int]$s.Start, [int]$s.Start))
    $fn.Range.Text = "각주 내용입니다. Footnote text."
    ToEnd
    $s.TypeText(" 입니다.")
    $s.TypeParagraph()

    Write-Host "2. 목록과 탭"
    Style -2; Para "2. 목록과 탭"
    Style -1
    $s.Range.ListFormat.ApplyListTemplate($w.ListGalleries.Item(2).ListTemplates.Item(1)) | Out-Null
    Para "첫째 번호 항목"
    Para "둘째 번호 항목"
    Para "셋째 번호 항목"
    $s.Range.ListFormat.RemoveNumbers()
    $s.Range.ListFormat.ApplyListTemplate($w.ListGalleries.Item(1).ListTemplates.Item(1)) | Out-Null
    Para "글머리 기호 항목 하나"
    Para "글머리 기호 항목 둘"
    $s.Range.ListFormat.RemoveNumbers()
    $s.Range.ListFormat.ApplyListTemplate($w.ListGalleries.Item(3).ListTemplates.Item(1)) | Out-Null
    Para "다단계 1"
    $s.Range.ListFormat.ListIndent(); Para "다단계 1.1"
    Para "다단계 1.2"
    $s.Range.ListFormat.ListOutdent(); Para "다단계 2"
    $s.Range.ListFormat.RemoveNumbers()
    $s.ParagraphFormat.TabStops.ClearAll()
    $s.ParagraphFormat.TabStops.Add(400, 2, 1) | Out-Null
    Para "목차 항목 하나`t3"
    Para "목차 항목 둘`t15"
    $s.ParagraphFormat.TabStops.ClearAll()
    $s.ParagraphFormat.TabStops.Add(100, 0, 0) | Out-Null
    $s.ParagraphFormat.TabStops.Add(250, 1, 0) | Out-Null
    Para "이름`t가운데`t끝"
    $s.ParagraphFormat.TabStops.ClearAll()

    Write-Host "3. 표"
    Style -2; Para "3. 표"
    Style -1
    $t = $d.Tables.Add($s.Range, 5, 4)
    $t.Borders.Enable = 1
    $hdr = @("항목", "1분기", "2분기", "합계")
    for ($c = 1; $c -le 4; $c++) { $t.Cell(1, $c).Range.Text = $hdr[$c - 1]; $t.Cell(1, $c).Shading.BackgroundPatternColor = 0xC47244; $t.Cell(1, $c).Range.Font.Color = 0xFFFFFF; $t.Cell(1, $c).Range.Font.Bold = 1 }
    $rows = @(@("제품 A", "1,200", "1,350", "2,550"), @("제품 B", "800", "950", "1,750"), @("제품 C", "430", "510", "940"), @("합계", "2,430", "2,810", "5,240"))
    for ($r2 = 0; $r2 -lt 4; $r2++) { for ($c = 1; $c -le 4; $c++) { $t.Cell($r2 + 2, $c).Range.Text = $rows[$r2][$c - 1]; if ($c -gt 1) { $t.Cell($r2 + 2, $c).Range.ParagraphFormat.Alignment = 2 } } }
    $t.Rows.Item(5).Shading.BackgroundPatternColor = 0xEFEFEF
    $t.Cell(2, 1).Merge($t.Cell(3, 1))
    $s.EndKey(6) | Out-Null
    $s.TypeParagraph()
    $t2 = $d.Tables.Add($s.Range, 3, 3)
    try { $t2.Style = $d.Styles.Item(-206) } catch { $t2.Borders.Enable = 1 }
    for ($r2 = 1; $r2 -le 3; $r2++) { for ($c = 1; $c -le 3; $c++) { $t2.Cell($r2, $c).Range.Text = "셀 $r2-$c" } }
    $t2.Cell(1, 1).Merge($t2.Cell(1, 2))
    $s.EndKey(6) | Out-Null
    $s.TypeParagraph()

    Write-Host "4. 그림과 도형"
    Style -2; Para "4. 그림과 도형"
    Style -1
    $s.TypeText("인라인 그림: ")
    $s.InlineShapes.AddPicture($png) | Out-Null
    $s.TypeParagraph()
    Para ("떠 있는 그림 옆으로 글자가 흐릅니다. 정사각형 배치 시험 문장입니다. " * 5)
    $sh = $d.Shapes.AddPicture($png, $false, $true, [single]300, [single]0, [single]120, [single]75, (LastTyped))
    $sh.RelativeHorizontalPosition = 0   # 여백 기준
    $sh.RelativeVerticalPosition = 2     # 문단 기준
    $sh.Left = [single]330; $sh.Top = [single]0
    $sh.WrapFormat.Type = 0              # 정사각형
    ToEnd
    Para "글상자 아래 문단 (위아래 배치)"
    $tb = $d.Shapes.AddTextbox(1, [single]0, [single]0, [single]180, [single]50, (LastTyped))
    $tb.TextFrame.TextRange.Text = "글상자 안의 글자"
    $tb.RelativeHorizontalPosition = 0
    $tb.RelativeVerticalPosition = 2
    $tb.Left = [single]0; $tb.Top = [single]0
    $tb.WrapFormat.Type = 4              # 위아래
    ToEnd

    Write-Host "5. 문단 서식"
    Style -2; Para "5. 문단 서식"
    Style -1
    $s.ParagraphFormat.LineSpacingRule = 1; Para ("1.5줄 간격 문단입니다. " * 6)
    $s.ParagraphFormat.LineSpacingRule = 4; $s.ParagraphFormat.LineSpacing = 24; Para ("고정 24pt 줄 간격 문단입니다. " * 6)
    $s.ParagraphFormat.LineSpacingRule = 0
    $s.ParagraphFormat.Borders.Enable = 1
    $s.ParagraphFormat.Shading.BackgroundPatternColor = 0xE6F0FF
    Para "테두리와 음영이 있는 문단"
    $s.ParagraphFormat.Borders.Enable = 0
    $s.ParagraphFormat.Shading.BackgroundPatternColor = -16777216
    $s.ParagraphFormat.SpaceBefore = 6; $s.ParagraphFormat.SpaceAfter = 12
    Para "앞 6pt, 뒤 12pt 간격 문단"
    $s.ParagraphFormat.SpaceBefore = 12; $s.ParagraphFormat.SpaceAfter = 6
    Para "앞 12pt, 뒤 6pt 간격 문단"
    $s.ParagraphFormat.SpaceBefore = 0; $s.ParagraphFormat.SpaceAfter = 8

    # 가로 방향 구역
    $s.InsertBreak(2)
    $d.Sections.Item(2).PageSetup.Orientation = 1
    Write-Host "6. 가로 방향 구역"
    Style -2; Para "6. 가로 방향 구역"
    Style -1
    Para ("가로 방향 쪽의 본문입니다. " * 20)
    $d.Paragraphs.Last.Range.Delete() | Out-Null

    $d.SaveAs2($out, 16)
    $d.Close(0)
    "저장: $out"
} finally {
    # 목록 갤러리 사용으로 바뀐 Normal 서식 파일은 저장하지 않음
    try { $w.NormalTemplate.Saved = $true } catch { }
    $w.Quit()
}
