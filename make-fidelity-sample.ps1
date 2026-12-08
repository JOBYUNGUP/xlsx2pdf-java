# 개발용: Excel로 기능 종합 시험 파일을 만듭니다 (samples\fidelity.xlsx)
# 사용법: powershell -STA -ExecutionPolicy Bypass -File .\make-fidelity-sample.ps1
$ErrorActionPreference = "Stop"
Add-Type -AssemblyName System.Drawing
$out = Join-Path $PSScriptRoot "samples\fidelity.xlsx"
$png = Join-Path $env:TEMP "xlsx2pdf-fidelity.png"

# 시험용 그림
$bmp = New-Object System.Drawing.Bitmap 160, 100
$g = [System.Drawing.Graphics]::FromImage($bmp)
$g.SmoothingMode = "AntiAlias"
$g.Clear([System.Drawing.Color]::FromArgb(255, 235, 245, 255))
$g.FillEllipse([System.Drawing.Brushes]::SteelBlue, 20, 15, 70, 70)
$g.FillRectangle([System.Drawing.Brushes]::Orange, 95, 30, 50, 50)
$g.Dispose()
$bmp.Save($png, [System.Drawing.Imaging.ImageFormat]::Png)
$bmp.Dispose()

function RGB($r, $g, $b) { return $r + $g * 256 + $b * 65536 }

$excel = New-Object -ComObject Excel.Application
$excel.Visible = $false
$excel.DisplayAlerts = $false
try {
    $wb = $excel.Workbooks.Add()
    while ($wb.Worksheets.Count -lt 5) { $wb.Worksheets.Add([Type]::Missing, $wb.Worksheets.Item($wb.Worksheets.Count)) | Out-Null }

    # ---------------------------------------------------------------- 1. 서식
    $ws = $wb.Worksheets.Item(1)
    $ws.Name = "서식"
    $ws.Columns("A").ColumnWidth = 16
    $ws.Columns("B:H").ColumnWidth = 13
    $ws.Range("A1").Value2 = "서식 종합 시험"
    $ws.Range("A1").Font.Size = 18
    $ws.Range("A1").Font.Bold = $true

    # 글꼴
    $fonts = @(@("맑은 고딕", 11), @("굴림", 11), @("바탕", 12), @("Arial", 10), @("Times New Roman", 12), @("돋움", 9), @("Calibri", 14), @("궁서", 11))
    for ($i = 0; $i -lt $fonts.Count; $i++) {
        $c = $ws.Cells(3, 1 + $i)
        $c.Value2 = "가Aa1 " + $fonts[$i][0]
        $c.Font.Name = $fonts[$i][0]
        $c.Font.Size = $fonts[$i][1]
    }
    $ws.Range("A4").Value2 = "굵게"; $ws.Range("A4").Font.Bold = $true
    $ws.Range("B4").Value2 = "기울임"; $ws.Range("B4").Font.Italic = $true
    $ws.Range("C4").Value2 = "밑줄"; $ws.Range("C4").Font.Underline = 2
    $ws.Range("D4").Value2 = "이중 밑줄"; $ws.Range("D4").Font.Underline = -4119
    $ws.Range("E4").Value2 = "취소선"; $ws.Range("E4").Font.Strikethrough = $true
    $ws.Range("F4").Value2 = "빨강 글자"; $ws.Range("F4").Font.Color = (RGB 220 0 0)
    $ws.Range("G4").Value2 = "파랑 굵게 기울임"; $ws.Range("G4").Font.Color = (RGB 0 70 200); $ws.Range("G4").Font.Bold = $true; $ws.Range("G4").Font.Italic = $true
    $ws.Range("H4").Value2 = "작은 글자 8pt"; $ws.Range("H4").Font.Size = 8

    # 서식 있는 텍스트 (일부만 굵게·빨강·위첨자)
    $ws.Range("A5").Value2 = "일부만 굵게 빨강 x2"
    $ws.Range("A5").Characters(4, 2).Font.Bold = $true
    $ws.Range("A5").Characters(7, 2).Font.Color = (RGB 255 0 0)
    $ws.Range("A5").Characters(11, 1).Font.Superscript = $true

    # 채우기
    $ws.Range("B5").Value2 = "단색"; $ws.Range("B5").Interior.Color = (RGB 255 230 153)
    $ws.Range("C5").Value2 = "무늬 12.5%"; $ws.Range("C5").Interior.Pattern = 17
    $ws.Range("D5").Value2 = "빗금"; $ws.Range("D5").Interior.Pattern = 13; $ws.Range("D5").Interior.PatternColor = (RGB 0 112 192)
    $ws.Range("E5").Value2 = "그라데이션"
    $ws.Range("E5").Interior.Pattern = 4000
    $ws.Range("E5").Interior.Gradient.Degree = 0
    $ws.Range("E5").Interior.Gradient.ColorStops.Clear()
    $ws.Range("E5").Interior.Gradient.ColorStops.Add(0).Color = (RGB 255 255 255)
    $ws.Range("E5").Interior.Gradient.ColorStops.Add(1).Color = (RGB 91 155 213)
    $ws.Range("F5").Value2 = "어두운 채우기"; $ws.Range("F5").Interior.Color = (RGB 31 56 100); $ws.Range("F5").Font.Color = (RGB 255 255 255)

    # 테두리 13종
    $styles = @(
        @(1, 1, "가는 실선(헤어)"), @(1, 2, "실선"), @(1, -4138, "보통 실선"), @(1, 4, "굵은 실선"),
        @(-4115, 2, "파선"), @(-4118, 2, "점선"), @(-4119, 4, "이중선"), @(4, 2, "일점쇄선"),
        @(5, 2, "이점쇄선"), @(-4115, -4138, "보통 파선"), @(4, -4138, "보통 일점쇄선"), @(5, -4138, "보통 이점쇄선"),
        @(13, -4138, "기울인 일점쇄선"))
    for ($i = 0; $i -lt $styles.Count; $i++) {
        $row = [int](7 + [Math]::Floor($i / 4) * 2)
        $col = 1 + ($i % 4) * 2
        $c = $ws.Cells($row, $col)
        $c.Value2 = $styles[$i][2]
        foreach ($edge in 7, 8, 9, 10) {
            $b = $c.Borders.Item($edge)
            $b.LineStyle = $styles[$i][0]
            $b.Weight = $styles[$i][1]
            if ($i % 3 -eq 1) { $b.Color = (RGB 192 0 0) }
        }
    }
    $ws.Range("H13").Value2 = "대각선"
    $ws.Range("H13").Borders.Item(5).LineStyle = 1
    $ws.Range("H13").Borders.Item(6).LineStyle = 1

    # 맞춤
    $ws.Range("A15").Value2 = "왼쪽"; $ws.Range("A15").HorizontalAlignment = -4131
    $ws.Range("B15").Value2 = "가운데"; $ws.Range("B15").HorizontalAlignment = -4108
    $ws.Range("C15").Value2 = "오른쪽"; $ws.Range("C15").HorizontalAlignment = -4152
    $ws.Range("D15").Value2 = "*-"; $ws.Range("D15").HorizontalAlignment = 5
    $ws.Range("E15").Value2 = "들여쓰기 2"; $ws.Range("E15").IndentLevel = 2
    $ws.Range("F15").Value2 = "선택 영역의 가운데로"; $ws.Range("F15:H15").HorizontalAlignment = 7
    $ws.Rows(16).RowHeight = 45
    $ws.Range("A16").Value2 = "위"; $ws.Range("A16").VerticalAlignment = -4160
    $ws.Range("B16").Value2 = "가운데"; $ws.Range("B16").VerticalAlignment = -4108
    $ws.Range("C16").Value2 = "아래"; $ws.Range("C16").VerticalAlignment = -4107
    $ws.Range("D16").Value2 = "자동 줄 바꿈이 켜진 긴 문장입니다 Wrap text"; $ws.Range("D16").WrapText = $true
    $ws.Range("E16").Value2 = "셀에 맞춤으로 줄어드는 긴 글자"; $ws.Range("E16").ShrinkToFit = $true
    $ws.Range("F16").Value2 = "45도"; $ws.Range("F16").Orientation = 45
    $ws.Range("G16").Value2 = "-45도"; $ws.Range("G16").Orientation = -45
    $ws.Range("H16").Value2 = "세로"; $ws.Range("H16").Orientation = -4166
    $ws.Range("A17").Value2 = "양쪽 맞춤 Justify 텍스트가 길어서 여러 줄로 나뉩니다"; $ws.Range("A17").HorizontalAlignment = -4130; $ws.Rows(17).RowHeight = 48
    $ws.Range("B17").Value2 = "균등 분할"; $ws.Range("B17").HorizontalAlignment = -4117

    # 표시 형식
    $nf = @(
        @(1234567.891, "#,##0"), @(1234567.891, "#,##0.00"), @(0.4567, "0.00%"), @(-1234.5, "#,##0;[Red]-#,##0"),
        @(15000, "₩#,##0"), @(45321.5, "yyyy-mm-dd"), @(45321, 'yyyy"년" m"월" d"일"'), @(0.75, "h:mm AM/PM"),
        @(123456789, "0.00E+00"), @(0.25, "# ?/?"), @("1234", "@"), @(-1500, '_-* #,##0_-;-* #,##0_-;_-* "-"_-;_-@_-'))
    for ($i = 0; $i -lt $nf.Count; $i++) {
        $c = $ws.Cells([int](19 + [Math]::Floor($i / 4)), [int](1 + ($i % 4) * 2))
        try { $c.NumberFormat = $nf[$i][1] } catch { "표시 형식 설정 실패($i): $($nf[$i][1])"; $c.NumberFormatLocal = $nf[$i][1].Replace("[Red]", "[빨강]") }
        $v = $nf[$i][0]
        if ($v -is [string]) { $c.Value2 = [string]$v } else { $c.Value2 = [double]$v }
    }
    # 넘치는 텍스트, ###, 긴 숫자
    $ws.Range("A23").Value2 = "이 긴 텍스트는 오른쪽 빈 셀로 넘쳐서 표시됩니다 (Overflow to the right)"
    $ws.Range("H24").Value2 = "오른쪽 맞춤 텍스트가 왼쪽으로 넘침"; $ws.Range("H24").HorizontalAlignment = -4152
    $ws.Range("D25").Value2 = "가운데 맞춤 텍스트가 양쪽으로 넘칩니다"; $ws.Range("D25").HorizontalAlignment = -4108
    $ws.Range("A26").Value2 = "뒤에 값이 있어 잘리는 긴 텍스트입니다"; $ws.Range("B26").Value2 = "값"
    $ws.Columns("J").ColumnWidth = 4
    $ws.Range("J19").NumberFormat = "#,##0"; $ws.Range("J19").Value2 = [double]1234567
    $ws.Range("J20").Value2 = [double]3.14159265358979
    # 병합
    $ws.Range("A28:C29").Merge()
    $ws.Range("A28").Value2 = "병합 (가운데)"
    $ws.Range("A28").HorizontalAlignment = -4108; $ws.Range("A28").VerticalAlignment = -4108
    $ws.Range("A28:C29").Borders.LineStyle = 1
    $ws.Range("A28:C29").Interior.Color = (RGB 226 239 218)
    $ws.Range("E28:E30").Merge(); $ws.Range("E28").Value2 = "세로 병합"; $ws.Range("E28").VerticalAlignment = -4160
    $ws.Range("E28:E30").BorderAround(1, -4138) | Out-Null
    # 숨긴 행·열
    $ws.Range("A31").Value2 = "숨긴 행 다음 행"; $ws.Rows(30).Hidden = $true; $ws.Range("A30").Value2 = "숨긴 행"
    $ws.Columns("I").Hidden = $true; $ws.Range("I3").Value2 = "숨긴 열"
    # 수식, 하이퍼링크, 오류
    $ws.Range("A33").Value2 = [double]10; $ws.Range("B33").Value2 = [double]20
    $ws.Range("C33").Formula = "=A33*B33"
    $ws.Range("D33").Formula = "=SUM(A33:C33)"
    $ws.Range("E33").Formula = "=1/0"
    $ws.Range("F33").Value2 = $true
    $ws.Hyperlinks.Add($ws.Range("G33"), "https://example.com/", "", "", "예제 링크") | Out-Null

    # ---------------------------------------------------------------- 2. 조건부 서식
    $ws2 = $wb.Worksheets.Item(2)
    $ws2.Name = "조건부"
    $ws2.Range("A1").Value2 = "값"; $ws2.Range("B1").Value2 = "데이터 막대"; $ws2.Range("C1").Value2 = "색조"; $ws2.Range("D1").Value2 = "아이콘"; $ws2.Range("E1").Value2 = "강조"
    $ws2.Range("A1:E1").Font.Bold = $true
    $vals = @(10, 25, 40, 55, 70, 85, 100, 5, 60, 30)
    for ($i = 0; $i -lt $vals.Count; $i++) {
        foreach ($col in 1..5) { $ws2.Cells(2 + $i, $col).Value2 = [double]$vals[$i] }
    }
    $ws2.Range("B2:B11").FormatConditions.AddDatabar() | Out-Null
    $ws2.Range("C2:C11").FormatConditions.AddColorScale(3) | Out-Null
    $is = $ws2.Range("D2:D11").FormatConditions.AddIconSetCondition()
    $is.IconSet = $wb.IconSets.Item(1)
    $fc = $ws2.Range("E2:E11").FormatConditions.Add(1, 5, "=50")
    $fc.Interior.Color = (RGB 255 199 206); $fc.Font.Color = (RGB 156 0 6)
    $ws2.Columns("A:E").ColumnWidth = 12

    # ---------------------------------------------------------------- 3. 개체
    $ws3 = $wb.Worksheets.Item(3)
    $ws3.Name = "개체"
    $ws3.Range("A1").Value2 = "항목"; $ws3.Range("B1").Value2 = "매출"; $ws3.Range("C1").Value2 = "비용"
    $items = @("1월", "2월", "3월", "4월")
    for ($i = 0; $i -lt 4; $i++) {
        $ws3.Cells(2 + $i, 1).Value2 = $items[$i]
        $ws3.Cells(2 + $i, 2).Value2 = [double](100 + $i * 30)
        $ws3.Cells(2 + $i, 3).Value2 = [double](80 + $i * 10)
    }
    $ch = $ws3.Shapes.AddChart2(201, 51, 200, 10, 320, 200)
    $ch.Chart.SetSourceData($ws3.Range("A1:C5"))
    $ch.Chart.HasTitle = $true
    $ch.Chart.ChartTitle.Text = "월별 매출"
    $pie = $ws3.Shapes.AddChart2(251, 5, 200, 220, 260, 180)
    $pie.Chart.SetSourceData($ws3.Range("A1:B5"))
    $shape = $ws3.Shapes.AddShape(5, 10, 130, 150, 60)
    $shape.TextFrame2.TextRange.Text = "둥근 사각형 도형"
    $shape.Fill.ForeColor.RGB = (RGB 112 173 71)
    $line = $ws3.Shapes.AddConnector(1, 10, 210, 160, 260)
    $line.Line.ForeColor.RGB = (RGB 192 0 0)
    $line.Line.Weight = 2
    $ws3.Shapes.AddPicture($png, 0, -1, 10, 280, 120, 75) | Out-Null

    # ---------------------------------------------------------------- 4. 표 스타일
    $ws4 = $wb.Worksheets.Item(4)
    $ws4.Name = "표"
    $hdr = @("이름", "부서", "점수")
    $rowsT = @(@("김철수", "영업", 87), @("이영희", "개발", 92), @("박민수", "인사", 78), @("최지우", "개발", 95))
    for ($j = 0; $j -lt 3; $j++) { $ws4.Cells(1, 1 + $j).Value2 = $hdr[$j] }
    for ($i = 0; $i -lt 4; $i++) { for ($j = 0; $j -lt 3; $j++) { $v = $rowsT[$i][$j]; if ($v -is [string]) { $ws4.Cells(2 + $i, 1 + $j).Value2 = [string]$v } else { $ws4.Cells(2 + $i, 1 + $j).Value2 = [double]$v } } }
    $lo = $ws4.ListObjects.Add(1, $ws4.Range("A1:C5"), [Type]::Missing, 1)
    $lo.TableStyle = "TableStyleMedium9"
    $ws4.Columns("A:C").ColumnWidth = 12

    # ---------------------------------------------------------------- 5. 숨긴 시트
    $ws5 = $wb.Worksheets.Item(5)
    $ws5.Name = "숨김"
    $ws5.Range("A1").Value2 = "숨긴 시트 (출력되지 않아야 함)"
    $ws5.Visible = 0

    $wb.Worksheets.Item(1).Activate()
    if (Test-Path $out) { Remove-Item $out }
    $wb.SaveAs($out, 51)
    $wb.Close($false)
    "저장: $out"
} finally {
    $excel.Quit()
    [System.Runtime.InteropServices.Marshal]::ReleaseComObject($excel) | Out-Null
    Remove-Item $png -ErrorAction SilentlyContinue
}
