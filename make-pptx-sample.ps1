# 개발용: PowerPoint로 기능 종합 시험 파일을 만듭니다 (samples\slides.pptx)
# 사용법: powershell -STA -ExecutionPolicy Bypass -File .\make-pptx-sample.ps1
$ErrorActionPreference = "Stop"
Add-Type -AssemblyName System.Drawing
$out = Join-Path $PSScriptRoot "samples\slides.pptx"
$tmp = Join-Path $env:TEMP "xlsx2pdf-pptx"
New-Item -ItemType Directory -Force $tmp | Out-Null

# 시험용 그림: PNG(투명 배경) · JPEG(사진 대용 그라데이션)
$png = Join-Path $tmp "logo.png"
$bmp = New-Object System.Drawing.Bitmap 240, 160
$g = [System.Drawing.Graphics]::FromImage($bmp)
$g.SmoothingMode = "AntiAlias"
$g.Clear([System.Drawing.Color]::Transparent)
$g.FillEllipse((New-Object System.Drawing.SolidBrush ([System.Drawing.Color]::FromArgb(255, 68, 114, 196))), 10, 10, 140, 140)
$g.FillRectangle((New-Object System.Drawing.SolidBrush ([System.Drawing.Color]::FromArgb(200, 237, 125, 49))), 100, 40, 130, 90)
$g.DrawString("LOGO", (New-Object System.Drawing.Font "Arial", 28, ([System.Drawing.FontStyle]::Bold)), [System.Drawing.Brushes]::White, 40, 60)
$g.Dispose(); $bmp.Save($png, [System.Drawing.Imaging.ImageFormat]::Png); $bmp.Dispose()

$jpg = Join-Path $tmp "photo.jpg"
$bmp = New-Object System.Drawing.Bitmap 800, 500
$g = [System.Drawing.Graphics]::FromImage($bmp)
$rect = New-Object System.Drawing.Rectangle 0, 0, 800, 500
$lg = New-Object System.Drawing.Drawing2D.LinearGradientBrush $rect, ([System.Drawing.Color]::FromArgb(255, 30, 90, 160)), ([System.Drawing.Color]::FromArgb(255, 250, 220, 120)), 35
$g.FillRectangle($lg, $rect)
for ($i = 0; $i -lt 12; $i++) {
    $g.FillEllipse((New-Object System.Drawing.SolidBrush ([System.Drawing.Color]::FromArgb(120, 255, 255, 255))), 40 + $i * 60, 300 - ($i % 4) * 50, 50, 50)
}
$g.DrawString("사진 샘플 800x500", (New-Object System.Drawing.Font "맑은 고딕", 30), [System.Drawing.Brushes]::White, 30, 30)
$g.Dispose(); $bmp.Save($jpg, [System.Drawing.Imaging.ImageFormat]::Jpeg); $bmp.Dispose()

$pp = New-Object -ComObject PowerPoint.Application
try {
    # 차트·SmartArt는 창이 있는 프레젠테이션에서만 만들 수 있음 (최소화)
    $pp.Visible = -1; $pp.WindowState = 2
    $pres = $pp.Presentations.Add(-1)
    $pres.PageSetup.SlideWidth = 960; $pres.PageSetup.SlideHeight = 540

    function Rgb($r, $gg, $b) { return $r + $gg * 256 + $b * 65536 }

    # 1. 제목 슬라이드
    $s = $pres.Slides.Add(1, 1)
    $s.Shapes.Item(1).TextFrame.TextRange.Text = "2026년 4분기 실적 보고"
    $s.Shapes.Item(2).TextFrame.TextRange.Text = "영업기획팀 · Sales Planning Team"

    # 2. 글머리 기호·번호·글자 서식
    $s = $pres.Slides.Add(2, 2)
    $s.Shapes.Item(1).TextFrame.TextRange.Text = "주요 성과 Highlights"
    $tr = $s.Shapes.Item(2).TextFrame.TextRange
    $tr.Text = "매출 전년 대비 12.5% 증가`r국내 시장 점유율 1위 유지`r신규 고객 1,250곳 확보`r수도권 820곳`r지방 430곳`r영업 이익률 개선 (8.2% → 9.7%)`rRevenue grew by 12.5% year over year"
    $tr.Paragraphs(4).IndentLevel = 2; $tr.Paragraphs(5).IndentLevel = 2
    $tr.Paragraphs(1).Characters(1, 2).Font.Bold = 1
    $tr.Paragraphs(1).Characters(10, 5).Font.Color.RGB = (Rgb 192 0 0)
    $tr.Paragraphs(2).Characters(10, 2).Font.Italic = 1
    $tr.Paragraphs(3).Characters(4, 5).Font.Underline = 1
    $tr.Paragraphs(7).Font.Name = "Arial"

    # 3. 번호 목록, 양쪽 맞춤, 줄 간격, 위/아래 첨자, 링크
    $s = $pres.Slides.Add(3, 11)   # 제목만
    $s.Shapes.Item(1).TextFrame.TextRange.Text = "문단 서식"
    $tb = $s.Shapes.AddTextbox(1, 40, 110, 420, 380)
    $tb.TextFrame.WordWrap = -1
    $t = $tb.TextFrame.TextRange
    $t.Text = "첫째 항목입니다`r둘째 항목입니다`r셋째 항목입니다`r양쪽 맞춤 문단: 가나다라마바사 아자차카타파하 가나다라마바사 아자차카타파하 가나다라마바사 아자차카타파하 가나다라마바사 아자차카타파하 끝.`rH2O, E=mc2, x1`r자세한 내용은 홈페이지를 참고하세요."
    $t.Font.Size = 16
    for ($i = 1; $i -le 3; $i++) { $t.Paragraphs($i).ParagraphFormat.Bullet.Type = 2 }
    $t.Paragraphs(4).ParagraphFormat.Alignment = 4   # 양쪽
    $t.Paragraphs(4).ParagraphFormat.SpaceWithin = 1.3
    $t.Paragraphs(5).Characters(2, 1).Font.Subscript = -1
    $t.Paragraphs(5).Characters(9, 1).Font.Superscript = -1
    $t.Paragraphs(5).Characters(12, 1).Font.Subscript = -1
    $link = $t.Paragraphs(6).Characters(8, 5)
    $link.ActionSettings(1).Hyperlink.Address = "https://www.example.com/"
    $tb2 = $s.Shapes.AddTextbox(5, 520, 110, 60, 380)   # 세로 쓰기
    $tb2.TextFrame.TextRange.Text = "세로 쓰기 글자"
    $tb2.TextFrame.TextRange.Font.Size = 20
    $tb3 = $s.Shapes.AddTextbox(1, 620, 110, 300, 120)
    $tb3.TextFrame.TextRange.Text = "가운데 정렬`r오른쪽 정렬"
    $tb3.TextFrame.TextRange.Paragraphs(1).ParagraphFormat.Alignment = 2
    $tb3.TextFrame.TextRange.Paragraphs(2).ParagraphFormat.Alignment = 3
    $tb3.Line.Visible = -1; $tb3.Line.ForeColor.RGB = (Rgb 128 128 128)
    $tb4 = $s.Shapes.AddTextbox(1, 620, 260, 300, 60)
    $tb4.TextFrame.TextRange.Text = "큰 글자 굵게 기울임"
    $tb4.TextFrame.TextRange.Font.Size = 28; $tb4.TextFrame.TextRange.Font.Bold = -1; $tb4.TextFrame.TextRange.Font.Italic = -1
    $tb4.TextFrame.TextRange.Font.Name = "바탕"
    $tb5 = $s.Shapes.AddTextbox(1, 620, 340, 300, 60)
    $tb5.TextFrame.TextRange.Text = "취소선 Strike 및 그림자"
    $tb5.TextFrame.TextRange.Font.Size = 20
    $tb5.TextFrame2.TextRange.Font.Strike = 1
    $tb5.TextFrame.TextRange.Font.Shadow = -1

    # 4. 도형
    $s = $pres.Slides.Add(4, 11)
    $s.Shapes.Item(1).TextFrame.TextRange.Text = "도형과 채우기"
    $r = $s.Shapes.AddShape(1, 40, 120, 160, 100)          # 사각형 + 그라데이션
    $r.Fill.TwoColorGradient(1, 1); $r.Fill.ForeColor.RGB = (Rgb 68 114 196); $r.Fill.BackColor.RGB = (Rgb 255 255 255)
    $r.TextFrame.TextRange.Text = "그라데이션"
    $r = $s.Shapes.AddShape(5, 230, 120, 160, 100)         # 둥근 사각형
    $r.Fill.ForeColor.RGB = (Rgb 112 173 71); $r.Line.Weight = 3; $r.Line.ForeColor.RGB = (Rgb 56 87 35)
    $r.TextFrame.TextRange.Text = "둥근 사각형"
    $r = $s.Shapes.AddShape(9, 420, 120, 140, 100)         # 타원 + 그림자
    $r.Fill.ForeColor.RGB = (Rgb 237 125 49); $r.Shadow.Visible = -1; $r.Shadow.OffsetX = 6; $r.Shadow.OffsetY = 6
    $r = $s.Shapes.AddShape(33, 590, 130, 160, 80)         # 오른쪽 화살표
    $r.Fill.ForeColor.RGB = (Rgb 165 165 165); $r.Rotation = 20
    $r = $s.Shapes.AddShape(92, 780, 110, 130, 130)        # 별 5
    $r.Fill.ForeColor.RGB = (Rgb 255 192 0); $r.Fill.Transparency = 0.4
    $r = $s.Shapes.AddShape(105, 40, 280, 180, 100)        # 말풍선
    $r.Fill.ForeColor.RGB = (Rgb 255 255 255); $r.Line.ForeColor.RGB = (Rgb 68 114 196)
    $r.TextFrame.TextRange.Text = "말풍선 설명"; $r.TextFrame.TextRange.Font.Color.RGB = (Rgb 0 0 0)
    $r = $s.Shapes.AddShape(7, 260, 280, 140, 110)         # 삼각형 + 뒤집기
    $r.Fill.ForeColor.RGB = (Rgb 91 155 213); $r.Flip(1)
    $r = $s.Shapes.AddShape(4, 430, 280, 150, 110)         # 다이아몬드(마름모)
    $r.Fill.Patterned(6); $r.Fill.ForeColor.RGB = (Rgb 192 0 0); $r.Fill.BackColor.RGB = (Rgb 255 230 230)
    $l = $s.Shapes.AddLine(620, 300, 900, 380)
    $l.Line.Weight = 2.5; $l.Line.EndArrowheadStyle = 2; $l.Line.DashStyle = 4; $l.Line.ForeColor.RGB = (Rgb 192 0 0)
    $r = $s.Shapes.AddShape(52, 620, 400, 120, 90)         # 하트 대신 육각형
    $r.Fill.ForeColor.RGB = (Rgb 112 48 160)
    $r = $s.Shapes.AddShape(1, 780, 400, 130, 90)          # 방사형 그라데이션
    $r.Fill.TwoColorGradient(7, 1); $r.Fill.ForeColor.RGB = (Rgb 255 255 255); $r.Fill.BackColor.RGB = (Rgb 0 112 192)

    # 5. 그림
    $s = $pres.Slides.Add(5, 11)
    $s.Shapes.Item(1).TextFrame.TextRange.Text = "그림"
    $p = $s.Shapes.AddPicture($jpg, 0, -1, 40, 120, 400, 250)
    $p.Line.Visible = -1; $p.Line.Weight = 4; $p.Line.ForeColor.RGB = (Rgb 255 255 255)
    $p = $s.Shapes.AddPicture($jpg, 0, -1, 480, 120, 200, 125)
    $p.PictureFormat.CropLeft = 200; $p.PictureFormat.CropTop = 50
    $p = $s.Shapes.AddPicture($png, 0, -1, 720, 120, 180, 120)
    $p.Rotation = 15
    $p = $s.Shapes.AddPicture($png, 0, -1, 500, 320, 120, 80)
    $p.Fill.Transparency = 0; $p.PictureFormat.TransparentBackground = 0
    $p.Flip(0)
    $p = $s.Shapes.AddPicture($jpg, 0, -1, 680, 320, 240, 150)
    $p.PictureFormat.Brightness = 0.6

    # 6. 표
    $s = $pres.Slides.Add(6, 11)
    $s.Shapes.Item(1).TextFrame.TextRange.Text = "표"
    $tbl = $s.Shapes.AddTable(5, 4, 60, 120, 840, 300).Table
    $data = @(@("지역", "1분기", "2분기", "합계"), @("서울", "1,200", "1,350", "2,550"), @("부산", "800", "870", "1,670"), @("대구", "560", "610", "1,170"), @("합계", "2,560", "2,830", "5,390"))
    for ($i = 1; $i -le 5; $i++) { for ($j = 1; $j -le 4; $j++) {
        $tbl.Cell($i, $j).Shape.TextFrame.TextRange.Text = $data[$i - 1][$j - 1]
        if ($j -gt 1) { $tbl.Cell($i, $j).Shape.TextFrame.TextRange.ParagraphFormat.Alignment = 3 }
    } }
    $tbl.Cell(5, 1).Shape.TextFrame.TextRange.Font.Bold = -1
    $tbl.Cell(2, 4).Shape.Fill.ForeColor.RGB = (Rgb 255 242 204)

    # 7. 차트 (막대·원형)
    $s = $pres.Slides.Add(7, 11)
    $s.Shapes.Item(1).TextFrame.TextRange.Text = "차트"
    try {
        $c = $s.Shapes.AddChart2(-1, 51, 40, 110, 440, 400).Chart     # 묶은 세로 막대
        $c.ChartData.Workbook.Close()
        $c = $s.Shapes.AddChart2(-1, 5, 500, 110, 420, 400).Chart      # 원형
        $c.ChartData.Workbook.Close()
    } catch { "차트 생략: $($_.Exception.Message)" }

    # 8. 그룹·연결선·SmartArt
    $s = $pres.Slides.Add(8, 11)
    $s.Shapes.Item(1).TextFrame.TextRange.Text = "그룹과 SmartArt"
    $a = $s.Shapes.AddShape(1, 60, 140, 120, 60); $a.TextFrame.TextRange.Text = "시작"
    $b = $s.Shapes.AddShape(1, 60, 300, 120, 60); $b.TextFrame.TextRange.Text = "끝"
    $cn = $s.Shapes.AddConnector(2, 0, 0, 10, 10)
    $cn.ConnectorFormat.BeginConnect($a, 3); $cn.ConnectorFormat.EndConnect($b, 1); $cn.Line.EndArrowheadStyle = 2
    $grp = $s.Shapes.Range([object[]]@($a.Name, $b.Name, $cn.Name)).Group()
    $grp.Rotation = 10
    try {
        $sa = $s.Shapes.AddSmartArt($pp.SmartArtLayouts.Item(1), 300, 120, 600, 380)
        $nodes = $sa.SmartArt.AllNodes
        $nodes.Item(1).TextFrame2.TextRange.Text = "기획"
        $nodes.Item(2).TextFrame2.TextRange.Text = "개발"
        $nodes.Item(3).TextFrame2.TextRange.Text = "출시"
    } catch { "SmartArt 생략: $($_.Exception.Message)" }

    # 9. 배경 그림·그라데이션 배경
    $s = $pres.Slides.Add(9, 12)   # 빈 화면
    $s.FollowMasterBackground = 0
    $s.Background.Fill.UserPicture($jpg)
    $t = $s.Shapes.AddTextbox(1, 100, 200, 760, 100)
    $t.TextFrame.TextRange.Text = "배경 그림 위의 글자"
    $t.TextFrame.TextRange.Font.Size = 44; $t.TextFrame.TextRange.Font.Color.RGB = (Rgb 255 255 255)
    $t.TextFrame.TextRange.ParagraphFormat.Alignment = 2
    $s = $pres.Slides.Add(10, 12)
    $s.FollowMasterBackground = 0
    $s.Background.Fill.TwoColorGradient(2, 1); $s.Background.Fill.ForeColor.RGB = (Rgb 31 56 100); $s.Background.Fill.BackColor.RGB = (Rgb 157 195 230)
    $t = $s.Shapes.AddTextbox(1, 100, 220, 760, 100)
    $t.TextFrame.TextRange.Text = "감사합니다 Thank you"
    $t.TextFrame.TextRange.Font.Size = 48; $t.TextFrame.TextRange.Font.Color.RGB = (Rgb 255 255 255)
    $t.TextFrame.TextRange.ParagraphFormat.Alignment = 2

    # 11. 숨긴 슬라이드 (PDF에 나오지 않아야 함)
    $s = $pres.Slides.Add(11, 12)
    $s.Shapes.AddTextbox(1, 100, 200, 500, 100).TextFrame.TextRange.Text = "숨긴 슬라이드"
    $s.SlideShowTransition.Hidden = -1

    $pres.SaveAs($out, 24)   # ppSaveAsOpenXMLPresentation
    $pres.Close()
    "저장: $out"
} finally {
    $pp.Quit()
    [void][Runtime.InteropServices.Marshal]::ReleaseComObject($pp)
}
