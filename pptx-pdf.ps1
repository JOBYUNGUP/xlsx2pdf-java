# 개발용: PowerPoint "PDF로 저장" 결과 만들기 (변환 결과 비교용)
# 사용법: .\pptx-pdf.ps1 입력.pptx 출력.pdf
param([string]$In, [string]$Out)
$ErrorActionPreference = "Stop"
$pp = New-Object -ComObject PowerPoint.Application
try {
    $src = (Resolve-Path $In).Path
    $dst = [System.IO.Path]::GetFullPath($Out)
    $pres = $pp.Presentations.Open($src, -1, 0, 0)   # 읽기 전용, 창 없음
    $pres.SaveAs($dst, 32)   # ppSaveAsPDF
    $pres.Close()
    "저장: $dst"
} finally {
    $pp.Quit()
    [void][Runtime.InteropServices.Marshal]::ReleaseComObject($pp)
}
