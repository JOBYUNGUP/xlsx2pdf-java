# 개발용: Excel이 화면에 그리는 모습을 그림으로 저장 (HTML 변환 결과와 비교용)
# 사용법: .\excel-shot.ps1 입력.xlsx 출력.png [시트 번호(1부터)] [범위, 기본: 사용 범위 + 그림]
param([string]$Xlsx, [string]$Out, [int]$Sheet = 1, [string]$Range = "")

$ErrorActionPreference = "Stop"
Add-Type -AssemblyName System.Windows.Forms
Add-Type -AssemblyName System.Drawing

$excel = New-Object -ComObject Excel.Application
$excel.Visible = $true
$excel.WindowState = -4140  # 최소화
$excel.DisplayAlerts = $false
try {
    $wb = $excel.Workbooks.Open((Resolve-Path $Xlsx).Path, 0, $true)
    $ws = $wb.Worksheets.Item($Sheet)
    $ws.Activate()
    if ($Range -eq "") {
        $r = $ws.UsedRange
        $lastRow = $r.Row + $r.Rows.Count - 1
        $lastCol = $r.Column + $r.Columns.Count - 1
        foreach ($s in $ws.Shapes) {
            $lastRow = [Math]::Max($lastRow, $s.BottomRightCell.Row)
            $lastCol = [Math]::Max($lastCol, $s.BottomRightCell.Column)
        }
        $rng = $ws.Range($ws.Cells(1, 1), $ws.Cells($lastRow, $lastCol))
    } else {
        $rng = $ws.Range($Range)
    }
    [System.Windows.Forms.Clipboard]::Clear()
    # xlScreen(1), xlBitmap(2): 화면에 보이는 그대로 (눈금선 포함)
    $rng.CopyPicture(1, 2)
    Start-Sleep -Milliseconds 300
    $img = [System.Windows.Forms.Clipboard]::GetImage()
    if ($img -eq $null) { throw "클립보드에 그림이 없습니다." }
    $img.Save($Out, [System.Drawing.Imaging.ImageFormat]::Png)
    "$Out ($($img.Width)x$($img.Height))"
    $wb.Close($false)
} finally {
    $excel.Quit()
    [System.Runtime.InteropServices.Marshal]::ReleaseComObject($excel) | Out-Null
}
