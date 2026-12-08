# 개발용: 시험 파일의 셀마다 Excel이 보여 주는 글자(Range.Text)를 저장 (FormatProbe 참고)
# 사용법: .\format-probe.ps1 probe.xlsx excel.tsv
param([string]$Xlsx, [string]$Out)
$ErrorActionPreference = "Stop"
$excel = New-Object -ComObject Excel.Application
$excel.Visible = $false
$excel.DisplayAlerts = $false
$lines = New-Object System.Collections.Generic.List[string]
try {
    $path = (Resolve-Path $Xlsx).Path
    try {
        $wb = $excel.Workbooks.Open($path, 0, $true)
    } catch {
        # 형식 오류가 있으면 복구 모드로 열기 (복구된 형식은 F 줄로 확인)
        "일반 열기 실패, 복구 모드로 엽니다: $($_.Exception.Message)"
        $wb = $excel.Workbooks.Open($path, 0, $true, [Type]::Missing, [Type]::Missing, [Type]::Missing, [Type]::Missing,
            [Type]::Missing, [Type]::Missing, [Type]::Missing, [Type]::Missing, [Type]::Missing, [Type]::Missing, [Type]::Missing, 1)
    }
    $ws = $wb.Worksheets.Item(1)
    $used = $ws.UsedRange
    $rows = $used.Rows.Count
    $cols = $used.Columns.Count
    for ($r = 2; $r -le $rows; $r++) {
        $lines.Add("F`t$($r - 1)`t$([string]$ws.Cells($r, 2).NumberFormat)")
        for ($c = 2; $c -le $cols; $c++) {
            $t = [string]$ws.Cells($r, $c).Text
            $lines.Add("$($r - 1)`t$($c - 1)`t$t")
        }
    }
    $wb.Close($false)
} finally {
    $excel.Quit()
    [System.Runtime.InteropServices.Marshal]::ReleaseComObject($excel) | Out-Null
}
[System.IO.File]::WriteAllLines($ExecutionContext.SessionState.Path.GetUnresolvedProviderPathFromPSPath($Out), $lines, (New-Object System.Text.UTF8Encoding $false))
"$Out ($($lines.Count)칸)"
