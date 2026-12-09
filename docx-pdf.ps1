# 개발용: Word "PDF로 저장" 결과 만들기 (변환 결과 비교용)
# 사용법: .\docx-pdf.ps1 입력.docx 출력.pdf
param([string]$In, [string]$Out)
$ErrorActionPreference = "Stop"
$w = New-Object -ComObject Word.Application
try {
    # COM 인수로 넘기는 경로는 반드시 [string]으로 (PowerShell 개체로 감싼 문자열을 넘기면 Word가 멈춤)
    [string]$src = (Resolve-Path $In).Path
    [string]$dst = [System.IO.Path]::GetFullPath((Join-Path (Get-Location).Path $Out))
    $d = $w.Documents.Open($src, $false, $true)   # 읽기 전용
    $d.ExportAsFixedFormat($dst, 17)
    $d.Close(0)
    "저장: $dst"
} finally {
    try { $w.NormalTemplate.Saved = $true } catch { }
    $w.Quit()
}
