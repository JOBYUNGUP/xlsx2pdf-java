# 기능 시험용 Tomcat 실행·중지
# 사용법: .\tomcat.ps1 [run|debug|start|stop]
#   run   : 이 터미널에서 실행 (Ctrl+C 또는 stop으로 종료)
#   debug : run + 디버그 포트 localhost:8000 (VS Code "Tomcat 디버그 연결")
#   start : 별도 창에서 실행
#   stop  : 중지하고 끝날 때까지 기다림 (실행 중이 아니면 그대로 성공)
# Tomcat 위치: 환경 변수 CATALINA_HOME, 없으면 이 폴더 옆의 ..\tomcat
param([ValidateSet("run", "debug", "start", "stop")][string]$Action = "run")

$tomcatHome = $env:CATALINA_HOME
if (-not $tomcatHome) { $tomcatHome = Join-Path (Split-Path $PSScriptRoot -Parent) "tomcat" }
$catalina = Join-Path $tomcatHome "bin\catalina.bat"
if (-not (Test-Path $catalina)) {
    Write-Host "Tomcat을 찾을 수 없습니다: $tomcatHome (CATALINA_HOME 확인)"
    exit 1
}
$env:CATALINA_HOME = $tomcatHome
$env:CATALINA_BASE = $tomcatHome

function Test-Port([int]$port) {
    $c = Get-NetTCPConnection -LocalPort $port -State Listen -ErrorAction SilentlyContinue
    return [bool]$c
}

switch ($Action) {
    "stop" {
        if (-not (Test-Port 8005)) {
            Write-Host "Tomcat이 실행 중이 아닙니다."
            exit 0
        }
        & $catalina stop
        for ($i = 0; $i -lt 60 -and ((Test-Port 8080) -or (Test-Port 8005)); $i++) {
            Start-Sleep -Milliseconds 500
        }
        if (Test-Port 8080) {
            Write-Host "Tomcat이 30초 안에 끝나지 않았습니다."
            exit 1
        }
        Write-Host "Tomcat 중지됨"
        exit 0
    }
    default {
        if (Test-Port 8080) {
            Write-Host "포트 8080이 이미 사용 중입니다. 먼저 .\tomcat.ps1 stop"
            exit 1
        }
        if (-not (Test-Path (Join-Path $PSScriptRoot "erms-web\target\erms-web\WEB-INF"))) {
            Write-Host "웹앱이 빌드되지 않았습니다. 먼저 .\web-build.ps1"
            exit 1
        }
        Write-Host "주소: http://localhost:8080/erms/"
        if ($Action -ne "start") {
            chcp 65001 > $null   # Tomcat 콘솔 로그(UTF-8)의 한글이 터미널에서 깨지지 않게
        }
        switch ($Action) {
            "run"   { & $catalina run }
            "debug" { & $catalina jpda run }
            "start" { & $catalina start }
        }
        exit $LASTEXITCODE
    }
}
