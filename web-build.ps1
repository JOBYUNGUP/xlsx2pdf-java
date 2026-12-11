# 라이브러리 설치 + 기능 시험 웹앱(erms-web) 빌드 (결과: erms-web\target\erms-web)
# 사용법: .\web-build.ps1 [-SkipLibrary]
# Tomcat이 실행 중이면 WEB-INF\lib의 jar가 잠겨 실패하므로 먼저 .\tomcat.ps1 stop
param([switch]$SkipLibrary)

Set-Location $PSScriptRoot

if (-not $SkipLibrary) {
    Write-Host "라이브러리 빌드·설치 (mvn install)"
    mvn -q install -DskipTests
    if ($LASTEXITCODE -ne 0) { exit $LASTEXITCODE }
}

Write-Host "웹앱 빌드 (erms-web)"
mvn -q -f erms-web\pom.xml package
if ($LASTEXITCODE -ne 0) { exit $LASTEXITCODE }
Write-Host "완료: erms-web\target\erms-web"
