# 샘플 xlsx를 PDF로 변환해 확인합니다. (결과: target\sample-output)
# 사용법: .\run-samples.ps1 [샘플 폴더]
param([string]$Samples = "samples")

$ErrorActionPreference = "Stop"
Set-Location $PSScriptRoot

mvn -q test-compile
if ($LASTEXITCODE -ne 0) { exit $LASTEXITCODE }

$cpFile = "target\test-classpath.txt"
mvn -q dependency:build-classpath "-Dmdep.outputFile=$cpFile" "-Dmdep.includeScope=test"
if ($LASTEXITCODE -ne 0) { exit $LASTEXITCODE }
$deps = (Get-Content $cpFile -Raw).Trim()

java -Xmx1g -cp "target\classes;target\test-classes;$deps" com.example.export.SampleRunner $Samples target\sample-output
exit $LASTEXITCODE
