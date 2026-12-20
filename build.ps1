# ChurchPPTMaker 빌드 스크립트
#   .\build.ps1            가상환경(.venv) 준비 → 패키지 설치 → dist\ChurchPPTMaker\ (exe + _internal) 와 배포용 zip 생성
#   .\build.ps1 -Clean     build\, dist\ 를 지우고 새로 빌드
#   .\build.ps1 -Version 1.2.0   version.py 의 버전을 1.2.0 으로 바꾼 뒤 빌드
# 버전은 version.py 하나에서 관리 → 화면 제목과 exe 파일 속성(파일/제품 버전)에 함께 반영된다.
# 폴더(onedir) 빌드: exe 하나(onefile)는 켤 때마다 내용물을 임시 폴더에 풀어 창이 뜨기까지 1.6~3.5초 걸렸다
# (GitHub Windows 러너 실측, onedir 0.63~0.78초). zip 은 폴더 '안의' 파일을 담으므로 기존 프로그램 폴더에 풀면
# ChurchPPTMaker.exe 를 덮어쓰고 config.json·templates\ 등은 그대로 남는다.
param([switch]$Clean, [string]$Version)

$ErrorActionPreference = 'Stop'
Set-Location $PSScriptRoot

$venvPy = Join-Path $PSScriptRoot '.venv\Scripts\python.exe'

if (-not (Test-Path $venvPy)) {
    Write-Host '[1/3] 가상환경(.venv) 생성' -ForegroundColor Cyan
    if (Get-Command py -ErrorAction SilentlyContinue) { py -3 -m venv .venv }
    elseif (Get-Command python -ErrorAction SilentlyContinue) { python -m venv .venv }
    else { throw 'Python 3.10 이상이 필요합니다. https://www.python.org 에서 설치하세요.' }
    if ($LASTEXITCODE -ne 0) { throw '가상환경 생성 실패' }
} else {
    Write-Host '[1/3] 가상환경(.venv) 사용' -ForegroundColor Cyan
}

Write-Host '[2/3] 패키지 설치' -ForegroundColor Cyan
& $venvPy -m pip install --disable-pip-version-check -q -r requirements-build.txt
if ($LASTEXITCODE -ne 0) { throw '패키지 설치 실패' }

if ($Clean) {
    Remove-Item -Recurse -Force build, dist -ErrorAction SilentlyContinue
}
# 예전 exe 하나 빌드의 결과물은 헷갈리지 않게 지움
Remove-Item -Force dist\ChurchPPTMaker.exe, dist\ChurchPPTMaker-v*.zip -ErrorAction SilentlyContinue

if ($Version) {
    & $venvPy version.py --set $Version
    if ($LASTEXITCODE -ne 0) { throw '버전 변경 실패' }
}
$versionInfo = Join-Path $PSScriptRoot 'build\version_info.txt'
$appVersion = (& $venvPy version.py --write-info $versionInfo)
if ($LASTEXITCODE -ne 0) { throw '버전 정보 생성 실패' }

Write-Host "[3/3] PyInstaller 빌드 (v$appVersion)" -ForegroundColor Cyan
& $venvPy -m PyInstaller --noconfirm --clean --onedir --windowed `
    --name ChurchPPTMaker --icon assets/app.ico --add-data "assets/app.ico;assets" `
    --version-file $versionInfo --collect-data customtkinter main.py
if ($LASTEXITCODE -ne 0) { throw 'PyInstaller 빌드 실패' }

$appDir = Join-Path $PSScriptRoot 'dist\ChurchPPTMaker'
$exe = Join-Path $appDir 'ChurchPPTMaker.exe'
if (-not (Test-Path $exe)) { throw "exe 가 만들어지지 않았습니다: $exe" }
$zip = Join-Path $PSScriptRoot "dist\ChurchPPTMaker-v$appVersion.zip"
Compress-Archive -Path (Join-Path $appDir '*') -DestinationPath $zip -Force
$dirMB = [math]::Round(((Get-ChildItem $appDir -Recurse -File | Measure-Object Length -Sum).Sum) / 1MB, 1)
$zipMB = [math]::Round((Get-Item $zip).Length / 1MB, 1)
Write-Host "완료: $exe (v$appVersion, 폴더 $dirMB MB)" -ForegroundColor Green
Write-Host "배포용: $zip ($zipMB MB) — 프로그램 폴더에 풀어 덮어쓰기" -ForegroundColor Green
