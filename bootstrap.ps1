# ClassPulse PowerPoint 추가 기능 — Windows 원클릭 부트스트랩
#
# 사용 (PowerShell):
#   irm https://raw.githubusercontent.com/tgtec26/classpulse-addin-setup/main/bootstrap.ps1 | iex
#
# 매니페스트와 설치 스크립트를 내려받아 install.ps1 을 실행한다.
# install.ps1 이 SMB 공유 생성을 위해 스스로 관리자 권한(UAC)을 요청한다.

$ErrorActionPreference = 'Stop'
$base = 'https://raw.githubusercontent.com/tgtec26/classpulse-addin-setup/main'
$tmp  = Join-Path $env:TEMP 'classpulse-addin-setup'
New-Item -ItemType Directory -Force -Path $tmp | Out-Null

Write-Host "ClassPulse 추가 기능 파일 다운로드 중..." -ForegroundColor Cyan
foreach ($f in 'manifest.xml', 'manifest-content.xml', 'install.ps1') {
  Invoke-WebRequest -Uri "$base/$f" -OutFile (Join-Path $tmp $f) -UseBasicParsing
}

& (Join-Path $tmp 'install.ps1')
