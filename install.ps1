# ClassPulse PowerPoint 추가 기능 — Windows 자동 설치 스크립트
#
# 최신 PowerPoint(Microsoft 365)에는 "내 추가 기능 업로드" 버튼이 없습니다.
# 대신 "신뢰할 수 있는 추가 기능 카탈로그(공유 폴더)"로 사이드로딩해야 합니다.
# 이 스크립트가 그 과정을 한 번에 처리합니다:
#   1) 매니페스트를 C:\ClassPulseAddin 으로 복사
#   2) 그 폴더를 SMB 공유(\\PC이름\ClassPulseAddin)로 게시
#   3) PowerPoint 신뢰 카탈로그 레지스트리에 그 공유를 등록
# 실행 후 PowerPoint 를 완전히 종료했다 다시 켜고,
#   삽입 → 추가 기능 → 고급(또는 내 추가 기능) → 공유 폴더 에서 Pulse 를 추가하세요.
#
# 관리자 권한이 필요합니다(SMB 공유 생성). 권한이 없으면 자동으로 UAC 창을 띄웁니다.

$ErrorActionPreference = 'Stop'

# --- 관리자 권한 자가 승격 ---
$isAdmin = ([Security.Principal.WindowsPrincipal][Security.Principal.WindowsIdentity]::GetCurrent()).IsInRole([Security.Principal.WindowsBuiltinRole]::Administrator)
if (-not $isAdmin) {
  Write-Host "관리자 권한이 필요합니다. UAC 창에서 '예'를 눌러주세요..." -ForegroundColor Yellow
  Start-Process -FilePath 'powershell.exe' -Verb RunAs -ArgumentList @(
    '-NoProfile', '-ExecutionPolicy', 'Bypass', '-File', "`"$PSCommandPath`""
  )
  return
}

$shareName = 'ClassPulseAddin'
$folder    = 'C:\ClassPulseAddin'
$pc        = $env:COMPUTERNAME
$unc       = "\\$pc\$shareName"
$srcDir    = $PSScriptRoot   # 이 스크립트(=office-addin 폴더) 위치
$manifests = @('manifest.xml', 'manifest-content.xml')

Write-Host "ClassPulse 추가 기능 설치 시작..." -ForegroundColor Cyan

# --- 1) 폴더 + 매니페스트 복사 ---
New-Item -ItemType Directory -Force -Path $folder | Out-Null
foreach ($m in $manifests) {
  $src = Join-Path $srcDir $m
  if (-not (Test-Path $src)) { throw "매니페스트를 찾을 수 없습니다: $src (이 스크립트를 office-addin 폴더 안에서 실행하세요)" }
  Copy-Item $src $folder -Force
}
Write-Host "  [1/3] 매니페스트 복사 완료 -> $folder" -ForegroundColor Green

# --- 2) SMB 공유 게시 (없을 때만) ---
$share = Get-SmbShare -Name $shareName -ErrorAction SilentlyContinue
if ($share) {
  if ($share.Path -ne $folder) {
    Write-Host "  [2/3] 기존 공유가 다른 폴더($($share.Path))를 가리킵니다. 재생성합니다." -ForegroundColor Yellow
    Remove-SmbShare -Name $shareName -Force
    New-SmbShare -Name $shareName -Path $folder -ReadAccess 'Everyone' | Out-Null
  }
  Write-Host "  [2/3] 공유 확인됨 -> $unc" -ForegroundColor Green
} else {
  New-SmbShare -Name $shareName -Path $folder -ReadAccess 'Everyone' | Out-Null
  Write-Host "  [2/3] 공유 생성됨 -> $unc" -ForegroundColor Green
}

# --- 3) PowerPoint 신뢰 카탈로그 레지스트리 등록 (없을 때만) ---
# Office 16.0 = 2016/2019/2021/Microsoft 365 공통
$catRoot = 'HKCU:\Software\Microsoft\Office\16.0\WEF\TrustedCatalogs'
New-Item -Path $catRoot -Force | Out-Null
$already = Get-ChildItem $catRoot -ErrorAction SilentlyContinue |
  Where-Object { (Get-ItemProperty $_.PSPath -ErrorAction SilentlyContinue).Url -eq $unc }
if ($already) {
  Write-Host "  [3/3] 신뢰 카탈로그 이미 등록됨" -ForegroundColor Green
} else {
  $guid = [guid]::NewGuid().ToString('B').ToUpper()   # {XXXX-...}
  $key  = Join-Path $catRoot $guid
  New-Item -Path $key -Force | Out-Null
  New-ItemProperty -Path $key -Name 'Id'    -Value $guid -PropertyType String -Force | Out-Null
  New-ItemProperty -Path $key -Name 'Url'   -Value $unc  -PropertyType String -Force | Out-Null
  New-ItemProperty -Path $key -Name 'Flags' -Value 1     -PropertyType DWord  -Force | Out-Null
  Write-Host "  [3/3] 신뢰 카탈로그 등록됨 -> $unc" -ForegroundColor Green
}

Write-Host ""
Write-Host "설치 완료!" -ForegroundColor Cyan
Write-Host "다음 순서로 마무리하세요:" -ForegroundColor White
Write-Host "  1. PowerPoint 를 완전히 종료했다가 다시 켜기" -ForegroundColor White
Write-Host "  2. 삽입 → 추가 기능 → (고급... 또는 내 추가 기능) → '공유 폴더' 탭" -ForegroundColor White
Write-Host "  3. 'Pulse 진행자'(작업창) 또는 '콘텐츠'(질문 슬라이드) 선택" -ForegroundColor White
Write-Host ""
Write-Host "※ '공유 폴더' 탭이 비어 있으면(조직 관리 PC 등):" -ForegroundColor DarkYellow
Write-Host "   파일 → 옵션 → 보안 센터 → 보안 센터 설정 → 신뢰할 수 있는 추가 기능 카탈로그" -ForegroundColor DarkYellow
Write-Host "   에서 아래 경로를 추가하고 '메뉴에 표시' 체크 후 PowerPoint 재시작." -ForegroundColor DarkYellow
Write-Host ""
Write-Host "※ 진행자 패널에서 '한꺼번에 삽입'이 '추가 기능 오류'로 뜨면," -ForegroundColor DarkYellow
Write-Host "   접이식('추가 기능 오류로 뜨나요?')을 펼치고 '발표 PC 이름' 칸에" -ForegroundColor DarkYellow
Write-Host "   이 PC의 이름만 입력하세요:" -ForegroundColor DarkYellow
Write-Host ""
Write-Host "      $pc" -ForegroundColor Green
Write-Host ""
Write-Host "   (전체 경로 $unc 를 넣어도 됩니다.)" -ForegroundColor DarkGray
Write-Host ""
Write-Host "아무 키나 누르면 닫힙니다..." -ForegroundColor DarkGray
$null = $Host.UI.RawUI.ReadKey('NoEcho,IncludeKeyDown')
