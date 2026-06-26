#!/bin/bash
# ClassPulse PowerPoint 추가 기능 — macOS 원클릭 설치
#
# 사용 (터미널):
#   curl -fsSL https://raw.githubusercontent.com/tgtec26/classpulse-addin-setup/main/install.sh | bash
#
# 매니페스트를 PowerPoint 의 wef 폴더에 내려받아 사이드로딩한다.
# (관리자 권한·공유·레지스트리 불필요.)

set -e

base="https://raw.githubusercontent.com/tgtec26/classpulse-addin-setup/main"
WEF="$HOME/Library/Containers/com.microsoft.Powerpoint/Data/Documents/wef"

echo "ClassPulse 추가 기능 설치 (macOS)..."
mkdir -p "$WEF"
curl -fsSL "$base/manifest.xml"          -o "$WEF/manifest.xml"
curl -fsSL "$base/manifest-content.xml"  -o "$WEF/manifest-content.xml"

echo ""
echo "설치 완료! 다음 순서로 마무리하세요:"
echo "  1. PowerPoint 를 ⌘+Q 로 완전히 종료했다가 다시 켜기"
echo "  2. 삽입 → 추가 기능 → 내 추가 기능"
echo "  3. 'Pulse 진행자'(작업창) 또는 '콘텐츠'(질문 슬라이드) 선택"
