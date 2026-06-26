# ClassPulse PowerPoint 추가 기능 — 원클릭 설치

발표자 PC(Windows·Mac)에 ClassPulse PowerPoint 추가 기능을 한 줄 명령어로 설치합니다.
Slido·Mentimeter처럼 슬라이드에 질문을 고정하고, 진행자 패널에서 실시간으로 진행합니다.

> 데스크톱 PowerPoint 전용입니다(웹·모바일 미지원). 추가 기능 자체는 프로덕션
> 서버(`https://classpulse-d5mq.onrender.com`)를 가리키므로, 설치 후 바로 사용할 수 있습니다.

---

## Windows (PowerShell)

PowerShell 을 열고 아래 한 줄을 붙여넣어 실행하세요. 중간에 UAC 창이 뜨면 **예**를 누릅니다.

```powershell
irm https://raw.githubusercontent.com/tgtec26/classpulse-addin-setup/main/bootstrap.ps1 | iex
```

하는 일:
- 매니페스트를 `C:\ClassPulseAddin` 으로 내려받음
- 그 폴더를 `\\<PC이름>\ClassPulseAddin` 네트워크 공유로 게시(관리자 권한 필요)
- PowerPoint 신뢰할 수 있는 추가 기능 카탈로그에 등록

설치가 끝나면 콘솔이 **이 PC의 이름**을 알려줍니다. PowerPoint 를 다시 켜고
**삽입 → 추가 기능 → (고급… 또는 내 추가 기능) → 공유 폴더** 에서 ClassPulse 를 고르세요.

## macOS (터미널)

```bash
curl -fsSL https://raw.githubusercontent.com/tgtec26/classpulse-addin-setup/main/install.sh | bash
```

매니페스트를 PowerPoint 의 `wef` 폴더에 복사합니다(관리자 권한 불필요). PowerPoint 를
`⌘+Q` 로 완전히 종료했다가 다시 켜고 **삽입 → 추가 기능 → 내 추가 기능** 에서 고릅니다.

---

## 한꺼번에 삽입(전체 질문 슬라이드)

진행자 패널의 **"이 PPT에 질문 슬라이드 삽입"** 버튼으로 방의 모든 질문을 한 번에 넣습니다.

- **Mac / 개발자 모드가 허용된 Windows**: 그대로 동작합니다.
- **직장 PC 등 개발자 모드가 막힌 Windows**: 패널의 접이식
  **"한꺼번에 삽입이 '추가 기능 오류'로 뜨나요?"** 를 펼치고 **발표 PC 이름**(예: `CHOIJONGHUN`)을
  입력하면 신뢰할 수 있는 카탈로그로 삽입됩니다. PC 이름은 위 Windows 설치가 끝날 때 알려줍니다.

---

## 파일

| 파일 | 용도 |
|---|---|
| `bootstrap.ps1` | Windows `irm \| iex` 진입점 — 파일 내려받아 `install.ps1` 실행 |
| `install.ps1` | Windows 본 설치(공유 + 신뢰 카탈로그), UAC 자가 승격 |
| `install.sh` | macOS `curl \| bash` 진입점 — wef 폴더에 매니페스트 복사 |
| `manifest.xml` | 작업창(진행자 패널) 추가 기능 매니페스트 |
| `manifest-content.xml` | 콘텐츠(질문 고정 슬라이드) 추가 기능 매니페스트 |

> **동기화 주의**: `manifest.xml`·`manifest-content.xml`·`install.ps1` 은 본 저장소
> (classpulse)의 `office-addin/` 에서 복사한 사본입니다. 원본이 바뀌면 이 저장소에도
> 반영해야 합니다.
