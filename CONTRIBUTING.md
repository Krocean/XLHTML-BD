# 함께 만들기

XLHTML-BD 에 관심 가져 주셔서 고맙습니다. 목표는 **엑셀 시트 위에서 웹 페이지가 그대로 움직이고, 셀과 이어지는 것**입니다.

## 이렇게 참여할 수 있어요

| 하고 싶은 것 | 방법 |
|---|---|
| 내 PC 에서 돌려 본 결과 알리기 | 이슈 → "PC 실행 결과". 예제를 만들어 본 보고를 붙여 주세요(사용자 이름·경로는 지워 주세요). 확인한 PC 가 1대뿐이라 가장 큰 도움입니다 |
| 문제 알리기 | 이슈 → "문제 신고". 무엇을 했고, 무엇을 기대했고, 무엇이 나왔는지 |
| 아이디어 | 이슈 → "제안" |
| 코드·문서 고치기 | 저장소를 Fork → 고치고 → Pull Request |

특히 이런 환경의 결과를 기다립니다: 실제 Mac 의 Excel, 32비트 Excel, Microsoft 365 구독판, Excel 2016·2019·2021, WebView2 가 없는 PC, 매크로가 정책으로 막힌 PC.

## Pull Request 규칙

- **모든 변경은 Pull Request 로 들어오고, 관리자(@Krocean)가 검토·수락해야 반영됩니다.**
- 한 PR 에는 한 가지 변경만. 무엇을 왜 바꿨는지, **어떻게 확인했는지**(어느 PC, 어떤 명령, 결과)를 적어 주세요.
- 올리기 전에 돌려 주세요:
  - `powershell -NoProfile -ExecutionPolicy Bypass -File tests\check-static.ps1` (Excel 없이, 몇 초)
  - `scripts/js/xl-bridge.js` 나 `examples/live-cells/index.html` 을 고쳤다면 `node tests/js/run.js` (Node.js 만으로, 몇 초. 설치할 패키지 없음)
  - 코드를 고쳤다면 `tests\run-tests.ps1` (화면에 보이지 않는 별도의 Excel 에서, 몇 분)
- 위의 두 줄(`check-static.ps1`, `tests/js/run.js`)은 올리면 GitHub Actions 에서도 돕니다. `run-tests.ps1` 은 Excel 이 있어야 해서 거기서는 돌지 않습니다.

## 코드를 고칠 때 꼭 지킬 것

- `.ps1`, `.cs`, `scripts/vba/*`, `.cmd` 는 **ASCII 만** 씁니다(Windows PowerShell 5.1 이 BOM 없는 파일을 PC 의 옛 코드 페이지로 읽기 때문). 사람에게 보이는 문구는 `assets/strings.ko.json` 과 `assets/strings.en.json` 에 같은 키로 둡니다.
- VBA 한 줄은 1000자 이하.
- 통합 문서는 Windows 와 Mac 에서 함께 열립니다. Windows API 를 쓰는 코드는 Windows 쪽에만 둡니다.
- `scripts/vba` 나 `scripts/js/xl-bridge.js` 를 고쳤으면 `examples\build-examples.ps1` 로 예제 `.xlsm` 을 다시 만듭니다. 손으로 고치지 않습니다. 이 스크립트는 끝에 `examples\clear-info.ps1` 을 돌려, Excel 이 저장할 때마다 파일에 써 넣는 Office 계정 이름과 PC 폴더 경로를 지웁니다(`check-static.ps1` 이 봅니다).
- 판 번호는 `VERSION`, `scripts/vba/modXlHtml.bas` 의 `XH_VERSION`, `CHANGELOG.md` 의 맨 위 항목 세 곳이 같아야 합니다(`check-static.ps1` 이 봅니다).
- 사용자의 Excel 창, 레지스트리, 보안 설정을 건드리는 코드는 받지 않습니다. 모든 Excel 작업은 숨은 별도 인스턴스에서 합니다.
- 보안 프로그램이 막는 것을 우회하는 코드는 받지 않습니다(막히면 건너뛰고 알리는 방식).
- 예제 내용은 지어낸 것으로, 실제 회사·기관·사람과 닮지 않게 합니다.
- 확인하지 못한 것은 "확인했다"고 쓰지 않습니다. 문서에 확인 범위를 정직하게 적습니다.

## 폴더 안내

- `SKILL.md` — AI 가 읽는 사용 설명서(스킬 본체)
- `html2xl.cmd` — 사람이 끌어다 놓는 실행 파일
- `scripts/` — 실행하는 PowerShell 스크립트, `scripts/vba` — 통합 문서에 들어가는 매크로 원본, `scripts/js` — 페이지에 들어가는 `window.xl`, `scripts/cs` — C# 도우미
- `assets/` — 문구(한국어·영어), 소개 그림
- `references/` — 자세한 문서 (`cells.md`, `how-it-works.md`)
- `examples/` — 예제 HTML 과 만들어진 `.xlsm`
- `tests/` — 자동 검사와 측정
- `docs/research/` — 실험 기록(도구의 일부가 아님)

## 행동 원칙

서로 존중합니다. 초보자의 질문을 환영합니다. 사람을 공격하는 말, 차별, 괴롭힘은 받지 않습니다. 자세한 내용은 [CODE_OF_CONDUCT.md](CODE_OF_CONDUCT.md).
