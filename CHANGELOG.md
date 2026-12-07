# 변경 이력

새 판을 낼 때는 `VERSION` 과 `scripts/vba/modXlHtml.bas` 의 `XH_VERSION` 숫자를 올리고, 이 파일 맨 위에 `## 새버전 — 날짜` 항목을 더해 main 에 올립니다.
그러면 GitHub Actions(`.github/workflows/release.yml`)가 `v새버전` 릴리스를 만들고, 그 항목을 릴리스 설명으로 씁니다.
같은 판의 릴리스가 이미 있으면 아무것도 하지 않습니다.

무엇이 얼마나 나아졌는지 숫자로 적어 두면 좋습니다. 예: "확인한 PC 1대 → 3대", "예제 3개 → 5개".

## 0.2.0 — 2026-12-08

**Windows 에서 만든 파일과 Mac 에서 만든 파일이 서로 오가도 똑같이 열립니다.** Mac 에서 만드는 제작기가 생겼고, 한국어 Windows 에서 만든 파일이 Mac 에서 열리지 않던 문제를 실제 Mac 의 Excel 에서 찾아 고쳤습니다. 확인한 환경 1대(Windows) → Windows 1대 + 실제 Mac 두 종류.

- **0.1.x 로 한국어 Windows 에서 만든 파일은 Mac 에서 열리지 않았습니다. 다시 만들어 주세요.** 실제 Excel for Mac 에서 열자마자 "Compile error: Syntax error" 로 멈췄습니다. 매크로 묶음에 통합 문서와 시트의 모듈이 없으면 Excel 이 자기 언어로 이름을 붙여 만들고(한국어 Excel 은 `현재_통합_문서`), Excel for Mac 은 그 이름을 다른 문자표로 읽다 깨뜨립니다. 이제 두 제작기 모두 통합 문서와 모든 시트의 모듈을 영문 이름(`ThisWorkbook`, `Sheet1`, …)으로 넣습니다. 어느 언어의 Excel 에서 저장해도 이름이 그대로입니다. 저장소의 예제 3개도 다시 만들었습니다.
- **Mac · Linux 에서 만들기(`scripts/portable_xlsm.py`).** Excel 없이 Python 3.9 이상만으로 `.xlsm` 을 씁니다(설치할 것 없음). HTML 한 파일·폴더, 기존 `.xlsx` 의 원하는 셀 자리에 넣기, 셀 연결을 받습니다. Chrome 이나 Edge 가 있으면 화면에 나타나지 않게 띄워 정지 그림을 찍고(셀과 이은 페이지에는 통합 문서에 저장된 셀 값을 채워서), 없으면 임시 그림을 넣습니다. 매크로 묶음은 `scripts/vba` 의 원본으로 그 자리에서 쓰며, Windows 제작기가 넣는 것과 내용이 같습니다(검사가 Windows 자체 기능으로 읽어 비교). 완성한 파일을 Excel 로 열어 확인해 주지는 못하고, 이미 페이지가 든 통합 문서는 고치지 못합니다.
- **실제 Mac 의 Excel 에서 확인했습니다.** GitHub 의 macOS 러너 두 종류(macOS 26.7 Apple Silicon 의 Excel 16.115, macOS 15.7 Intel 의 Excel 16.112. Microsoft 365 로그인 없는 읽기 전용 모드)에서 화면을 실제로 클릭했습니다. 한국어 Windows 에서 만든 파일과 그 Mac 에서 만든 파일 모두 오류 없이 열렸고, 그림을 한 번 누르자 Safari 가 페이지를 열어 셀 값을 보였습니다. 엑셀에서 수량을 300 으로 바꾸자 페이지가 300개 · 3,240,000원 · 162.0% 로 따라 바뀌었습니다(두 Mac, 두 파일 모두에서 Safari 가 가진 페이지의 글자를 바꾸기 전과 뒤에 읽었습니다). 점검 매크로 `XlHtml_Check` 는 두 Mac 에서 `OK 3 file(s) written with plain VBA and checked` 를 보였습니다. 실험은 `mac-lab` 브랜치의 `dev/mac-lab` 에 있습니다.
- **연달아 돌린 빌드가 멈추지 않습니다.** 빌드가 끝난 직후 다음 빌드를 시작하면 가끔 `OpenDesktop failed 2` 로 멈췄습니다. 앞선 숨은 Excel 이 정리되기를 기다린 뒤 시작합니다.
- **검사.** `tests\run-tests.ps1` 177개 → 196개(Python 제작기가 만든 파일을 실제 Excel 이 열어 돌리고, 저장한 뒤에도 모듈 이름이 영문인지 봅니다). `tests\check-static.ps1` 28개 → 29개(저장소의 통합 문서가 영문 모듈 이름을 갖는지). Python 제작기 테스트 17개(`python tests/test_portable_xlsm.py`, GitHub Actions 의 Windows·macOS·Linux 에서 Python 3.9 와 최신판으로 돕니다).
- **문서.** README·`SKILL.md`·`llms.txt` 에 Mac · Linux 에서 만드는 법과 실제 Mac 에서 확인한 것, `references/how-it-works.md` 에 Python 제작기와 "통합 문서와 시트의 모듈 이름".
- 확인: Windows 11, Excel LTSC 2024(64비트), Edge WebView2 에서 `tests\run-tests.ps1` 196개 통과(실패 0), `tests\check-static.ps1` 29개, `node tests/js/run.js` 60개, `python tests/test_portable_xlsm.py` 17개 통과. Mac 은 위의 두 러너.
- 확인하지 못한 것: Microsoft 365 에 로그인한 Mac, 기본 브라우저가 Safari 가 아닌 Mac, 여러 파일을 `fetch`·모듈로 부르는 페이지의 Mac 브라우저 동작, Mac 에서 매크로를 끄고 열었을 때, 사람이 직접 쓰는 것. Windows 쪽은 0.1.1 과 같습니다(PowerShell 7 실제 실행, 다른 언어의 Windows, 32비트 Excel).

## 0.1.1 — 2026-12-06

**Windows와 Mac 양쪽을 영역별로 훑어 고쳤습니다.** 새 기능은 없습니다. 영역 4개(PowerShell 빌드, VBA, 페이지 스크립트, 테스트·CI)를 따로 감사하고 독립 검토를 한 번 더 받았습니다. 정적 검사 14개 → 28개, 페이지 스크립트 테스트 0개 → 60개(`node tests/js/run.js`, GitHub Actions의 Windows·macOS·Linux에서 돕니다).

- **빌드가 서로를 끊지 않습니다.** 숨은 Excel은 PC에 하나인데, 전에는 빌드나 테스트를 둘 동시에 돌리면 뒤의 것이 앞의 Excel을 끝냈습니다. 이제 한 번에 하나만 돌고, 뒤의 것은 길어야 120초 기다린 뒤 이어 가거나 "다른 빌드가 쓰고 있다"고 알리고 종료 코드 1로 끝납니다.
- **끌어다 놓기.** `&`나 `^`가 든 경로(`C:\R&D\page.html`)가 잘리거나 바뀌던 것을 고쳤습니다. `html2xl.cmd`는 다른 배치 파일이나 프롬프트에서 불렀을 때 빌드의 종료 코드를 그대로 돌려줍니다.
- **정지 그림이 임시 그림이면 알립니다.** 엔진은 있는데 페이지 그림을 찍지 못한 빌드는 그 줄을 내고 종료 코드 3으로 끝납니다(전에는 0이었습니다).
- **다른 나라 설정의 Windows.** VBA가 `True`·`False`를 글자로 이어 Windows 언어에 따라 다른 낱말이 나오던 곳을 `BoolText`로 바꿨고, 날짜 셀을 연·월·일 숫자로 조립해 불교력 같은 달력 설정에서도 같은 값이 페이지에 갑니다. 테스트의 숫자 기대값 15곳은 그 PC의 자릿수·소수점 기호로 만듭니다.
- **Mac.** 임시 폴더가 청소되어 풀어 둔 페이지 파일이 사라졌는데 표식만 남은 경우, 그림을 눌러도 빈 페이지가 열릴 수 있었습니다. 이제 페이지 파일까지 있어야 풀려 있다고 봅니다(Windows에서 Mac용 코드를 읽어 고친 것이고, 실제 Mac에서는 확인하지 못했습니다).
- **큰 표가 빨라졌습니다.** `data-xl-table`의 10,000행 처음 그리기 587 ms → 63 ms. 브라우저에서 연 `live-cells` 예제는 쓸 수 없는 입력을 모두 끕니다.
- **그 밖.** 페이지가 뜨는 동안의 상태를 `1`로 알립니다(전에는 그사이 "실패"로 읽힐 수 있었습니다). 셀 글자의 제어 문자 하나(29번)를 공백으로 바꿉니다. `new-book.ps1`이 UTF-8이 아닌(CP949) JSON도 읽습니다. `clear-info.ps1`이 조직 이름(`<Company>`)도 지웁니다. `usage` 문구에 빠져 있던 옵션 4개(`-Hint`, `-SettleMs`, `-Preview`, `-Lang`)를 더했습니다. 테스트와 예제 빌드는 PowerShell 7에서 시작해도 Windows PowerShell 5.1로 빌드를 부릅니다.
- **릴리스.** `XH_VERSION`이 `VERSION`과 다르거나 이 파일에 그 판의 항목이 없으면 릴리스를 만들지 않고 이유를 적습니다.
- **문서.** 빌드가 한 번에 하나씩 도는 것과 새 결과 줄을 `SKILL.md`에, 없는 주소·날짜·자주 다시 그리는 부분의 주의를 `references/cells.md`에, Mac의 대체 폴더를 `how-it-works.md`와 `SECURITY.md`에 적었습니다.
- 확인: Windows 11, Excel(64비트), Edge WebView2. 예제 3개를 다시 만들었고 `tests\run-tests.ps1`의 자동 검사 177개 통과(실패 0), `tests\check-static.ps1` 28개 통과, `node tests/js/run.js` 60개 통과. 빌드 잠금은 Excel 없이 프로세스 두 개로, 배치 파일은 대역 도구로 인수와 종료 코드를 확인했습니다.
- 확인하지 못한 것: **실제 Mac의 Excel**, PowerShell 7 실제 실행(이 PC에 없음), 다른 언어의 Windows(흉내로만), 32비트 Excel. 확인한 PC는 1대입니다.

## 0.1.0 — 2026-12-05

**첫 공개.** HTML 페이지를 엑셀 통합 문서(`.xlsm`) 안에 넣어 시트 위 그 자리에서 돌리고, 셀과 양방향으로 잇습니다. 판 번호가 0 으로 시작하는 것은 확인한 PC 가 1대뿐이기 때문입니다.

- **HTML → 엑셀.** `html2xl.cmd` 에 HTML(과 엑셀 파일)을 끌어다 놓거나 `scripts\html2xl.ps1` 을 돌리면 `.xlsm` 하나가 나옵니다. 한 파일짜리 HTML, CSS·JS·그림이 딸린 폴더, `fetch`·모듈·워커를 쓰는 페이지, 웹 주소를 받습니다. 원본 통합 문서는 바꾸지 않습니다. 받는 사람은 아무것도 설치하지 않습니다.
- **셀 ↔ 페이지.** 페이지에 자동으로 들어가는 `window.xl` 로 셀을 읽고, 지켜보고, 씁니다. 속성만으로(`data-xl`, `data-xl-table`, `data-xl-var`, `data-xl-class`, `data-xl-show`) 또는 스크립트로(`xl.get` · `xl.text` · `xl.set` · `xl.watch` · `xl.table` · `xl.append` · `xl.goalSeek` · `xl.onSelect` · `xl.select`). 엑셀 표의 행 추가·필터·선택을 따라갑니다. 페이지가 보낸 글자는 수식이 되지 않습니다.
- **어디서 어떻게 보이나.** Windows Excel(매크로 허용)에서는 Edge 엔진(WebView2)으로 시트 위에서 실행됩니다. Mac Excel 에서는 그림을 누르면 브라우저로 열리고 셀 값을 따라갑니다(브라우저에서 바꾼 값은 엑셀로 돌아오지 않음). 매크로가 꺼진 곳·웹·휴대폰·인쇄물에는 정지 그림이 보이고, 그 그림은 셀이 바뀐 뒤 저장·인쇄·닫을 때 그때의 모습으로 바뀝니다.
- **AI 스킬.** `SKILL.md` 와 `.claude-plugin/marketplace.json` 이 들어 있어 Claude Code·Codex·Gemini CLI 의 스킬(`xl-html`)로 쓸 수 있습니다. "이 엑셀 표로 눌러 보는 대시보드 만들어 줘" 같은 요청을 받아 페이지를 쓰고, 통합 문서에 넣고, 미리 보기 그림으로 확인합니다.
- **통합 문서 만들기.** `scripts\new-book.ps1` 이 JSON 설명(셀·수식·표시 형식·이름·엑셀 표, 시트 여러 개)에서 `.xlsx` 를 만듭니다. 사용자에게 엑셀 파일이 없을 때 셀과 이을 통합 문서를 만드는 데 씁니다.
- **Excel 이 시작하다 실패해도 이어 갑니다.** 드물게 Excel 자신이 시작 직후 오류로 끝나고, 그다음 시작은 "안전 모드로 시작할까요?" 창을 띄운 채 기다립니다(이 PC 에서 한 번 겪음: 빌드 두 번이 연달아 실패). 이제 바로 끝난 시작과 물음 창에 막힌 시작은 세 번까지 스스로 다시 합니다(밖에서 끝내서 흉내 낸 경우 13초에 회복). 세 번 다 막히면 무엇을 하면 되는지 알립니다.
- **그래픽 카드가 바쁜 PC 에서도 확인이 헛돌지 않습니다.** 다른 프로그램이 GPU 를 70~90% 쓰는 동안에는 앞선 페이지 엔진(WebView2)이 끝나는 데 20초 넘게 걸려, 새 엔진이 제때 뜨지 못하고 빌드가 "페이지가 시트 위에 뜨지 않았습니다"(종료 코드 3)로 끝났습니다(파일은 멀쩡). 이제 숨은 Excel 을 시작하기 전에 앞선 엔진이 남긴 프로세스를 정리하고, 마지막 확인이 실패하면 앞선 엔진이 끝나기를 기다렸다가 한 번 더 확인합니다. 평소 빌드 시간은 그대로입니다.
- **AI 가 찾아 읽기 좋게.** `llms.txt`(영어로 줄인 설명: 언제 쓰고 언제 쓰지 않나, 설치·빌드 명령, 문서 주소)와 README 의 질문형 "자주 묻는 질문"을 넣었습니다.
- **예제 3개.** `examples\live-cells.xlsm`(셀과 이은 매출 시뮬레이터), `sales-dashboard.xlsm`(한 파일짜리 대시보드), `multi-file.xlsm`(여러 파일, `fetch`).
- **검사.** `tests\run-tests.ps1` 은 화면에 보이지 않는 별도의 Excel 에서 페이지와 셀을 실제로 조작해 확인합니다. `tests\check-static.ps1` 은 Excel 없이 구문·ASCII·문구·문서 링크·판 번호와, 저장소의 통합 문서에 Office 계정 이름·PC 폴더 경로가 남지 않았는지를 봅니다(GitHub Actions 에서도 돕니다). `tests\measure.ps1` 은 빌드 시간과 반응 시간을 잽니다.
- 확인: Windows 11, Excel LTSC 2024(64비트), Edge WebView2. `tests\run-tests.ps1` 의 자동 검사 177개 통과(실패 0). `tests\check-static.ps1` 의 검사 14개 통과. 예제 만들기는 한 개에 15~18초, 페이지에서 값을 바꿔 셀과 수식을 거쳐 페이지로 돌아오기까지 0.01~0.03초(잰 값은 [references/cells.md](references/cells.md) 6번).
- 확인하지 못한 것: 확인한 PC 는 1대입니다. 실제 Mac 의 Excel(Mac 용 코드를 Windows 에서 돌려 파일 쓰기까지만 확인), 32비트 Excel, Microsoft 365 구독판과 Excel 2016·2019·2021, WebView2 런타임이 실제로 없는 PC(엔진을 꺼서 흉내만 냄), 매크로나 Win32 API 호출이 조직 정책으로 막힌 PC, 긴 경로 지원이 꺼진 PC, 사람이 보이는 Excel 창에서 마우스·키보드로 쓰는 것. AI 스킬 설치는 공개한 저장소에서 `git clone` 과 Claude Code 플러그인 설치 명령까지 확인했고, 설치한 스킬을 AI 가 대화 중에 불러 쓰는 것과 Codex·Gemini CLI 는 해 보지 못했습니다.
