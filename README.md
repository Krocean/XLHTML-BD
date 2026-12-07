# XLHTML-BD

**한국어** · [English](README-EN.md)

<h2>엑셀 시트 안에서 움직이는 HTML.<br>셀을 고치면 페이지가, 페이지를 만지면 셀이 바뀝니다.</h2>

[![release](https://img.shields.io/github/v/release/Krocean/XLHTML-BD?label=release)](https://github.com/Krocean/XLHTML-BD/releases)
[![checks](https://github.com/Krocean/XLHTML-BD/actions/workflows/checks.yml/badge.svg)](https://github.com/Krocean/XLHTML-BD/actions/workflows/checks.yml)
[![license: MIT](https://img.shields.io/badge/license-MIT-blue)](LICENSE)
[![Claude Code plugin](https://img.shields.io/badge/Claude_Code-plugin-D97757)](#방법-3-claude-code-플러그인)

![엑셀 시트의 표 옆에서 웹 페이지가 움직인다. 셀의 수량을 고치면 페이지의 숫자와 막대가 따라 바뀌고, 페이지의 슬라이더를 움직이면 셀과 수식 결과가 바뀌고, 페이지의 단추가 엑셀의 목표값 찾기를 부르고 표에 행을 더한다](assets/demo.gif)

<sub>실제 Excel 창을 그대로 찍은 화면입니다(예제 `examples\live-cells.xlsm`, `tests\make-demo.ps1` 로 다시 만들 수 있습니다). 숫자는 지어낸 예시입니다.</sub>

HTML 페이지를 엑셀 통합 문서(`.xlsm`) 안에 넣습니다. 뷰어를 따로 띄우는 것이 아니라 **시트 위 그 자리에서** 페이지가 돌아가고, 셀과 양방향으로 연결됩니다.
AI(Claude Code·Codex·Gemini CLI)에게 "이 엑셀 표로 눌러 보는 대시보드 만들어 줘"라고 말하면 `.xlsm` 이 나옵니다. AI 없이 HTML 을 `html2xl.cmd` 에 끌어다 놓아도 됩니다.

- 🔁 **셀 → 페이지**: 셀 값을 고치면 페이지가 바로 따라 바뀝니다(수식 결과 포함).
- 🎚️ **페이지 → 셀**: 페이지의 슬라이더·입력란·단추가 셀 값을 바꾸고, 엑셀 수식이 다시 계산됩니다.
- 📊 **표가 그대로 차트로**: 엑셀의 표가 페이지의 표·차트가 됩니다. 행을 늘리거나 필터를 걸면 따라가고, 페이지에서 행을 더할 수도 있습니다.
- 🖱️ **선택 연동**: 엑셀에서 선택한 행이 페이지에 표시되고, 페이지에서 누른 행이 엑셀에서 선택됩니다. 엑셀의 목표값 찾기도 페이지 단추로 부릅니다.
- 📦 **파일 하나**: 서버·애드인 없이 `.xlsm` 하나. 받는 사람은 아무것도 설치하지 않습니다.

쓸모 있었다면 GitHub ⭐ 하나 눌러 주세요. 다른 사람이 이 도구를 찾는 데 도움이 됩니다.

[English](README-EN.md) · [설치](#설치) · [직접 만들기](#직접-만들기) · [셀과 연결하기](#셀과-연결하기) · [예제](#예제) · [동작 원리](references/how-it-works.md) · [변경 이력](CHANGELOG.md)

> **자매 프로젝트: [PPHTML-BD](https://github.com/Krocean/PPHTML-BD)** — PowerPoint 슬라이드 쇼 안에서 웹 페이지가 그대로 움직입니다. XLHTML-BD 는 그 WebView2 실행부를 엑셀용으로 옮긴 것입니다.

## 설치

만들 때는 **Windows 와 Excel(데스크톱 앱)** 이 필요합니다. 아래 방법 중 하나만 하면 됩니다.

### 방법 1. AI 에게 맡기기 (가장 쉬움)

쓰는 AI(Claude Code, Codex, Gemini CLI)를 열고 이렇게 말합니다.

```text
https://github.com/Krocean/XLHTML-BD 이 스킬 설치해 줘
```

### 방법 2. 명령 한 줄

쓰는 AI 에 맞는 줄을 PowerShell 에 붙여 넣습니다(git 이 있어야 합니다).

Claude Code:

```powershell
git clone https://github.com/Krocean/XLHTML-BD.git "$env:USERPROFILE\.claude\skills\xl-html"
```

Codex(GPT) · Gemini CLI (둘 다 이 폴더를 읽습니다):

```powershell
git clone https://github.com/Krocean/XLHTML-BD.git "$env:USERPROFILE\.agents\skills\xl-html"
```

### 방법 3. Claude Code 플러그인

Claude Code 에 두 줄을 차례로 입력합니다.

```text
/plugin marketplace add Krocean/XLHTML-BD
/plugin install xl-html@xl-html
```

방법 2 로 `.claude\skills\xl-html` 에 이미 받아 두었다면 그 폴더는 지우세요. 둘 다 있으면 같은 스킬이 두 번 보입니다.

### AI 없이 쓰기

이 저장소를 받아(초록색 **Code** → **Download ZIP**, 또는 `git clone`) 아무 폴더에나 풉니다. 설치할 것은 없습니다. 바로 [직접 만들기](#직접-만들기)로 가면 됩니다.

### 써 보기

AI 에게 이렇게 말합니다.

- "이 엑셀 파일의 실적표로, 시트 위에서 눌러 볼 수 있는 대시보드를 만들어 줘"
- "단가·수량·할인율을 슬라이더로 바꾸면 매출이 다시 계산되는 화면을 엑셀에 넣어 줘"
- "이 HTML 을 엑셀 파일 안에 넣어 줘"

사용법 전체는 [SKILL.md](SKILL.md) 에 있습니다.

### 처음 쓸 때 Star 를 한 번 여쭤봅니다

처음 무언가를 만들어 달라고 하면 AI가 시작하기 전에 이 저장소에 Star(★)를 눌러도 되는지 **한 번** 묻습니다. 엑셀 파일에 화면 넣기든, 이미 있는 HTML 넣기든, 어떤 제작이든 같습니다.

- "예"라고 하면: [GitHub CLI](https://cli.github.com/)(`gh`)로 로그인돼 있으면 그 계정으로 바로 누르고, 아니면 저장소 페이지를 브라우저로 열어 드립니다(직접 누릅니다).
- "아니요"라고 하면: 그냥 넘어가고 다시 묻지 않습니다. **기능은 똑같습니다.**
- 대답은 이 PC 의 `%LOCALAPPDATA%\xl-html\star.json` 에 날짜와 함께만 남습니다(어디로도 보내지 않습니다). 지우면 다시 묻습니다.
- 허락 없이 누르는 일은 없습니다. 하는 일은 [scripts/star.ps1](scripts/star.ps1) 에서 그대로 볼 수 있습니다.

## 직접 만들기

**가장 쉬운 방법**: HTML 파일(또는 폴더)을 `html2xl.cmd` 위에 끌어다 놓습니다. 이미 있는 엑셀 파일에 넣으려면 HTML 과 엑셀 파일을 함께 끌어다 놓습니다. 그냥 더블클릭하면 파일을 고르는 창이 뜹니다. 끝나면 결과 파일이 엑셀로 열립니다.

명령으로:

```powershell
powershell -ExecutionPolicy Bypass -File scripts\html2xl.ps1 내페이지.html
```

이미 있는 통합 문서의 표 옆에 넣기:

```powershell
powershell -ExecutionPolicy Bypass -File scripts\html2xl.ps1 내페이지.html -Workbook 보고서.xlsx -Cell "D2"
```

자주 쓰는 옵션은 인수 없이 실행하면 나오고, 전체 목록은 [SKILL.md](SKILL.md) 의 "`html2xl.ps1` 의 옵션"에 있습니다. 만드는 동안 엑셀은 화면에 보이지 않는 별도 창에서 돌아가므로, 쓰고 있는 엑셀은 그대로 써도 됩니다. 원본 통합 문서는 바꾸지 않고 `.xlsm` 을 새로 만듭니다.

어떤 HTML 이든 넣을 수 있습니다. 한 파일짜리, CSS·JS·그림이 딸린 폴더, `fetch`·모듈을 쓰는 페이지, 웹 주소(`https://…`)까지. Windows 에서는 Edge 와 같은 엔진으로 그려집니다.

- **폴더를 주면** 폴더 안의 파일이 전부 들어갑니다. 여러 파일로 된 페이지는 이쪽이 확실합니다.
- **HTML 파일 하나를 주면** 그 HTML·CSS·스크립트가 이름으로 가리키는 파일을 찾아 함께 넣습니다. 스크립트가 이름을 조립해서 불러오는 파일(`"data/" + id + ".json"`)은 찾지 못하니, 그런 페이지는 폴더째 주세요.
- 페이지 파일은 합쳐서 200 MB 까지입니다. 폴더·파일 이름에 한글이나 공백이 있어도 됩니다. 받는 사람의 Windows 사용자 폴더에 그 PC 의 코드 페이지에 없는 글자가 있어도 됩니다(그런 폴더를 흉내 내어 확인).
- 페이지 안의 폴더가 아주 깊어 받는 사람 PC 에서 전체 경로가 260자를 넘게 되는 파일은, 그 파일만 불러오지 못합니다(만들 때 알려 줍니다).

셀과 이을 통합 문서가 아직 없으면 `scripts\new-book.ps1` 로 JSON 설명에서 만들 수 있습니다(형식은 [SKILL.md](SKILL.md) 의 "통합 문서 설명", 예는 `examples\live-cells\cells.json`).

### Mac · Linux 에서 만들기

Excel 이 없어도 됩니다. Python 3.9 이상만 있으면 되고(macOS 에 들어 있는 `python3` 로 충분), 따로 설치할 것이 없습니다.

```bash
python3 scripts/portable_xlsm.py 내페이지.html
python3 scripts/portable_xlsm.py 내페이지.html --workbook 보고서.xlsx --cell "D2"
```

Windows 에서 만든 것과 **같은 파일**이 나옵니다. 그 파일을 Windows 로 보내면 시트 위에서 돌고, Windows 에서 만든 파일을 Mac 으로 가져와도 똑같이 열립니다. 이 제작기는 Excel 을 켜지 않고 통합 문서 파일을 직접 씁니다. Chrome 이나 Edge 가 있으면 화면에 나타나지 않게 한 번 띄워 정지 그림을 찍고(셀과 이은 페이지에는 통합 문서에 저장된 셀 값을 채워서), 없으면 임시 그림을 넣습니다. 임시 그림은 Windows Excel 에서 저장할 때 실제 화면으로 바뀝니다.

Windows 제작기와 다른 점: 완성한 파일을 Excel 로 열어 확인해 주지 못하고(한 번 열어 보세요), 이미 페이지가 든 통합 문서에 페이지를 더하거나 바꾸지 못합니다(원본 `.xlsx` 로 다시 만드세요). 옵션은 `python3 scripts/portable_xlsm.py --help`.

## 셀과 연결하기

스크립트 없이, 속성 하나로:

```html
<b data-xl="B5"></b>                           <!-- 셀을 엑셀에 보이는 그대로 표시 -->
<input type="range" data-xl="B2" min="0" max="100">   <!-- 셀 값을 보여 주고, 움직이면 셀에 씀 -->
<table data-xl-table="실적표"></table>          <!-- 엑셀의 표를 그대로 (행 추가·필터를 따라감) -->
<div data-xl-var="--rate:B7"></div>            <!-- 셀 값을 CSS 변수로 -->
<p data-xl-show="B20">…</p>                    <!-- 셀이 참일 때만 보임 (data-xl-class 는 클래스) -->
```

스크립트로:

```js
xl.get("Sheet1!A1:C5")          // Promise: 값 하나 또는 행 배열
xl.text("B7")                   // 표시 형식이 적용된 글자
xl.set("B2", 42)                // 쓰기. xl.set("A1:B2", [[1,2],[3,4]]) 도 가능
xl.watch("A10:B15", rows => {}) // 지금 값 + 바뀔 때마다
xl.table("실적표", rows => {})   // 표를 머리글 이름의 객체들로: rows[0]["실적"]
xl.append("실적표", { "월": "7월", "실적": 1800000 })   // 표 끝에 행 더하기
xl.goalSeek("B5", 2000000, "B2") // 엑셀의 목표값 찾기
xl.onSelect(s => {})            // 엑셀에서 선택한 셀.  xl.select("A12:C12") 는 반대 방향
xl.live                         // 시트 위에서 연결됐으면 true
```

시트 이름을 안 쓰면 페이지가 놓인 시트의 셀입니다. 통합 문서에 정의한 이름과 엑셀 표의 이름도 주소로 쓸 수 있습니다. 페이지가 보낸 글자는 수식이 되지 않습니다(`=`로 시작해도 글자로 들어감). 자세한 내용과 반응 시간은 [references/cells.md](references/cells.md).

## 예제

| 파일 | 내용 |
|---|---|
| `examples\live-cells.xlsm` | 표 옆에 놓인 매출 시뮬레이터(위 그림). 셀을 고치면 페이지가, 슬라이더를 움직이면 셀이 바뀜. 엑셀 표가 차트와 표로 보이고(필터·행 추가를 따라감), 단추로 행 추가와 목표값 찾기 |
| `examples\sales-dashboard.xlsm` | 한 파일짜리 대시보드 (차트·탭·애니메이션) |
| `examples\multi-file.xlsm` | CSS·JS·그림·데이터 파일이 딸린 페이지 (`fetch` 사용) |

원본 HTML 은 같은 폴더에 있고, `examples\build-examples.ps1` 로 다시 만들 수 있습니다.

## 어디서 어떻게 보이나

| 환경 | 동작 |
|---|---|
| Windows Excel (매크로 허용) | 시트 위에서 실행, 셀과 양방향 연결. `Ctrl+Shift+H` 로 끄고 켬 |
| Mac Excel (매크로 허용) | 그림을 클릭하면 브라우저로 열림. 그때의 셀 값으로 열리고, 통합 문서가 열려 있는 동안 셀이 바뀌면 따라 바뀜. **브라우저에서 조작한 값은 엑셀로 돌아오지 않음** |
| 매크로 꺼짐·웹·휴대폰·인쇄 | 정지 그림만 보임 |

받은 파일은 "콘텐츠 사용"을 눌러야 실행됩니다. 인터넷에서 받은 파일은 속성에서 "차단 해제"가 먼저 필요할 수 있습니다.

정지 그림은 셀이 바뀐 뒤 저장·인쇄·닫을 때 그때의 페이지 모습으로 바뀝니다(그 순간 실행 취소 기록이 지워집니다). 만들 때 모습 그대로 두려면 `-KeepPicture` 로 만듭니다. 틀 고정이 있는 시트에서도 페이지는 제자리를 따라갑니다.

## 매크로와 안전

만들어진 `.xlsm` 에는 VBA 매크로가 들어 있습니다. 원본은 [scripts/vba](scripts/vba) 에 글자 그대로 있고, 모든 통합 문서에 같은 코드가 들어갑니다.

- 받는 사람이 "콘텐츠 사용"을 눌러야 실행됩니다. 엑셀의 보안 설정, 신뢰할 수 있는 위치, 레지스트리를 바꾸지 않습니다.
- 매크로가 셀을 바꾸는 것은 통합 문서에 들어 있는 페이지가 요청했을 때뿐이고, 페이지가 보낸 글자는 수식이 되지 않습니다.
- 통합 문서에 이미 다른 매크로가 있으면 넣지 않고 멈춥니다.

자세한 내용은 [SECURITY.md](SECURITY.md) 와 [references/how-it-works.md](references/how-it-works.md) 에 있습니다.

## 자주 묻는 질문

**엑셀 시트 안에 웹 페이지(HTML)를 넣을 수 있나요?**
네. `html2xl.cmd` 에 HTML 을 끌어다 놓으면 페이지가 든 `.xlsm` 이 나옵니다. Windows 엑셀에서는 그림이 아니라 페이지가 시트 위 그 자리에서 실제로 돌고, 셀과 양방향으로 이어집니다.

**AI(Claude, GPT, Gemini)에게 엑셀 대시보드를 만들게 할 수 있나요?**
네. 이 저장소를 스킬로 설치한 뒤([설치](#설치)) Claude Code·Codex·Gemini CLI 에 "이 엑셀 표로 눌러 보는 대시보드 만들어 줘"라고 하면, AI 가 페이지를 쓰고 통합 문서에 넣고 미리 보기 그림으로 확인합니다. 웹 채팅(claude.ai, ChatGPT, Gemini)에서는 되지 않습니다. Windows 와 엑셀이 있어야 하기 때문입니다.

**받는 사람은 무엇을 설치해야 하나요?**
아무것도 없습니다. Windows 의 엑셀 데스크톱 앱에서 파일을 열고 "콘텐츠 사용"을 누르면 됩니다. 페이지는 Windows 에 들어 있는 Edge 엔진(WebView2)으로 돕니다.

**Office 추가 기능(Add-in)과 무엇이 다른가요?**
서버도, 추가 기능 설치도, 계정도 없이 `.xlsm` 파일 하나로 끝납니다. 대신 웹용 엑셀과 휴대폰에서는 정지 그림만 보이고, Mac 에서는 브라우저로 열립니다. 어디서나 똑같이 돌아야 하면 Office 추가 기능이 맞습니다.

**Mac 에서도 되나요?**
됩니다. 만드는 것은 Windows(Excel 필요)와 Mac · Linux(Python 만 있으면 됨) 어디서나 되고, 어느 쪽에서 만든 파일이든 Mac 의 엑셀에서 열면 그림을 눌렀을 때 페이지가 브라우저로 열리고 셀 값을 따라갑니다. 브라우저에서 바꾼 값은 엑셀로 돌아오지 않습니다. 실제 Mac 두 종류(Apple Silicon, Intel)의 Excel 에서 확인했습니다(아래 "확인된 것과 아닌 것"). 0.1.x 로 만든 파일은 0.2.0 으로 다시 만들어야 Mac 에서 열립니다.

**PowerPoint 에서도 되나요?**
자매 프로젝트 [PPHTML-BD](https://github.com/Krocean/PPHTML-BD) 가 슬라이드 쇼 안에서 같은 일을 합니다.

AI 가 읽기 좋게 줄인 설명은 [llms.txt](llms.txt) 에 있습니다.

## 확인된 것과 아닌 것

- **Windows — 확인함**: 화면에 보이지 않는 별도 엑셀(Excel LTSC 2024, 64비트)에서 자동 검사 196개 통과 (`tests\run-tests.ps1`). 들어 있는 것:
  - 시트 위 실행과 그림 자리 일치, 스크롤·확대/축소, 시트 전환, 끄고 켜기, 닫고 다시 열기, 여러 파일 페이지, 기존 통합 문서에 넣기
  - 셀 ↔ 페이지 양방향: 수식 재계산, 날짜, 보호된 시트, 바깥 링크 차단, 다른 시트의 이름과 표
  - 엑셀 표 → 페이지의 표·차트, 필터 따라가기, 행 추가(표와 표가 아닌 목록), 목표값 찾기, 선택 연동(양방향), `data-xl-var`·`data-xl-class`·`data-xl-show`
  - 틀 고정(행·열)이 있는 시트에서의 위치와 잘림
  - 정지 그림이 저장·인쇄 때 바뀌는 것과 `-KeepPicture`
  - 3,000행 목록과 반응 시간 한도(타이머 한 박자 평균 5ms 미만, 셀 → 페이지 평균 15ms 미만, 페이지 → 셀 → 수식 → 페이지 가운데 값 0.15초 미만. 실제로 잰 값은 [references/cells.md](references/cells.md) 6번)
  - 요즘 방식으로 쓴 페이지(`tests\pages\compat`)를 HTML 파일 하나로 주었을 때: 모듈과 `import()`, `fetch`, 워커, `localStorage`(다시 열어도 남음), `@import` 가 든 CSS, 이름에 공백·한글이 든 그림
  - 글자로 바꾼 조각이 `+` 로 시작하는 파일(전에는 이런 파일이 든 페이지를 만들지 못했음)이 그대로 도착하는지 (SHA-256 대조)
  - 페이지 파일이 풀리는 폴더에 이 Windows 의 코드 페이지에 없는 글자가 들어 있을 때 (그런 사용자 이름의 PC 를 흉내 냄)
  - 페이지 안에 아주 깊은 파일이 있을 때, 그리고 원본 경로를 `\\?\C:\…` 꼴로 주었을 때
  - 별도 엑셀이 시작하다가 끝났을 때(밖에서 끝내서 흉내 냄): 도구가 스스로 다시 시작해 이어 감
  - WebView2 를 쓸 수 없는 PC 를 흉내 냈을 때(엔진을 끄고 엶): 메시지 없이 열리고, 정지 그림이 남고, 브라우저용 파일에 셀 값이 들어가고 따라 바뀜
- Excel 없이 도는 검사(`tests\check-static.ps1`): 스크립트 구문, 코드 파일이 ASCII 인지, 배치 파일의 줄 끝, VBA 에서 Windows 만 컴파일하는 줄과 Mac 만 컴파일하는 줄이 서로의 이름을 쓰지 않는지, C# 이 스크립트가 쓰는 방식 그대로 컴파일되는지, 두 언어의 문구가 같은 키와 같은 값 자리를 갖는지, 문서가 가리키는 파일과 제목이 있는지, 판 번호 세 곳이 같은지, 저장소의 통합 문서에 Office 계정 이름·조직 이름·PC 폴더 경로가 남지 않았는지, 그 통합 문서의 매크로 모듈 이름이 영문인지(Excel for Mac 이 읽는 이름). GitHub Actions 에서도 돕니다.
- 페이지에 들어가는 스크립트(`scripts\js\xl-bridge.js`)는 Node.js 만으로 도는 검사(`tests\js\run.js`)가 따로 있습니다. 브라우저와 Excel 을 흉내 낸 대역으로 돌리는 것이라 실제 브라우저·Excel 확인을 대신하지는 않습니다. GitHub Actions 에서 Windows·macOS·Linux 로 돕니다.
- 빌드 시간·파일 크기·큰 파일이 든 페이지의 첫 열기·셀을 많이 지켜보는 페이지의 반응은 `tests\measure.ps1` 로 잽니다.
- **Windows — 확인하지 못함**: 검사는 스크립트가 페이지와 셀을 조작한 것입니다. 다음은 돌려 보지 못했습니다.
  - WebView2 런타임이 실제로 없는 PC (위의 흉내는 엔진 시작 실패 뒤의 동작만 확인한 것)
  - 매크로나 Win32 API 호출이 조직 정책(그룹 정책, Defender ASR)으로 막힌 PC. 이때는 정지 그림만 보일 것으로 예상하지만 돌려 보지 못했습니다.
  - 긴 경로 지원이 꺼진 PC(레지스트리 `LongPathsEnabled=0`, Windows 기본값)에서 만드는 일. 확인한 PC 는 켜져 있습니다.
  - 사람이 보이는 엑셀 창에서 마우스·키보드로 쓰는 것
  - 셀을 편집하는 도중에 페이지가 값을 쓰는 경우
  - 실제 인쇄(인쇄 직전에 그림을 바꾸는 처리만 불러서 확인), 자동 저장이 켜진 클라우드 파일
  - "큰 목록은 사람이 0.3초 쉴 때 읽는다"는 실제 키 입력이 아니라 입력 시각을 흉내 내서 확인
  - 32비트 Excel 과 다른 Excel 버전(Microsoft 365 구독판, 2016·2019·2021)
- **Mac — 실제 Mac 의 Excel 에서 확인함 (2026-12-08)**: GitHub 의 macOS 러너 두 종류에 Excel for Mac 을 설치하고, Microsoft 365 에 로그인하지 않은 읽기 전용 모드에서 화면을 실제로 클릭했습니다. macOS 26.7(Apple Silicon)의 Excel 16.115 와 macOS 15.7(Intel)의 Excel 16.112 입니다. 실험 스크립트는 `mac-lab` 브랜치의 `dev/mac-lab` 에 있습니다.
  - **Windows 에서 만든 파일과 Mac 에서 만든 파일이 똑같이 열렸습니다.** 한국어 Windows 의 `html2xl.ps1` 로 만든 통합 문서와, 그 Mac 에서 방금 `portable_xlsm.py` 로 만든 통합 문서(Mac 의 `python3` 과 Chrome) 모두 복구 메시지나 컴파일 오류 없이 열렸습니다. 매크로 질문에 **Enable Macros** 를 고르고 그림을 한 번 누르자 Safari 가 페이지를 열었고 셀 값(단가·수량·매출·월별 표)이 보였습니다.
  - **셀을 바꾸면 브라우저의 페이지가 따라 바뀌었습니다.** 엑셀에서 수량을 300 으로 고치자 페이지가 300개 · 3,240,000원 · 162.0% 가 됐습니다(읽기 전용 모드에서도 셀은 바뀌고 저장만 안 됩니다). 두 Mac 모두, 두 파일 모두에서 Safari 가 가진 페이지의 글자를 바꾸기 전과 뒤에 읽어 확인했습니다(150개 · 1,620,000원 · 81.0% → 300개 · 3,240,000원 · 162.0%).
  - 페이지 파일은 `~/Library/Containers/com.microsoft.Excel/Data/tmp/xl-html` 에 풀렸습니다. 점검 매크로 `XlHtml_Check` 는 두 Mac 모두에서 `OK 3 file(s) written with plain VBA and checked` 와 `xl-html 0.2.0 (Mac) pages=1` 을 보였습니다.
  - 브라우저 없이 만든 파일(임시 그림이 든 것)도 열렸고 매크로가 돌았습니다.
  - **0.1.x 로 한국어 Windows 에서 만든 파일은 Mac 에서 열리지 않습니다.** 같은 실험에서 0.1.1 로 만든 파일은 열자마자 "Compile error: Syntax error" 로 멈췄습니다(통합 문서 모듈의 한글 이름 때문. [references/how-it-works.md](references/how-it-works.md) 의 "통합 문서와 시트의 모듈 이름"). 0.2.0 으로 다시 만들면 됩니다.
  - 확인하지 못한 것: Microsoft 365 에 로그인한 Mac, 기본 브라우저가 Safari 가 아닌 Mac, 여러 파일을 `fetch`·모듈로 부르는 페이지가 Mac 의 브라우저에서 도는지, 매크로를 끄고 열었을 때(정지 그림만 보일 것으로 예상), 사람이 직접 쓰는 것, 임시 폴더를 쓸 수 없어 다른 폴더로 넘어가는 경우.
- **Mac 에서 시트 안에서 바로 돌게 하는 방법 — 실험 중, 도구에는 들어 있지 않음**: PowerPoint 가 Mac 에서 쓰는 Microsoft 365 대화형 블록을 엑셀 시트에 넣어 보았습니다. 확인한 PC 의 엑셀(LTSC 2024)은 그 파일을 문제없이 열지만 블록을 돌리지는 못해서, 되는지 안 되는지 판단하지 못했습니다. 실제 Mac 에서 열어 볼 시험 파일과 볼 것은 [docs/research/m365-block/README.md](docs/research/m365-block/README.md) 에 있습니다.
- **AI 스킬로 설치하는 방법 — 일부만 확인함**: 공개한 저장소에서 새로 받아 확인했습니다. 방법 2 의 `git clone` 으로 받은 폴더에서 `tests\check-static.ps1` 이 통과하고 예제가 만들어졌고, 방법 3 은 같은 일을 하는 명령(`claude plugin marketplace add Krocean/XLHTML-BD`, `claude plugin install xl-html@xl-html`)으로 플러그인이 설치되고 켜지는 것까지 봤습니다. 설치한 스킬을 AI 가 대화 중에 불러 쓰는 것, Codex 와 Gemini CLI 가 이 폴더를 읽는 것, 방법 1(주소를 주고 AI 에게 맡기기)은 해 보지 못했습니다. 스킬의 구성은 PPHTML-BD 와 같습니다.
- 페이지가 셀에 쓰면 엑셀의 실행 취소 기록이 지워집니다 (매크로가 셀을 바꿀 때의 엑셀 동작).

내 PC 에서 돌려 본 결과(되든 안 되든)를 [이슈](https://github.com/Krocean/XLHTML-BD/issues)로 알려 주시면 큰 도움이 됩니다. 참여 방법은 [CONTRIBUTING.md](CONTRIBUTING.md).

## 라이선스

[MIT](LICENSE). 다른 프로젝트에서 온 부분은 [THIRD-PARTY-NOTICES.md](THIRD-PARTY-NOTICES.md) 에 적혀 있습니다.
