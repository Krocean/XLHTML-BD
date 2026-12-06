## 무엇을, 왜 바꿨나요


## 어떻게 확인했나요
<!-- 어느 PC(Windows/Excel 버전), 어떤 명령, 결과(보고의 "Windows 실행 확인" 줄, 그림). 확인하지 못한 것도 적어 주세요. -->


## 점검
- [ ] `tests\check-static.ps1` 이 통과한다
- [ ] `scripts/js` 나 `examples/live-cells/index.html` 을 고쳤다면 `node tests/js/run.js` 가 통과한다
- [ ] 코드를 고쳤다면 `tests\run-tests.ps1` 을 돌렸다 (결과를 위에 적었다)
- [ ] `.ps1` / `.cs` / VBA / `.cmd` 는 ASCII 만 썼고, 문구는 `assets/strings.ko.json` 과 `strings.en.json` 에 같은 키로 넣었다
- [ ] `scripts/vba` 나 `scripts/js` 를 고쳤다면 `examples\build-examples.ps1` 로 예제를 다시 만들었다
- [ ] 사용자 이름·경로·메일 같은 개인 정보가 들어 있지 않다
- [ ] 문서(SKILL.md, references, README 두 언어)에 바뀐 동작을 적었다
