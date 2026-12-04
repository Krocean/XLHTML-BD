---
name: PC 실행 결과
about: 내 PC 에서 예제를 만들거나 열어 본 결과 (되든 안 되든)
title: "[PC] Windows ? / Excel ? : 결과"
---

- Windows 또는 macOS 버전:
- Excel 버전 (32/64비트, Microsoft 365 · LTSC · 2016/2019/2021 등):
- 한 일 (예제를 만들어 봄 / 받은 `.xlsm` 을 열어 봄):
- 결과 (시트 위에서 움직임 / 그림만 보임 / 브라우저로 열림 / 안 됨):

<details><summary>만들기 보고 (사용자 이름·경로는 지워 주세요)</summary>

```
powershell -NoProfile -ExecutionPolicy Bypass -File scripts\html2xl.ps1 examples\sales-dashboard.html -Out %TEMP%\xlhtml-try.xlsm
```

```
```
</details>
