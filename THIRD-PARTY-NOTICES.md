# Third-party notices

Parts of XLHTML-BD come from other openly licensed projects. Their licences apply to those parts; the MIT licence in `LICENSE` covers the rest of the project.

## PPHTML-BD — MIT License

https://github.com/Krocean/PPHTML-BD · Copyright (c) 2026 Krocean and PPHTML-BD contributors

| File | What comes from PPHTML-BD |
|---|---|
| `scripts/vba/modXlWv2.bas` | the WebView2 host (adapted from PowerPoint to Excel) |
| `scripts/cs/DeskKit.cs` | the hidden desktop the build tool runs Excel on (same file as in PPHTML-BD) |
| `scripts/cs/VbaKit.cs` | writing a VBA project without the VBA object model (same file as in PPHTML-BD) |

The structure of the build tool and of the engine also follows that project.

## VBA-Web — MIT License

https://github.com/VBA-tools/VBA-Web · Copyright (c) Tim Hall

The way a shell command is run from VBA on a Mac (`popen` in libc), used in `scripts/vba/modXlHtml.bas`.
