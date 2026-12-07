# XLHTML-BD

[한국어](README.md) · **English**

<h2>Live HTML on an Excel sheet.<br>Change a cell and the page follows; touch the page and the cell changes.</h2>

[![release](https://img.shields.io/github/v/release/Krocean/XLHTML-BD?label=release)](https://github.com/Krocean/XLHTML-BD/releases)
[![checks](https://github.com/Krocean/XLHTML-BD/actions/workflows/checks.yml/badge.svg)](https://github.com/Krocean/XLHTML-BD/actions/workflows/checks.yml)
[![license: MIT](https://img.shields.io/badge/license-MIT-blue)](LICENSE)
[![Claude Code plugin](https://img.shields.io/badge/Claude_Code-plugin-D97757)](#3-claude-code-plugin)

![A web page runs next to a table on an Excel sheet. Changing the quantity cell updates the numbers and bars of the page, moving a slider of the page changes the cell and the formula results, and buttons of the page call Excel's Goal Seek and add a row to the table](assets/demo.gif)

<sub>A recording of the real Excel window (the example `examples\live-cells.xlsm`; `tests\make-demo.ps1` makes it again). The example is in Korean and its numbers are made up.</sub>

XLHTML-BD puts HTML pages into an Excel workbook (`.xlsm`). There is no separate viewer: the page runs **in place on the sheet** and is linked both ways with the cells.
Tell your coding agent (Claude Code, OpenAI Codex or Gemini CLI) "turn this table into a dashboard people can click, on the sheet" and you get an `.xlsm`. Without an agent, drop an HTML file on `html2xl.cmd`.

- 🔁 **Cells → page**: change a cell and the page follows at once (formula results included).
- 🎚️ **Page → cells**: sliders, inputs and buttons of the page change cells, and Excel recalculates its formulas.
- 📊 **A table becomes a chart**: an Excel table is the table and chart of the page. It follows added rows and filters, and the page can add rows.
- 🖱️ **Selection both ways**: the row selected in Excel lights up on the page, a row clicked on the page is selected in Excel. A button of the page can call Excel's Goal Seek.
- 📦 **One file**: no server, no add-in, just an `.xlsm`. The person who receives it installs nothing.

If it is useful to you, a GitHub ⭐ helps other people find it.

[한국어](README.md) · [Install](#install) · [Build it yourself](#build-it-yourself) · [Linking with cells](#linking-with-cells) · [Examples](#examples) · [Changelog](CHANGELOG.md)

> **Sister project: [PPHTML-BD](https://github.com/Krocean/PPHTML-BD)** runs live web pages inside PowerPoint slide shows. XLHTML-BD carries its WebView2 host over to Excel.

The detailed documents ([SKILL.md](SKILL.md), [references/cells.md](references/cells.md), [references/how-it-works.md](references/how-it-works.md)) are in Korean. The tool itself reports in English on a PC that is not Korean (`-Lang en` forces it).

## Install

Building needs **Windows and Excel (the desktop app)**. Pick one of the ways below.

### 1. Let your agent do it (easiest)

Open your agent (Claude Code, Codex, Gemini CLI) and say:

```text
Install this skill: https://github.com/Krocean/XLHTML-BD
```

### 2. One command

Paste the line for your agent into PowerShell (needs git).

Claude Code:

```powershell
git clone https://github.com/Krocean/XLHTML-BD.git "$env:USERPROFILE\.claude\skills\xl-html"
```

Codex (GPT) · Gemini CLI (both read this folder):

```powershell
git clone https://github.com/Krocean/XLHTML-BD.git "$env:USERPROFILE\.agents\skills\xl-html"
```

### 3. Claude Code plugin

Enter these two lines in Claude Code, one after the other.

```text
/plugin marketplace add Krocean/XLHTML-BD
/plugin install xl-html@xl-html
```

If you already cloned into `.claude\skills\xl-html` (way 2), delete that folder: with both, the skill shows up twice.

### Without an agent

Get this repository (green **Code** → **Download ZIP**, or `git clone`) and unpack it anywhere. Nothing is installed. Go on to [Build it yourself](#build-it-yourself).

### Try it

Say to your agent:

- "Make a dashboard from the table in this Excel file that I can click, on the sheet."
- "Put a screen into this workbook where sliders for price, quantity and discount recalculate the revenue."
- "Put this HTML into an Excel file."

### It asks for a Star once

The first time you ask it to build something, the agent asks **once**, before starting, whether it may star this repository. This is the same for every kind of build (a screen for your Excel file, an existing HTML page).

- Yes: if the [GitHub CLI](https://cli.github.com/) (`gh`) is signed in, it stars with that account; otherwise it opens the repository page so you can press Star yourself.
- No: it moves on and never asks again. **Everything works the same.**
- Your answer is stored only on this PC, with a date, in `%LOCALAPPDATA%\xl-html\star.json` (sent nowhere). Delete it to be asked again.
- It never stars without your yes. What it does is in [scripts/star.ps1](scripts/star.ps1).

## Build it yourself

**The easy way**: drop an HTML file (or a folder) on `html2xl.cmd`. To put it into an existing Excel file, drop the HTML and the Excel file together. A double-click opens a file dialog. When it is done the result opens in Excel.

From the command line:

```powershell
powershell -ExecutionPolicy Bypass -File scripts\html2xl.ps1 mypage.html
```

Next to a table of an existing workbook:

```powershell
powershell -ExecutionPolicy Bypass -File scripts\html2xl.ps1 mypage.html -Workbook report.xlsx -Cell "D2"
```

Run it without arguments to see the common options; the full list is the options table of `html2xl.ps1` in [SKILL.md](SKILL.md) (Korean). While it builds, Excel runs in a separate window that does not appear on screen, so you can go on using your own Excel. The original workbook is not changed; a new `.xlsm` is written.

Any HTML goes in: a single file, a folder with CSS, scripts and pictures, a page that uses `fetch` and modules, a web address (`https://…`). On Windows it is drawn by the same engine as Edge.

- **A folder**: every file in it goes in. This is the sure way for a page of several files.
- **One HTML file**: the files its HTML, CSS and scripts name are found and taken along. A file whose name a script puts together (`"data/" + id + ".json"`) is not found, so give the folder for such a page.
- Up to 200 MB of page files. Folder and file names may contain spaces and non-ASCII characters. The Windows user folder of the person who opens the file may contain characters outside the PC's code page (checked by simulating such a folder).
- A file so deep inside the page that its whole path exceeds 260 characters on the receiving PC is the only file that fails to load (the build tells you).

When there is no workbook yet to link with, `scripts\new-book.ps1` makes one from a description in JSON (cells, formulas, number formats, names, Excel tables). `examples\live-cells\cells.json` is such a description.

### Building on a Mac or on Linux

No Excel needed: Python 3.9 or later is enough (the `python3` that comes with macOS will do), and there is nothing to install.

```bash
python3 scripts/portable_xlsm.py mypage.html
python3 scripts/portable_xlsm.py mypage.html --workbook report.xlsx --cell "D2"
```

The result is **the same kind of file** the Windows builder makes. Send it to a Windows PC and the page runs on the sheet; bring a file built on Windows to the Mac and it opens the same way. This builder does not start Excel: it writes the workbook file directly. When Chrome or Edge is installed it loads the page once without a window to take the still picture (for a page linked with cells, with the cell values the workbook file holds); without one it puts a stand-in picture, which Excel for Windows replaces with the real page when the workbook is saved there.

What differs from the Windows builder: it cannot open the finished file in Excel to check it (open it once yourself), and it cannot add or replace pages in a workbook that already holds pages (build again from the original `.xlsx`). Options: `python3 scripts/portable_xlsm.py --help`.

## Linking with cells

Without a script, with one attribute:

```html
<b data-xl="B5"></b>                           <!-- shows the cell as Excel shows it -->
<input type="range" data-xl="B2" min="0" max="100">   <!-- shows the cell value; moving it writes the cell -->
<table data-xl-table="Results"></table>        <!-- an Excel table as it is (follows added rows and filters) -->
<div data-xl-var="--rate:B7"></div>            <!-- a cell value as a CSS variable -->
<p data-xl-show="B20">…</p>                    <!-- visible only while the cell is true (data-xl-class sets a class) -->
```

With a script:

```js
xl.get("Sheet1!A1:C5")          // Promise: one value, or an array of rows
xl.text("B7")                   // the text with the number format applied
xl.set("B2", 42)                // write. xl.set("A1:B2", [[1,2],[3,4]]) works too
xl.watch("A10:B15", rows => {}) // the values now, and again whenever they change
xl.table("Results", rows => {}) // a table as objects by heading: rows[0]["Amount"]
xl.append("Results", { "Month": "July", "Amount": 1800000 })   // add a row at the end of the table
xl.goalSeek("B5", 2000000, "B2") // Excel's Goal Seek
xl.onSelect(s => {})            // the cell selected in Excel.  xl.select("A12:C12") goes the other way
xl.live                         // true when linked on the sheet
```

An address without a sheet name means the sheet the page sits on. Names defined in the workbook and names of Excel tables are addresses too. Text sent by a page never becomes a formula (text that starts with `=` goes in as text). Everything else, with measured response times, is in [references/cells.md](references/cells.md) (Korean).

## Examples

| File | What it is |
|---|---|
| `examples\live-cells.xlsm` | A revenue simulator next to a table (the picture above). Cells drive the page, sliders drive the cells. The Excel table is a chart and a table on the page (it follows filters and new rows); buttons add a row and call Goal Seek |
| `examples\sales-dashboard.xlsm` | A single-file dashboard (charts, tabs, animation) |
| `examples\multi-file.xlsm` | A page with CSS, script, picture and data files (uses `fetch`) |

The HTML sources are in the same folder, and `examples\build-examples.ps1` builds the workbooks again.

## What you see where

| Where | What happens |
|---|---|
| Excel on Windows (macros allowed) | Runs on the sheet, linked both ways with the cells. `Ctrl+Shift+H` turns it off and on |
| Excel for Mac (macros allowed) | A click on the picture opens the page in the browser, with the cell values of that moment; while the workbook is open it follows the cells. **Values changed in the browser do not come back to Excel** |
| Macros off, Excel on the web, phones, print | The still picture |

A received file runs after "Enable Content" is clicked. A file from the internet may first need "Unblock" in its file properties.

After cells have changed, the still picture becomes what the page shows when the workbook is saved, printed or closed (the undo history is cleared at that moment). Build with `-KeepPicture` to keep the picture as it was built. On a sheet with frozen panes the page stays in its place too.

## The macro and safety

A built `.xlsm` contains a VBA macro. Its source is in [scripts/vba](scripts/vba) as plain text and is the same in every workbook.

- It runs only after the person who opens the file clicks "Enable Content". It changes no security setting of Excel, no trusted location and nothing in the registry.
- The macro changes cells only when a page stored in the workbook asks for it, and text sent by a page never becomes a formula.
- A workbook that already has other macros is refused: nothing is added to it.

More in [SECURITY.md](SECURITY.md) and [references/how-it-works.md](references/how-it-works.md) (Korean).

## FAQ

**Can I put a web page (HTML) on an Excel sheet?**
Yes. Drop an HTML file on `html2xl.cmd` and you get an `.xlsm` with the page in it. In Excel for Windows it is not a picture: the page really runs in place on the sheet and is linked both ways with the cells.

**Can an AI (Claude, GPT, Gemini) build an Excel dashboard with this?**
Yes. Install this repository as a skill ([Install](#install)) and tell Claude Code, Codex or Gemini CLI "make a dashboard from this Excel table that I can click". The agent writes the page, puts it into the workbook and checks the result on a preview picture. It does not work in the web chats (claude.ai, ChatGPT, Gemini), because it needs Windows and Excel.

**What does the person who receives the file have to install?**
Nothing. They open the file in the Excel desktop app on Windows and click "Enable Content". The page runs on the Edge engine (WebView2) that Windows already has.

**How is it different from an Office Add-in?**
No server, no add-in to install, no account: one `.xlsm` file. In return, Excel for the web and phones show a still picture, and a Mac opens the page in the browser. If it has to run the same everywhere, an Office Add-in is the right tool.

**Does it work on a Mac?**
Yes. Building works on Windows (with Excel) and on a Mac or Linux (Python alone), and a file from either builder opens in Excel for Mac the same way: a click on the picture opens the page in the browser, where it follows the cell values. Values changed in the browser do not come back to Excel. This was verified in Excel on two kinds of real Macs, Apple Silicon and Intel (see "What is verified and what is not" below). A file built with 0.1.x has to be built again with 0.2.0 to open on a Mac.

**And PowerPoint?**
The sister project [PPHTML-BD](https://github.com/Krocean/PPHTML-BD) does the same inside slide shows.

A short description written for AI agents is in [llms.txt](llms.txt).

## What is verified and what is not

- **Windows, verified**: 196 automated checks pass in a separate Excel that does not appear on screen (Excel LTSC 2024, 64-bit), `tests\run-tests.ps1`. They cover:
  - running on the sheet in the place of the picture, scrolling and zooming, switching sheets, turning off and on, closing and opening again, pages of several files, putting a page into an existing workbook
  - cells ↔ page both ways: formulas recalculating, dates, protected sheets, links that lead elsewhere, names and tables on other sheets
  - an Excel table as table and chart of the page, following filters, adding rows (tables and plain lists), Goal Seek, selection both ways, `data-xl-var`, `data-xl-class`, `data-xl-show`
  - place and clipping on sheets with frozen rows and columns
  - the still picture changing when the workbook is saved or printed, and `-KeepPicture`
  - a list of 3,000 rows and limits for the response times (the measured values are in [references/cells.md](references/cells.md), section 6)
  - a page written the current way (`tests\pages\compat`) given as one HTML file: modules and `import()`, `fetch`, a worker, `localStorage` (kept after opening again), CSS with `@import`, pictures with spaces and Korean in their names
  - files whose encoded pieces start with `+` arriving unchanged (compared by SHA-256)
  - a cache folder with characters outside the code page of this Windows (simulating a PC with such a user name)
  - a very deep file inside a page, and a source path given as `\\?\C:\…`
  - the separate Excel ending while it starts (ended from outside): the tool starts another one by itself and goes on
  - a PC that cannot use WebView2, simulated by switching the engine off: the workbook opens without a message, the still picture stays, the file for the browser gets the cell values and follows them
- Checks that need no Excel (`tests\check-static.ps1`): the scripts parse, the code files are ASCII, the batch file has the line ends cmd.exe wants, no VBA line that only Windows compiles uses a name only the Mac part has (and the other way round), the C# compiles the way the scripts compile it, the texts of both languages have the same keys and the same places for values, the documents point at files and headings that exist, the three places of the version agree, the workbooks of the repository carry no Office account name, no organization name and no folder of a PC, and the macro modules of those workbooks have names in plain letters (the names Excel for Mac can read). They also run in GitHub Actions.
- The script that goes into the pages (`scripts\js\xl-bridge.js`) has tests of its own that need only Node.js (`tests\js\run.js`). They run it with stand-ins for the browser and for Excel, so they do not replace a check in a real browser or a real Excel. GitHub Actions runs them on Windows, macOS and Linux.
- Build time, file size, the first opening of a page with large files and the response of a page that watches many cells are measured with `tests\measure.ps1`.
- **Windows, not verified**: the tests are scripts operating the page and the cells. These were not run:
  - a PC that really has no WebView2 runtime
  - a PC where macros or Win32 API calls are blocked by policy (Group Policy, Defender ASR). The still picture is expected there, but it was not tried.
  - building on a PC with long path support switched off (the Windows default); the PC used here has it on
  - a person using a visible Excel window with mouse and keyboard
  - a page writing while a cell is being edited
  - real printing, and cloud files with AutoSave on
  - "a large list is read when the person pauses for 0.3 seconds" was checked with simulated input times, not with real keystrokes
  - 32-bit Excel and other versions of Excel (Microsoft 365 subscription, 2016, 2019, 2021)
- **Mac, verified in Excel on real Macs (2026-12-08)**: Excel for Mac was installed on two kinds of GitHub macOS runners and operated with real clicks on the screen, in read-only mode without a Microsoft 365 sign-in: Excel 16.115 on macOS 26.7 (Apple Silicon) and Excel 16.112 on macOS 15.7 (Intel). The scripts of the experiment are in `dev/mac-lab` on the `mac-lab` branch.
  - **A file built on Windows and a file built on the Mac opened the same way.** The workbook made by `html2xl.ps1` on a Korean Windows and the workbook made on that Mac by `portable_xlsm.py` (the Mac's `python3` and Chrome) both opened without a repair message or a compile error. After **Enable Macros**, one click on the picture opened the page in Safari with the cell values (price, quantity, revenue, the monthly table).
  - **The page in the browser followed the cells.** With the quantity cell changed to 300 in Excel, the page showed 300, 3,240,000 and 162.0% (cells can be changed in read-only mode; only saving is off). On both Macs and for both files, the text of the page as Safari holds it was read before and after the change (150, 1,620,000, 81.0% → 300, 3,240,000, 162.0%).
  - The page files went to `~/Library/Containers/com.microsoft.Excel/Data/tmp/xl-html`. The check macro `XlHtml_Check` showed `OK 3 file(s) written with plain VBA and checked` and `xl-html 0.2.0 (Mac) pages=1` on both Macs.
  - A file built without a browser (with the stand-in picture) opened too, and its macros ran.
  - **A file built with 0.1.x on a Korean Windows does not open on a Mac.** In the same experiment a file built with 0.1.1 stopped with "Compile error: Syntax error" as soon as it opened (the Korean name of the workbook module; see "통합 문서와 시트의 모듈 이름" in [references/how-it-works.md](references/how-it-works.md)). Build it again with 0.2.0.
  - Not verified: a Mac signed in to Microsoft 365, a Mac whose default browser is not Safari, whether a page that loads several files with `fetch` or modules works in the browser of a Mac, opening with macros disabled (the still picture is expected), a person using it by hand, and the case where the temporary folder cannot be written and another folder is used.
- **Running in place on the sheet on a Mac is an experiment and not part of the tool**: [docs/research/m365-block/README.md](docs/research/m365-block/README.md) (Korean) has the test file and what to look for on a real Mac.
- **Installing as an agent skill, verified in part**: checked from a fresh copy of the public repository. In a folder fetched with the `git clone` of way 2, `tests\check-static.ps1` passed and an example was built; for way 3, the commands that do the same (`claude plugin marketplace add Krocean/XLHTML-BD`, `claude plugin install xl-html@xl-html`) installed the plugin and showed it enabled. Not tried: an agent calling the installed skill in a conversation, Codex and Gemini CLI reading the folder, and way 1 (giving the address to an agent). The layout of the skill is that of PPHTML-BD.
- When a page writes a cell, Excel's undo history is cleared (this is what Excel does when a macro changes a cell).

Results from your PC, working or not, are a great help: please open an [issue](https://github.com/Krocean/XLHTML-BD/issues). See [CONTRIBUTING.md](CONTRIBUTING.md) (Korean).

## License

[MIT](LICENSE). Parts that come from other projects are listed in [THIRD-PARTY-NOTICES.md](THIRD-PARTY-NOTICES.md).
