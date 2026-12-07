#!/bin/bash
# Real Excel for Mac on a GitHub-hosted macOS runner, without a Microsoft 365 sign-in (the recipe of the Mac
# lab of PPHTML-BD): install it, walk through the first-run sheets into read-only mode, open the workbooks,
# click the picture of the page and look at what happened. A screenshot after every step.
# No AppleEvents go to Excel itself (they raise a macOS automation prompt over the screen); only System Events
# UI scripting (ui.js) and synthetic mouse/keyboard input (cliclick).
#
#   bash dev/mac-lab/excel.sh out-folder
set -u
out="$1"; mkdir -p "$out"
here="$(cd "$(dirname "$0")" && pwd)"
root="$(cd "$here/../.." && pwd)"
xl='Microsoft Excel'
app="/Applications/$xl.app"
log() { echo "[$(date +%T)] $*" | tee -a "$out/steps.log"; }
shot() { if screencapture -x "$out/$1.png" 2>>"$out/steps.log"; then log "shot $1"; else log "screencapture failed for $1"; fi; }
ui() { log "ui.js $*"; osascript -l JavaScript "$here/ui.js" "$xl" "$@" >>"$out/steps.log" 2>&1; log "  -> exit $?"; }
click() { log "click $1 ($2)"; cliclick "c:$1" >>"$out/steps.log" 2>&1; }
front() { osascript -e 'tell application "System Events" to get name of first process whose frontmost is true' 2>&1; }
# first-run, sales and privacy sheets, and the macro question ($1 = enable | disable)
sheets() {
  for i in 1 2 3 4 5 6 7 8 9 10 11 12 13 14; do
    state="$(osascript -l JavaScript "$here/ui.js" "$xl" state 2>&1)"
    log "state: $state"
    case "$state" in dialog*) ;; *) break ;; esac
    log "macro sheet: $(osascript -l JavaScript "$here/ui.js" "$xl" macros "$1" 2>&1 | tr '\n' ' ' | cut -c1-500)"
    ui dismiss
    sleep 6
  done
}

log "macOS $(sw_vers -productVersion), $(uname -m)"
log "screen: $(osascript -e 'tell application "Finder" to get bounds of window of desktop' 2>&1)"
log "default browser: $(defaults read com.apple.LaunchServices/com.apple.launchservices.secure LSHandlers 2>/dev/null | grep -B1 -A3 'https' | tr '\n' ' ' | cut -c1-300)"
log 'installing Excel (Homebrew cask)'
if ! brew install --cask microsoft-excel >"$out/brew.log" 2>&1; then
  log 'install failed'; tail -30 "$out/brew.log"; exit 1
fi
log "Excel $(defaults read "$app/Contents/Info.plist" CFBundleShortVersionString 2>/dev/null)"
codesign -d --entitlements :- "$app" >"$out/entitlements.xml" 2>>"$out/steps.log"
log "entitlements: $(grep -o 'com.apple.security[a-z.A-Z-]*' "$out/entitlements.xml" | sort -u | tr '\n' ' ')"
defaults write com.microsoft.Excel kSubUIAppCompletedFirstRunSetup1507 -bool true
defaults write com.microsoft.autoupdate2 HowToCheck -string Manual
brew install cliclick >/dev/null 2>&1 && log 'cliclick ready' || log 'cliclick missing'

parts="${LAB_PARTS:-bcd}"
log "parts: $parts"
has() { case "$parts" in *"$1"*) return 0 ;; esac; return 1; }

# ---- A. a workbook without macros that carries a Microsoft 365 interactive content block
#      (run 47868961894: Excel shows "We can't start this feature because it isn't set up properly")
if has a; then
log 'A. block-test.xlsx (no macros, one content block)'
cp "$root/docs/research/m365-block/block-test.xlsx" "$out/block-test.xlsx"
open -a "$app" "$out/block-test.xlsx"
sleep 60
shot a01-opened
sheets disable
shot a02-after-sheets
ui dump
sleep 20
shot a03-20s-later
ps -axo pid,comm | grep -iE 'excel|webkit|webcontent|addin|webview' | grep -v grep | tee -a "$out/steps.log"
fi

# Runs a macro the way the troubleshooting text tells a person to: Tools > Macro > Macros, the name, Run.
# $1 = the macro, $2 = the name of the screenshots, $3 = seconds to wait afterwards
run_macro() {
  open -a "$app"; sleep 2
  log "macro $1 through Tools > Macro > Macros"
  log "  $(osascript -l JavaScript "$here/ui.js" "$xl" menu Tools Macro Macros 2>&1 | tr '\n' ' ' | cut -c1-500)"
  sleep 3
  shot "$2-dialog"
  ui dump
  cliclick "t:$1" >>"$out/steps.log" 2>&1
  sleep 1
  log "  $(osascript -l JavaScript "$here/ui.js" "$xl" press '^run$' 2>&1 | tr '\n' ' ' | cut -c1-200)"
  sleep "${3:-8}"
  shot "$2-after"
  log "texts of the dialogs after $1:"
  osascript -l JavaScript "$here/ui.js" "$xl" texts 2>&1 | cut -c1-3000 | tee -a "$out/steps.log" | cat >"$out/$2-texts.txt"
  ui dump
}
where_files() {
  for base in "$HOME/Library/Containers/com.microsoft.Excel" "$HOME/Library/Group Containers/UBF8T346G9.Office" /private/var/folders "$out"; do
    find "$base" -name 'xl-snapshot.js' 2>/dev/null | while read -r f; do
      log "snapshot: $f"
      ls -la "$(dirname "$f")" | tee -a "$out/steps.log"
      xattr -l "$(dirname "$f")/index.html" 2>&1 | cut -c1-200 | tee -a "$out/steps.log"
      cp "$f" "$out/$1" 2>/dev/null
    done
  done
}
browsers() {
  log "Safari: $(osascript -e 'tell application "System Events" to get name of every window of process "Safari"' 2>&1 | cut -c1-300)"
  log "Chrome: $(osascript -e 'tell application "System Events" to get name of every window of process "Google Chrome"' 2>&1 | cut -c1-300)"
}

# ---- B and C. a workbook with macros and a page linked with cells, macros allowed:
#      B = built on Windows (html2xl.ps1), C = built on this Mac just now (portable_xlsm.py)
# $1 = the workbook, $2 = the letter of the screenshots
try_book() {
  book="$1"; p="$2"
  killall "$xl" >/dev/null 2>&1; sleep 6
  killall Safari 'Google Chrome' >/dev/null 2>&1
  find "$HOME/Library/Containers/com.microsoft.Excel" "$HOME/Library/Group Containers/UBF8T346G9.Office" /private/var/folders -name 'xl-snapshot.js' -delete 2>/dev/null
  rm -f "$out/snapshot-1.js" "$out/snapshot-2.js"
  open -a "$app" "$book"
  sleep 45
  shot "${p}01-opened"
  sheets enable
  sleep 5
  shot "${p}02-ready"
  ui dump
  frame="$(python3 "$here/find_frame.py" "$out/${p}02-ready.png" 2>>"$out/steps.log")"
  log "magenta frame in the screenshot (left top width height, picture size): ${frame:-not found}"
  [ -n "$frame" ] || return
  read -r fl ft fw fh pw ph <<<"$frame"
  # screenshot pixels -> screen points
  sw="$(osascript -e 'tell application "Finder" to get bounds of window of desktop' | awk -F', ' '{print $3}')"
  pt() { awk -v x="$1" -v y="$2" -v pw="$pw" -v sw="$sw" 'BEGIN { s = sw / pw; printf "%d,%d", x * s, y * s }'; }
  # the first click may only make the window the active one (run 47868961894: nothing happened after one
  # click): Excel to the front first, and a second click when the first one did nothing
  open -a "$app"; sleep 3
  click "$(pt $((fl + fw / 2)) $((ft + fh / 2)))" 'the picture of the page'
  sleep 12
  shot "${p}03-after-click"
  log "frontmost: $(front)"
  ui dump
  log 'where the page files went (after the first click)'
  where_files "${p}-snapshot-1.js"
  if [ ! -f "$out/${p}-snapshot-1.js" ] && [ "$(front)" = "$xl" ]; then
    click "$(pt $((fl + fw / 2)) $((ft + fh / 2)))" 'the picture of the page, second click'
    sleep 12
    shot "${p}03b-after-second-click"
    log "frontmost: $(front)"
    ui dump
    log 'where the page files went (after the second click)'
    where_files "${p}-snapshot-1.js"
  fi
  browsers
  sleep 4
  shot "${p}04-browser"
  page_text "${p}-page-first.txt"
  # what the workbook itself says on this Mac (the macro of the troubleshooting text): the files written with
  # plain VBA, the folder, the log
  # (round 2: the Macros dialog of the menu held the UI scripting for 35 minutes. Only on request.)
  if [ "${LAB_MACROS:-0}" = 1 ]; then
  run_macro XlHtml_Check "${p}05-check" 10
  log "  $(osascript -l JavaScript "$here/ui.js" "$xl" press '^ok$' 2>&1 | tr '\n' ' ')"
  sleep 2
  fi
  # the same way in, for the browser: the macro a person can run when a click does nothing
  if [ "${LAB_MACROS:-0}" = 1 ] && [ ! -f "$out/${p}-snapshot-1.js" ]; then
    run_macro XlHtml_OpenInBrowser "${p}06-open" 14
    log "frontmost: $(front)"
    log 'where the page files went (after XlHtml_OpenInBrowser)'
    where_files "${p}-snapshot-1.js"
    browsers
    shot "${p}06-open-browser"
  fi
  # can a cell be changed in read-only mode, and does the browser page follow? Back to Excel, cell B3 (left of
  # the picture: the picture starts at column E, row 2), a number, Return.
  open -a "$app"; sleep 4
  click "$(pt $((fl - 124)) $((ft + 23)))" 'cell B3'
  sleep 1
  cliclick t:300 kp:return >>"$out/steps.log" 2>&1
  sleep 5
  shot "${p}07-after-typing"
  ui dump
  log "  $(osascript -l JavaScript "$here/ui.js" "$xl" press '^(ok|cancel)$' 2>&1 | tr '\n' ' ')"
  where_files "${p}-snapshot-2.js"
  if [ -f "$out/${p}-snapshot-1.js" ] && [ -f "$out/${p}-snapshot-2.js" ]; then
    if cmp -s "$out/${p}-snapshot-1.js" "$out/${p}-snapshot-2.js"; then log 'snapshot unchanged after typing'; else log 'snapshot CHANGED after typing'; fi
  fi
  # back to the browser: did the page follow the cell?
  sleep 3
  osascript -e 'tell application "System Events" to set frontmost of (first process whose name is "Safari" or name is "Google Chrome") to true' >>"$out/steps.log" 2>&1
  sleep 3
  shot "${p}08-browser-again"
  page_text "${p}-page-after-typing.txt"
  # what the workbook says about itself (AppleEvents to Excel: round 2 showed them allowed on the runner)
  open -a "$app"; sleep 3
  name="$(basename "$book")"
  ask 'get name of active workbook' "${p}-as-book.txt"
  ask 'run VB macro "XlHtml_Status"' "${p}-as-status.txt"
  ask "run VB macro \"'$name'!XlHtml_Status\"" "${p}-as-status2.txt"
  ask 'run VB macro "XlHtml_SelfTest"' "${p}-as-selftest.txt"
  # the check a person runs (a message box with the self test and the status): started, pictured, closed
  ( osascript -e 'tell application "Microsoft Excel" to run VB macro "XlHtml_Check"' >"$out/${p}-as-check.txt" 2>&1 & pid=$!; sleep 12; screencapture -x "$out/${p}09-check.png"; osascript -l JavaScript "$here/ui.js" "$xl" texts >"$out/${p}09-check-texts.txt" 2>&1 & tp=$!; sleep 20; kill $tp 2>/dev/null; cliclick kp:return; sleep 3; kill $pid 2>/dev/null )
  log "AppleScript XlHtml_Check: $(tr '\n\r' '  ' <"$out/${p}-as-check.txt" | cut -c1-600)"
  log "texts of the check: $(tr '\n\r' '  ' <"$out/${p}09-check-texts.txt" | cut -c1-2500)"
  shot "${p}10-after-check"
}
# AppleScript to Excel with a time limit: $1 = what to tell Excel, $2 = file of the answer
ask() {
  ( osascript -e "tell application \"Microsoft Excel\" to $1" >"$out/$2" 2>&1 & pid=$!; sleep 20; kill $pid 2>/dev/null )
  log "AppleScript [$1]: $(tr '\n\r' '  ' <"$out/$2" | cut -c1-1800)"
}
# the text of the page as Safari has it (not a picture of it): $1 = file of the text
page_text() {
  ( osascript -e 'tell application "Safari" to get text of front document' >"$out/$1" 2>&1 & pid=$!; sleep 15; kill $pid 2>/dev/null )
  log "page text in Safari: $(tr '\n\r' '||' <"$out/$1" | cut -c1-700)"
}
allow_events() {
  for db in "$HOME/Library/Application Support/com.apple.TCC/TCC.db" "/Library/Application Support/com.apple.TCC/TCC.db"; do
    log "TCC Safari $db: $(sudo sqlite3 "$db" "CREATE TEMP TABLE t AS SELECT * FROM access WHERE service='kTCCServiceAppleEvents' AND indirect_object_identifier='com.apple.systemevents'; UPDATE t SET indirect_object_identifier='com.apple.Safari'; INSERT OR REPLACE INTO access SELECT * FROM t; SELECT count(*) FROM t;" 2>&1 | tr '\n' ' ' | cut -c1-200)"
  done
  log "csrutil: $(csrutil status 2>&1)"
  for db in "$HOME/Library/Application Support/com.apple.TCC/TCC.db" "/Library/Application Support/com.apple.TCC/TCC.db"; do
    log "TCC $db: $(sudo sqlite3 "$db" "CREATE TEMP TABLE t AS SELECT * FROM access WHERE service='kTCCServiceAppleEvents' AND indirect_object_identifier='com.apple.systemevents'; UPDATE t SET indirect_object_identifier='com.microsoft.Excel'; INSERT OR REPLACE INTO access SELECT * FROM t; SELECT client FROM access WHERE service='kTCCServiceAppleEvents' AND indirect_object_identifier='com.microsoft.Excel';" 2>&1 | tr '\n' ' ' | cut -c1-400)"
  done
}
allow_events

defaults write com.microsoft.Excel VisualBasicMacroExecutionState -string EnabledAll
if has b; then
  log 'B. lab.xlsm (built on Windows), macro setting EnabledAll'
  cp "$here/lab.xlsm" "$out/lab.xlsm"
  try_book "$out/lab.xlsm" b
fi

if has c; then
log 'C. built on this Mac with scripts/portable_xlsm.py'
log "python3: $(python3 --version 2>&1), Chrome: $(ls -d '/Applications/Google Chrome.app' 2>&1)"
python3 "$root/scripts/portable_xlsm.py" "$here/page/index.html" --workbook "$here/lab-cells.xlsx" --cell E2 --width 560 --canvas 820x600 --out "$out/mac-built.xlsm" --lang en 2>&1 | tee -a "$out/steps.log"
if [ -f "$out/mac-built.xlsm" ]; then
  try_book "$out/mac-built.xlsm" c
else
  log 'the builder wrote no file'
fi
fi
# the same without a browser on the computer (stand-in picture): does Excel take the file?
if has d; then
python3 "$root/scripts/portable_xlsm.py" "$root/examples/sales-dashboard.html" --no-browser --out "$out/mac-built-plain.xlsm" --lang en 2>&1 | tee -a "$out/steps.log"
if [ -f "$out/mac-built-plain.xlsm" ]; then
  killall "$xl" >/dev/null 2>&1; sleep 6
  open -a "$app" "$out/mac-built-plain.xlsm"
  sleep 40
  sheets enable
  sleep 4
  shot d01-plain-opened
  ui dump
fi
fi

# ---- last, because a question of macOS may stay on the screen: AppleEvents to Excel itself (after a try to
#      allow them), which would give the whole status text of the workbook
log "csrutil: $(csrutil status 2>&1)"
for db in "$HOME/Library/Application Support/com.apple.TCC/TCC.db" "/Library/Application Support/com.apple.TCC/TCC.db"; do
  log "TCC $db: $(sudo sqlite3 "$db" "CREATE TEMP TABLE t AS SELECT * FROM access WHERE service='kTCCServiceAppleEvents' AND indirect_object_identifier='com.apple.systemevents'; UPDATE t SET indirect_object_identifier='com.microsoft.Excel'; INSERT OR REPLACE INTO access SELECT * FROM t; SELECT client FROM t;" 2>&1 | tr '\n' ' ' | cut -c1-400)"
done
( osascript -e 'tell application "Microsoft Excel" to run VB macro "XlHtml_Status"' >"$out/applescript.txt" 2>&1 & pid=$!; sleep 25; kill $pid 2>/dev/null )
log "AppleScript: $(tr '\n\r' '  ' <"$out/applescript.txt" | cut -c1-1500)"
shot z01-applescript

log 'sandbox messages of the last minutes'
log show --last 6m --style compact --predicate '(eventMessage CONTAINS[c] "deny") AND (eventMessage CONTAINS[c] "Excel" OR eventMessage CONTAINS[c] "xl-html")' 2>/dev/null | tail -40 >"$out/sandbox.log"
wc -l "$out/sandbox.log" | tee -a "$out/steps.log"
log 'processes at the end'
ps -axo pid,comm | grep -iE 'excel|safari|chrome|webkit|webcontent' | grep -v grep | cut -c1-160 | tee -a "$out/steps.log"
log 'done'
