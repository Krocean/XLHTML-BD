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

# ---- A. a workbook without macros that carries a Microsoft 365 interactive content block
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

# ---- B. a workbook built on Windows (macros + a page linked with cells), macros allowed
killall "$xl" >/dev/null 2>&1; sleep 6
defaults write com.microsoft.Excel VisualBasicMacroExecutionState -string EnabledAll
log 'B. lab.xlsm, macro setting EnabledAll'
cp "$here/lab.xlsm" "$out/lab.xlsm"
open -a "$app" "$out/lab.xlsm"
sleep 45
shot b01-opened
sheets enable
sleep 5
shot b02-ready
ui dump
frame="$(python3 "$here/find_frame.py" "$out/b02-ready.png" 2>>"$out/steps.log")"
log "magenta frame in the screenshot (left top width height, picture size): ${frame:-not found}"
if [ -n "$frame" ]; then
  read -r fl ft fw fh pw ph <<<"$frame"
  # screenshot pixels -> screen points
  sw="$(osascript -e 'tell application "Finder" to get bounds of window of desktop' | awk -F', ' '{print $3}')"
  pt() { awk -v x="$1" -v y="$2" -v pw="$pw" -v sw="$sw" 'BEGIN { s = sw / pw; printf "%d,%d", x * s, y * s }'; }
  click "$(pt $((fl + fw / 2)) $((ft + fh / 2)))" 'the picture of the page'
  sleep 20
  shot b03-after-click
  log "frontmost: $(front)"
  ui dump
  log 'where the page files went'
  for base in "$HOME/Library/Containers/com.microsoft.Excel" "$HOME/Library/Group Containers/UBF8T346G9.Office" /private/var/folders "$out"; do
    find "$base" -name 'xl-snapshot.js' 2>/dev/null | while read -r f; do
      log "snapshot: $f"
      ls -la "$(dirname "$f")" | tee -a "$out/steps.log"
      cp "$f" "$out/snapshot-1.js" 2>/dev/null
    done
  done
  log "Safari: $(osascript -e 'tell application "System Events" to get name of every window of process "Safari"' 2>&1 | cut -c1-300)"
  log "Chrome: $(osascript -e 'tell application "System Events" to get name of every window of process "Google Chrome"' 2>&1 | cut -c1-300)"
  sleep 5
  shot b04-browser
  # can a cell be changed in read-only mode, and does the browser page follow? Back to Excel, a cell left of
  # the picture (column B, a few rows down), a number, Return.
  open -a "$app"; sleep 4
  click "$(pt $((fl - 330)) $((ft + 48)))" 'a cell in column B'
  sleep 1
  cliclick t:300 kp:return >>"$out/steps.log" 2>&1
  sleep 4
  shot b05-after-typing
  ui dump
  find "$HOME/Library/Containers/com.microsoft.Excel" "$HOME/Library/Group Containers/UBF8T346G9.Office" /private/var/folders "$out" -name 'xl-snapshot.js' 2>/dev/null | head -1 | while read -r f; do cp "$f" "$out/snapshot-2.js"; done
  if [ -f "$out/snapshot-1.js" ] && [ -f "$out/snapshot-2.js" ]; then
    if cmp -s "$out/snapshot-1.js" "$out/snapshot-2.js"; then log 'snapshot unchanged after typing'; else log 'snapshot CHANGED after typing'; fi
  fi
  sleep 3
  shot b06-end
fi
log 'sandbox messages of the last minutes'
log show --last 6m --style compact --predicate '(eventMessage CONTAINS[c] "deny") AND (eventMessage CONTAINS[c] "Excel" OR eventMessage CONTAINS[c] "xl-html")' 2>/dev/null | tail -40 >"$out/sandbox.log"
wc -l "$out/sandbox.log" | tee -a "$out/steps.log"
log 'processes at the end'
ps -axo pid,comm | grep -iE 'excel|safari|chrome|webkit|webcontent' | grep -v grep | cut -c1-160 | tee -a "$out/steps.log"
log 'done'
