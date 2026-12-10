# Workflow: Consulting Case Log

All paths are relative to this repo's folder (`~/Projects/Claude/case-log`). GitHub: `ryandkim/Consulting-Case-Log`. Push to `main`. Never commit the workbook, because the repo is public.

## Goal
Keep a log of every practice case. Claude turns raw feedback notes into consistent theme tags so development patterns show up over time. A matrix shows which Industry × Problem combinations have been practised.

## Files
| What | Where |
|---|---|
| Workbook (the user's data, gitignored, never pushed) | `Case_Log.xlsm` (starts as `Case_Log.xlsx` before setup) |
| Builds a fresh workbook | `tools/build_case_log.py` |
| AI tagger (called by the button) | `tools/case_log_ai.py` |
| VBA macro behind the buttons | `excel/CaseLogUpdate.bas` |
| Bridge source → installed copy | `excel/CaseLogAI.applescript` → `~/Library/Application Scripts/com.microsoft.Excel/CaseLogAI.scpt` |
| Log of each AI run | `.tmp/case_log_ai.log` |

## How the Update Tags button works
1. Excel (VBA) collects every case, the theme list and the problem list.
2. Excel calls the AppleScript bridge through `AppleScriptTask`. That's the only way sandboxed Mac Excel can run outside programs.
3. The bridge saves the data to `.tmp/excel_payload.txt` and runs `case_log_ai.py`.
4. The tool applies the user's manual edits from the Theme Tracker (Rename To, Retired).
5. It sends only new or changed notes to `claude -p`:
   - Model: Sonnet.
   - Tools, MCP servers and settings/hooks are all switched off.
   - Runs in an empty temp folder.
   - Uses the user's subscription, so there's no API cost.
6. The tool returns tab-separated lines. VBA writes the tags into the case rows, rewrites the Themes table, and saves the file.

## Rules baked in
- **Hand edits win.** The user edits Strength Tags / Improvement Tags directly (changed 2026-12-10, replacing the old "Add/Remove Tags (manual)" columns). On each run the tool compares the visible cells with what it last wrote. The difference is the user's edit and is remembered in the hidden `_ManualAdd` (`S:Name; G:Name`) and `_ManualRemove` columns, so a re-tag never undoes it. A deleted tag stays deleted, a typed tag stays (a new name becomes a new theme of that column's type), and a tag moved to the other column stays there. Retired themes are stripped from every case.
- **Old workbooks upgrade themselves.** The macro's `EnsureLayout` renames the old manual columns to `_ManualAdd`/`_ManualRemove`, hides them and updates the help text on the first Update Tags. Old unprefixed entries get their side from the theme type.
- **Theme statuses:**
  - Active: Claude may merge near-duplicates.
  - Locked: Claude never merges it away or rewords it.
  - Retired: never used.
- **Unchanged cases are not re-sent to Claude.** A hidden `_NotesSig` hash tracks whether the notes changed. "Re-tag All Cases" forces a full re-read.
- **First run.** If the Themes table is empty, the MBB / M7 starter library in `case_log_ai.py` (`STARTER_THEMES`) is loaded first.
- **Problem names are tidied.** Spelling is normalised against the Lists tab (aliases plus fuzzy matching). Problem types not on the list are reported in the result message.
- **Batching.** Large back-loads are tagged in batches of 20 cases per Claude call.

## One-time setup (user does this; Claude can't install macros)
1. Open `Case_Log.xlsx` in Excel.
2. Go to Tools → Macro → Visual Basic Editor, then File → Import File… and choose `excel/CaseLogUpdate.bas`. Close the editor.
3. Go to Tools → Macro → Macros…, choose **SetupCaseLog**, and click Run. This adds the buttons and saves the file as `Case_Log.xlsm`. Click **Grant Access** if Excel asks.
4. Delete the old `Case_Log.xlsx` so only one copy exists.

## Adding past cases in bulk
Paste rows into the Case Log table, then click **Update Tags**. Never rebuild the workbook over existing data: `build_case_log.py` creates a fresh, empty file.

When the boss sends a document of past cases (done 2026-12-10, 7 cases from a .docx):
1. Convert it to text inside `.tmp/` (`textutil -convert txt -stdout <file> > .tmp/past_cases.txt`). It holds personal feedback, so keep it out of git.
2. Map each case: Case Name / Source; Industry and Core Problems using exact names from the Lists tab (look up casebook cases by name if the context isn't in the notes); "went well" bullets to What Went Well and everything else to To Improve, word for word. Leave Date blank unless given.
3. Back up first: `cp Case_Log.xlsm .tmp/Case_Log_backup_before_import_<date>.xlsm`.
4. Write through Excel (the workbook must be open; the boss clicks Enable Macros): in AppleScript, `resize lo range` the Cases table to the new size, `clear contents` the old input and AI-state cells, then `set value of range "B<r>:G<r>"` per row. Escape `\`, `"` and newlines. The calculated columns (Case No, _AllTags, etc.) fill in by themselves.
5. Run `TestUpdateTags` (see Edge cases), then read back the tags, the theme counts and the Coverage Matrix. About 100 s for 7 cases, $0.

## Edge cases / fixes
| Symptom | Cause / fix |
|---|---|
| "AppleScriptTask… script not found" | The bridge isn't installed. Run `osacompile -o ~/Library/Application\ Scripts/com.microsoft.Excel/CaseLogAI.scpt excel/CaseLogAI.applescript` |
| "Can't find the Claude Code app" | The `claude` CLI moved. Update `find_claude()` in `case_log_ai.py`. |
| Claude error / not logged in | Run `claude` once in Terminal and log in. Then check `.tmp/case_log_ai.log`. |
| A case isn't in the matrix | Its problem type isn't on the Lists tab (check the Update message), or its Industry is blank. |
| Python moved | Update `pythonPath` in `CaseLogAI.applescript` and recompile it with `osacompile`. |
| "Couldn't save the case data for Claude (closing the file, error -50): Parameter error" | Inside Excel's AppleScriptTask, AppleScript's `close access` fails even though the write worked. The bridge now saves with a shell `printf` instead (fixed 2026-12-10). If a save error comes back, the message names the failing step and error number. |
| A bridge change works through `osascript` but fails from the Excel button | Scripts called through AppleScriptTask run in a stricter environment than `osascript`. Always do the final test from inside Excel: `osascript -e 'tell application "Microsoft Excel" to run VB macro "UpdateTags"'` (any message box must then be clicked by the boss). |
| Unexpected "Auto-save:" commits, or a `memory/` folder appears in the repo | The global AutoSave hook is running here. The `.no-autosave` file must stay in this folder; never delete it. `memory/` is git-ignored. If anything private gets pushed, remove it from history (`git filter-branch --index-filter 'git rm -r --cached --ignore-unmatch <path>'`, then a force-push) and ask GitHub Support to purge cached commits. |
| Testing the macro without popups | Work on a COPY (`cp Case_Log.xlsm .tmp/Case_Log_TEST.xlsm`, then open it via osascript; the boss must click Enable Macros). Then run `osascript -e 'tell application "Microsoft Excel" to run VB macro "'"'"'Case_Log_TEST.xlsm'"'"'!TestUpdateTags"'`: it returns the message instead of showing a popup. Close the copy with `saving no` and delete it afterwards. |
| Hand-edit logic tests (no Claude call, free) | `python3 tests/test_hand_edits.py` |
| Test without Excel | Build a payload (see `tag_samples()` in `build_case_log.py`), then run `python3 tools/case_log_ai.py --input <file>` |

## Verified 2026-12-10
- `claude -p` tagging: about 20 seconds for 3 cases.
- The bridge called through `osascript`: rename, retire, manual remove and new-theme creation all worked.
- In Excel 365: every formula calculated correctly, including theme counts, first/last seen, the matrix, totals, the explorer, and auto-expansion when a new row is added.
- The VBA button inside Excel (after the boss's macro import): it saves the payload, runs the tool and finishes cleanly, once the -50 save fix was in. That run only covered "no changed notes". AI tagging launched from Excel itself still needs a run with a new or edited case.
