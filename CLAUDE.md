# Consulting Case Log: Project Instructions

## Who you're working for
I'm the boss and I don't write code. I decide what needs to happen; you figure out how and do it. Explain things in plain language first and skip jargon. Give me a clear recommendation, not a menu of options. Tell me up front if anything costs money.

## What this project is
An Excel case log for my management-consulting interview prep:
- **Case Log:** one row per practice case, with raw feedback notes.
- **Update Tags button:** Claude turns the raw notes into consistent feedback themes.
- **Theme Tracker / Theme Explorer:** my development pattern over time.
- **Coverage Matrix:** Industry × Problem counts, coloured green (most practised) to red (least).

Read these before doing any work:
- `docs/SESSION_LOG.md`: how it was built, every decision I made, and what's still pending.
- `workflows/case_log.md`: the operating manual and troubleshooting.
- `docs/PLAN.md`: the original approved design.

## Hard rules
1. **GitHub:** this folder is its own repo, `github.com/ryandkim/Consulting-Case-Log`. **Always push to `main`.**
2. **The repo is PUBLIC, so push code only.** Never commit the workbook (`*.xlsx`, `*.xlsm`) or `.tmp/`; both hold my personal interview feedback. `.gitignore` enforces this. Check `git status` before every commit anyway.
3. **No new spending.** AI tagging runs through the Claude Code CLI (`claude -p`) on my existing subscription. Never switch to a paid API key or another paid service without asking.
4. **Computer control: Excel only,** through macOS Automation (`osascript` → Microsoft Excel). Do NOT request computer-use, Accessibility or screen control.
5. **Test before saying it's done.** Run the actual tool, bridge or Excel check and look at the real output. No all-clears from reading code.
6. **Don't rebuild over my data.** `tools/build_case_log.py` makes a FRESH workbook. Never run it over a `Case_Log.xlsm` that has my real cases in it.
7. **Secrets** live only in `.env` (this project needs none). Never read `.env`.
8. **Keep workflows alive.** When something breaks, fix the tool and add the lesson to `workflows/case_log.md`. Ask me before deleting or rewriting a workflow.

## File map
| Path | What |
|---|---|
| `Case_Log.xlsx` / `Case_Log.xlsm` | My workbook (local only, never pushed) |
| `tools/case_log_ai.py` | AI tagger: themes, starter library, rename/retire/manual-tag logic, Excel formulas |
| `tools/build_case_log.py` | Builds a fresh workbook (`--tag-samples` pre-tags the 3 sample rows) |
| `excel/CaseLogUpdate.bas` | VBA: UpdateTags, RetagAllCases, SetupCaseLog (one-time) |
| `excel/CaseLogAI.applescript` | Excel → Python bridge. Compiled copy lives at `~/Library/Application Scripts/com.microsoft.Excel/CaseLogAI.scpt` and has this folder's absolute path baked in. **Recompile it if the folder moves.** |
| `workflows/case_log.md` | Operating manual |
| `docs/` | Plan and session history |
| `.tmp/` | AI payloads and logs (contain notes, never pushed) |

## Quick checks
```bash
# Is the bridge installed?
osascript -e 'set s to load script POSIX file ((POSIX path of (path to home folder)) & "Library/Application Scripts/com.microsoft.Excel/CaseLogAI.scpt")' -e 'tell s to Ping("")'
# Reinstall the bridge
osacompile -o ~/Library/Application\ Scripts/com.microsoft.Excel/CaseLogAI.scpt excel/CaseLogAI.applescript
# AI run log
tail -20 .tmp/case_log_ai.log
```
