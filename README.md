# Consulting Case Log

An Excel case log for management-consulting interview prep:
- Log every practice case: date, industry, problem type(s), and raw feedback notes.
- Click **Update Tags**. Claude turns the raw notes into consistent feedback themes, such as *Rambling*, *Framework not MECE* or *No equation before calculating*. It starts from a library based on how MBB firms and M7 consulting clubs score cases.
- **Theme Tracker** and **Theme Explorer** show how often each theme comes up, when it first and last appeared, and whether it's improving.
- **Coverage Matrix** counts Industry × Problem combinations, coloured from green (practised most) to red (practised least).
- Your manual edits always win: add, remove, rename, merge, lock or retire any theme.

It runs on Excel 365 for Mac and the Claude Code CLI (`claude -p`) on an existing Claude subscription. No API key is needed.

## Layout
| Path | What |
|---|---|
| `tools/build_case_log.py` | Builds a fresh workbook (`python3 tools/build_case_log.py [--tag-samples]`) |
| `tools/case_log_ai.py` | The AI tagger that the Excel button calls |
| `excel/CaseLogUpdate.bas` | VBA macro: Update Tags, Re-tag All Cases, and SetupCaseLog |
| `excel/CaseLogAI.applescript` | Bridge from Excel to Python (compile it into `~/Library/Application Scripts/com.microsoft.Excel/`) |
| `workflows/case_log.md` | Full how-to, setup steps and troubleshooting |

The workbook itself (`*.xlsx` / `*.xlsm`) is gitignored on purpose, because it holds personal feedback.
