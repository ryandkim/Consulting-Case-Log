# Session Log: building the Case Log (2026-12-10)

Everything a new session needs to pick up where this one left off.

## 1. What the boss asked for
- A management-consulting **Case Log** in Excel: every case done, industry, date, key feedback.
- Raw feedback notes are typed in. AI then **synthesises them into concise theme buckets** (e.g. "rambling", "need math equation beforehand", "framework not MECE"), so patterns show across cases and themes can be filtered.
- A second tab with a **matrix of Industry × Core Problem counts**, with a gradient from darkest green (done most) to darkest red (done least).
- **Dynamic:** adding a row should auto-generate tags and update the matrix.

## 2. Decisions the boss made
| Question | Answer |
|---|---|
| How should AI tagging run? | An AI "Update" **button inside Excel**. Use macros, Claude and existing tools. **No new spending.** |
| Which app? | **Excel 365 on Mac** |
| Multiple problem types per case? | **Yes, comma-separated** in one column |
| Extra columns | **Strengths vs. gaps** (separate "What Went Well" and "To Improve") |
| First run, when no tags exist yet | Seed themes from **MBB / M7 case-coaching best practice** |
| Manual control | Must be able to **add, remove and change** tags and themes by hand in Excel |
| Computer access | **Excel only**, through macOS Automation. **No** computer-use or Accessibility control. |
| GitHub | Repo `ryandkim/Consulting-Case-Log` (**public**). **Code only**, workbook never pushed. **All pushes to `main`.** |
| Folder | Self-contained Claude project at `Projects/Claude/case-log/` |

Defaults applied because the boss didn't specify (all can be changed on the Lists tab):
- "airlines/utilities" was read as **Airlines / Transportation**.
- Added Healthcare/Pharma, Private Equity and Public Sector.
- Added problem types Pricing, Operations, New Product Launch and Competitive Response.
- In the matrix, 0 counts as "least", so it shows darkest red.
- The workbook ships with 3 sample rows marked "SAMPLE (delete me)".

## 3. How it works
Click **Update Tags**:
1. The VBA macro packs the cases, themes and problem list into one text payload (chr 30 / chr 31 separators).
2. `AppleScriptTask("CaseLogAI.scpt", "RunCaseLogUpdate", payload)` hands it to the bridge.
3. The bridge writes the payload to `.tmp/excel_payload.txt` and runs `python3 tools/case_log_ai.py --input …`.
4. The tool:
   - applies the boss's Rename To and Retired edits,
   - sends only new or changed notes (tracked by the hidden `_NotesSig` hash) to `claude -p --model sonnet --tools "" --strict-mcp-config --setting-sources "" --no-session-persistence`, run in an empty temp folder,
   - reads the user's hand edits of the tag cells (remembered in hidden `_ManualAdd` / `_ManualRemove`),
   - tidies problem names (aliases plus fuzzy matching).
5. The tool returns tab-separated `STATUS` / `CASE` / `THEME` lines.
6. VBA writes them back into the workbook and saves.

Live formulas (no macro needed) power the Theme Tracker counts, Theme Explorer, Coverage Matrix and row highlighting:
- They rely on hidden helper columns in the Cases table: `_AllTags`, `_ProblemKey` and `_HasNotes`.
- They use `FIND` on `"; tag;"` so one theme name can't accidentally match inside a longer one.

**Theme statuses:**
- Active: Claude may merge near-duplicates.
- Locked: never merged or reworded.
- Retired: stripped from every case and never suggested again.

**Rename To:**
- A new name renames the theme everywhere.
- An existing theme's name merges the two.

## 4. Changes from the plan (and why)
- **No copy in Downloads.** Two copies of the workbook would drift apart. There is one master file in this folder.
- **The workbook ships as `.xlsx`.** A macro-enabled `.xlsm` can't be generated from Python. The one-time `SetupCaseLog` macro converts it to `.xlsm` and adds the buttons.
- **Theme Explorer is its own tab** rather than part of the Theme Tracker.
- **Trend arrows** need 6+ cases before they show; until then they read "Need 6+ cases".
- **"Locked"** means Claude never merges or rewords that theme. Claude can merge Active duplicates.
- **Folder moves:** files started in `Projects/Claude/tools/` + `case_log/`. They were then moved into this self-contained repo, and the folder was renamed `case_log` → `case-log`. The bridge was recompiled with the new path each time.

## 5. Verified (actually run, not just read)
- `claude -p` tagging on the 3 samples: about 20 seconds, sensible tags, $0.
- Full bridge run via `osascript` (11.5 s):
  - unchanged cases were skipped,
  - a new case created the new theme "Defensive to pushback",
  - the rename "Rambling" → "Rambling / long-winded" applied everywhere,
  - the retired theme "Filler words" was never used,
  - a manual Remove tag stuck.
- In Excel 365, using a test copy opened through Automation:
  - Theme counts, percentages, first/last seen and "last 5" all calculate.
  - The matrix counts, including multi-problem cases, and its totals are correct.
  - Theme Explorer lists the right cases.
  - Typing a new row auto-expands the table and fills Case No and the helper formulas.
- The bridge works again from the final `case-log` path (Ping, plus a no-AI run).

## 6. NOT yet verified / pending
- [x] **The boss's one-time macro import.** Done; the workbook is now `Case_Log.xlsm`.
- [x] **The Update Tags button inside Excel.** The first click failed: "Couldn't save the case data for Claude: Parameter error" (-50 on `close access`, which happens only under AppleScriptTask). The bridge now saves with a shell `printf` and was reinstalled. An Excel-triggered run then completed: the payload was saved and the tool ran. A real Claude re-tag launched from Excel (on a test copy) was verified later the same day.
- [x] **Past cases loaded (2026-12-10).** The boss's case history document (7 cases) was mapped to Industry / Core Problems / notes, with casebook context looked up online. It was written into the live workbook through Excel; the 3 sample rows were removed at the boss's request, and Update Tags labelled the cases. A backup from just before the import is in `.tmp/`. Method: `workflows/case_log.md` → "Adding past cases in bulk".
- [ ] **Boss to fill in:** case dates (blank, so First/Last Seen and trends can't work yet), and feedback for the one case that has none. Then click Update Tags.
- [x] **AutoSave leak (fixed 2026-12-10).** The global AutoSave Stop hook (`Master Architecture/AutoSave/auto_save.py`) DID run here. It copied Claude's memory notes (with the boss's email addresses) into `memory/` and pushed them to this public repo. Fix: `.no-autosave` marker file in this folder (AutoSave now skips any folder that has one), `memory/` in `.gitignore`, and history rewritten and force-pushed without `memory/`. The boss then approved deleting and re-creating the GitHub repo (same name, public, same description), and only the clean history was pushed. Old commit links now return 404. GitHub's code-search index still listed the old memory file right afterwards (the link itself is dead). Re-check later by searching the repo for one of the boss's email addresses; it should find nothing.
- [x] **Direct tag editing (2026-12-10, boss's request).** The "Add/Remove Tags (manual)" columns were dropped. The boss now edits Strength / Improvement Tags directly, and edits survive re-tagging. Tested: 23 logic tests (`tests/test_hand_edits.py`), plus a test copy of the live workbook in Excel. On the copy, the layout upgraded itself, hand adds/deletes/new themes were remembered, and a real Claude re-tag kept them. The boss re-imported the macro. The real workbook then upgraded itself on the boss's click (verified; columns hidden, tags intact).
- [ ] Pushes are manual now. Commit and push to `main` yourself after checking `git status`.

## 7. Lessons
- Global hooks run in EVERY repo, including this one. Before trusting a repo to be "code only", check `~/.claude/settings.json` hooks and the git log for commits you didn't make. Keep `.no-autosave` in this folder.
- An Excel AppleEvent timeout during automation usually means Excel is showing a dialog. Retry with short `with timeout` blocks and read-only calls first.
- The Python-built workbook needs the `_xlfn.AGGREGATE` prefix inside the file. VBA's `Formula2` needs it WITHOUT the prefix, so `case_log_ai.py` strips it in its output.
- `claude --bare` can't be used: it requires a paid API key. Use the flags listed in step 4 of section 3 instead.
