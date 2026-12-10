> Approved design from the build session on 2026-12-10. What was actually built differs in a few places; see SESSION_LOG.md, "Changes from the plan".

# Consulting Case Log: Excel + free "Update" AI button

## Context
You're recruiting for management consulting and want one Excel workbook that:
- logs every practice case,
- turns raw feedback notes into consistent theme labels you can filter by,
- shows coverage of Industry × Problem as a green-to-red heatmap,
- updates with no extra cost when you click **Update**.

Your answers: Excel 365 on Mac; problems can be comma-separated; strengths and gaps tracked separately; no new spending.

What I checked on your Mac: Excel and the Claude Code app are both installed, and Excel's script folder exists.
So the AI step can run through your existing Claude subscription (`claude -p`). There's no API key and no per-use charge; each click uses a bit of your normal Claude usage allowance.

## How the Update button works
1. You add a case row and type raw notes in **What Went Well** and **To Improve**.
2. You click **🔄 Update Tags** (a button on the sheet).
3. A VBA macro saves the file. It then calls an AppleScript "bridge", because Mac Excel can only run outside programs this way.
4. The bridge runs `tools/case_log_ai.py`, which:
   - reads all cases plus the current theme list,
   - asks Claude, via `claude -p` with strict JSON output, to (a) reuse existing themes wherever they fit, (b) create a new short theme only for a truly new pattern, and (c) tag every case,
   - returns the tags to the macro.
5. The macro writes the tags into the case rows and refreshes the Theme Tracker. The matrix and filters already update by themselves through formulas.

Takes about 20–60 seconds per click. Old tags stay consistent because the existing theme list is always passed back to Claude.

## Starter theme library (used on the very first Update)
When no tags exist yet, Claude doesn't invent labels from scratch. It starts from a built-in library based on how MBB firms (McKinsey, BCG, Bain) and M7 MBA consulting clubs score case interviews. Each theme comes with a one-line definition.

**Structure / Framework**
- Gaps: Framework not MECE; Generic/canned framework; Not hypothesis-driven; Didn't prioritize branches; Weak clarifying questions.
- Strengths: Tailored structure; Clear hypothesis.

**Quant / Math**
- Gaps: No equation before calculating; Math errors; Slow math; Didn't state "so what" of numbers; Units/zeros sloppy.
- Strengths: Clean math setup; Fast mental math.

**Exhibits / Data**
- Gaps: Missed key insight in chart; Described instead of interpreted.

**Brainstorming / Creativity**
- Gaps: Unstructured brainstorm; Too few ideas.
- Strengths: Creative/insightful ideas.

**Synthesis / Recommendation**
- Gaps: No clear recommendation; Weak synthesis; Missing risks/next steps.
- Strengths: Strong top-down conclusion.

**Communication**
- Gaps: Rambling; Not top-down; Didn't signpost; Low confidence; Filler words.
- Strengths: Concise; Executive presence.

**Case Leadership / Business Judgment**
- Gaps: Didn't drive the case; Lost track of the objective; Lacked business intuition.
- Strengths: Strong business judgment.

After the first run, Claude adds new themes only when your notes show a pattern the library doesn't cover.

## Manual edits (you're always in control)
**On the Theme Tracker tab**, the theme list is a normal editable table:
- **Add** a theme: type a new row with name, type and definition. Claude will start using it on the next Update.
- **Rename** a theme: type the new name in the "Rename to" column. The next Update changes it in every case.
- **Remove** a theme: set Status to "Retired". It's stripped from cases and never suggested again.
- **Merge** two themes: rename one to match the other's name.
- **Lock** a theme: set Status to "Locked" so Claude never renames or redefines it.

**On the Case Log tab** (changed 2026-12-10: the two columns below were replaced by editing the Strength / Improvement Tags cells directly; see `workflows/case_log.md`), each case also has two manual columns:
- **Add Tags (manual):** tags you want on that case. They're always kept.
- **Remove Tags (manual):** tags you never want on that case. Claude will never re-add them.

Rule: your manual edits always win over the AI. The live filters and highlights work the same whether a tag came from Claude or from you.

## Workbook: `Case_Log.xlsm`

**Tab 1: Case Log** (Excel Table, so new rows inherit formulas and dropdowns automatically)

| Column | What goes in it |
|---|---|
| Case # | Filled in automatically |
| Date | You type it |
| Case Name / Source | You type it |
| Industry | Dropdown |
| Core Problem(s) | Comma-separated, e.g. "Market Entry, Profit Max" |
| What Went Well (raw) | Your raw notes |
| To Improve (raw) | Your raw notes |
| Strength Tags (AI) | Filled by the Update button |
| Improvement Tags (AI) | Filled by the Update button |
| Last Tagged | Filled by the Update button |

- Filter with the built-in column filters (Text Filters → Contains "Rambling").
- A "Highlight theme" dropdown at the top shades every row containing the chosen theme.

**Tab 2: Theme Tracker** (your development pattern)
- One row per theme, with:
  - type (Strength or Gap) and a one-line definition,
  - total count and % of cases,
  - first seen and last seen,
  - hits in your last 5 cases, with a trend arrow (▲ getting worse / ▼ improving).
- A theme picker that shows a live list of every case with that theme (the FILTER formula), including date and the raw note.

**Tab 3: Coverage Matrix**
- Rows are industries, columns are problem types. Each cell is a live count (COUNTIFS that handles comma-separated problems).
- Row and column totals.
- 3-color scale: darkest red = fewest (including 0), yellow in between, darkest green = most.

**Tab 4: Lists**
- Industries and problem types that you can edit. Add a row there and the dropdowns and matrix pick it up.

## Defaults I'll use for questions you didn't answer (easy to change later)

**Industries:** Restaurants, CPG, Real Estate, Retail, Non-profit/Education, Energy/Utilities, Financial Services, TMT, Entertainment/Media, Hotels/Hospitality, Manufacturing, Airlines/Transportation (your list said "airlines/utilities"; I'm treating that as a typo), Healthcare/Pharma, Private Equity, Public Sector, Other.

**Problems:** M&A, Profit Maximization, Cost Reduction, Revenue/Channel Growth, Market Entry, Investment Decision, Growth Strategy, Organization, Pricing, Operations, New Product Launch, Competitive Response, Other.

**Starting data:** 3 sample rows marked "SAMPLE, delete me" to show it working. Send past cases any time and I'll load them.

**Save location:** `Projects/Claude/case-log/Case_Log.xlsm` (see SESSION_LOG: Downloads copy dropped).

## Files I'll create

| File | Purpose |
|---|---|
| `tools/build_case_log.py` | Builds the workbook (openpyxl, a free library I'll install) |
| `tools/case_log_ai.py` | The AI step: reads cases, calls `claude -p`, returns tags |
| `excel/CaseLogUpdate.bas` | The VBA macro behind the button |
| `~/Library/Application Scripts/com.microsoft.Excel/CaseLogAI.scpt` | The bridge from Excel to the Python tool |
| `workflows/case_log.md` | Manual: adding cases, clicking Update, fixing problems |

## One-time 2-minute step for you
Apple and Microsoft block anything from installing a macro into Excel automatically, and I won't change that security setting. So once, you'll:
1. Open the file.
2. Go to Tools → Macro → Visual Basic Editor → File → Import, and choose `CaseLogUpdate.bas`.
3. Right-click the button → Assign Macro.

The workflow file has screenshots-level steps.

## Verification
1. Build the file and scan every formula for errors with a Python check.
2. Run `case_log_ai.py` on the 3 sample rows directly and confirm the tags come back as valid JSON.
3. Run the AppleScript bridge from Terminal and confirm it returns the same output.
4. After your one-time import, click Update in Excel. I'll watch with screen control (with your OK) and confirm the tags fill in, the Theme Tracker counts change, the matrix and colors update, and the filters work.
5. Add a 4th test row with a new kind of feedback and confirm a new theme appears.
