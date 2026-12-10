"""
Case Log AI — turns raw case-interview feedback notes into consistent theme tags.

Called by the "Update Tags" button in Case_Log.xlsm (VBA -> AppleScript -> this script).
Uses the Claude Code CLI (`claude -p`) so it runs on the user's existing Claude
subscription: no API key, no per-call charge.

Input:  --input <file>  UTF-8 payload written by the AppleScript bridge.
        Records are separated by chr(30); fields inside a record by chr(31).
          OPT  | force_all(0/1)
          P    | problem name                      (canonical problem list)
          T    | name | type | category | definition | status | rename_to
          C    | row | date | industry | problems | went_well | to_improve |
                 manual_add | manual_remove | ai_strengths | ai_gaps | sig |
                 shown_strength_tags | shown_improvement_tags
Output: stdout, one record per line, tab-separated:
          STATUS | OK/ERROR | message
          CASE   | row | strength_tags | gap_tags | ai_strengths | ai_gaps |
                   manual_add | manual_remove | sig | last_tagged | problems

Hand edits: the user edits the visible Strength / Improvement Tags cells directly.
Each run compares what is shown with what this tool last wrote (AI tags + remembered
manual adds - remembered removals). The difference is the user's edit and is remembered
in the hidden _ManualAdd ("S:Name; G:Name") and _ManualRemove ("Name; Name") columns,
so it survives later re-tagging. Your edits always win.
          THEME  | 12 cells for the Themes table (values or formulas)
Log:    .tmp/case_log_ai.log
"""

import argparse
import datetime as dt
import difflib
import hashlib
import json
import os
import re
import shutil
import subprocess
import sys
import tempfile

# ── Config ────────────────────────────────────────────────────────────────────

PROJECT_DIR = os.path.dirname(os.path.dirname(os.path.abspath(__file__)))
LOG_DIR = os.path.join(PROJECT_DIR, ".tmp")
CLAUDE_MODEL = "sonnet"          # alias for the latest Sonnet; good balance of speed/quality
CLAUDE_TIMEOUT_SEC = 300
CASES_PER_CALL = 20              # large back-loads are tagged in batches

RS, US = chr(30), chr(31)

CATEGORIES = [
    "Structure / Framework",
    "Quant / Math",
    "Exhibits / Data",
    "Brainstorming / Creativity",
    "Synthesis / Recommendation",
    "Communication",
    "Case Leadership / Judgment",
    "Other",
]
TYPES = ["Gap", "Strength"]
STATUSES = ["Active", "Locked", "Retired"]

# Starter library: how MBB interviewers and M7 consulting clubs score cases.
# (name, type, category, definition)
STARTER_THEMES = [
    # Structure / Framework
    ("Framework not MECE", "Gap", "Structure / Framework",
     "Buckets overlap or leave gaps; not mutually exclusive and collectively exhaustive."),
    ("Generic / canned framework", "Gap", "Structure / Framework",
     "Used a memorized framework (e.g. 4Ps, Porter) instead of one tailored to this client's question."),
    ("Not hypothesis-driven", "Gap", "Structure / Framework",
     "Explored areas without stating a hypothesis or a reason for where to dig first."),
    ("Didn't prioritize branches", "Gap", "Structure / Framework",
     "Treated every branch equally instead of starting with the most likely driver."),
    ("Weak clarifying questions", "Gap", "Structure / Framework",
     "Missed or rushed clarifying the objective, metrics, timeline or constraints up front."),
    ("Tailored structure", "Strength", "Structure / Framework",
     "Framework was case-specific, MECE and clearly laid out."),
    ("Clear hypothesis", "Strength", "Structure / Framework",
     "Stated and refined a hypothesis that guided the analysis."),
    # Quant / Math
    ("No equation before calculating", "Gap", "Quant / Math",
     "Started crunching numbers without first laying out the approach or equation."),
    ("Math errors", "Gap", "Quant / Math",
     "Arithmetic or calculation mistakes."),
    ("Slow math", "Gap", "Quant / Math",
     "Calculations took too long; needs faster mental math and rounding."),
    ("Missing so-what on numbers", "Gap", "Quant / Math",
     "Calculated a result but didn't explain what it means for the client."),
    ("Units / zeros sloppy", "Gap", "Quant / Math",
     "Lost track of units, decimal places or orders of magnitude."),
    ("Clean math setup", "Strength", "Quant / Math",
     "Laid out the calculation clearly before solving; easy to follow."),
    ("Fast mental math", "Strength", "Quant / Math",
     "Quick, accurate calculations with sensible rounding."),
    # Exhibits / Data
    ("Missed key chart insight", "Gap", "Exhibits / Data",
     "Didn't spot the most important takeaway in an exhibit."),
    ("Described instead of interpreted", "Gap", "Exhibits / Data",
     "Read the chart back rather than explaining the implication."),
    ("Sharp exhibit reading", "Strength", "Exhibits / Data",
     "Quickly found the key insight in the data and tied it to the question."),
    # Brainstorming / Creativity
    ("Unstructured brainstorm", "Gap", "Brainstorming / Creativity",
     "Listed ideas randomly instead of grouping them into clear buckets."),
    ("Too few ideas", "Gap", "Brainstorming / Creativity",
     "Brainstorm was thin or missed obvious areas."),
    ("Creative ideas", "Strength", "Brainstorming / Creativity",
     "Generated insightful, non-obvious ideas."),
    # Synthesis / Recommendation
    ("No clear recommendation", "Gap", "Synthesis / Recommendation",
     "Ended without a firm answer to the client's question."),
    ("Weak synthesis", "Gap", "Synthesis / Recommendation",
     "Summary repeated facts instead of tying them into a conclusion."),
    ("Missing risks / next steps", "Gap", "Synthesis / Recommendation",
     "Recommendation lacked risks, caveats or next steps."),
    ("Strong top-down conclusion", "Strength", "Synthesis / Recommendation",
     "Answer first, then supporting reasons, then risks and next steps."),
    # Communication
    ("Rambling", "Gap", "Communication",
     "Answers were long-winded or wandered off the point."),
    ("Not top-down", "Gap", "Communication",
     "Built up to the point instead of leading with it."),
    ("Didn't signpost", "Gap", "Communication",
     "Didn't tell the interviewer where they were going or how many points were coming."),
    ("Low confidence / hesitant", "Gap", "Communication",
     "Came across unsure; hedging, long pauses or seeking approval."),
    ("Filler words", "Gap", "Communication",
     "Frequent 'um', 'like', 'so', 'basically'."),
    ("Concise communication", "Strength", "Communication",
     "Crisp, structured, easy to follow."),
    ("Executive presence", "Strength", "Communication",
     "Calm, confident and conversational; felt client-ready."),
    # Case Leadership / Judgment
    ("Didn't drive the case", "Gap", "Case Leadership / Judgment",
     "Waited for the interviewer to say what to do next instead of proposing it."),
    ("Lost track of objective", "Gap", "Case Leadership / Judgment",
     "Analysis drifted away from the client's actual question."),
    ("Weak business intuition", "Gap", "Case Leadership / Judgment",
     "Missed common-sense business implications or sanity checks."),
    ("Strong business judgment", "Strength", "Case Leadership / Judgment",
     "Good commercial instincts; sanity-checked numbers and ideas."),
    ("Drove the case", "Strength", "Case Leadership / Judgment",
     "Proactively led the case and proposed next steps."),
]

DEFAULT_INDUSTRIES = [
    "Restaurants", "CPG", "Real Estate", "Retail", "Non-profit / Education",
    "Energy / Utilities", "Financial Services", "TMT", "Entertainment / Media",
    "Hotels / Hospitality", "Manufacturing", "Airlines / Transportation",
    "Healthcare / Pharma", "Private Equity", "Public Sector", "Other",
]
DEFAULT_PROBLEMS = [
    "M&A", "Profit Maximization", "Cost Reduction", "Revenue / Channel Growth",
    "Market Entry", "Investment Decision", "Growth Strategy", "Organization",
    "Pricing", "Operations", "New Product Launch", "Competitive Response", "Other",
]
# Common ways people write a problem type -> canonical name (keys are normalised)
PROBLEM_ALIASES = {
    "ma": "M&A", "mergers": "M&A", "acquisition": "M&A", "merger": "M&A", "mergersandacquisitions": "M&A",
    "profitability": "Profit Maximization", "profit": "Profit Maximization", "profitmax": "Profit Maximization",
    "profitmaximisation": "Profit Maximization",
    "costcutting": "Cost Reduction", "costs": "Cost Reduction", "cost": "Cost Reduction",
    "revenuegrowth": "Revenue / Channel Growth", "channelgrowth": "Revenue / Channel Growth",
    "revenue": "Revenue / Channel Growth",
    "entry": "Market Entry", "marketsizing": "Market Entry",
    "investment": "Investment Decision", "capitalinvestment": "Investment Decision",
    "growth": "Growth Strategy", "org": "Organization", "organizational": "Organization",
    "organisation": "Organization", "orgdesign": "Organization",
    "ops": "Operations", "productlaunch": "New Product Launch", "launch": "New Product Launch",
    "competitive": "Competitive Response", "competitor": "Competitive Response",
    "mktentry": "Market Entry", "marketentrystrategy": "Market Entry",
    "newproduct": "New Product Launch", "turnaround": "Cost Reduction",
}

# Themes table layout (must match tools/build_case_log.py and the VBA macro)
THEME_COLUMNS = ["Theme", "Type", "Category", "Definition", "Status", "Rename To",
                 "Cases Hit", "Share of Cases", "First Seen", "Last Seen",
                 "Last 5 Cases", "Trend"]


# ── Excel formulas for the computed Themes columns ───────────────────────────

def theme_formulas():
    """Formulas for the 6 computed Themes columns (same string for every row)."""
    t = "Themes[[#This Row],[Theme]]"
    hit = "Themes[[#This Row],[Cases Hit]]"
    match = f'ISNUMBER(FIND("; "&{t}&";",Cases[_AllTags]))'
    n_notes = "SUM(Cases[_HasNotes])"
    dated = '(Cases[_HasNotes]=1)*ISNUMBER(Cases[Date])'
    cutoff = (f"_xlfn.AGGREGATE(14,6,Cases[Date]/({dated}),"
              f"MIN(5,SUMPRODUCT({dated})))")
    recent = f"Themes[[#This Row],[Last 5 Cases]]/MIN(5,{n_notes})"
    overall = f"{hit}/{n_notes}"
    return [
        f'=IF({t}="","",SUMPRODUCT(--{match}))',
        f'=IF(OR({t}="",{n_notes}=0),"",{hit}/{n_notes})',
        f'=IF(OR({t}="",{hit}=0),"",IFERROR(_xlfn.AGGREGATE(15,6,Cases[Date]/({match}*ISNUMBER(Cases[Date])),1),""))',
        f'=IF(OR({t}="",{hit}=0),"",IFERROR(_xlfn.AGGREGATE(14,6,Cases[Date]/({match}*ISNUMBER(Cases[Date])),1),""))',
        f'=IF({t}="","",IFERROR(SUMPRODUCT((Cases[Date]>={cutoff})*ISNUMBER(Cases[Date])*{match}),0))',
        (f'=IF({t}="","",IF({hit}=0,"—",IF({n_notes}<6,"Need 6+ cases",'
         f'IF(Themes[[#This Row],[Type]]="Strength",'
         f'IF({recent}>{overall},"▲ Getting stronger",IF({recent}<{overall},"▼ Fading","■ Steady")),'
         f'IF({recent}<{overall},"▼ Improving",IF({recent}>{overall},"▲ Showing up more","■ Steady"))))))'),
    ]


# ── Helpers ───────────────────────────────────────────────────────────────────

def log(msg):
    os.makedirs(LOG_DIR, exist_ok=True)
    with open(os.path.join(LOG_DIR, "case_log_ai.log"), "a", encoding="utf-8") as f:
        f.write(f"{dt.datetime.now():%Y-%m-%d %H:%M:%S}  {msg}\n")


def key(name):
    """Case/spacing/apostrophe-insensitive key used to match theme names."""
    s = (name or "").replace("’", "'").replace("‘", "'").lower()
    return re.sub(r"\s+", " ", s).strip()


def clean_name(name):
    """Theme names can't contain separators or Excel wildcard characters."""
    s = re.sub(r"[;,\t\r\n?*~\"]", " ", str(name or ""))
    s = re.sub(r"\s+", " ", s).strip().lstrip("=+-@ ")
    return s[:45]


def one_line(s):
    return re.sub(r"[\t\r\n]+", " ", str(s or "")).strip()


def split_tags(s):
    return [clean_name(p) for p in re.split(r"[;,\n]", s or "") if clean_name(p)]


def join_tags(tags):
    return "; ".join(tags)


def dedupe(tags):
    seen, out = set(), []
    for t in tags:
        if key(t) not in seen:
            seen.add(key(t))
            out.append(t)
    return out


def notes_sig(well, improve):
    return hashlib.sha1(f"{well}\x1f{improve}".encode("utf-8")).hexdigest()[:12]


def norm_problem_key(s):
    return re.sub(r"[^a-z0-9&]", "", (s or "").lower().replace(" and ", "&"))


def normalise_problems(text, canonical):
    """Map free-typed problems ('profitability, mkt entry') to the canonical list."""
    by_key = {norm_problem_key(p): p for p in canonical}
    out, unknown = [], []
    for part in re.split(r"[,;/\n]|\band\b", text or ""):
        raw = part.strip()
        if not raw:
            continue
        k = norm_problem_key(raw)
        hit = by_key.get(k) or PROBLEM_ALIASES.get(k.replace("&", ""))
        if not hit:  # prefix match, e.g. "profit max" -> "Profit Maximization"
            hits = [p for kk, p in by_key.items() if kk.startswith(k) and len(k) >= 4]
            hit = hits[0] if len(hits) == 1 else None
        if hit and hit not in canonical and hit in DEFAULT_PROBLEMS:
            hit = None  # alias target was removed from the user's list
        if hit:
            out.append(hit)
        else:
            out.append(raw)
            unknown.append(raw)
    return ", ".join(dedupe(out)), unknown


# Canonical problems contain "/" (e.g. "Revenue / Channel Growth"), so splitting on "/"
# above would break them. Re-join: try the whole comma-separated chunk first.
def normalise_problems_safe(text, canonical):
    by_key = {norm_problem_key(p): p for p in canonical}
    chunks = [c.strip() for c in re.split(r"[,;\n]", text or "") if c.strip()]
    out, unknown = [], []
    for c in chunks:
        k = norm_problem_key(c)
        if k in by_key:
            out.append(by_key[k])
            continue
        alias = PROBLEM_ALIASES.get(k.replace("&", ""))
        if alias and alias in canonical:
            out.append(alias)
            continue
        hits = [p for kk, p in by_key.items() if len(k) >= 4 and (kk.startswith(k) or k in kk)]
        if len(hits) == 1:
            out.append(hits[0])
            continue
        close = difflib.get_close_matches(k, list(by_key), n=1, cutoff=0.8)
        if close:  # typos / near-misses, e.g. "competitor response"
            out.append(by_key[close[0]])
            continue
        n, unk = normalise_problems(c, canonical)
        out.extend([x.strip() for x in n.split(",") if x.strip()])
        unknown.extend(unk)
    return ", ".join(dedupe(out)), unknown


# ── Payload parsing ───────────────────────────────────────────────────────────

def parse_manual_add(text):
    """_ManualAdd holds "S:Name; G:Name". Entries without a prefix (older workbooks'
    'Add Tags (manual)' column) get their side from the theme type later."""
    add_s, add_g, add_any = [], [], []
    for t in re.split(r"[;\n]", text or ""):
        t = t.strip()
        if t[:2].upper() == "S:":
            add_s.append(clean_name(t[2:]))
        elif t[:2].upper() == "G:":
            add_g.append(clean_name(t[2:]))
        else:
            add_any.append(clean_name(t))
    return [x for x in add_s if x], [x for x in add_g if x], [x for x in add_any if x]


def format_manual_add(add_s, add_g):
    return join_tags([f"S:{t}" for t in add_s] + [f"G:{t}" for t in add_g])


def parse_payload(text):
    force_all, problems, themes, cases = False, [], [], []
    for rec in text.split(RS):
        if not rec.strip(RS + US + "\r\n "):
            continue
        f = rec.split(US)
        kind = f[0].strip()
        has_shown = len(f) >= 14          # older macros don't send the visible tag cells
        f += [""] * 14
        if kind == "OPT":
            force_all = f[1].strip() == "1"
        elif kind == "P" and f[1].strip():
            problems.append(f[1].strip())
        elif kind == "T" and clean_name(f[1]):
            themes.append({
                "name": clean_name(f[1]),
                "type": "Strength" if f[2].strip().lower().startswith("s") else "Gap",
                "category": f[3].strip() or "Other",
                "definition": one_line(f[4]),
                "status": next((s for s in STATUSES if s.lower() == f[5].strip().lower()), "Active"),
                "rename_to": clean_name(f[6]),
            })
        elif kind == "C":
            add_s, add_g, add_any = parse_manual_add(f[7])
            cases.append({
                "row": f[1].strip(), "date": f[2].strip(), "industry": f[3].strip(),
                "problems": f[4].strip(), "well": f[5].strip(), "improve": f[6].strip(),
                "add_s": add_s, "add_g": add_g, "add_any": add_any, "remove": split_tags(f[8]),
                "ai_s": split_tags(f[9]), "ai_g": split_tags(f[10]), "sig": f[11].strip(),
                "shown_s": split_tags(f[12]) if has_shown else None,
                "shown_g": split_tags(f[13]) if has_shown else None,
            })
    return force_all, (problems or DEFAULT_PROBLEMS), themes, cases


# ── Claude call ───────────────────────────────────────────────────────────────

SYSTEM_PROMPT = """You are an experienced MBB (McKinsey/BCG/Bain) case-interview coach.
You read a candidate's raw feedback notes from practice cases and map them to a short, consistent
taxonomy of feedback themes, the way top consulting clubs track candidate development.
Reply with ONE JSON object and nothing else - no prose, no markdown fences."""

PROMPT_TEMPLATE = """Tag each case's feedback with themes.

RULES
1. Reuse existing themes (exact names) whenever the note fits one. Consistency across cases matters most.
2. Create a new theme ONLY when a note describes a pattern no existing theme covers. New theme names:
   2-5 words, plain coaching language (like "Rambling", "Framework not MECE"), no commas/semicolons.
   Give each new theme a type (Gap or Strength), a category from {categories}, and a one-sentence definition.
3. "strengths" may only hold Strength themes, taken from the WENT WELL notes.
   "gaps" may only hold Gap themes, taken from the TO IMPROVE notes (or clear criticism anywhere).
   Tag only what the notes actually say. Typically 1-4 tags per side; an empty side gets [].
4. Never use these retired themes: {retired}
5. "merges": list pairs of ACTIVE themes (never Locked ones as "from") that clearly mean the same thing,
   so the taxonomy stays tight. Usually this list is empty.
6. "definitions": give a type, category and one-sentence definition for every name in
   NEEDS_DEFINITION, plus any existing theme whose definition is blank.

EXISTING THEMES (name | type | category | status | definition):
{themes}

NEEDS_DEFINITION: {needs_def}

CASES:
{cases}

Return exactly this JSON shape:
{{"new_themes":[{{"name":"","type":"Gap","category":"","definition":""}}],
  "definitions":[{{"name":"","type":"Gap","category":"","definition":""}}],
  "merges":[{{"from":"","into":""}}],
  "cases":[{{"id":"","strengths":[],"gaps":[]}}]}}"""


def find_claude():
    for p in (shutil.which("claude"), os.path.expanduser("~/.local/bin/claude"),
              "/opt/homebrew/bin/claude", "/usr/local/bin/claude"):
        if p and os.path.exists(p):
            return p
    raise RuntimeError("Can't find the Claude Code app (the 'claude' command). "
                       "Install it, or check that ~/.local/bin/claude exists.")


def call_claude(prompt):
    claude = find_claude()
    env = dict(os.environ)
    env["PATH"] = os.pathsep.join([os.path.dirname(claude), "/usr/local/bin", "/opt/homebrew/bin",
                                   "/usr/bin", "/bin", env.get("PATH", "")])
    env.setdefault("HOME", os.path.expanduser("~"))
    cmd = [claude, "-p", "--model", CLAUDE_MODEL, "--tools", "", "--strict-mcp-config",
           "--setting-sources", "", "--no-session-persistence",
           "--system-prompt", SYSTEM_PROMPT]
    with tempfile.TemporaryDirectory() as tmp:  # neutral folder: no project files/hooks
        last_err = ""
        for attempt in (1, 2):
            r = subprocess.run(cmd, input=prompt, capture_output=True, text=True,
                               cwd=tmp, env=env, timeout=CLAUDE_TIMEOUT_SEC)
            out = (r.stdout or "").strip()
            log(f"claude exit={r.returncode} attempt={attempt} out_len={len(out)} err={r.stderr[-300:]!r}")
            if r.returncode != 0:
                last_err = (r.stderr or out or "unknown error").strip()[-400:]
                continue
            m = re.search(r"\{.*\}", out, re.S)
            if m:
                try:
                    return json.loads(m.group(0))
                except json.JSONDecodeError as e:
                    last_err = f"Claude's reply wasn't valid JSON ({e})"
            else:
                last_err = "Claude's reply had no JSON in it"
        raise RuntimeError(f"Claude didn't answer properly: {last_err}")


# ── Core logic ────────────────────────────────────────────────────────────────

def _keys(tags):
    return {key(t) for t in tags}


def final_tags(c, retired):
    """What the visible tag cells should show: AI tags + manual adds - removals - retired.
    A tag the user put on the other side wins over the AI's side."""
    removed = _keys(c["remove"]) | retired
    s = dedupe([t for t in c["ai_s"] if key(t) not in _keys(c["add_g"])] + c["add_s"])
    g = dedupe([t for t in c["ai_g"] if key(t) not in _keys(c["add_s"])] + c["add_g"])
    return ([t for t in s if key(t) not in removed], [t for t in g if key(t) not in removed])


def read_hand_edits(c, retired, ensure_theme):
    """Turn differences between the visible tag cells and what this tool last wrote
    into remembered manual adds / removals (so they survive re-tagging)."""
    for t in c.pop("add_any"):               # legacy entries: side follows the theme type
        th = ensure_theme(t)
        (c["add_s"] if th["type"] == "Strength" else c["add_g"]).append(th["name"])
    c["add_s"] = dedupe([t for t in c["add_s"] if key(t) not in retired])
    c["add_g"] = dedupe([t for t in c["add_g"] if key(t) not in retired])
    if c["shown_s"] is None:
        return
    exp_s, exp_g = final_tags(c, retired)
    shown_s = [t for t in c["shown_s"] if key(t) not in retired]
    shown_g = [t for t in c["shown_g"] if key(t) not in retired]
    new_s = [t for t in shown_s if key(t) not in _keys(exp_s)]
    new_g = [t for t in shown_g if key(t) not in _keys(exp_g)]
    drop_s = [t for t in exp_s if key(t) not in _keys(shown_s)]
    drop_g = [t for t in exp_g if key(t) not in _keys(shown_g)]
    added = []
    for t, side, ttype in [(t, "add_s", "Strength") for t in new_s] + [(t, "add_g", "Gap") for t in new_g]:
        name = ensure_theme(t, ttype)["name"]
        c[side] = dedupe(c[side] + [name])
        c["remove"] = [x for x in c["remove"] if key(x) != key(name)]
        added.append(name)
    for t, side in [(t, "add_s") for t in drop_s] + [(t, "add_g") for t in drop_g]:
        c[side] = [x for x in c[side] if key(x) != key(t)]
        moved = key(t) in _keys(added)
        if not moved and key(t) in _keys(c["ai_s"] + c["ai_g"]):
            c["remove"] = dedupe(c["remove"] + [t])


def process(payload_text, force_all_override=False, ai_caller=call_claude):
    """Returns (message, case_results, theme_rows). Pure apart from ai_caller."""
    force_all, canonical_problems, themes, cases = parse_payload(payload_text)
    force_all = force_all or force_all_override
    messages = []

    # First run ever: no themes in the table yet -> start from the best-practice library.
    if not themes:
        themes = [{"name": n, "type": t, "category": c, "definition": d,
                   "status": "Active", "rename_to": ""} for n, t, c, d in STARTER_THEMES]
        messages.append("Loaded the MBB / M7 starter theme library.")

    # 1. Manual renames / merges from the Theme Tracker "Rename To" column.
    rename = {}
    by_key = {}
    for th in themes:
        if th["rename_to"] and key(th["rename_to"]) != key(th["name"]):
            rename[key(th["name"])] = th["rename_to"]
    for th in themes:
        new = rename.get(key(th["name"]))
        if new:
            target = next((x for x in themes if key(x["name"]) == key(new)), None)
            if target and target is not th:
                th["_drop"] = True          # merge into an existing theme
                messages.append(f"Merged '{th['name']}' into '{target['name']}'.")
            else:
                messages.append(f"Renamed '{th['name']}' to '{new}'.")
                th["name"] = new
        th["rename_to"] = ""
    themes = [t for t in themes if not t.get("_drop")]
    for th in themes:
        by_key.setdefault(key(th["name"]), th)

    def canon(tag):
        new = rename.get(key(tag))
        tag = new or tag
        th = by_key.get(key(tag))
        return th["name"] if th else tag

    def canon_case_tags():
        for c in cases:
            for f in ("add_s", "add_g", "add_any", "remove", "ai_s", "ai_g", "shown_s", "shown_g"):
                if c.get(f) is not None:
                    c[f] = dedupe([canon(t) for t in c[f]])

    canon_case_tags()
    retired = {k for k, th in by_key.items() if th["status"] == "Retired"}

    def ensure_theme(name, ttype="Gap", category="Other", definition=""):
        name = clean_name(name)
        if not name:
            return None
        th = by_key.get(key(name))
        if th is None:
            th = {"name": name, "type": ttype if ttype in TYPES else "Gap",
                  "category": category if category in CATEGORIES else "Other",
                  "definition": one_line(definition), "status": "Active", "rename_to": ""}
            themes.append(th)
            by_key[key(name)] = th
        return th

    # 1b. Read the user's hand edits of the visible tag cells.
    for c in cases:
        read_hand_edits(c, retired, ensure_theme)

    # 2. Work out what Claude needs to do.
    to_tag = [c for c in cases if (c["well"] or c["improve"]) and
              (force_all or c["sig"] != notes_sig(c["well"], c["improve"])
               or not (c["ai_s"] or c["ai_g"]))]
    needs_def = dedupe([th["name"] for th in themes if not th["definition"] and th["status"] != "Retired"])

    ai_tags = {}
    new_theme_names = []
    if to_tag or needs_def:
        batches = [to_tag[i:i + CASES_PER_CALL] for i in range(0, len(to_tag), CASES_PER_CALL)] or [[]]
        for bi, batch in enumerate(batches):
            theme_lines = "\n".join(
                f"- {th['name']} | {th['type']} | {th['category']} | {th['status']} | {th['definition']}"
                for th in themes if th["status"] != "Retired")
            case_lines = "\n".join(
                f'[id {c["row"]}]\nWENT WELL: {c["well"] or "(none)"}\nTO IMPROVE: {c["improve"] or "(none)"}\n'
                for c in batch) or "(no cases need tagging this time)"
            prompt = PROMPT_TEMPLATE.format(
                categories=", ".join(CATEGORIES),
                retired=", ".join(th["name"] for th in themes if th["status"] == "Retired") or "(none)",
                themes=theme_lines,
                needs_def=", ".join(needs_def if bi == 0 else []) or "(none)",
                cases=case_lines)
            resp = ai_caller(prompt)

            for nt in resp.get("new_themes", []) or []:
                name = clean_name(nt.get("name"))
                if not name or key(name) in retired:
                    continue
                if key(name) not in by_key:
                    new_theme_names.append(name)
                ensure_theme(name, nt.get("type"), nt.get("category"), nt.get("definition"))
            for d in resp.get("definitions", []) or []:
                th = ensure_theme(d.get("name"), d.get("type"), d.get("category"), d.get("definition"))
                if th and not th["definition"]:
                    th["definition"] = one_line(d.get("definition"))
                    if d.get("type") in TYPES:
                        th["type"] = d["type"]
                    if d.get("category") in CATEGORIES:
                        th["category"] = d["category"]
            for mg in resp.get("merges", []) or []:
                a, b = by_key.get(key(mg.get("from"))), by_key.get(key(mg.get("into")))
                if a and b and a is not b and a["status"] == "Active" and b["status"] != "Retired":
                    a["_drop"] = True
                    rename[key(a["name"])] = b["name"]
                    by_key[key(a["name"])] = b
                    messages.append(f"Claude merged '{a['name']}' into '{b['name']}'.")
            for rc in resp.get("cases", []) or []:
                ai_tags[str(rc.get("id", "")).strip()] = (rc.get("strengths") or [], rc.get("gaps") or [])

        themes = [t for t in themes if not t.get("_drop")]
        canon_case_tags()

    # 3. Build final tags per case. Manual edits always win.
    now = dt.datetime.now().strftime("%Y-%m-%d %H:%M")
    results = []
    unknown_problems = []
    tagged = 0
    for c in cases:
        last_tagged = ""
        if c in to_tag and c["row"] in ai_tags:
            s, g = ai_tags[c["row"]]
            ai_s, ai_g = [], []
            for name in s:
                th = ensure_theme(name, "Strength")
                if th and key(th["name"]) not in retired:
                    (ai_s if th["type"] == "Strength" else ai_g).append(th["name"])
            for name in g:
                th = ensure_theme(name, "Gap")
                if th and key(th["name"]) not in retired:
                    (ai_g if th["type"] == "Gap" else ai_s).append(th["name"])
            c["ai_s"], c["ai_g"] = dedupe(ai_s), dedupe(ai_g)
            c["sig"] = notes_sig(c["well"], c["improve"])
            last_tagged = now
            tagged += 1
        elif not (c["well"] or c["improve"]):
            c["ai_s"], c["ai_g"], c["sig"] = [], [], ""

        strengths, gaps = final_tags(c, retired)

        problems, unk = normalise_problems_safe(c["problems"], canonical_problems)
        unknown_problems += unk
        results.append([c["row"], join_tags(strengths), join_tags(gaps),
                        join_tags(c["ai_s"]), join_tags(c["ai_g"]),
                        format_manual_add(c["add_s"], c["add_g"]), join_tags(c["remove"]),
                        c["sig"], last_tagged, problems])

    # 4. Theme table rows: Gaps first, then Strengths, grouped by category; Retired last.
    order = {c: i for i, c in enumerate(CATEGORIES)}
    themes.sort(key=lambda t: (t["status"] == "Retired", t["type"] != "Gap",
                               order.get(t["category"], 99)))
    formulas = theme_formulas()
    theme_rows = [[t["name"], t["type"], t["category"], t["definition"], t["status"], ""] + formulas
                  for t in themes]

    summary = f"Tagged {tagged} case(s)." if tagged else "No new or changed notes to tag."
    if new_theme_names:
        summary += f" New theme(s): {', '.join(dedupe(new_theme_names))}."
    if messages:
        summary += " " + " ".join(messages)
    if unknown_problems:
        summary += (" Problem types not on your Lists tab (won't show in the matrix): "
                    + ", ".join(dedupe(unknown_problems)) + ".")
    return summary, results, theme_rows


def format_output(summary, results, theme_rows):
    lines = ["\t".join(["STATUS", "OK", one_line(summary)])]
    lines += ["\t".join(["CASE"] + [one_line(x) for x in r]) for r in results]
    # VBA's Formula2 wants plain function names (the _xlfn. prefix is file-format only)
    lines += ["\t".join(["THEME"] + [one_line(x).replace("_xlfn.", "") for x in r]) for r in theme_rows]
    return "\n".join(lines) + "\n"


# ── Entry point ───────────────────────────────────────────────────────────────

def run():
    ap = argparse.ArgumentParser(description=__doc__.split("\n")[1])
    ap.add_argument("--input", required=True, help="payload file written by the Excel bridge")
    ap.add_argument("--force-all", action="store_true", help="re-tag every case")
    args = ap.parse_args()
    try:
        with open(args.input, encoding="utf-8") as f:
            payload = f.read()
        log(f"start: payload {len(payload)} chars")
        summary, results, theme_rows = process(payload, args.force_all)
        sys.stdout.write(format_output(summary, results, theme_rows))
        log(f"done: {summary}")
    except Exception as e:  # always answer Excel with a readable message
        log(f"ERROR: {e!r}")
        sys.stdout.write("\t".join(["STATUS", "ERROR", one_line(e)]) + "\n")


if __name__ == "__main__":
    run()
