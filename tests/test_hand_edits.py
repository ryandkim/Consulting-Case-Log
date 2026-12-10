"""Tests for editing tags directly in the Strength / Improvement Tags cells.
Run: python3 tests/test_hand_edits.py   (no Claude call: the AI is faked)"""

import os
import sys

sys.path.insert(0, os.path.join(os.path.dirname(os.path.dirname(os.path.abspath(__file__))), "tools"))
import case_log_ai as ai  # noqa: E402

RS, US = ai.RS, ai.US
WELL, IMPROVE = "Good structure.", "Rambled at the end."
SIG = ai.notes_sig(WELL, IMPROVE)


def theme(name, ttype, status="Active", rename=""):
    return US.join(["T", name, ttype, "Communication", "def", status, rename])


THEMES = [theme("Tailored structure", "Strength"), theme("Rambling", "Gap"),
          theme("Weak synthesis", "Gap"), theme("Fast mental math", "Strength")]


def case(row=1, add="", remove="", ai_s="Tailored structure", ai_g="Rambling", sig=SIG,
         shown_s=None, shown_g=None, well=WELL, improve=IMPROVE):
    f = ["C", str(row), "2026-12-01", "Retail", "Pricing", well, improve, add, remove, ai_s, ai_g, sig]
    if shown_s is not None:
        f += [shown_s, shown_g]
    return US.join(f)


def run(cases, themes=THEMES, ai_resp=None):
    calls = []

    def fake(prompt):
        calls.append(prompt)
        return ai_resp or {"cases": [{"id": "1", "strengths": ["Tailored structure"], "gaps": ["Rambling"]}]}

    payload = RS.join([US.join(["OPT", "0"])] + themes + cases)
    _, results, theme_rows = ai.process(payload, ai_caller=fake)
    r = results[0]
    return {"s": r[1], "g": r[2], "add": r[5], "remove": r[6], "calls": len(calls),
            "themes": {t[0]: t[1] for t in theme_rows}}


def check(label, got, want):
    ok = got == want
    print(("PASS " if ok else "FAIL ") + label + ("" if ok else f"\n     got:  {got!r}\n     want: {want!r}"))
    return ok


results = []

# 1. Nothing edited: tags stay, nothing remembered, no Claude call
o = run([case(shown_s="Tailored structure", shown_g="Rambling")])
results += [check("unedited: strengths kept", o["s"], "Tailored structure"),
            check("unedited: nothing remembered", (o["add"], o["remove"]), ("", "")),
            check("unedited: no Claude call", o["calls"], 0)]

# 2. User deletes an AI tag -> remembered as a removal
o = run([case(shown_s="Tailored structure", shown_g="")])
results += [check("delete AI tag: gone", o["g"], ""),
            check("delete AI tag: remembered", o["remove"], "Rambling")]

# 3. ...and it stays gone after the notes change and Claude re-tags
o = run([case(remove="Rambling", sig="old", shown_s="Tailored structure", shown_g="")])
results += [check("removal survives re-tag", o["g"], ""),
            check("re-tag happened", o["calls"], 1)]

# 4. User types an existing theme (any capitalisation) -> kept, cleaned to the real name
o = run([case(shown_s="Tailored structure; fast mental MATH", shown_g="Rambling")])
results += [check("add existing theme: shown", o["s"], "Tailored structure; Fast mental math"),
            check("add existing theme: remembered", o["add"], "S:Fast mental math")]

# 5. ...and it survives a re-tag that doesn't suggest it
o = run([case(add="S:Fast mental math", sig="old",
              shown_s="Tailored structure; Fast mental math", shown_g="Rambling")])
results += [check("manual add survives re-tag", o["s"], "Tailored structure; Fast mental math")]

# 6. User types a brand-new theme -> becomes a theme of that column's type
o = run([case(shown_s="Tailored structure", shown_g="Rambling; Too slow on charts")],
        ai_resp={"definitions": [{"name": "Too slow on charts", "type": "Gap",
                                  "category": "Analysis", "definition": "Slow."}]})
results += [check("new theme: on the case", o["g"], "Rambling; Too slow on charts"),
            check("new theme: added to Themes as Gap", o["themes"].get("Too slow on charts"), "Gap")]

# 7. User un-does an earlier removal by typing the tag back in
o = run([case(remove="Rambling", shown_s="Tailored structure", shown_g="Rambling")])
results += [check("re-added tag: shown", o["g"], "Rambling"),
            check("re-added tag: removal forgotten", o["remove"], "")]

# 8. User moves a tag to the other column -> stays where they put it, even after re-tag
o = run([case(sig="old", shown_s="Tailored structure; Rambling", shown_g="")])
results += [check("moved tag: in strengths", o["s"], "Tailored structure; Rambling"),
            check("moved tag: not in gaps", o["g"], "")]

# 9. Renaming a theme on the Theme Tracker is not mistaken for a hand edit
o = run([case(shown_s="Tailored structure", shown_g="Rambling")],
        themes=[theme("Tailored structure", "Strength"), theme("Rambling", "Gap", rename="Long-winded")])
results += [check("rename: applied", o["g"], "Long-winded"),
            check("rename: not a hand edit", (o["add"], o["remove"]), ("", ""))]

# 10. Retiring a theme is not mistaken for a hand edit
o = run([case(shown_s="Tailored structure", shown_g="Rambling")],
        themes=[theme("Tailored structure", "Strength"), theme("Rambling", "Gap", status="Retired")])
results += [check("retire: stripped", o["g"], ""),
            check("retire: not a hand edit", o["remove"], "")]

# 11. Older workbook data: unprefixed 'Add Tags (manual)' entry, no visible-cell fields
o = run([case(add="Weak synthesis")])
results += [check("legacy add: side from theme type", o["g"], "Rambling; Weak synthesis"),
            check("legacy add: converted", o["add"], "G:Weak synthesis")]

# 12. Brand-new row: user types tags before any Update -> kept alongside Claude's
o = run([case(ai_s="", ai_g="", sig="", shown_s="", shown_g="Weak synthesis")])
results += [check("new row: Claude tags + user tag", o["g"], "Rambling; Weak synthesis")]

print(f"\n{sum(results)}/{len(results)} passed")
sys.exit(0 if all(results) else 1)
