"""ppt_com.py - drive PowerPoint through COM for the ppt-review skill.

Windows + PowerPoint + pywin32 only. Works on the deck open in PowerPoint (opens it
if needed). NEVER saves: the user reviews on screen, then saves or discards, and uses
PowerPoint's own Undo to roll back.

Commands (python ppt_com.py <command> <deck.pptx> [options]):
  inspect   dump slides/shapes/master as JSON (facts for judgment checks)
  check     mechanical findings as JSON (no changes made)
  fix       apply the direct edits; prints a JSON list of "Done" items
  annotate  add [review] stickies from a findings JSON (--findings file)
  clean     delete every [review] sticky
  render    export slides to PNG (--out dir --tag before|after)
  compare   pixel-diff two render sets (--out dir --tag before --tag2 after)
"""
import argparse
import json
import os
import re
import sys

try:
    import win32com.client as win32
    from pywintypes import com_error
except ImportError:  # pragma: no cover
    sys.exit("pywin32 is required: run this script with a Python 3 that has it installed (pip install pywin32)")

try:
    sys.stdout.reconfigure(encoding="utf-8")
except Exception:
    pass

MSO_TRUE, MSO_FALSE = -1, 0
T_GROUP, T_PLACEHOLDER, T_TEXTBOX, T_PICTURE, T_GRAPHIC = 6, 14, 17, 13, 28
PH_TITLE, PH_BODY, PH_CTITLE, PH_DATE, PH_NUM, PH_FOOTER = 1, 2, 3, 16, 13, 15
STATUS_WORDS = {"preliminary", "illustrative", "draft", "backup", "deep dive", "for discussion"}
SEV = {
    "H1": "Must", "H2": "Must", "H3": "Should", "H4": "Should",
    "L1": "Must", "L2": "Must", "L3": "Should", "L4": "Should", "L5": "Should", "L6": "Should",
    "A1": "Must", "A2": "Should", "A3": "Should", "A4": "Must", "A5": "Should", "A6": "Should",
    "A7": "Should", "A8": "Should", "T1": "Should", "T2": "Must",
    "E1": "Polish", "E2": "Must", "E3": "Should", "E4": "Polish", "E5": "Should", "E6": "Polish",
    "C1": "Should", "C2": "Should", "C3": "Should", "I1": "Should", "I2": "Polish", "I3": "Polish",
    "W1": "Should", "B1": "Should", "D1": "Should", "D2": "Polish", "S1": "Should", "S2": "Should",
}
EDIT_RULES = ["L1", "L2", "L3", "L4", "L5", "L6", "A4", "A5", "T1", "E1", "I2", "S1"]
THEME_NAMES = ["dk1", "lt1", "dk2", "lt2", "accent1", "accent2", "accent3", "accent4",
               "accent5", "accent6", "hlink", "folHlink"]
ALLOWED_SYMBOL_FONTS = {"wingdings", "symbol", "segoe ui symbol", "segoe ui emoji"}


# ----------------------------------------------------------------- connection
def get_app():
    try:
        return win32.GetActiveObject("PowerPoint.Application")
    except com_error:
        return win32.Dispatch("PowerPoint.Application")


def open_pres(path):
    app = get_app()
    full = os.path.normcase(os.path.abspath(path))
    for i in range(1, app.Presentations.Count + 1):
        pr = app.Presentations(i)
        if os.path.normcase(pr.FullName) == full:
            return app, pr
    app.Visible = MSO_TRUE
    return app, app.Presentations.Open(os.path.abspath(path), MSO_FALSE, MSO_FALSE, MSO_TRUE)


def items(coll):
    for i in range(1, coll.Count + 1):
        yield coll.Item(i)


def walk(shapes):
    """Yield every shape, descending into groups."""
    for s in items(shapes):
        yield s
        if s.Type == T_GROUP:
            yield from walk(s.GroupItems)


def is_sticky(s):
    return s.Name.startswith("[review]")


def has_text(s):
    try:
        return bool(s.HasTextFrame and s.TextFrame.HasText)
    except com_error:
        return False


def text_of(s):
    try:
        return s.TextFrame.TextRange.Text if has_text(s) else ""
    except com_error:
        return ""


def runs_of(tr):
    n = tr.Runs().Count
    for i in range(1, n + 1):
        yield tr.Runs(i)


def table_cells(s):
    t = s.Table
    for r in range(1, t.Rows.Count + 1):
        for c in range(1, t.Columns.Count + 1):
            yield r, c, t.Cell(r, c)


def rgb_tuple(v):
    return (v & 255, (v >> 8) & 255, (v >> 16) & 255)


def hexof(v):
    r, g, b = rgb_tuple(v)
    return "#%02X%02X%02X" % (r, g, b)


def is_neutral(v):
    r, g, b = rgb_tuple(v)
    return max(r, g, b) - min(r, g, b) <= 24


# ----------------------------------------------------------------- deck facts
class Deck:
    def __init__(self, pres, tol=6.0):
        self.p = pres
        self.tol = tol
        self.W = pres.PageSetup.SlideWidth
        self.H = pres.PageSetup.SlideHeight
        self.n = pres.Slides.Count
        m = pres.Designs(1).SlideMaster
        self.master = m
        fs = m.Theme.ThemeFontScheme
        self.major = fs.MajorFont(1).Name
        self.minor = fs.MinorFont(1).Name
        self.theme_rgb = [m.Theme.ThemeColorScheme.Colors(i).RGB for i in range(1, 13)]
        self.margin_l, self.title_top, self.title_bottom, self.body_top = 36.0, 24.0, 90.0, 100.0
        self.margin_r = 36.0
        for s in items(m.Shapes):
            if s.Type == T_PLACEHOLDER:
                pt = s.PlaceholderFormat.Type
                if pt in (PH_TITLE, PH_CTITLE):
                    self.margin_l = s.Left
                    self.margin_r = self.W - (s.Left + s.Width)
                    self.title_top = s.Top
                    self.title_bottom = s.Top + s.Height
                elif pt == PH_BODY:
                    self.body_top = s.Top

    def slide_type(self, idx, slide):
        if idx == 1:
            return "title"
        if re.search(r"section|divider|agenda|contents", slide.CustomLayout.Name, re.I):
            return "divider"
        return "content"

    def title_shape(self, slide):
        for s in items(slide.Shapes):
            if s.Type == T_PLACEHOLDER and s.PlaceholderFormat.Type in (PH_TITLE, PH_CTITLE):
                return s
        return None

    def panel_left(self, slide):
        """Left edge of a tall filled panel on the right (split background), else None."""
        for s in items(slide.Shapes):
            if is_sticky(s) or s.Type == T_PLACEHOLDER:
                continue
            try:
                if (s.Fill.Visible and s.Height >= 0.8 * self.H and s.Width >= 0.15 * self.W
                        and s.Left >= 0.4 * self.W):
                    return s.Left
            except com_error:
                continue
        return None

    def is_footnote(self, s):
        t = text_of(s).strip()
        if not t or s.Top < 0.8 * self.H:
            return False
        return bool(re.match(r"^(sources?|notes?)\b|^\d+[.)]\s|^[\u00b9\u00b2\u00b3\u2074-\u2079]", t, re.I))

    def is_status_tag(self, s):
        return has_text(s) and s.Type == T_TEXTBOX and text_of(s).strip().lower().rstrip(".") in STATUS_WORDS

    def icons(self, slide):
        out = []
        for s in items(slide.Shapes):
            if s.Type in (T_PICTURE, T_GRAPHIC) and 8 <= s.Width <= 64 and 8 <= s.Height <= 64:
                out.append(s)
        return out


def finding(slide, rule, text, suggestion=None, part="review", sev=None):
    return {"slide": slide, "part": part, "rule": rule, "severity": sev or SEV.get(rule, "Should"),
            "text": text, "suggestion": suggestion}


# ----------------------------------------------------------------- spelling / acronyms
ACRONYM_OK = set("""AI API B2B B2C BCG CAGR CAPEX CEO CFO CHRO CIO CMO COGS COO CPU CRM CSR CTO CX DIY EBIT EBITDA
EMEA ERP ESG ETA EU EUR FAQ FTE FY GBP GDP GDPR GPU GTM HQ HR ID INR IP IRR IT KPI LLM MBB MECE ML MOM MVP NA NDA
NPV OEM OK OKR OPEX OT PC PDF PE PM PMO PPT QA QOQ RACI RFI RFP ROI SAM SLA SOM SOW SQL TAM TV UI UK UN URL US USA
USD UX VAT VC YOY YTD APAC LATAM AM""".split())
WORD_RE = re.compile(r"[A-Za-z][A-Za-z'’]*[A-Za-z]")
REPEAT_OK = {"that", "had"}


def load_ignore():
    p = os.path.join(os.path.dirname(os.path.abspath(__file__)), "spell_ignore.txt")
    out = set()
    if os.path.exists(p):
        for line in open(p, encoding="utf-8"):
            line = line.strip()
            if line and not line.startswith("#"):
                out.add(line.lower())
    return out


def text_ranges(deck):
    """Yield (slide_index, TextRange) for every text in the deck, table cells included."""
    for idx in range(1, deck.n + 1):
        for s in walk(deck.p.Slides(idx).Shapes):
            if is_sticky(s):
                continue
            if getattr(s, "HasTable", False) and s.HasTable:
                for _, _, cell in table_cells(s):
                    tr = cell.Shape.TextFrame.TextRange
                    if tr.Text.strip():
                        yield idx, tr
            elif has_text(s):
                yield idx, s.TextFrame.TextRange


def within_one(a, b):
    """True if a and b differ by exactly one insert, delete, substitute or adjacent swap."""
    if a == b:
        return False
    la, lb = len(a), len(b)
    if abs(la - lb) > 1:
        return False
    if la == lb:
        d = [i for i in range(la) if a[i] != b[i]]
        return len(d) == 1 or (len(d) == 2 and d[1] == d[0] + 1 and a[d[0]] == b[d[1]] and a[d[1]] == b[d[0]])
    s, l = (a, b) if la < lb else (b, a)
    i = 0
    while i < len(s) and s[i] == l[i]:
        i += 1
    return s[i:] == l[i + 1:]


class Speller:
    """Word's proofing engine on a private, hidden Word instance (never the user's)."""

    def __enter__(self):
        self.wd = win32.DispatchEx("Word.Application")
        self.wd.Visible = False
        self.wd.DisplayAlerts = 0
        self.doc = self.wd.Documents.Add()
        return self

    def __exit__(self, *a):
        try:
            self.doc.Close(False)
        finally:
            self.wd.Quit()

    def errors(self, words):
        """word -> suggestions, for every misspelled word in the list."""
        if not words:
            return {}
        self.doc.Content.Text = "\r".join(words)
        self.doc.Content.LanguageID = 1033
        self.doc.Content.NoProofing = False
        out = {}
        for e in self.doc.SpellingErrors:
            out[e.Text] = [x.Name for x in e.GetSpellingSuggestions()]
        return out


def spell_scan(deck, ignore):
    """Spelling and acronym facts. 'obvious' = all-lowercase word whose top Word suggestion
    is one edit away (insert, delete, substitute or swap). Capitalised words (names) and
    anything less certain are 'dubious' and only get a sticky."""
    uses = {}          # word -> {slide: count}
    acr = {}           # acronym -> set(slides)
    defined = set()
    repeats = {}       # slide -> set(phrases)
    for idx, tr in text_ranges(deck):
        t = tr.Text
        defined.update(re.findall(r"\(([A-Z]{2,6})s?\)", t))
        defined.update(m for m in re.findall(r"\b([A-Z]{2,6})s?\s*\([A-Za-z][^)]{3,}\)", t))
        letters = [c for c in t if c.isalpha()]
        shouting = len(letters) > 12 and sum(c.isupper() for c in letters) / len(letters) > 0.8
        t2 = re.sub(r"https?://\S+|\S+@\S+", " ", t)
        if not shouting:
            for a in re.findall(r"\b[A-Z]{2,6}\b", t2):
                acr.setdefault(a, set()).add(idx)
        for m in re.finditer(r"\b([A-Za-z]{3,})\s+\1\b", t2, re.I):
            if m.group(1).lower() not in REPEAT_OK:
                repeats.setdefault(idx, set()).add(m.group(0))
        for w in WORD_RE.findall(t2):
            w = w.strip("'’")
            if len(w) < 3 or w.lower() in ignore or w.isupper() or any(c.isupper() for c in w[1:]):
                continue
            uses.setdefault(w, {})
            uses[w][idx] = uses[w].get(idx, 0) + 1
    res = {"lang_mismatch": False, "obvious": {}, "dubious": {}, "uses": uses, "repeats": repeats,
           "acronyms": {a: sorted(s) for a, s in acr.items()
                        if a not in ACRONYM_OK and a not in defined and a.lower() not in ignore}}
    with Speller() as sp:
        errs = sp.errors(sorted(uses))
    if uses and len(errs) / len(uses) > 0.30:
        res["lang_mismatch"] = True
    for w, sug in errs.items():
        if w.islower() and sug and " " not in sug[0] and within_one(w, sug[0].lower()):
            res["obvious"][w] = sug[0]
        else:
            res["dubious"][w] = sug[:3]
    return res


def spell_findings(deck, scan, fixed=False):
    F = []
    if scan["lang_mismatch"]:
        F.append(finding(0, "S1", "Over 30% of words look misspelled: probably a language mismatch, spell check skipped.",
                         "Check the deck language."))
        obvious, dubious = {}, {}
    else:
        obvious, dubious = scan["obvious"], scan["dubious"]
    by_slide = {}
    for w, fx in obvious.items():
        for s, n in scan["uses"][w].items():
            by_slide.setdefault(s, {"ob": [], "du": []})["ob"].append("%s -> %s" % (w, fx))
    for w, sug in dubious.items():
        for s, n in scan["uses"][w].items():
            by_slide.setdefault(s, {"ob": [], "du": []})["du"].append(
                "%s%s" % (w, (" (closest: %s)" % ", ".join(sug)) if sug else ""))
    for s, d in sorted(by_slide.items()):
        if d["ob"]:
            F.append(finding(s, "S1", "Misspelled: %s." % ", ".join(w.split(" -> ")[0] for w in d["ob"][:6]),
                             "Replace: " + "; ".join(d["ob"][:6]) + "."))
        if d["du"]:
            F.append(finding(s, "S1", "Unknown or dubious words: %s." % "; ".join(d["du"][:5]),
                             "Confirm the spelling or name. If it is a real term, add it to scripts/spell_ignore.txt."))
    first = {}
    for a, sl in scan["acronyms"].items():
        first.setdefault(sl[0], []).append(a)
    for s, lst in sorted(first.items()):
        F.append(finding(s, "S2", "Unusual acronym(s) never defined in the deck: %s." % ", ".join(sorted(lst)[:8]),
                         "Spell out on first use or add to a glossary."))
    for s, ph in sorted(scan["repeats"].items()):
        F.append(finding(s, "S2", "Repeated word: %s." % "; ".join(sorted(ph)[:4]), "Remove the duplicate."))
    return F


# ----------------------------------------------------------------- inspect
def cmd_inspect(deck, args):
    out = {"slide_size": [deck.W, deck.H], "slides_n": deck.n,
           "theme": {"major": deck.major, "minor": deck.minor,
                     "colors": {THEME_NAMES[i]: hexof(c) for i, c in enumerate(deck.theme_rgb)}},
           "grid": {"margin_left": deck.margin_l, "margin_right": deck.margin_r,
                    "title_top": deck.title_top, "title_bottom": deck.title_bottom, "body_top": deck.body_top},
           "designs": deck.p.Designs.Count, "slides": []}
    for idx in range(1, deck.n + 1):
        sl = deck.p.Slides(idx)
        info = {"index": idx, "type": deck.slide_type(idx, sl), "layout": sl.CustomLayout.Name,
                "hidden": bool(sl.SlideShowTransition.Hidden), "shapes": []}
        for s in walk(sl.Shapes):
            if is_sticky(s):
                continue
            d = {"name": s.Name, "type": s.Type, "l": round(s.Left, 1), "t": round(s.Top, 1),
                 "w": round(s.Width, 1), "h": round(s.Height, 1)}
            if s.Type == T_PLACEHOLDER:
                d["placeholder"] = s.PlaceholderFormat.Type
            if has_text(s):
                tr = s.TextFrame.TextRange
                d["text"] = tr.Text[:400]
                bold = tot = 0
                sizes = set()
                fonts = set()
                for r in runs_of(tr):
                    k = len(r.Text)
                    tot += k
                    bold += k if r.Font.Bold == MSO_TRUE else 0
                    sizes.add(r.Font.Size)
                    fonts.add(r.Font.Name)
                d["bold_ratio"] = round(bold / tot, 2) if tot else 0
                d["sizes"] = sorted(sizes)
                d["fonts"] = sorted(fonts)
            if getattr(s, "HasTable", False) and s.HasTable:
                d["table"] = [s.Table.Rows.Count, s.Table.Columns.Count]
            if getattr(s, "HasChart", False) and s.HasChart:
                d["chart"] = True
            info["shapes"].append(d)
        out["slides"].append(info)
    return out


# ----------------------------------------------------------------- check
def cell_merged(t, r, c, cell):
    """A merged cell's shape is larger than its own column/row."""
    try:
        return bool(cell.Merged)
    except (AttributeError, com_error):
        sh = cell.Shape
        return abs(sh.Width - t.Columns(c).Width) > 1 or abs(sh.Height - t.Rows(r).Height) > 1


def table_blocker(s):
    """Reason a table can't be auto-converted, or None."""
    t = s.Table
    if t.Columns.Count > 8 or t.Rows.Count > 15:
        return "larger than 8 columns x 15 rows"
    for r, c, cell in table_cells(s):
        if cell_merged(t, r, c, cell):
            return "has merged cells"
        tr = cell.Shape.TextFrame.TextRange
        if tr.Runs().Count > 1:
            sig = {(x.Font.Name, x.Font.Size, x.Font.Bold, x.Font.Italic) for x in runs_of(tr)}
            if len(sig) > 1:
                return "mixed formatting inside a cell"
    return None


def cmd_check(deck, args, edits_applied=()):
    F = []
    types = {i: deck.slide_type(i, deck.p.Slides(i)) for i in range(1, deck.n + 1)}
    if deck.p.Designs.Count > 1 and "L1" not in edits_applied:
        F.append(finding(0, "L1", "Deck uses %d masters." % deck.p.Designs.Count,
                         "Move all slides onto one master."))
    trans, anim = [], []
    for idx in range(1, deck.n + 1):
        sl = deck.p.Slides(idx)
        ty = types[idx]
        shapes = [s for s in walk(sl.Shapes) if not is_sticky(s)]
        top = [s for s in items(sl.Shapes) if not is_sticky(s)]
        # --- hygiene
        for s in shapes:
            t = text_of(s)
            if re.search(r"\b(TBD|TBC|XX+|lorem ipsum|click to add)\b|\[(insert|xx)[^\]]*\]", t, re.I):
                F.append(finding(idx, "H1", "Placeholder text in '%s'." % s.Name, "Replace with final content."))
            if s.Type == T_PLACEHOLDER and not has_text(s) and s.HasTextFrame:
                if s.PlaceholderFormat.Type not in (PH_NUM, PH_FOOTER, PH_DATE):
                    F.append(finding(idx, "H1", "Empty placeholder '%s'." % s.Name, "Fill or delete it."))
        for s in top:
            if s.Width >= deck.W * 0.98 and s.Height >= deck.H * 0.98:
                continue
            if (s.Left < -1 or s.Top < -1 or s.Left + s.Width > deck.W + 1 or s.Top + s.Height > deck.H + 1):
                F.append(finding(idx, "H2", "'%s' sits off the slide." % s.Name, "Move it inside the slide."))
            elif has_text(s) and (s.Left < deck.margin_l - deck.tol or
                                  s.Left + s.Width > deck.W - deck.margin_r + deck.tol):
                F.append(finding(idx, "H2", "'%s' extends outside the margins." % s.Name,
                                 "Pull it back to the margin."))
            try:
                if has_text(s) and s.TextFrame.AutoSize == 0 and s.TextFrame.WordWrap:
                    if s.TextFrame.TextRange.BoundHeight > s.Height + 2:
                        F.append(finding(idx, "H2", "Text overflows '%s'." % s.Name,
                                         "Cut text or split the slide. Do not shrink the font."))
            except com_error:
                pass
        tbs = [s for s in top if has_text(s)]
        for i in range(len(tbs)):
            for j in range(i + 1, len(tbs)):
                a, b = tbs[i], tbs[j]
                w = min(a.Left + a.Width, b.Left + b.Width) - max(a.Left, b.Left)
                h = min(a.Top + a.Height, b.Top + b.Height) - max(a.Top, b.Top)
                if w > 0 and h > 0 and w * h > 0.25 * min(a.Width * a.Height, b.Width * b.Height):
                    F.append(finding(idx, "H2", "'%s' and '%s' overlap." % (a.Name, b.Name), "Separate them."))
        if sl.SlideShowTransition.Hidden == MSO_TRUE:
            F.append(finding(idx, "H3", "Slide is hidden.", "Unhide it or remove it."))
        try:
            if sl.Comments.Count:
                F.append(finding(idx, "H3", "%d leftover comment(s)." % sl.Comments.Count, "Resolve and delete."))
        except com_error:
            pass
        try:
            nt = sl.NotesPage.Shapes.Placeholders(2).TextFrame.TextRange.Text.strip()
            if nt:
                F.append(finding(idx, "H3", "Speaker notes present.", "Confirm they should ship."))
        except com_error:
            pass
        if sl.SlideShowTransition.EntryEffect != 0:
            trans.append(idx)
        try:
            if sl.TimeLine.MainSequence.Count:
                anim.append(idx)
        except com_error:
            pass
        if ty == "divider" and deck.n < 15:
            F.append(finding(idx, "D2", "Divider slide in a deck of %d slides." % deck.n,
                             "Consider removing it and rely on titles or the tracker."))
        if ty != "content":
            continue
        # --- layout
        for s in shapes:
            if getattr(s, "HasTable", False) and s.HasTable:
                why = table_blocker(s)
                if "T1" not in edits_applied:
                    F.append(finding(idx, "T1", "Table object '%s'%s." % (s.Name, (" (not auto-convertible: %s)" % why) if why else ""),
                                     "Rebuild as text boxes with hairline row dividers, bold row and column headers."))
        for s in top:
            if s.Type == T_TEXTBOX and s.Line.Visible == MSO_TRUE and "L5" not in edits_applied:
                F.append(finding(idx, "L5", "Text box '%s' has a border." % s.Name, "Remove the border."))
        if "L4" not in edits_applied:
            bad = set()
            for s in shapes:
                if has_text(s):
                    for r in runs_of(s.TextFrame.TextRange):
                        n = r.Font.Name
                        if n not in (deck.major, deck.minor) and n.lower() not in ALLOWED_SYMBOL_FONTS:
                            bad.add(n)
            if bad:
                F.append(finding(idx, "L4", "Fonts outside the master (%s)." % ", ".join(sorted(bad)),
                                 "Use %s / %s." % (deck.major, deck.minor)))
        # --- anatomy
        title = deck.title_shape(sl)
        if title is None or not has_text(title):
            F.append(finding(idx, "A1", "No title.", "Add an action title."))
        else:
            try:
                if title.TextFrame.TextRange.Lines().Count > 2:
                    F.append(finding(idx, "A1", "Title runs over 2 lines.", "Shorten the title to 2 lines."))
            except com_error:
                pass
        has_exhibit = any((getattr(s, "HasChart", False) and s.HasChart) or (getattr(s, "HasTable", False) and s.HasTable)
                          or (s.Type == T_PICTURE and s.Width > 150) for s in top)
        if has_exhibit and not any(re.match(r"^\s*(sources?|note)s?\b", text_of(s), re.I) for s in top):
            F.append(finding(idx, "A4", "Exhibit without a source line.", "Add 'Source: ...' (9pt, bottom-left)."))
        pl = deck.panel_left(sl)
        fn_boxes = [s for s in top if deck.is_footnote(s)]
        if len(fn_boxes) > 1:
            F.append(finding(idx, "A4", "Footnotes sit in %d separate boxes." % len(fn_boxes),
                             "Merge into one paragraph: '1. ...; 2. ...; 3. ...', 9pt, full width."))
        for s in top:
            if deck.is_footnote(s):
                tr = s.TextFrame.TextRange
                want_w = (pl - deck.margin_l - 12) if pl else deck.W - deck.margin_l - deck.margin_r
                if (abs(tr.Font.Size - 9) > 0.1 or abs(s.Width - want_w) > deck.tol) and "A4" not in edits_applied:
                    F.append(finding(idx, "A4", "Footnote '%s' is not 9pt / full width." % s.Name,
                                     "Set 9pt and span the page width."))
            if deck.is_status_tag(s) and "A5" not in edits_applied:
                tr = s.TextFrame.TextRange
                if (abs(tr.Font.Size - 10) > 0.1 or tr.Font.Bold != MSO_TRUE or tr.Font.Underline != MSO_TRUE
                        or abs(s.Left - deck.margin_l) > deck.tol):
                    F.append(finding(idx, "A5", "Status tag '%s' is not 10pt bold underlined under the title, left." % text_of(s).strip(),
                                     "Reformat the tag."))
        # fonts / colours
        small = []
        offt = set()
        fills = set()
        for s in shapes:
            if has_text(s) and not deck.is_footnote(s):
                for r in runs_of(s.TextFrame.TextRange):
                    if 0 < r.Font.Size < 12:
                        small.append(r.Font.Size)
                    try:
                        if r.Font.Color.Type == 1 and not is_neutral(r.Font.Color.RGB) and r.Font.Color.RGB not in deck.theme_rgb:
                            offt.add(r.Font.Color.RGB)
                    except com_error:
                        pass
            try:
                if s.Type != T_PLACEHOLDER and s.Fill.Visible and s.Fill.ForeColor.Type in (1, 2):
                    v = s.Fill.ForeColor.RGB
                    if not (s.Width >= deck.W * 0.98 and s.Height >= deck.H * 0.98):
                        if not is_neutral(v):
                            fills.add(v)
                        if s.Fill.ForeColor.Type == 1 and not is_neutral(v) and v not in deck.theme_rgb:
                            offt.add(v)
            except com_error:
                pass
        if small:
            F.append(finding(idx, "A8", "Body text as small as %gpt (%d runs)." % (min(small), len(small)),
                             "Raise to 12pt or cut text."))
        if offt:
            def near(v):
                r, g, b = rgb_tuple(v)
                best = min(range(12), key=lambda i: sum((a - c) ** 2 for a, c in zip((r, g, b), rgb_tuple(deck.theme_rgb[i]))))
                return "%s %s" % (THEME_NAMES[best], hexof(deck.theme_rgb[best]))
            F.append(finding(idx, "C1", "Off-theme colours: %s." % ", ".join(hexof(v) for v in sorted(offt)),
                             "Nearest theme: " + "; ".join("%s -> %s" % (hexof(v), near(v)) for v in sorted(offt))))
        if len(fills) > 4:
            F.append(finding(idx, "C2", "%d distinct non-grey fills." % len(fills), "Reduce to one accent plus grey."))
        elif len(fills) >= 2:
            cap = any(deck.title_bottom - 4 <= s.Top <= deck.title_bottom + 70 and s.Left > 0.5 * deck.W and has_text(s)
                      for s in top)
            if not cap:
                F.append(finding(idx, "A6", "%d non-grey colours, no caption top right under the title." % len(fills),
                                 "Add a legend or caption explaining the colours."))
        for s in shapes:
            if has_text(s) and s.Type != T_PLACEHOLDER and not deck.is_footnote(s):
                tr = s.TextFrame.TextRange
                if len(tr.Text) >= 80:
                    bold = sum(len(r.Text) for r in runs_of(tr) if r.Font.Bold == MSO_TRUE)
                    if bold / max(len(tr.Text), 1) > 0.30:
                        F.append(finding(idx, "B1", "Over 30%% bold in '%s'." % s.Name,
                                         "Keep bold to lead-ins and key figures."))
        ic = deck.icons(sl)
        if len(ic) >= 2 and "I2" not in edits_applied:
            hs = [round(s.Height) for s in ic]
            if (max(hs) - min(hs)) / max(max(hs), 1) > 0.10:
                F.append(finding(idx, "I2", "Icon sizes vary (%s pt)." % ", ".join(str(h) for h in sorted(set(hs))),
                                 "Make icons one size."))
    if trans:
        F.append(finding(0, "H3", "Slide transitions on slides %s." % ",".join(map(str, trans)), "Remove them."))
    if anim:
        F.append(finding(0, "H3", "Animations on slides %s." % ",".join(map(str, anim)), "Remove them."))
    try:
        F.extend(spell_findings(deck, spell_scan(deck, load_ignore())))
    except com_error as e:
        F.append(finding(0, "S1", "Spell check skipped (Word proofing unavailable: %s)." % str(e)[:60], None))
    return F


# ----------------------------------------------------------------- fix
def convert_table(deck, slide, shp, group_idx):
    t = shp.Table
    R, C = t.Rows.Count, t.Columns.Count
    xs, x = [], shp.Left
    for c in range(1, C + 1):
        xs.append(x)
        x += t.Columns(c).Width
    total_w = x - shp.Left
    ys, y = [], shp.Top
    for r in range(1, R + 1):
        ys.append(y)
        y += t.Rows(r).Height
    names = []
    for r in range(1, R + 1):
        for c in range(1, C + 1):
            cell = t.Cell(r, c)
            src = cell.Shape.TextFrame
            tb = slide.Shapes.AddTextbox(1, xs[c - 1], ys[r - 1], t.Columns(c).Width, t.Rows(r).Height)
            tb.Name = "tbl%d_r%dc%d" % (group_idx, r, c)
            tb.TextFrame.WordWrap = MSO_TRUE
            tb.TextFrame.AutoSize = 0
            tb.TextFrame.MarginLeft, tb.TextFrame.MarginRight = src.MarginLeft, src.MarginRight
            tb.TextFrame.MarginTop, tb.TextFrame.MarginBottom = src.MarginTop, src.MarginBottom
            tb.TextFrame.VerticalAnchor = src.VerticalAnchor
            tr = tb.TextFrame.TextRange
            tr.Text = src.TextRange.Text
            sf = src.TextRange.Font
            tr.Font.Name, tr.Font.Size = sf.Name, sf.Size
            tr.Font.Bold = MSO_TRUE if (r == 1 or c == 1) else sf.Bold
            tr.Font.Italic = sf.Italic
            tr.Font.Color.RGB = sf.Color.RGB
            tr.ParagraphFormat.Alignment = src.TextRange.ParagraphFormat.Alignment
            tb.Height = t.Rows(r).Height
            tb.Line.Visible = MSO_FALSE
            try:
                if cell.Shape.Fill.Visible:
                    tb.Fill.Visible = MSO_TRUE
                    tb.Fill.ForeColor.RGB = cell.Shape.Fill.ForeColor.RGB
                else:
                    tb.Fill.Visible = MSO_FALSE
            except com_error:
                tb.Fill.Visible = MSO_FALSE
            names.append(tb.Name)
    for r in range(1, R + 1):
        yb = ys[r - 1] + t.Rows(r).Height
        ln = slide.Shapes.AddLine(shp.Left, yb, shp.Left + total_w, yb)
        ln.Name = "tbl%d_rule%d" % (group_idx, r)
        ln.Line.Weight = 0.5
        ln.Line.ForeColor.RGB = 191 + 191 * 256 + 191 * 65536
        names.append(ln.Name)
    shp.Delete()
    g = slide.Shapes.Range(names).Group()
    g.Name = "Table (text boxes) %d" % group_idx
    return R, C


def cmd_fix(deck, args):
    only = set(args.only.split(",")) if args.only else set(EDIT_RULES)
    done = []
    pres = deck.p

    def D(slide, rule, text):
        done.append(finding(slide, rule, text, part="layout"))

    if "L1" in only and pres.Designs.Count > 1:
        base = pres.Designs(1)
        for idx in range(1, deck.n + 1):
            sl = pres.Slides(idx)
            if sl.Design.Name != base.Name:
                lname = sl.CustomLayout.Name
                sl.Design = base
                for k in range(1, base.SlideMaster.CustomLayouts.Count + 1):
                    if base.SlideMaster.CustomLayouts(k).Name == lname:
                        sl.CustomLayout = base.SlideMaster.CustomLayouts(k)
                        break
        D(0, "L1", "Moved all slides onto master '%s'." % base.Name)
        deck.__init__(pres, deck.tol)
    tbl_n = 0
    for idx in range(1, deck.n + 1):
        sl = pres.Slides(idx)
        ty = deck.slide_type(idx, sl)
        top = [s for s in items(sl.Shapes) if not is_sticky(s)]
        if "L2" in only and ty != "title":
            lay = {}
            for s in items(sl.CustomLayout.Shapes):
                if s.Type == T_PLACEHOLDER:
                    lay.setdefault(s.PlaceholderFormat.Type, s)
            for s in top:
                if s.Type == T_PLACEHOLDER and s.PlaceholderFormat.Type in (PH_TITLE, PH_NUM, PH_FOOTER, PH_DATE):
                    ls = lay.get(s.PlaceholderFormat.Type)
                    if ls and any(abs(a - b) > 1 for a, b in ((s.Left, ls.Left), (s.Top, ls.Top), (s.Width, ls.Width), (s.Height, ls.Height))):
                        s.Left, s.Top, s.Width, s.Height = ls.Left, ls.Top, ls.Width, ls.Height
                        D(idx, "L2", "Reset '%s' to the master position." % s.Name)
        if ty != "content":
            continue
        if "L4" in only:
            n = 0
            for s in walk(sl.Shapes):
                if is_sticky(s) or not has_text(s):
                    continue
                tgt = deck.major if (s.Type == T_PLACEHOLDER and s.PlaceholderFormat.Type in (PH_TITLE, PH_CTITLE)) else deck.minor
                for r in runs_of(s.TextFrame.TextRange):
                    nm = r.Font.Name
                    if nm not in (deck.major, deck.minor) and nm.lower() not in ALLOWED_SYMBOL_FONTS:
                        r.Font.Name = tgt
                        n += 1
            if n:
                D(idx, "L4", "Replaced %d off-master font run(s) with the master font." % n)
        if "L5" in only:
            n = 0
            for s in top:
                if s.Type == T_TEXTBOX and s.Line.Visible == MSO_TRUE:
                    s.Line.Visible = MSO_FALSE
                    n += 1
            if n:
                D(idx, "L5", "Removed borders from %d text box(es)." % n)
        if "T1" in only:
            for s in list(top):
                if getattr(s, "HasTable", False) and s.HasTable and table_blocker(s) is None:
                    tbl_n += 1
                    R, C = convert_table(deck, sl, s, tbl_n)
                    D(idx, "T1", "Converted a %dx%d table to text boxes with hairline row dividers; headers bold." % (R, C))
            top = [s for s in items(sl.Shapes) if not is_sticky(s)]
        if "L3" in only:
            n = 0
            for s in top:
                if s.Type == T_PLACEHOLDER or s.Rotation != 0 or s.Width >= deck.W * 0.9:
                    continue
                if 0 < abs(s.Left - deck.margin_l) <= deck.tol:
                    s.Left = deck.margin_l
                    n += 1
                if 0 < abs(s.Top - deck.body_top) <= deck.tol:
                    s.Top = deck.body_top
                    n += 1
            if n:
                D(idx, "L3", "Snapped %d edge(s) to the master left/top grid." % n)
        if "L6" in only:
            try:
                if sl.HeadersFooters.SlideNumber.Visible != MSO_TRUE:
                    sl.HeadersFooters.SlideNumber.Visible = MSO_TRUE
                    D(idx, "L6", "Switched on the page number.")
            except com_error:
                pass
        pl = deck.panel_left(sl)
        if "A4" in only:
            for s in top:
                if deck.is_footnote(s):
                    want_w = (pl - deck.margin_l - 12) if pl else deck.W - deck.margin_l - deck.margin_r
                    tr = s.TextFrame.TextRange
                    if abs(tr.Font.Size - 9) > 0.1 or abs(s.Width - want_w) > deck.tol or abs(s.Left - deck.margin_l) > deck.tol:
                        tr.Font.Size = 9
                        s.Left, s.Width = deck.margin_l, want_w
                        D(idx, "A4", "Footnote set to 9pt, full width.")
        if "A5" in only:
            tt = deck.title_shape(sl)
            ttop = (tt.Top + tt.Height + 2) if tt else deck.title_bottom + 2
            for s in top:
                if deck.is_status_tag(s):
                    tr = s.TextFrame.TextRange
                    tr.Font.Size, tr.Font.Bold, tr.Font.Underline = 10, MSO_TRUE, MSO_TRUE
                    s.Left, s.Top = deck.margin_l, ttop
                    D(idx, "A5", "Status tag '%s' reformatted (10pt bold underlined, under the title, left)." % text_of(s).strip())
        if "E1" in only:
            for s in top:
                if getattr(s, "HasChart", False) and s.HasChart:
                    try:
                        ch = s.Chart
                        n = ch.SeriesCollection().Count
                        added = False
                        for k in range(1, n + 1):
                            se = ch.SeriesCollection(k)
                            if not se.HasDataLabels:
                                se.HasDataLabels = True
                                added = True
                        if added:
                            D(idx, "E1", "Data labels switched on for chart '%s'." % s.Name)
                        if n == 1 and ch.HasLegend:
                            ch.HasLegend = False
                            D(idx, "E1", "Dropped the redundant legend on single-series chart '%s'." % s.Name)
                    except com_error:
                        pass
        if "I2" in only:
            ic = deck.icons(sl)
            if len(ic) >= 2:
                hs = [round(s.Height) for s in ic]
                if (max(hs) - min(hs)) / max(max(hs), 1) > 0.10:
                    modal = max(set(hs), key=hs.count)
                    for s in ic:
                        s.LockAspectRatio = MSO_TRUE
                        s.Height = modal
                    D(idx, "I2", "Icons resized to one height (%d pt)." % modal)
    if "S1" in only:
        try:
            scan = spell_scan(deck, load_ignore())
        except com_error:
            scan = None
        if scan and not scan["lang_mismatch"] and scan["obvious"]:
            fixed = {}
            for idx, tr in text_ranges(deck):
                for w, fx in scan["obvious"].items():
                    if re.search(r"\b%s\b" % re.escape(w), tr.Text):
                        for _ in range(50):
                            if tr.Replace(w, fx, 0, MSO_TRUE, MSO_TRUE) is None:
                                break
                            fixed.setdefault(idx, {})
                            fixed[idx][(w, fx)] = fixed[idx].get((w, fx), 0) + 1
            for idx, d in sorted(fixed.items()):
                D(idx, "S1", "Corrected spelling: %s." % ", ".join(
                    "%s -> %s%s" % (w, fx, " (x%d)" % n if n > 1 else "") for (w, fx), n in d.items()))
    return done


# ----------------------------------------------------------------- annotate / clean
def cmd_clean(deck, args):
    n = 0
    for idx in range(1, deck.n + 1):
        sl = deck.p.Slides(idx)
        for k in range(sl.Shapes.Count, 0, -1):
            if is_sticky(sl.Shapes(k)):
                sl.Shapes(k).Delete()
                n += 1
    return {"deleted": n}


def cmd_annotate(deck, args):
    cmd_clean(deck, args)
    data = json.load(open(args.findings, encoding="utf-8"))
    order = {"Must": 0, "Should": 1, "Polish": 2}
    by = {}
    for f in data:
        if f["slide"] >= 1:
            by.setdefault(f["slide"], []).append(f)
    made = 0
    for idx, fs in sorted(by.items()):
        layout = [f for f in fs if f["part"] == "layout"]
        allrev = [f for f in fs if f["part"] == "review"]
        review = sorted([f for f in allrev if f["severity"] != "Polish"], key=lambda f: order.get(f["severity"], 1))
        polish = [f for f in allrev if f["severity"] == "Polish"]
        beauty = [f for f in fs if f["part"] == "beautify"]
        cap = args.cap
        lines = [("h", "Review - slide %d" % idx)]
        if layout:
            lines.append(("h", "Layout"))
            for f in layout[:cap]:
                lines.append(("t", "Done: %s" % f["text"]))
            if len(layout) > cap:
                lines.append(("t", "+%d more edits (see summary)" % (len(layout) - cap)))
        if review:
            lines.append(("h", "Needs review"))
            for k, f in enumerate(review[:cap], 1):
                s = "%d. [%s - %s] %s" % (k, f["severity"], f["rule"], f["text"])
                if f.get("suggestion"):
                    s += " Suggest: %s" % f["suggestion"]
                lines.append(("t", s))
            if len(review) > cap:
                lines.append(("t", "+%d more (see summary)" % (len(review) - cap)))
        if polish:
            lines.append(("t", "Polish: " + "; ".join(
                "%s%s" % (f["text"].rstrip("."), (" - " + f["suggestion"].rstrip(".")) if f.get("suggestion") else "")
                for f in polish) + "."))
        if beauty:
            lines.append(("h", "Beautify"))
            for f in beauty[:2]:
                lines.append(("t", "%s (%s)" % (f["text"], f["rule"])))
        sl = deck.p.Slides(idx)
        box = sl.Shapes.AddShape(1, deck.W + 12, 12, 270, 60)
        box.Name = "[review] slide %d" % idx
        box.Fill.ForeColor.RGB = 255 + 242 * 256 + 153 * 65536
        box.Line.Visible = MSO_FALSE
        tf = box.TextFrame
        tf.WordWrap = MSO_TRUE
        tf.MarginLeft = tf.MarginRight = tf.MarginTop = tf.MarginBottom = 6
        tf.VerticalAnchor = 1
        tf.TextRange.Text = "\r".join(t for _, t in lines)
        tf.TextRange.Font.Size = 9
        tf.TextRange.Font.Name = "Segoe UI"
        tf.TextRange.Font.Color.RGB = 0
        tf.TextRange.Font.Bold = MSO_FALSE
        tf.TextRange.ParagraphFormat.Alignment = 1
        for k, (kind, _) in enumerate(lines, 1):
            if kind == "h":
                tf.TextRange.Paragraphs(k).Font.Bold = MSO_TRUE
        tf.AutoSize = 1
        made += 1
    return {"stickies": made}


# ----------------------------------------------------------------- render / compare
def cmd_render(deck, args):
    args.out = os.path.abspath(args.out)
    os.makedirs(args.out, exist_ok=True)
    paths = []
    for idx in range(1, deck.n + 1):
        p = os.path.join(args.out, "%s_%02d.png" % (args.tag, idx))
        deck.p.Slides(idx).Export(p, "PNG", 1280, int(1280 * deck.H / deck.W))
        paths.append(p)
    return {"rendered": paths}


def cmd_compare(deck, args):
    from PIL import Image, ImageChops
    args.out = os.path.abspath(args.out)
    res = []
    for idx in range(1, deck.n + 1):
        a = Image.open(os.path.join(args.out, "%s_%02d.png" % (args.tag, idx))).convert("RGB")
        b = Image.open(os.path.join(args.out, "%s_%02d.png" % (args.tag2, idx))).convert("RGB")
        diff = ImageChops.difference(a, b).convert("L").point(lambda v: 255 if v > 24 else 0)
        pct = sum(1 for v in diff.getdata() if v) / (diff.width * diff.height) * 100
        res.append({"slide": idx, "changed_pct": round(pct, 2)})
    return res


COMMANDS = {"inspect": cmd_inspect, "check": cmd_check, "fix": cmd_fix, "annotate": cmd_annotate,
            "clean": cmd_clean, "render": cmd_render, "compare": cmd_compare}


def main():
    ap = argparse.ArgumentParser(description=__doc__, formatter_class=argparse.RawDescriptionHelpFormatter)
    ap.add_argument("command", choices=COMMANDS)
    ap.add_argument("deck")
    ap.add_argument("--only", help="comma-separated edit rule IDs for fix")
    ap.add_argument("--findings", help="findings JSON for annotate")
    ap.add_argument("--out", help="output dir for render/compare")
    ap.add_argument("--tag", default="before")
    ap.add_argument("--tag2", default="after")
    ap.add_argument("--tol", type=float, default=6.0, help="snap tolerance in points")
    ap.add_argument("--cap", type=int, default=4, help="max sticky items per part")
    args = ap.parse_args()
    _, pres = open_pres(args.deck)
    deck = Deck(pres, args.tol)
    result = COMMANDS[args.command](deck, args)
    print(json.dumps(result, ensure_ascii=False, indent=1))


if __name__ == "__main__":
    main()
