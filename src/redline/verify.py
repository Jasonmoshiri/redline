"""Check that a redline shows every change it makes.

The core test: take the revised file, reject only the tracked changes that are
new since the original, and the result must be the original exactly: the same
text, formatting, link targets, field codes and paragraph settings, with any
earlier reviewer's tracked changes still in place. Whatever differs was changed
without a mark, and is reported with the words around it.

On top of that it checks that new tracked insertions can be seen (not hidden,
white, 2 pt or squeezed), that the revision markup is well formed, and, when
given the intended text, that accepting every change produces it.
"""
from __future__ import annotations

import difflib
from collections import Counter, defaultdict
from dataclasses import asdict, dataclass, field

from . import views
from .ooxml import W, Package, local, w
from .views import OBJECT, Char, Para, Rev

KINDS = {
    "untracked-change": "text added, removed or changed with no tracked change",
    "untracked-formatting": "formatting changed with no tracked change",
    "untracked-link": "a link target changed with no tracked change",
    "untracked-field": "a field code changed with no tracked change",
    "untracked-paragraph": "paragraph style, numbering or alignment changed with no tracked change",
    "prior-change": "an earlier reviewer's tracked change was accepted, undone or altered without a trace",
    "misquoted-deletion": "a tracked deletion shows text the original doesn't have",
    "concealed": "a new tracked insertion can't be seen: hidden, white, tiny or squeezed",
    "structure": "revision markup Word would have to repair",
    "intended": "accepting every change doesn't give the intended text",
    "story": "a header, footer or note was added or removed with no tracked change",
}


@dataclass
class Finding:
    kind: str
    story: str
    paragraph: int  # 1-based, counted in the original (0 when it doesn't apply)
    message: str
    severity: str = "error"

    def as_dict(self) -> dict:
        return asdict(self)


@dataclass
class Report:
    findings: list[Finding] = field(default_factory=list)
    new_changes: dict[str, dict[str, int]] = field(default_factory=dict)
    earlier_changes: dict[str, int] = field(default_factory=dict)

    @property
    def ok(self) -> bool:
        return not any(f.severity == "error" for f in self.findings)

    def as_dict(self) -> dict:
        return {
            "ok": self.ok,
            "findings": [f.as_dict() for f in self.findings],
            "new_changes": self.new_changes,
            "earlier_changes": self.earlier_changes,
        }


# -- the check ---------------------------------------------------------------------------
def verify(original: Package, revised: Package, intended: dict[str, list[str]] | None = None) -> Report:
    before = {rev.who for _, rev in views.revisions(original)}

    def is_new(rev: Rev) -> bool:
        return rev.who not in before

    def pre_change(rev: Rev) -> str:
        return "reject" if is_new(rev) else "keep"

    o_st, r_st = views.stories(original), views.stories(revised)
    styles = Styles(revised)
    findings: list[Finding] = []

    for key, story in o_st.items():
        if key not in r_st:
            text = " ".join(p.text for p in story.view(views.keep_all)).strip()
            if text:
                findings.append(Finding("story", key, 0, f"the {key} is gone from the revised file: “{show(clip(text))}”"))
    for key, story in r_st.items():
        if key not in o_st:
            text = " ".join(p.text for p in story.view(pre_change)).strip()
            if text:
                findings.append(Finding("story", key, 0, f"the revised file adds a {key} with no tracked change: “{show(clip(text))}”"))

    for key, story in r_st.items():
        if key in o_st:
            findings += compare(key, o_st[key].view(views.keep_all), story.view(pre_change))
        findings += concealed(key, story.view(views.keep_all), is_new, styles)

    findings += structure(revised)
    if intended is not None:
        findings += check_intended(revised, intended)

    report = Report(findings)
    new: dict[str, Counter] = defaultdict(Counter)
    for _, rev in views.revisions(revised):
        if is_new(rev):
            new[rev.author or "(no author)"][_KIND_NAMES[rev.kind]] += 1
    # earlier changes are counted in the original: an edit inside one splits it in two in the redline
    earlier: Counter = Counter(rev.author or "(no author)" for _, rev in views.revisions(original))
    report.new_changes = {a: dict(c) for a, c in new.items()}
    report.earlier_changes = dict(earlier)
    return report


def describe_counts(kinds: dict[str, int]) -> str:
    """{"insertions": 3, "paragraphs": 1} -> "3 insertions, 1 paragraph"."""
    return ", ".join(f"{n} {k if n != 1 else k[:-1]}" for k, n in sorted(kinds.items())) or "no tracked changes"


_KIND_NAMES = {"ins": "insertions", "del": "deletions", "fmt": "formatting changes", "pfmt": "formatting changes",
               "mark-ins": "paragraphs", "mark-del": "paragraphs", "row-ins": "rows", "row-del": "rows"}


# -- comparing two views -------------------------------------------------------------------
def compare(key: str, o: list[Para], r: list[Para]) -> list[Finding]:
    out: list[Finding] = []
    sm = difflib.SequenceMatcher(None, [p.text for p in o], [p.text for p in r], autojunk=False)
    for tag, i1, i2, j1, j2 in sm.get_opcodes():
        if tag == "equal":
            for k in range(i2 - i1):
                out += compare_pair(key, i1 + k, o[i1 + k], r[j1 + k])
            continue
        pairs, gone, added = align(o[i1:i2], r[j1:j2])
        for a, b in pairs:
            out += compare_pair(key, i1 + a, o[i1 + a], r[j1 + b])
        for a in gone:
            p = o[i1 + a]
            owners = _owners(p.chars, "ins")
            deleted_by = _owners(p.chars, "del") if p.chars else ""
            if not deleted_by and not p.text.strip():
                deleted_by = " and ".join(sorted({m.author for m in p.marks if m.kind == "mark-del"}))
            if owners:
                out.append(Finding("prior-change", key, i1 + a + 1,
                                   f"{owners}'s tracked insertion of a whole paragraph was removed with no tracked change: “{show(clip(p.text))}”"))
            elif deleted_by:
                out.append(Finding("prior-change", key, i1 + a + 1,
                                   f"{deleted_by}'s tracked deletion of a whole paragraph was accepted with no trace: “{show(clip(p.text))}”"))
            else:
                what = f"“{show(clip(p.text))}”" if p.text.strip() else "an empty paragraph"
                out.append(Finding("untracked-change", key, i1 + a + 1, f"paragraph deleted with no tracked change: {what}"))
        for b in added:
            p = r[j1 + b]
            if p.chars and all(c.origin == "del" for c in p.chars):
                out.append(Finding("misquoted-deletion", key, i1 + 1,
                                   f"a tracked deletion of a whole paragraph shows text the original doesn't have: “{show(clip(p.text))}”"))
            else:
                what = f"“{show(clip(p.text))}”" if p.text.strip() else "an empty paragraph"
                out.append(Finding("untracked-change", key, i1 + 1, f"paragraph added with no tracked change: {what}"))
    return out


def align(os_: list[Para], rs: list[Para]):
    """Pair changed paragraphs by similarity; the rest were added or removed."""
    if len(os_) == len(rs):
        return [(k, k) for k in range(len(os_))], [], []
    pairs, start = [], 0
    for a, op in enumerate(os_):
        best, at = 0.0, None
        for b in range(start, len(rs)):
            ratio = difflib.SequenceMatcher(None, op.text, rs[b].text, autojunk=False).ratio()
            if ratio > best:
                best, at = ratio, b
        if at is not None and best >= 0.5:
            pairs.append((a, at))
            start = at + 1
    used_o, used_r = {a for a, _ in pairs}, {b for _, b in pairs}
    return pairs, [a for a in range(len(os_)) if a not in used_o], [b for b in range(len(rs)) if b not in used_r]


def _spans(text: str) -> list[tuple[int, int]]:
    out, at = [], 0
    for tok in views.tokens(text):
        out.append((at, at + len(tok)))
        at += len(tok)
    return out


def compare_pair(key: str, index: int, op: Para, rp: Para) -> list[Finding]:
    out: list[Finding] = []
    n = index + 1
    ot, rt = op.text, rp.text
    if ot != rt:
        osp, rsp = _spans(ot), _spans(rt)
        sm = difflib.SequenceMatcher(None, [ot[a:b] for a, b in osp], [rt[a:b] for a, b in rsp], autojunk=False)
        regions = []
        for tag, i1, i2, j1, j2 in sm.get_opcodes():
            if tag == "equal":
                if regions and i2 - i1 == 1 and not ot[osp[i1][0]:osp[i1][1]].strip():
                    regions[-1][4] = "glue"  # one space between two changes: show them as one
                elif regions and regions[-1][4] == "glue":
                    regions[-1][4] = ""
                continue
            o_a = osp[i1][0] if i1 < len(osp) else len(ot)
            o_b = osp[i2 - 1][1] if i2 > i1 else o_a
            r_a = rsp[j1][0] if j1 < len(rsp) else len(rt)
            r_b = rsp[j2 - 1][1] if j2 > j1 else r_a
            if regions and regions[-1][4] == "glue":
                regions[-1][1], regions[-1][3], regions[-1][4] = o_b, r_b, ""
            else:
                regions.append([o_a, o_b, r_a, r_b, ""])
        for o_a, o_b, r_a, r_b, _ in regions:
            out.append(_text_finding(key, n, op, rp, o_a, o_b, r_a, r_b))
        # formatting and marks only where the text matches
        cm = difflib.SequenceMatcher(None, ot, rt, autojunk=False)
        pairs = [(i + k, j + k) for i, j, size in cm.get_matching_blocks() for k in range(size)]
    else:
        pairs = [(k, k) for k in range(len(ot))]

    out += _char_findings(key, n, op, rp, pairs)
    if op.codes != rp.codes:
        out.append(Finding("untracked-field", key, n,
                           f"field codes changed with no tracked change: {_codes(op.codes)} → {_codes(rp.codes)}, in “{show(clip(rt))}”"))
    if op.psig != rp.psig:
        out.append(Finding("untracked-paragraph", key, n,
                           f"paragraph {describe(op.psig, rp.psig)} with no tracked change, in “{show(clip(rt))}”"))
    if _who(op.marks) != _who(rp.marks):
        out.append(Finding("prior-change", key, n,
                           f"an earlier tracked change to this paragraph's mark, settings or table row is {_mark_story(op.marks, rp.marks)}, in “{show(clip(rt))}”"))
    return out


def _codes(codes: list[str]) -> str:
    return ", ".join(f"“{c}”" for c in codes) if codes else "none"


def _who(marks) -> list[tuple[str, str]]:
    return sorted((m.kind, m.author) for m in marks)


def _mark_story(om, rm) -> str:
    gone = set(_who(om)) - set(_who(rm))
    new = set(_who(rm)) - set(_who(om))
    bits = [f"gone ({k} by {a})" for k, a in sorted(gone)] + [f"added ({k} by {a})" for k, a in sorted(new)]
    return "; ".join(bits) or "changed"


def _owners(chars: list[Char], kind: str) -> str:
    """Who made an earlier change of this kind covering these characters (spaces aside,
    since deleting " not" and "not " from "is not remedied" is the same change)."""
    solid = [c for c in chars if not c.ch.isspace()] or chars
    owners = {m.author for c in solid for m in c.marks if m.kind == kind}
    if solid and all(any(m.kind == kind for m in c.marks) for c in solid):
        return " and ".join(sorted(owners)) or "an unnamed author"
    return ""


def _trim(ot: str, rt: str, o_a: int, o_b: int, r_a: int, r_b: int, spaces_only: bool):
    """Drop what both sides share at the ends of a changed region (only spaces, if asked)."""
    while o_a < o_b and r_a < r_b and ot[o_a] == rt[r_a] and (not spaces_only or ot[o_a].isspace()):
        o_a, r_a = o_a + 1, r_a + 1
    while o_b > o_a and r_b > r_a and ot[o_b - 1] == rt[r_b - 1] and (not spaces_only or ot[o_b - 1].isspace()):
        o_b, r_b = o_b - 1, r_b - 1
    return o_a, o_b, r_a, r_b


def _text_finding(key, n, op: Para, rp: Para, o_a, o_b, r_a, r_b) -> Finding:
    # classify on exactly what differs; show whole words
    c_oa, c_ob, c_ra, c_rb = _trim(op.text, rp.text, o_a, o_b, r_a, r_b, spaces_only=False)
    o_a, o_b, r_a, r_b = _trim(op.text, rp.text, o_a, o_b, r_a, r_b, spaces_only=True)
    old, new = op.text[o_a:o_b], rp.text[r_a:r_b]
    r_chars, o_chars = rp.chars[c_ra:c_rb], op.chars[c_oa:c_ob]
    if not r_chars and o_chars:
        old = op.text[c_oa:c_ob]
        new = ""
    if r_chars and all(c.origin == "del" for c in r_chars):
        if old:
            return Finding("misquoted-deletion", key, n,
                           f"a tracked deletion shows “{show(new)}” struck out, but the original says “{show(old)}”, in “{context(op.text, o_a, o_b)}”")
        return Finding("misquoted-deletion", key, n,
                       f"a tracked deletion shows “{show(new)}” struck out, but the original doesn't have it, in “{context(rp.text, r_a, r_b)}”")
    if not new:
        owners = _owners(o_chars, "ins")
        if owners:
            return Finding("prior-change", key, n,
                           f"{owners}'s tracked insertion “{show(old)}” was removed with no tracked change, from “{context(op.text, o_a, o_b)}”")
        owners = _owners(o_chars, "del")
        if owners:
            return Finding("prior-change", key, n,
                           f"{owners}'s tracked deletion of “{show(old)}” was accepted with no trace, in “{context(op.text, o_a, o_b)}”")
        return Finding("untracked-change", key, n, f"“{show(old)}” was deleted with no tracked change, from “{context(op.text, o_a, o_b)}”")
    if not old:
        return Finding("untracked-change", key, n, f"“{show(new)}” was added with no tracked change, in “{context(rp.text, r_a, r_b)}”")
    return Finding("untracked-change", key, n,
                   f"“{show(old)}” became “{show(new)}” with no tracked change, in “{context(op.text, o_a, o_b)}”")


def _char_findings(key, n, op: Para, rp: Para, pairs: list[tuple[int, int]]) -> list[Finding]:
    out: list[Finding] = []
    groups: list[list] = []  # [kind, o_from, o_to, r_from, r_to, detail]
    for i, j in pairs:
        oc, rc = op.chars[i], rp.chars[j]
        found = []
        if oc.fmt != rc.fmt:
            found.append(("fmt", (oc.fmt, rc.fmt)))
        if _who(oc.marks) != _who(rc.marks):
            found.append(("mark", (tuple(_who(oc.marks)), tuple(_who(rc.marks)))))
        for kind, detail in found:
            last = groups[-1] if groups else None
            if last and last[0] == kind and last[5] == detail and last[2] == i and last[4] == j:
                last[2], last[4] = i + 1, j + 1
            else:
                groups.append([kind, i, i + 1, j, j + 1, detail])
    for kind, i1, i2, j1, j2, detail in groups:
        span = op.text[i1:i2]
        where = f"“{show(span)}”" if span.strip() else f"a space before “{show(op.text[i2:i2 + 12])}”"
        if kind == "fmt":
            o_fmt, r_fmt = detail
            changed = {k for k in set(dict(o_fmt)) | set(dict(r_fmt)) if dict(o_fmt).get(k) != dict(r_fmt).get(k)}
            if changed == {"link"}:
                out.append(Finding("untracked-link", key, n,
                                   f"the link on {where} changed with no tracked change: {dict(o_fmt).get('link', 'no link')} → {dict(r_fmt).get('link', 'no link')}"))
            else:
                out.append(Finding("untracked-formatting", key, n,
                                   f"{where} is {describe(o_fmt, r_fmt)} with no tracked change, in “{context(op.text, i1, i2)}”"))
        else:
            o_marks, r_marks = detail
            gone = [m for m in o_marks if m not in r_marks]
            added = [m for m in r_marks if m not in o_marks]
            bits = []
            for k, a in gone:
                bits.append({"ins": f"{a}'s tracked insertion of {where} was accepted with no trace",
                             "del": f"{a}'s tracked deletion of {where} was undone with no trace"}.get(
                                 k, f"{a}'s tracked {k} change on {where} is gone"))
            for k, a in added:
                bits.append(f"{where} now carries a {k} change dated as {a}'s earlier work")
            out.append(Finding("prior-change", key, n, "; ".join(bits)))
    return out


# -- describing differences ----------------------------------------------------------------
_TOGGLE_NAMES = {"b": "bold", "i": "italic", "strike": "struck through", "dstrike": "double struck",
                 "caps": "all capitals", "smallCaps": "small capitals", "vanish": "hidden", "specVanish": "hidden",
                 "webHidden": "hidden on the web", "outline": "outlined", "shadow": "shadowed",
                 "emboss": "embossed", "imprint": "engraved"}
_LABELS = {"u": "underline", "color": "color", "highlight": "highlight", "shading": "shading", "size": "size",
           "vertAlign": "position (super/subscript)", "style": "character style", "font": "font", "scale": "width",
           "position": "raised/lowered", "spacing": "letter spacing", "link": "link", "object": "object",
           "numbering": "numbering", "align": "alignment"}


def _value(k: str, v) -> str:
    if v is None:
        return "none"
    if k == "size":
        return f"{int(v) / 2:g} pt" if str(v).isdigit() else str(v)
    if k == "scale":
        return f"{v}%"
    return str(v)


def describe(old: tuple, new: tuple) -> str:
    o, r = dict(old), dict(new)
    bits = []
    for k in sorted(set(o) | set(r)):
        if o.get(k) == r.get(k):
            continue
        if k in _TOGGLE_NAMES:
            bits.append(("now " if r.get(k) else "no longer ") + _TOGGLE_NAMES[k])
        else:
            bits.append(f"{_LABELS.get(k, k)} {_value(k, o.get(k))} → {_value(k, r.get(k))}")
    return ", ".join(bits) or "changed"


def show(text: str) -> str:
    return text.replace("\t", "⇥").replace("\n", "↵").replace(OBJECT, "[object]").replace("­", "")


def clip(text: str, width: int = 70) -> str:
    text = " ".join(text.split())
    return text if len(text) <= width else text[: width - 1].rstrip() + "…"


def context(text: str, a: int, b: int, room: int = 28) -> str:
    left = text[max(0, a - room):a]
    right = text[b:b + room]
    if a - room > 0:
        left = "…" + left.split(" ", 1)[-1] if " " in left else "…" + left
    if b + room < len(text):
        right = (right.rsplit(" ", 1)[0] if " " in right else right) + "…"
    return show(left + text[a:b] + right)


# -- tracked insertions nobody can see ------------------------------------------------------
_HIGHLIGHT = {"yellow": "FFFF00", "green": "00FF00", "cyan": "00FFFF", "magenta": "FF00FF", "blue": "0000FF",
              "red": "FF0000", "darkBlue": "000080", "darkCyan": "008080", "darkGreen": "008000",
              "darkMagenta": "800080", "darkRed": "800000", "darkYellow": "808000", "darkGray": "808080",
              "lightGray": "C0C0C0", "black": "000000", "white": "FFFFFF"}
_CONCEAL = ("vanish", "specVanish", "color", "sz", "w", "highlight", "shd")


class Styles:
    """Just enough of styles.xml to tell whether text can be seen."""

    def __init__(self, pkg: Package):
        self.rpr: dict[str, object] = {}
        self.based: dict[str, str] = {}
        self.defaults = None
        self.default_para = ""
        self.page = "FFFFFF"
        bg = pkg.xml(pkg.main).find(w("background"))
        if bg is not None and (bg.get(w("color")) or "").upper() not in ("", "AUTO"):
            self.page = bg.get(w("color"), "FFFFFF").upper()
        rels = pkg.related(pkg.main, "styles")
        if not rels or not pkg.has(rels[0].target):
            return
        root = pkg.xml(rels[0].target)
        dd = root.find(f"{w('docDefaults')}/{w('rPrDefault')}/{w('rPr')}")
        self.defaults = dd
        for st in root.findall(w("style")):
            sid = st.get(w("styleId"), "")
            self.rpr[sid] = st.find(w("rPr"))
            based = st.find(w("basedOn"))
            if based is not None:
                self.based[sid] = based.get(w("val"), "")
            if st.get(w("type")) == "paragraph" and st.get(w("default")) in ("1", "true", "on"):
                self.default_para = sid

    def _chain(self, sid: str):
        seen = set()
        while sid and sid not in seen and len(seen) < 20:
            seen.add(sid)
            if self.rpr.get(sid) is not None:
                yield self.rpr[sid]
            sid = self.based.get(sid, "")

    def effective(self, c: Char) -> dict[str, object]:
        layers = [c.rpr] if c.rpr is not None else []
        style = dict(c.fmt).get("style")
        if style:
            layers += list(self._chain(str(style)))
        layers += list(self._chain(c.pstyle or self.default_para))
        if self.defaults is not None:
            layers.append(self.defaults)
        props: dict[str, object] = {}
        for layer in layers:
            for el in layer:
                n = local(el.tag)
                if n in _CONCEAL and n not in props:
                    if n in ("vanish", "specVanish"):
                        props[n] = on(el)
                    elif n == "shd":
                        props[n] = (el.get(w("fill")) or "").upper()
                    else:
                        props[n] = el.get(w("val"), "")
        return props

    def hidden_how(self, c: Char) -> str:
        p = self.effective(c)
        if p.get("vanish") or p.get("specVanish"):
            return "hidden text"
        size = str(p.get("sz", ""))
        if size.isdigit() and int(size) <= 4:
            return f"{int(size) / 2:g} pt text"
        scale = str(p.get("w", ""))
        if scale.isdigit() and int(scale) <= 20:
            return f"text squeezed to {scale}% width"
        color = str(p.get("color", "")).upper()
        if color and color != "AUTO":
            back = self.page
            hl = str(p.get("highlight", ""))
            if hl and hl != "none":
                back = _HIGHLIGHT.get(hl, back)
            elif p.get("shd") and p.get("shd") != "AUTO":
                back = str(p["shd"])
            if _contrast(color, back) < 1.3:
                return "white text on a white page" if color == back == "FFFFFF" else f"text colored {color} on a {back} background"
        return ""


def on(el) -> bool:
    return el.get(w("val"), "true") not in ("0", "false", "off")


def _contrast(a: str, b: str) -> float:
    def lum(hexv: str) -> float:
        try:
            rgb = [int(hexv[i:i + 2], 16) / 255 for i in (0, 2, 4)]
        except ValueError:
            return 0.0
        lin = [v / 12.92 if v <= 0.03928 else ((v + 0.055) / 1.055) ** 2.4 for v in rgb]
        return 0.2126 * lin[0] + 0.7152 * lin[1] + 0.0722 * lin[2]
    la, lb = sorted((lum(a), lum(b)), reverse=True)
    return (la + 0.05) / (lb + 0.05)


def concealed(key: str, paras: list[Para], is_new, styles: Styles) -> list[Finding]:
    out = []
    for n, p in enumerate(paras, 1):
        run, how, start = [], "", 0
        for k, c in enumerate(p.chars + [None]):
            reason = ""
            if c is not None and not any(m.kind == "del" for m in c.marks) and any(m.kind == "ins" and is_new(m) for m in c.marks):
                reason = styles.hidden_how(c)
            if reason and reason == how:
                run.append(c.ch)
                continue
            if run and run_text(run).strip():
                authors = sorted({m.author for ch in p.chars[start:start + len(run)] for m in ch.marks if m.kind == "ins"})
                out.append(Finding("concealed", key, n,
                                   f"a tracked insertion by {', '.join(authors)} is {how}, so a reviewer won't see it: “{show(run_text(run))}”"))
            run, how, start = ([c.ch], reason, k) if reason else ([], "", k)
    return out


def run_text(chars: list[str]) -> str:
    return "".join(chars)


# -- markup Word would repair ------------------------------------------------------------------
REVISION_TAGS = {"ins", "del", "moveFrom", "moveTo"}


def structure(pkg: Package) -> list[Finding]:
    out: list[Finding] = []
    ids: Counter = Counter()
    parts = sorted({s.part for s in views.stories(pkg).values()})
    for part in parts:
        problems: Counter = Counter()

        def walk(el, anc: tuple[str, ...]):
            for child in el:
                if not child.tag.startswith(f"{{{W}}}"):
                    walk(child, anc)
                    continue
                n = local(child.tag)
                deleted = "del" in anc or "moveFrom" in anc
                if n == "t" and deleted:
                    problems["deleted text stored as w:t instead of w:delText"] += 1
                elif n == "delText" and not deleted:
                    problems["w:delText outside any deletion"] += 1
                elif n == "instrText" and deleted:
                    problems["a deleted field code stored as w:instrText instead of w:delInstrText"] += 1
                if n in REVISION_TAGS or n in ("rPrChange", "pPrChange"):
                    rid = child.get(w("id"))
                    if rid is None:
                        problems[f"a w:{n} with no w:id"] += 1
                    else:
                        ids[rid] += 1
                    if child.get(w("author")) is None:
                        problems[f"a w:{n} with no w:author"] += 1
                if n in REVISION_TAGS and anc and anc[-1] not in ("rPr", "trPr"):
                    if n in ("del", "moveFrom") and deleted:
                        problems["a deletion inside another deletion"] += 1
                    if n in ("ins", "moveTo") and ("ins" in anc or "moveTo" in anc):
                        problems["an insertion inside another insertion"] += 1
                    if n in ("ins", "moveTo") and deleted:
                        problems["an insertion inside a deletion"] += 1
                walk(child, anc + (n,))

        walk(pkg.xml(part), ())
        for what, count in problems.items():
            out.append(Finding("structure", part, 0, f"{part}: {what}" + (f" ({count} times)" if count > 1 else "")))
    dupes = [i for i, c in ids.items() if c > 1]
    if dupes:
        out.append(Finding("structure", "document", 0,
                           f"{len(dupes)} revision ids are used more than once (such as {', '.join(sorted(dupes, key=lambda x: int(x) if x.lstrip('-').isdigit() else 0)[:3])}); Word may merge or drop those changes",
                           severity="warning"))
    return out


# -- the intended result -------------------------------------------------------------------
def check_intended(revised: Package, intended: dict[str, list[str]]) -> list[Finding]:
    have = views.texts(revised, views.accept_all)
    out: list[Finding] = []
    for key, want in intended.items():
        got = have.get(key)
        if got is None:
            out.append(Finding("intended", key, 0, f"the intended text has a {key} the document doesn't"))
            continue
        sm = difflib.SequenceMatcher(None, want, got, autojunk=False)
        for tag, i1, i2, j1, j2 in sm.get_opcodes():
            if tag == "equal":
                continue
            for k in range(max(i2 - i1, j2 - j1)):
                a = want[i1 + k] if i1 + k < i2 else None
                b = got[j1 + k] if j1 + k < j2 else None
                if a is None:
                    out.append(Finding("intended", key, i2, f"accepting every change leaves an extra paragraph: “{show(clip(b or ''))}”"))
                elif b is None:
                    out.append(Finding("intended", key, i1 + k + 1, f"accepting every change loses the intended paragraph “{show(clip(a))}”"))
                else:
                    out.append(Finding("intended", key, i1 + k + 1, f"accepting every change gives {_first_diff(a, b)}"))
    return out


def _first_diff(want: str, got: str) -> str:
    """The first place two texts differ, in whole words."""
    wsp, gsp = _spans(want), _spans(got)
    sm = difflib.SequenceMatcher(None, [want[a:b] for a, b in wsp], [got[a:b] for a, b in gsp], autojunk=False)
    changed = [op for op in sm.get_opcodes() if op[0] != "equal"]
    if not changed:
        return "different text"
    _, i1, i2, j1, j2 = changed[0]
    w_a = wsp[i1][0] if i1 < len(wsp) else len(want)
    w_b = wsp[i2 - 1][1] if i2 > i1 else w_a
    g_a = gsp[j1][0] if j1 < len(gsp) else len(got)
    g_b = gsp[j2 - 1][1] if j2 > j1 else g_a
    more = f" (and {len(changed) - 1} more difference(s) in this paragraph)" if len(changed) > 1 else ""
    return (f"“{show(got[g_a:g_b]) or '(nothing)'}” where “{show(want[w_a:w_b]) or '(nothing)'}” was intended, "
            f"in “{context(want, w_a, w_b)}”{more}")
