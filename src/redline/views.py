"""What a document says once its tracked changes are accepted, rejected or kept.

This reader is deliberately separate from the editing engine (apply.py): verify
uses it to check redlines made by anything, including the engine itself, so a
bug in one is not silently shared by the other.

A view is built per story (the body, each header and footer, each footnote and
endnote) as a list of paragraphs, each a list of characters carrying:

- the formatting a reader would see (direct run properties, plus the link target);
- the tracked changes kept in this view, such as an earlier reviewer's insertion;
- where the character came from: "del" when it was restored by rejecting a deletion.

Which changes are accepted, rejected or kept is up to a `decide` function, so
"reject only the changes that are new since the original" is as easy as
"accept all".
"""
from __future__ import annotations

import re
import xml.etree.ElementTree as ET
from dataclasses import dataclass, field
from typing import Callable

from .ooxml import R, W, XML_NS, Package, local, w

OBJECT = "￼"  # an image, footnote reference, equation or other non-text object
LINE_BREAK = "\n"
_XML_WS = str.maketrans({"\t": " ", "\n": " ", "\r": " "})


def shown(node: ET.Element) -> str:
    """The text Word shows for a w:t or w:delText. Tabs and line feeds typed into the
    text itself show as spaces, and without xml:space="preserve" Word drops leading
    and trailing spaces (checked against Word 16)."""
    text = (node.text or "").translate(_XML_WS)
    if node.get(f"{{{XML_NS}}}space") != "preserve":
        text = text.strip(" ")
    return text


@dataclass(frozen=True)
class Rev:
    kind: str  # ins, del, fmt (run formatting), pfmt (paragraph formatting), mark-ins, mark-del, row-ins, row-del
    author: str
    date: str

    @property
    def who(self) -> tuple[str, str]:
        return (self.author, self.date)


Decide = Callable[[Rev], str]  # "accept", "reject" or "keep"


def accept_all(rev: Rev) -> str:
    return "accept"


def reject_all(rev: Rev) -> str:
    return "reject"


def keep_all(rev: Rev) -> str:
    return "keep"


@dataclass
class Char:
    ch: str
    fmt: tuple
    marks: tuple[Rev, ...] = ()
    origin: str = ""  # "del": restored by rejecting a deletion
    rpr: ET.Element | None = None
    pstyle: str = ""


@dataclass
class Para:
    chars: list[Char] = field(default_factory=list)
    psig: tuple = ()
    marks: tuple[Rev, ...] = ()  # kept revisions on the paragraph mark, its properties and its table row
    codes: list[str] = field(default_factory=list)
    source: int = 0  # index of the first w:p it came from, in story order

    @property
    def text(self) -> str:
        return "".join(c.ch for c in self.chars)


@dataclass
class Story:
    key: str
    part: str
    blocks: list[tuple[ET.Element, tuple[Rev, ...]]]  # each w:p with the revisions on its table rows
    rels: dict

    def view(self, decide: Decide) -> list[Para]:
        return build_view(self, decide)


# -- story discovery ---------------------------------------------------------------------
def rev_of(el: ET.Element, kind: str) -> Rev:
    return Rev(kind, el.get(w("author"), ""), el.get(w("date"), ""))


def paragraphs(container: ET.Element, rows: tuple[Rev, ...] = ()):
    """Every w:p in reading order, through tables and content controls, with row revisions."""
    for child in container:
        if child.tag == w("p"):
            yield child, rows
        elif child.tag == w("tbl"):
            for tr in child.findall(w("tr")):
                row = rows
                trpr = tr.find(w("trPr"))
                if trpr is not None:
                    for tag, kind in (("ins", "row-ins"), ("del", "row-del")):
                        el = trpr.find(w(tag))
                        if el is not None:
                            row = row + (rev_of(el, kind),)
                for tc in tr.findall(w("tc")):
                    yield from paragraphs(tc, row)
                for sdt in tr.findall(w("sdt")):  # a content control around cells
                    content = sdt.find(w("sdtContent"))
                    if content is not None:
                        for tc in content.findall(w("tc")):
                            yield from paragraphs(tc, row)
        elif child.tag == w("sdt"):
            content = child.find(w("sdtContent"))
            if content is not None:
                yield from paragraphs(content, rows)
        elif child.tag in (w("customXml"), w("ins"), w("del")):
            yield from paragraphs(child, rows)


SECTION_TYPES = {"default": "", "first": ", first page", "even": ", even pages"}


def stories(pkg: Package) -> dict[str, Story]:
    main = pkg.main
    doc = pkg.xml(main)
    body = doc.find(w("body"))
    if body is None:
        raise ValueError(f"{pkg.name}: the document has no body")
    rels = pkg.rels(main)
    out = {"body": Story("body", main, list(paragraphs(body)), rels)}

    # headers and footers, named by the section and page type that use them
    sect_prs = [p.find(f"{w('pPr')}/{w('sectPr')}") for p, _ in paragraphs(body)]
    sect_prs = [s for s in sect_prs if s is not None] + [s for s in body.findall(w("sectPr"))]
    seen: set[str] = set()
    for n, sect in enumerate(sect_prs, 1):
        for ref in sect:
            kind = local(ref.tag).replace("Reference", "")
            if kind not in ("header", "footer"):
                continue
            rel = rels.get(ref.get(f"{{{R}}}id", ""))
            if rel is None or rel.external or not pkg.has(rel.target) or rel.target in seen:
                continue
            seen.add(rel.target)
            key = f"{kind} (section {n}{SECTION_TYPES.get(ref.get(w('type'), 'default'), '')})"
            root = pkg.xml(rel.target)
            out[key] = Story(key, rel.target, list(paragraphs(root)), pkg.rels(rel.target))

    # footnotes and endnotes, by id; separators are layout, not text
    for kind in ("footnotes", "endnotes"):
        for rel in pkg.related(main, kind):
            if not pkg.has(rel.target):
                continue
            root = pkg.xml(rel.target)
            note_rels = pkg.rels(rel.target)
            for note in root:
                if local(note.tag) not in ("footnote", "endnote"):
                    continue
                if note.get(w("type")) in ("separator", "continuationSeparator", "continuationNotice"):
                    continue
                key = f"{kind[:-1]} {note.get(w('id'))}"
                out[key] = Story(key, rel.target, list(paragraphs(note)), note_rels)
    return out


# -- signatures ------------------------------------------------------------------------
TOGGLES = {"b", "i", "strike", "dstrike", "caps", "smallCaps", "vanish", "specVanish", "webHidden",
           "outline", "shadow", "emboss", "imprint"}
OFF = {"0", "false", "off"}


def on(el: ET.Element) -> bool:
    return el.get(w("val"), "true") not in OFF


def rsig(rpr: ET.Element | None, link: str = "") -> tuple:
    """The run formatting a reader would notice. Language tags, proofing marks and
    revision ids are left out, because Word rewrites them freely on save."""
    props: dict[str, object] = {}
    if rpr is not None:
        for c in rpr:
            if not c.tag.startswith(f"{{{W}}}"):
                continue
            n = local(c.tag)
            val = c.get(w("val"))
            if n in TOGGLES:
                if on(c):
                    props[n] = True
            elif n == "u":
                if (val or "single") != "none":
                    props["u"] = val or "single"
            elif n == "color":
                if val and val.upper() != "AUTO":
                    props["color"] = val.upper()
            elif n == "highlight":
                if val and val != "none":
                    props["highlight"] = val
            elif n == "shd":
                fill = (c.get(w("fill")) or "").upper()
                if fill and fill != "AUTO":
                    props["shading"] = fill
            elif n == "sz":
                if val:
                    props["size"] = val
            elif n == "vertAlign":
                if val and val != "baseline":
                    props["vertAlign"] = val
            elif n == "rStyle":
                if val:
                    props["style"] = val
            elif n == "rFonts":
                font = c.get(w("ascii")) or c.get(w("hAnsi"))
                if font:
                    props["font"] = font
            elif n == "w":
                if val and val != "100":
                    props["scale"] = val
            elif n in ("position", "spacing"):
                if val and val != "0":
                    props[n] = val
    if link:
        props["link"] = link
    return tuple(sorted(props.items()))


def psig(ppr: ET.Element | None) -> tuple:
    props: dict[str, str] = {}
    if ppr is not None:
        st = ppr.find(w("pStyle"))
        if st is not None and st.get(w("val")):
            props["style"] = st.get(w("val"), "")
        num = ppr.find(w("numPr"))
        if num is not None:
            ilvl, nid = num.find(w("ilvl")), num.find(w("numId"))
            nid_v = nid.get(w("val"), "") if nid is not None else ""
            if nid_v and nid_v != "0":
                props["numbering"] = f"{nid_v}/{ilvl.get(w('val'), '0') if ilvl is not None else '0'}"
        jc = ppr.find(w("jc"))
        if jc is not None:
            v = {"left": "start", "right": "end"}.get(jc.get(w("val"), ""), jc.get(w("val"), ""))
            if v and v != "start":
                props["align"] = v
    return tuple(sorted(props.items()))


# -- building a view -------------------------------------------------------------------
@dataclass
class _Field:
    phase: str = "code"
    code: list[str] = field(default_factory=list)
    link: str = ""  # a HYPERLINK field's target: its result reads as linked text


_HYPERLINK = re.compile(r'^\s*HYPERLINK\b(?:\s+"([^"]*)"|\s+([^\s\\"]+))?(?:.*?\\l\s+"([^"]*)")?', re.IGNORECASE)


def hyperlink_target(code: str) -> str:
    """The target of a HYPERLINK field, written the way a w:hyperlink's target is,
    so the same link reads the same whichever way a file stores it (Word's Compare
    turns w:hyperlink elements into HYPERLINK fields)."""
    m = _HYPERLINK.match(code)
    if not m:
        return ""
    url = m.group(1) or m.group(2) or ""
    return url + ("#" + m.group(3) if m.group(3) else "")


class _Reader:
    def __init__(self, story: Story, decide: Decide):
        self.story = story
        self.decide = decide
        self.fields: list[_Field] = []

    def para(self, p: ET.Element, index: int) -> tuple[Para, bool]:
        """Read one w:p; the bool says whether its paragraph mark disappears in this view."""
        out = Para(source=index)
        ppr = p.find(w("pPr"))
        out.psig = psig(ppr)
        pstyle = dict(out.psig).get("style", "")
        removed = False
        marks: list[Rev] = []
        if ppr is not None:
            change = ppr.find(w("pPrChange"))
            if change is not None:
                rev = rev_of(change, "pfmt")
                d = self.decide(rev)
                if d == "reject":
                    out.psig = psig(change.find(w("pPr")))
                elif d == "keep":
                    marks.append(rev)
            mark_rpr = ppr.find(w("rPr"))
            if mark_rpr is not None:
                for tag, kind in (("ins", "mark-ins"), ("moveTo", "mark-ins"), ("del", "mark-del"), ("moveFrom", "mark-del")):
                    el = mark_rpr.find(w(tag))
                    if el is None:
                        continue
                    rev = rev_of(el, kind)
                    d = self.decide(rev)
                    if (kind == "mark-ins" and d == "reject") or (kind == "mark-del" and d == "accept"):
                        removed = True
                    elif d == "keep":
                        marks.append(rev)
        out.marks = tuple(marks)
        self._walk(p, (), "", out, pstyle)
        return out, removed

    def _walk(self, el: ET.Element, revs: tuple[Rev, ...], link: str, out: Para, pstyle: str) -> None:
        for child in el:
            tag = child.tag
            if not tag.startswith(f"{{{W}}}"):
                if local(tag) in ("oMath", "oMathPara", "AlternateContent"):
                    self._object(revs, link, out, pstyle, f"object:{local(tag)}")
                continue
            n = local(tag)
            if n in ("ins", "moveTo"):
                self._walk(child, revs + (rev_of(child, "ins"),), link, out, pstyle)
            elif n in ("del", "moveFrom"):
                self._walk(child, revs + (rev_of(child, "del"),), link, out, pstyle)
            elif n == "hyperlink":
                rid = child.get(f"{{{R}}}id")
                target = ""
                if rid:
                    rel = self.story.rels.get(rid)
                    target = rel.target if rel else f"missing:{rid}"
                if child.get(w("anchor")):
                    target += "#" + child.get(w("anchor"), "")
                self._walk(child, revs, target or link, out, pstyle)
            elif n in ("smartTag", "customXml", "dir", "bdo"):
                self._walk(child, revs, link, out, pstyle)
            elif n == "sdt":
                content = child.find(w("sdtContent"))
                if content is not None:
                    self._walk(content, revs, link, out, pstyle)
            elif n == "fldSimple":
                instr = " ".join((child.get(w("instr")) or "").split())
                target = hyperlink_target(instr)
                if not target and self._state(revs) is not None:
                    out.codes.append(instr)
                self.fields.append(_Field("result", link=target))
                self._walk(child, revs, link, out, pstyle)
                self.fields.pop()
            elif n == "r":
                self._run(child, revs, link, out, pstyle)

    def _state(self, revs: tuple[Rev, ...]):
        """None when the content is gone in this view; else (kept marks, origin)."""
        kept: list[Rev] = []
        origin = ""
        for rev in revs:
            d = self.decide(rev)
            if rev.kind == "ins":
                if d == "reject":
                    return None
                if d == "keep":
                    kept.append(rev)
            else:  # del
                if d == "accept":
                    return None
                if d == "reject":
                    origin = "del"
                else:
                    kept.append(rev)
        return tuple(kept), origin

    def _link(self, link: str) -> str:
        """The link text belongs to: the innermost HYPERLINK field around it, else the
        w:hyperlink element it sits in."""
        for f in reversed(self.fields):
            if f.link:
                return f.link
        return link

    def _code_done(self, f: _Field, out: Para, state) -> None:
        code = " ".join("".join(f.code).split())
        f.link = hyperlink_target(code)
        if not f.link and state is not None:
            out.codes.append(code)

    def _object(self, revs, link, out: Para, pstyle: str, what: str) -> None:
        state = self._state(revs)
        if state is None or (self.fields and self.fields[-1].phase == "code"):
            return
        out.chars.append(Char(OBJECT, (("object", what),) + rsig(None, self._link(link)), state[0], state[1], None, pstyle))

    def _run(self, r: ET.Element, revs, link, out: Para, pstyle: str) -> None:
        state = self._state(revs)
        rpr = r.find(w("rPr"))
        fmt_rpr = rpr
        marks: tuple[Rev, ...] = ()
        if rpr is not None:
            change = rpr.find(w("rPrChange"))
            if change is not None:
                rev = rev_of(change, "fmt")
                d = self.decide(rev)
                if d == "reject":
                    fmt_rpr = change.find(w("rPr"))
                elif d == "keep":
                    marks = (rev,)
        for c in r:
            if not c.tag.startswith(f"{{{W}}}"):
                if local(c.tag) == "AlternateContent" and state is not None:
                    self._object(revs, link, out, pstyle, "object:AlternateContent")
                continue
            n = local(c.tag)
            if n == "fldChar":
                kind = c.get(w("fldCharType"))
                if kind == "begin":
                    self.fields.append(_Field())
                elif kind == "separate" and self.fields:
                    f = self.fields[-1]
                    if f.phase == "code":
                        self._code_done(f, out, state)
                    f.phase = "result"
                elif kind == "end" and self.fields:
                    f = self.fields.pop()
                    if f.phase == "code":
                        self._code_done(f, out, state)
                continue
            fmt = rsig(fmt_rpr, self._link(link))
            if n in ("instrText", "delInstrText"):
                if self.fields and state is not None:
                    self.fields[-1].code.append(c.text or "")
                continue
            if state is None:
                continue
            if self.fields and self.fields[-1].phase == "code":
                continue
            text = None
            if n in ("t", "delText"):
                text = shown(c)
            elif n in ("tab", "ptab"):
                text = "\t"
            elif n in ("br", "cr"):
                text = LINE_BREAK
            elif n == "noBreakHyphen":
                text = "‑"
            elif n == "softHyphen":
                text = "­"
            elif n in ("drawing", "pict", "object", "sym", "embeddedObject", "contentPart", "ruby"):
                out.chars.append(Char(OBJECT, (("object", n),) + fmt, state[0] + marks, state[1], fmt_rpr, pstyle))
            elif n in ("footnoteReference", "endnoteReference"):
                ref = f"{n[:-9]}:{c.get(w('id'))}"
                out.chars.append(Char(OBJECT, (("object", ref),) + fmt, state[0] + marks, state[1], fmt_rpr, pstyle))
            if text:
                for ch in text:
                    out.chars.append(Char(ch, fmt, state[0] + marks, state[1], fmt_rpr, pstyle))


def build_view(story: Story, decide: Decide) -> list[Para]:
    reader = _Reader(story, decide)
    paras: list[Para] = []
    pending: Para | None = None
    for index, (p, rows) in enumerate(story.blocks):
        dropped = False
        row_marks: list[Rev] = []
        for rev in rows:
            d = decide(rev)
            if (rev.kind == "row-ins" and d == "reject") or (rev.kind == "row-del" and d == "accept"):
                dropped = True
            elif d == "keep":
                row_marks.append(rev)
        para, removed = reader.para(p, index)
        if dropped:
            continue
        para.marks = para.marks + tuple(row_marks)
        if pending is not None:
            para.chars = pending.chars + para.chars
            para.codes = pending.codes + para.codes
            para.source = pending.source
            pending = None
        if removed:
            pending = para
            continue
        paras.append(para)
    if pending is not None:
        paras.append(pending)
    return paras


# -- conveniences ----------------------------------------------------------------------
def texts(pkg: Package, decide: Decide = accept_all) -> dict[str, list[str]]:
    return {key: [p.text for p in story.view(decide)] for key, story in stories(pkg).items()}


def revisions(pkg: Package) -> list[tuple[str, Rev]]:
    """Every tracked change in the document stories: (part, revision)."""
    out = []
    kinds = {"ins": "ins", "moveTo": "ins", "del": "del", "moveFrom": "del", "rPrChange": "fmt", "pPrChange": "pfmt"}
    parts = {s.part for s in stories(pkg).values()}
    for part in sorted(parts):
        root = pkg.xml(part)
        parent_of = {c: p for p in root.iter() for c in p}
        for el in root.iter():
            n = local(el.tag) if el.tag.startswith(f"{{{W}}}") else ""
            if n not in kinds:
                continue
            kind = kinds[n]
            parent = parent_of.get(el)
            if kind in ("ins", "del") and parent is not None:
                if parent.tag == w("rPr"):
                    kind = "mark-" + kind
                elif parent.tag == w("trPr"):
                    kind = "row-" + kind
            out.append((part, rev_of(el, kind)))
    return out


# words, runs of spaces, single marks; a number with separators (2,000,000 or 4.5) is one word
_TOKEN = re.compile(r"\d+(?:[.,]\d+)+|\w+|\s+|[^\w\s]", re.UNICODE)


def tokens(text: str) -> list[str]:
    return _TOKEN.findall(text)


def markup(paras: list[Para]) -> list[str]:
    """CriticMarkup for a kept view: {++inserted++} and {--deleted--}."""
    lines = []
    for p in paras:
        out, state, buf = [], "", []

        def flush():
            if buf:
                s = "".join(buf)
                out.append({"ins": "{++" + s + "++}", "del": "{--" + s + "--}"}.get(state, s))
                buf.clear()

        for c in p.chars:
            kinds = {m.kind for m in c.marks}
            st = "del" if "del" in kinds else "ins" if "ins" in kinds else ""
            if st != state:
                flush()
                state = st
            buf.append(c.ch)
        flush()
        mk = {m.kind for m in p.marks}
        if "mark-ins" in mk:
            out.append("{++¶++}")
        elif "mark-del" in mk:
            out.append("{--¶--}")
        lines.append("".join(out))
    return lines
