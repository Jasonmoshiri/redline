"""Apply text edits to a .docx as Word tracked changes, word by word.

Edits are matched against the text a reader sees now (earlier tracked changes
accepted), then diffed word by word, so "thirty (30) days" -> "sixty (60) days"
becomes two small changes rather than one struck-out sentence. Runs are split
only where an edit starts or ends, deleted runs keep their formatting inside
w:del, and inserted text takes the formatting of the text it replaces or
follows.

The batch is all or nothing: every edit is matched and checked before the
document is touched, and if any edit can't be applied safely nothing is changed
(unless partial=True, which applies the rest). Edits are refused rather than
guessed at when the text occurs more than once, crosses a paragraph break, or
would change a field result, a footnote reference or another object.
"""
from __future__ import annotations

import copy
import itertools
import re
import xml.etree.ElementTree as ET
from dataclasses import dataclass, field
from datetime import datetime, timezone

from . import views
from .ooxml import PPR_ORDER, RPR_ORDER, W, XML_NS, Package, insert_ordered, local, w
from .views import OBJECT

TYPOGRAPHY = str.maketrans({
    "‘": "'", "’": "'", "‚": "'", "‛": "'", "′": "'",
    "“": '"', "”": '"', "„": '"', "‟": '"', "″": '"',
    "–": "-", "—": "-", "‒": "-", "―": "-", "‑": "-", "−": "-",
    " ": " ", " ": " ", " ": " ", " ": " ", " ": " ", " ": " ",
})
SPACE = f"{{{XML_NS}}}space"
REV_IN = {"ins", "moveTo"}
REV_OUT = {"del", "moveFrom"}
CONTAINERS = {"hyperlink", "smartTag", "customXml", "dir", "bdo"}
SUBSTANTIAL = {"r", "ins", "del", "moveTo", "moveFrom", "hyperlink", "smartTag", "sdt", "fldSimple", "customXml", "dir", "bdo"}
OBJECTS = {"drawing", "pict", "object", "sym", "embeddedObject", "contentPart", "ruby", "footnoteReference", "endnoteReference"}
VISIBLE = ("text", "object")
PARA_ID = re.compile(r"^(?:([A-Za-z]+\d*)\.)?p(\d+)$")


def norm(text: str) -> str:
    """Same length, typography folded: curly quotes, dashes and odd spaces match plain ones."""
    return text.translate(TYPOGRAPHY)


class EditError(Exception):
    """An edit list that can't be read at all."""


class Refused(Exception):
    pass


# -- the document as the engine sees it ---------------------------------------------------
@dataclass
class Atom:
    ch: str
    kind: str  # text, object, fieldchar, code, deleted
    run: ET.Element
    node: ET.Element
    off: int
    chain: tuple  # containers between the paragraph and the run
    parent: ET.Element
    field: int | None = None  # the field whose result this is (HYPERLINK fields don't count)
    fchar: str = ""
    link: int | None = None  # the HYPERLINK field this text is the visible link of


class _Flattener:
    """Stack entries are [id, phase, code so far, is-a-HYPERLINK]. A HYPERLINK field's
    result is ordinary linked text that Word never recomputes, so it stays editable."""

    def __init__(self, stack: list, ids):
        self.stack = stack
        self.ids = ids
        self.atoms: list[Atom] = []

    def para(self, p: ET.Element) -> list[Atom]:
        self.atoms = []
        self._walk(p, (), p, False, None)
        return self.atoms

    def _walk(self, el, chain, parent, deleted, simple):
        for child in el:
            tag = child.tag
            if not tag.startswith(f"{{{W}}}"):
                if local(tag) in ("oMath", "oMathPara", "AlternateContent"):
                    kind = "deleted" if deleted else "object"
                    self.atoms.append(Atom("" if deleted else OBJECT, kind, child, child, 0, chain, el, self._field(simple)))
                continue
            n = local(tag)
            if n in REV_IN or n in CONTAINERS:
                self._walk(child, chain + (child,), child, deleted, simple)
            elif n in REV_OUT:
                self._walk(child, chain + (child,), child, True, simple)
            elif n == "sdt":
                content = child.find(w("sdtContent"))
                if content is not None:
                    self._walk(content, chain + (child, content), content, deleted, simple)
            elif n == "fldSimple":
                self._walk(child, chain + (child,), child, deleted, None if _is_link_field(child) else next(self.ids))
            elif n == "r":
                self._run(child, chain, el, deleted, simple)

    def _field(self, simple):
        if simple is not None:
            return simple
        return next((s[0] for s in reversed(self.stack) if not s[3]), None)

    def _link(self):
        return next((s[0] for s in reversed(self.stack) if s[3]), None)

    def _run(self, r, chain, parent, deleted, simple):
        for c in r:
            if not c.tag.startswith(f"{{{W}}}"):
                if local(c.tag) == "AlternateContent":
                    self.atoms.append(Atom("" if deleted else OBJECT, "deleted" if deleted else "object", r, c, 0, chain, parent, self._field(simple)))
                continue
            n = local(c.tag)
            if n == "fldChar":
                kind = c.get(w("fldCharType"), "")
                if kind == "begin":
                    self.stack.append([next(self.ids), "code", [], False])
                    fid = self.stack[-1][0]
                elif kind == "separate" and self.stack:
                    top = self.stack[-1]
                    if top[1] == "code":
                        top[3] = bool(views.hyperlink_target(" ".join("".join(top[2]).split())))
                    top[1] = "result"
                    fid = top[0]
                elif kind == "end" and self.stack:
                    fid = self.stack.pop()[0]
                else:
                    fid = None
                self.atoms.append(Atom("", "fieldchar", r, c, 0, chain, parent, fid, kind))
                continue
            if n in ("instrText", "delInstrText"):
                if self.stack and self.stack[-1][1] == "code":
                    self.stack[-1][2].append(c.text or "")
                self.atoms.append(Atom("", "code", r, c, 0, chain, parent, self.stack[-1][0] if self.stack else None))
                continue
            if n == "rPr":
                continue
            if deleted:
                self.atoms.append(Atom("", "deleted", r, c, 0, chain, parent, self._field(simple)))
                continue
            if simple is None and self.stack and self.stack[-1][1] == "code":
                continue
            fid, link = self._field(simple), self._link()
            if n == "t":
                for k, ch in enumerate(c.text or ""):
                    self.atoms.append(Atom(ch, "text", r, c, k, chain, parent, fid, link=link))
            elif n in ("tab", "ptab"):
                self.atoms.append(Atom("\t", "text", r, c, 0, chain, parent, fid, link=link))
            elif n in ("br", "cr"):
                self.atoms.append(Atom("\n", "text", r, c, 0, chain, parent, fid, link=link))
            elif n == "noBreakHyphen":
                self.atoms.append(Atom("‑", "text", r, c, 0, chain, parent, fid, link=link))
            elif n == "softHyphen":
                self.atoms.append(Atom("­", "text", r, c, 0, chain, parent, fid, link=link))
            elif n in OBJECTS:
                self.atoms.append(Atom(OBJECT, "object", r, c, 0, chain, parent, fid, link=link))


@dataclass
class Paragraph:
    id: str
    story: str
    part: str
    el: ET.Element
    container: ET.Element
    stack: list  # open fields when the paragraph starts
    rows_deleted: bool
    mark_deleted: bool
    text: str = ""

    def label(self) -> str:
        return self.id


class Document:
    def __init__(self, pkg: Package):
        self.pkg = pkg
        self.paragraphs: list[Paragraph] = []
        self.by_id: dict[str, Paragraph] = {}
        self.by_story: dict[str, list[Paragraph]] = {}
        self._ids = itertools.count(1)
        found = views.stories(pkg)
        for part in {s.part for s in found.values()}:
            _normalize_text(pkg.xml(part))
        for key, story in found.items():
            short = _short(key, story.part)
            root = pkg.xml(story.part)
            parent_of = {c: p for p in root.iter() for c in p}
            stack: list = []
            items = []
            for n, (p, rows) in enumerate(story.blocks, 1):
                pid = f"p{n}" if key == "body" else f"{short}.p{n}"
                para = Paragraph(pid, key, story.part, p, parent_of.get(p, root), copy.deepcopy(stack),
                                 any(r.kind == "row-del" for r in rows), _mark_has(p, "del"))
                para.text = "".join(a.ch for a in self._flat(para, stack) if a.kind in VISIBLE)
                items.append(para)
                self.by_id[pid] = para
            self.by_story[key] = items
            self.paragraphs += items

    def _flat(self, para: Paragraph, stack: list | None = None) -> list[Atom]:
        if stack is None:
            stack = copy.deepcopy(para.stack)
        return _Flattener(stack, self._ids).para(para.el)

    def atoms(self, para: Paragraph) -> list[Atom]:
        return self._flat(para)


def _short(key: str, part: str) -> str:
    if key == "body":
        return "body"
    if key.startswith(("footnote ", "endnote ")):
        kind, nid = key.split(" ", 1)
        return f"{kind}{nid}"
    return part.rsplit("/", 1)[-1].rsplit(".", 1)[0]


def _mark_has(p: ET.Element, tag: str) -> bool:
    rpr = p.find(f"{w('pPr')}/{w('rPr')}")
    return rpr is not None and (rpr.find(w(tag)) is not None or rpr.find(w("moveFrom" if tag == "del" else "moveTo")) is not None)


# -- edits ---------------------------------------------------------------------------------
@dataclass
class Prim:
    kind: str  # del or ins
    start: int
    end: int = 0
    text: str = ""
    mode: str = ""  # for ins: "replace" (follows a deletion) or "pure"
    fmt_at: int = -1  # for ins after a deletion: the first deleted character, whose formatting the new text takes


@dataclass
class Op:
    edit: int
    para: Paragraph
    kind: str  # text, insert-after, insert-before, delete
    start: int = 0
    end: int = 0
    new: str = ""
    prims: list[Prim] = field(default_factory=list)
    mark_target: ET.Element | None = None  # for delete: the paragraph whose mark is deleted


@dataclass
class Result:
    applied: list[dict] = field(default_factory=list)
    refused: list[dict] = field(default_factory=list)
    intended: dict[str, list[str]] = field(default_factory=dict)
    changed: bool = False

    def as_dict(self) -> dict:
        return {"applied": self.applied, "refused": self.refused, "changed": self.changed}


def read_edits(data) -> tuple[list[dict], str | None]:
    """Accept {"author": ..., "edits": [...]} or a bare list."""
    author = None
    if isinstance(data, dict):
        author = data.get("author")
        data = data.get("edits")
    if not isinstance(data, list) or not data:
        raise EditError('expected a list of edits, or {"edits": [...]}')
    out = []
    for i, e in enumerate(data, 1):
        if not isinstance(e, dict):
            raise EditError(f"edit {i} is not an object")
        kinds = [k for k in ("find", "paragraph", "insert_after", "insert_before", "delete_paragraph") if k in e]
        if len(kinds) != 1:
            raise EditError(f"edit {i} needs exactly one of find, paragraph, insert_after, insert_before or delete_paragraph")
        k = kinds[0]
        if k == "find":
            if not isinstance(e.get("find"), str) or not e["find"]:
                raise EditError(f"edit {i}: find must be non-empty text")
            if not isinstance(e.get("replace"), str):
                raise EditError(f"edit {i}: replace must be text (empty to delete)")
        elif k in ("paragraph", "insert_after", "insert_before"):
            if not isinstance(e.get(k), str) or not isinstance(e.get("text"), str):
                raise EditError(f"edit {i}: {k} and text must both be text")
        elif not isinstance(e.get(k), str):
            raise EditError(f"edit {i}: delete_paragraph must be a paragraph id or text in it")
        if "occurrence" in e and (not isinstance(e["occurrence"], int) or e["occurrence"] < 1):
            raise EditError(f"edit {i}: occurrence counts from 1")
        out.append(e)
    return out, author


class Engine:
    def __init__(self, pkg: Package, author: str = "AI", date: str | None = None):
        self.pkg = pkg
        self.doc = Document(pkg)
        self.author = author
        self.date = date or datetime.now(timezone.utc).strftime("%Y-%m-%dT%H:%M:%SZ")
        self._next_id = pkg.next_revision_id()

    # -- revision elements
    def rev(self, tag: str) -> ET.Element:
        el = ET.Element(w(tag), {w("id"): str(self._next_id), w("author"): self.author, w("date"): self.date})
        self._next_id += 1
        return el

    def new_id(self) -> str:
        self._next_id += 1
        return str(self._next_id - 1)

    # -- matching
    def _find(self, i: int, e: dict) -> list[tuple[Paragraph, int, int]]:
        scope = e.get("in")
        paras = self.doc.paragraphs
        if scope:
            # a paragraph id (p12), a story (footnote 3, header (section 1)), a part (header1) or a kind (header, footnote)
            paras = [p for p in paras if scope in (p.id, p.story, _short(p.story, p.part), p.story.split(" ")[0])]
            if not paras:
                raise Refused(f'"in": no paragraph or story called {scope!r}')
        needle = norm(e["find"])
        hits = []
        for p in paras:
            hay = norm(p.text)
            at = hay.find(needle)
            while at >= 0:
                hits.append((p, at, at + len(needle)))
                at = hay.find(needle, at + len(needle))
        if not hits:
            crossing = any(needle in norm(a.text + sep + b.text) for a, b in zip(paras, paras[1:]) for sep in ("\n", " ", "\n\n", ""))
            if crossing or "\n\n" in e["find"]:
                raise Refused("the text crosses a paragraph break; edit each paragraph on its own")
            loose = " ".join(needle.lower().split())
            near = [p.id for p in paras if loose in " ".join(norm(p.text).lower().split())]
            hint = f" (it appears with different capitals or spacing in {', '.join(near[:3])})" if near else ""
            raise Refused(f"text not found: “{_short_text(e['find'])}”{hint}")
        if e.get("all"):
            return hits
        if "occurrence" in e:
            if e["occurrence"] > len(hits):
                raise Refused(f"occurrence {e['occurrence']} asked for, but the text appears {len(hits)} time(s)")
            return [hits[e["occurrence"] - 1]]
        if len(hits) > 1:
            where = ", ".join(sorted({h[0].id for h in hits}, key=_id_order)[:5])
            raise Refused(f"the text appears {len(hits)} times ({where}); add more words, \"in\", \"occurrence\" or \"all\": true")
        return hits

    def _para(self, ref: str) -> Paragraph:
        if PARA_ID.match(ref):
            if ref not in self.doc.by_id:
                raise Refused(f"no paragraph {ref}")
            return self.doc.by_id[ref]
        hits = [p for p in self.doc.paragraphs if norm(ref) in norm(p.text)]
        if not hits:
            raise Refused(f"no paragraph contains “{_short_text(ref)}”")
        if len(hits) > 1:
            raise Refused(f"{len(hits)} paragraphs contain “{_short_text(ref)}” ({', '.join(h.id for h in hits[:5])}); use a paragraph id")
        return hits[0]

    def resolve(self, edits: list[dict]) -> tuple[list[Op], list[dict]]:
        ops: list[Op] = []
        refused: list[dict] = []
        for i, e in enumerate(edits, 1):
            try:
                mine: list[Op] = []
                if "find" in e:
                    for para, a, b in self._find(i, e):
                        mine.append(Op(i, para, "text", a, b, e["replace"]))
                elif "paragraph" in e:
                    if not PARA_ID.match(e["paragraph"]):
                        raise Refused('"paragraph" takes a paragraph id such as p12; to match by text use "find"')
                    para = self._para(e["paragraph"])
                    mine.append(Op(i, para, "text", 0, len(para.text), e["text"]))
                elif "insert_after" in e or "insert_before" in e:
                    where = "insert_after" if "insert_after" in e else "insert_before"
                    para = self._para(e[where])
                    if OBJECT in e["text"]:
                        raise Refused("new paragraphs can't contain objects (U+FFFC)")
                    mine.append(Op(i, para, where.replace("_", "-"), new=e["text"]))
                else:
                    para = self._para(e["delete_paragraph"])
                    mine.append(Op(i, para, "delete", 0, len(para.text)))
                for op in mine:
                    self._plan(op)
                ops += mine
            except Refused as r:
                refused.append({"edit": i, "reason": str(r)})
        refused += self._conflicts(ops)
        bad = {r["edit"] for r in refused}
        return [op for op in ops if op.edit not in bad], refused

    def _plan(self, op: Op) -> None:
        """Work out the word-level changes and check every one is safe, before touching anything."""
        para = op.para
        if op.kind in ("insert-after", "insert-before"):
            if para.rows_deleted:
                raise Refused(f"{para.id} is in a table row that is already deleted")
            return
        atoms = [a for a in self.doc.atoms(para) if a.kind in VISIBLE]
        if op.kind == "delete":
            if para.mark_deleted:
                raise Refused(f"{para.id} is already deleted")
            op.mark_target = self._mark_target(op.para)
            op.prims = [Prim("del", 0, len(para.text))] if para.text else []
        else:
            if OBJECT in op.new and op.new.count(OBJECT) != para.text[op.start:op.end].count(OBJECT):
                raise Refused("the new text adds or drops an object marker (U+FFFC); objects can't be edited this way")
            op.prims = diff(para.text[op.start:op.end], op.new, op.start)
            if not op.prims:
                return
        for pr in op.prims:
            if pr.kind == "del":
                for a in atoms[pr.start:pr.end]:
                    if a.kind == "object":
                        raise Refused(f"{para.id}: the change would delete a footnote reference, image or other object; do that in Word")
                    if a.field is not None:
                        raise Refused(f"{para.id}: the change touches the result of a field (a cross-reference, date, page number or similar), which Word would overwrite; edit the field in Word")
            else:
                if OBJECT in pr.text:
                    raise Refused(f"{para.id}: the new text contains an object marker (U+FFFC)")
                left = atoms[pr.start - 1] if pr.start > 0 else None
                right = atoms[pr.start] if pr.start < len(atoms) else None
                if pr.mode == "pure" and left is not None and right is not None and left.field is not None and left.field == right.field:
                    raise Refused(f"{para.id}: the new text would go inside a field result, which Word would overwrite")

    def _mark_target(self, para: Paragraph) -> ET.Element:
        """Deleting a paragraph deletes its mark, so it folds into the next paragraph; the
        last paragraph of a cell, note or header folds the previous one into it instead."""
        sibs = list(para.container)
        k = sibs.index(para.el)
        nxt = next((s for s in sibs[k + 1:] if local(s.tag) in ("p", "tbl", "sdt")), None)
        prev = next((s for s in reversed(sibs[:k]) if local(s.tag) in ("p", "tbl", "sdt")), None)
        if nxt is not None and nxt.tag == w("p"):
            return para.el
        if prev is not None and prev.tag == w("p") and not _mark_has(prev, "del") and prev.find(f"{w('pPr')}/{w('sectPr')}") is None:
            return prev
        raise Refused(f"{para.id} is the last paragraph of its table cell, note or header and can't be removed; delete its text with a find edit instead")

    def _conflicts(self, ops: list[Op]) -> list[dict]:
        out = []
        by_para: dict[int, list[Op]] = {}
        for op in ops:
            by_para.setdefault(id(op.para.el), []).append(op)
        for group in by_para.values():
            deletes = [o for o in group if o.kind == "delete"]
            texts = sorted((o for o in group if o.kind == "text"), key=lambda o: (o.start, o.end))
            for d in deletes:
                for o in group:
                    if o is not d and o.kind in ("text", "delete", "insert-after") and o.edit != d.edit:
                        out.append({"edit": o.edit, "reason": f"{d.para.id} is also deleted by edit {d.edit}"})
            for a, b in zip(texts, texts[1:]):
                if b.start < a.end and a.edit != b.edit:
                    out.append({"edit": b.edit, "reason": f"overlaps edit {a.edit} in {a.para.id}"})
        return out

    # -- applying
    def apply(self, edits: list[dict], partial: bool = False) -> Result:
        ops, refused = self.resolve(edits)
        result = Result(refused=refused)
        if refused and not partial:
            return result
        touched: set[str] = set()
        # inline changes, right to left within each paragraph
        by_para: dict[int, list[Prim]] = {}
        paras: dict[int, Paragraph] = {}
        for op in ops:
            if op.kind in ("text", "delete"):
                by_para.setdefault(id(op.para.el), []).extend(op.prims)
                paras[id(op.para.el)] = op.para
        for key, prims in by_para.items():
            para = paras[key]
            for pr in sorted(prims, key=_order, reverse=True):
                if pr.kind == "ins":
                    self._insert(para, pr)
                else:
                    self._delete(para, pr.start, pr.end)
            touched.add(para.part)
        # paragraph marks and new paragraphs
        for op in ops:
            if op.kind == "delete":
                self._mark(op.mark_target, "del")
                touched.add(op.para.part)
        after: dict[int, list[Op]] = {}
        for op in ops:
            if op.kind == "insert-after":
                after.setdefault(id(op.para.el), []).append(op)
            elif op.kind == "insert-before":
                self._new_paragraphs(op.para, [op], before=True)
                touched.add(op.para.part)
        for group in after.values():
            self._new_paragraphs(group[0].para, group, before=False)
            touched.add(group[0].para.part)
        for part in touched:
            self.pkg.touch(part)
        result.changed = bool(ops)
        result.applied = [self._describe(op) for op in ops]
        result.intended = self._intended(ops)
        return result

    def _describe(self, op: Op) -> dict:
        if op.kind == "text":
            return {"edit": op.edit, "paragraph": op.para.id, "before": op.para.text[op.start:op.end], "after": op.new,
                    "changes": len(op.prims)}
        if op.kind == "delete":
            return {"edit": op.edit, "paragraph": op.para.id, "deleted_paragraph": op.para.text}
        return {"edit": op.edit, "paragraph": op.para.id, op.kind.replace("-", "_"): op.new}

    def _intended(self, ops: list[Op]) -> dict[str, list[str]]:
        """What accepting every change should give, worked out on plain strings."""
        new_text: dict[int, str] = {}
        deleted: set[int] = set()  # paragraphs whose mark goes when changes are accepted
        for op in ops:
            if op.kind == "delete":
                deleted.add(id(op.mark_target))
        for op in ops:
            if op.kind in ("text", "delete"):
                key = id(op.para.el)
                new_text.setdefault(key, op.para.text)
        prim_by: dict[int, list[Prim]] = {}
        for op in ops:
            if op.kind in ("text", "delete"):
                prim_by.setdefault(id(op.para.el), []).extend(op.prims)
        for key, prims in prim_by.items():
            s = new_text[key]
            for pr in sorted(prims, key=_order, reverse=True):
                s = s[:pr.start] + pr.text + s[pr.start:] if pr.kind == "ins" else s[:pr.start] + s[pr.end:]
            new_text[key] = s
        out: dict[str, list[str]] = {}
        for key, items in self.doc.by_story.items():
            entries: list[tuple[str, bool]] = []
            for para in items:
                k = id(para.el)
                befores = [op.new for op in ops if op.kind == "insert-before" and op.para is para]
                afters = [op.new for op in ops if op.kind == "insert-after" and op.para is para]
                entries += [(t, False) for t in befores]
                if not para.rows_deleted:
                    entries.append((new_text.get(k, para.text), para.mark_deleted or k in deleted))
                entries += [(t, False) for t in afters]
            merged, pending = [], None
            for text, gone in entries:
                if pending is not None:
                    text, pending = pending + text, None
                if gone:
                    pending = text
                    continue
                merged.append(text)
            if pending is not None:
                merged.append(pending)
            out[key] = merged
        return out

    # -- the XML work
    def _atoms(self, para: Paragraph) -> tuple[list[Atom], list[Atom]]:
        atoms = self.doc.atoms(para)
        return atoms, [a for a in atoms if a.kind in VISIBLE]

    def _split(self, atom: Atom, after: bool) -> None:
        """Split the atom's run so the atom starts it (after=False) or ends it (after=True)."""
        run, node = atom.run, atom.node
        if run is node:  # a paragraph-level object such as an equation: nothing to split
            return
        kids = list(run)
        at = kids.index(node)
        if node.tag == w("t"):
            text = node.text or ""
            cut = atom.off + (1 if after else 0)
            if 0 < cut < len(text):
                tail = ET.Element(node.tag, dict(node.attrib))
                tail.text = text[cut:]
                node.text = text[:cut]
                _preserve(node)
                _preserve(tail)
                run.insert(at + 1, tail)
                kids = list(run)
                at = at + 1
            elif cut >= len(text):
                at = at + 1
        elif after:
            at = at + 1
        content_start = 1 if kids and kids[0].tag == w("rPr") else 0
        if at <= content_start or at >= len(kids):
            return
        new_run = ET.Element(run.tag, {k: v for k, v in run.attrib.items()})
        if content_start:
            new_run.append(self._copy_rpr(kids[0]))
        for c in kids[at:]:
            run.remove(c)
            new_run.append(c)
        parent = atom.parent
        parent.insert(list(parent).index(run) + 1, new_run)

    def _copy_rpr(self, rpr: ET.Element) -> ET.Element:
        """Run properties for the second half of a split run. An earlier tracked formatting
        change goes with both halves, and each half needs its own revision id."""
        out = copy.deepcopy(rpr)
        for el in out.iter(w("rPrChange")):
            el.set(w("id"), self.new_id())
        return out

    def _delete(self, para: Paragraph, start: int, end: int) -> None:
        if end <= start:
            return
        _, vis = self._atoms(para)
        self._split(vis[end - 1], after=True)
        _, vis = self._atoms(para)
        self._split(vis[start], after=False)
        _, vis = self._atoms(para)
        runs: list[tuple[ET.Element, ET.Element]] = []
        for a in vis[start:end]:
            if not runs or runs[-1][0] is not a.run:
                runs.append((a.run, a.parent))
        groups: list[tuple[ET.Element, list[ET.Element]]] = []
        for run, parent in runs:
            if groups and groups[-1][0] is parent and _adjacent(parent, groups[-1][1][-1], run):
                groups[-1][1].append(run)
            else:
                groups.append((parent, [run]))
        for parent, rs in groups:
            kids = list(parent)
            first, last = kids.index(rs[0]), kids.index(rs[-1])
            wrapper = self.rev("del")
            moving = kids[first:last + 1]
            for el in moving:
                parent.remove(el)
                wrapper.append(el)
                if el.tag == w("r"):
                    _to_deleted(el)
            parent.insert(first, wrapper)

    def _insert(self, para: Paragraph, pr: Prim) -> None:
        atoms, vis = self._atoms(para)
        pos = pr.start
        left = vis[pos - 1] if pos > 0 else None
        right = vis[pos] if pos < len(vis) else None
        if pr.mode == "replace":
            source = vis[pr.fmt_at] if 0 <= pr.fmt_at < len(vis) else left
        else:
            source = left if left is not None else right
        rpr = source.run.find(w("rPr")) if source is not None and source.run.tag == w("r") else None
        if pr.mode == "replace" and source is not None and self._into_link(atoms, source, left, pr.text, rpr):
            return
        if left is None:
            new = self._ins_element(pr.text, rpr, drop_style=bool(source and (_in_link(source.chain) or source.link)), pure=True)
            if right is None:
                para.el.append(new)
                return
            target = right
            for fid in (right.link, right.field):
                if fid is not None:
                    begin = _fieldchar(atoms, fid, "begin")
                    target = begin or target
            top = target.chain[0] if target.chain else target.run
            para.el.insert(list(para.el).index(top), new)
            return
        anchor = left
        leaves_link = pr.mode == "pure" and left.link is not None and (right is None or right.link != left.link)
        if leaves_link:
            anchor = _fieldchar(atoms, left.link, "end") or anchor
        elif pr.mode == "pure" and left.field is not None and (right is None or right.field != left.field):
            anchor = _fieldchar(atoms, left.field, "end") or anchor
        outside: ET.Element | None = None  # a w:hyperlink the new text must not join
        if pr.mode == "replace" and source is not None:
            near = _link_of(left)
            if near is not None and near != _link_of(source):
                if near[0] == "field":
                    anchor = _fieldchar(atoms, near[1], "end") or anchor
                else:
                    outside = near[1]
        if anchor.kind in VISIBLE:
            self._split(anchor, after=True)
        else:
            self._split_after_node(anchor)
        if pr.mode == "replace":
            chain = anchor.chain
            if outside is not None and outside in chain:
                chain = chain[:chain.index(outside)]
            level = _cut_at_revision(chain)
        else:
            shared = []
            for x, y in zip(anchor.chain, right.chain if right is not None else ()):
                if x is not y:
                    break
                shared.append(x)
            level = _cut_at_revision(tuple(shared))
        new = self._ins_element(pr.text, rpr, drop_style=bool(source and ((_in_link(source.chain) and not _in_link(level))
                                                                        or leaves_link)),
                                pure=pr.mode == "pure")
        path = anchor.chain[len(level):] + (anchor.run,)
        for d in range(len(path) - 2, -1, -1):
            box, child = path[d], path[d + 1]
            kids = list(box)
            tail = kids[kids.index(child) + 1:]
            if not any(local(t.tag) in SUBSTANTIAL for t in tail):
                continue
            if local(box.tag) in ("sdt", "sdtContent"):
                raise Refused(f"{para.id}: the insertion would split a content control")
            clone = ET.Element(box.tag, dict(box.attrib))
            if w("id") in clone.attrib:
                clone.set(w("id"), self.new_id())
            for t in tail:
                box.remove(t)
                clone.append(t)
            holder = path[d - 1] if d > 0 else (level[-1] if level else para.el)
            holder.insert(list(holder).index(box) + 1, clone)
        container = level[-1] if level else para.el
        top = path[0]
        container.insert(list(container).index(top) + 1, new)

    def _into_link(self, atoms: list[Atom], source: Atom, left: Atom | None, text: str, rpr) -> bool:
        """A replacement that starts a link's text goes inside the link, so the new
        words stay linked (otherwise they would land just before it, unlinked)."""
        home = _link_of(source)
        if home is None or (left is not None and _link_of(left) == home):
            return False
        new = self._ins_element(text, rpr, drop_style=False, pure=False)
        if home[0] == "field":
            sep = _fieldchar(atoms, home[1], "separate")
            if sep is None:
                return False
            self._split_after_node(sep)
            sep.parent.insert(list(sep.parent).index(sep.run) + 1, new)
        else:
            home[1].insert(0, new)
        return True

    def _split_after_node(self, atom: Atom) -> None:
        """Split after a zero-width node such as a field's end marker."""
        run = atom.run
        kids = list(run)
        at = kids.index(atom.node) + 1
        if at >= len(kids):
            return
        new_run = ET.Element(run.tag, dict(run.attrib))
        if kids and kids[0].tag == w("rPr"):
            new_run.append(self._copy_rpr(kids[0]))
        for c in kids[at:]:
            run.remove(c)
            new_run.append(c)
        atom.parent.insert(list(atom.parent).index(run) + 1, new_run)

    def _ins_element(self, text: str, rpr, drop_style: bool, pure: bool) -> ET.Element:
        ins = self.rev("ins")
        run = ET.SubElement(ins, w("r"))
        if rpr is not None:
            new_rpr = copy.deepcopy(rpr)
            for c in list(new_rpr):
                n = local(c.tag)
                if n in ("rPrChange", "ins", "del", "moveFrom", "moveTo") or (drop_style and n == "rStyle") or (pure and n in ("vanish", "specVanish", "webHidden")):
                    new_rpr.remove(c)
            if len(new_rpr):
                run.append(new_rpr)
        for piece in re.split(r"([\t\n])", text):
            if piece == "\t":
                ET.SubElement(run, w("tab"))
            elif piece == "\n":
                ET.SubElement(run, w("br"))
            elif piece:
                t = ET.SubElement(run, w("t"))
                t.text = piece
                _preserve(t)
        return ins

    def _mark(self, p: ET.Element, tag: str) -> None:
        ppr = p.find(w("pPr"))
        if ppr is None:
            ppr = ET.Element(w("pPr"))
            p.insert(0, ppr)
        rpr = ppr.find(w("rPr"))
        if rpr is None:
            rpr = insert_ordered(ppr, ET.Element(w("rPr")), PPR_ORDER)
        insert_ordered(rpr, self.rev(tag), RPR_ORDER)

    def _new_paragraphs(self, anchor: Paragraph, ops: list[Op], before: bool) -> None:
        sibs = list(anchor.container)
        k = sibs.index(anchor.el)
        last_vis = [a for a in self.doc.atoms(anchor) if a.kind == "text" and a.run.tag == w("r")]
        rpr = last_vis[-1].run.find(w("rPr")) if last_vis else None
        if before:
            p = self._paragraph(anchor.el, ops[0].new, rpr, mark=True)
            anchor.container.insert(k, p)
            return
        nxt = next((s for s in sibs[k + 1:] if local(s.tag) in ("p", "tbl", "sdt")), None)
        has_sect = anchor.el.find(f"{w('pPr')}/{w('sectPr')}") is not None
        follow_p = nxt is not None and nxt.tag == w("p")
        clean_mark = not (_mark_has(anchor.el, "ins") or _mark_has(anchor.el, "del"))
        if follow_p or has_sect or not clean_mark:
            # every new paragraph carries its own inserted mark; rejecting folds it into the next one
            at = k + 1
            for op in ops:
                anchor.container.insert(at, self._paragraph(anchor.el, op.new, rpr, mark=True))
                at += 1
            return
        # the anchor ends its container: its own mark becomes the inserted one, and the
        # last new paragraph inherits the anchor's original mark
        self._mark(anchor.el, "ins")
        at = k + 1
        for n, op in enumerate(ops):
            anchor.container.insert(at, self._paragraph(anchor.el, op.new, rpr, mark=n < len(ops) - 1))
            at += 1

    def _paragraph(self, template: ET.Element, text: str, rpr, mark: bool) -> ET.Element:
        p = ET.Element(w("p"))
        tppr = template.find(w("pPr"))
        if tppr is not None:
            ppr = copy.deepcopy(tppr)
            for c in list(ppr):
                if local(c.tag) in ("sectPr", "pPrChange"):
                    ppr.remove(c)
            mrpr = ppr.find(w("rPr"))
            if mrpr is not None:
                for c in list(mrpr):
                    if local(c.tag) in ("ins", "del", "moveFrom", "moveTo", "rPrChange"):
                        mrpr.remove(c)
                if not len(mrpr):
                    ppr.remove(mrpr)
            if len(ppr):
                p.append(ppr)
        if mark:
            self._mark(p, "ins")
        if text:
            p.append(self._ins_element(text, rpr, drop_style=False, pure=True))
        return p


def _order(p: Prim) -> tuple[int, int]:
    """Right to left. At one position a deletion runs before an insertion, so a new
    insertion is never swallowed by a deletion that starts where it lands; inside
    one change the insertion (at the end of the deleted words) runs first anyway."""
    return (p.start, 1 if p.kind == "del" else 0)


def _normalize_text(root: ET.Element) -> None:
    """Store text the way Word shows it (see views.shown), so splitting a run never
    turns a space Word ignored into one it shows. A part is only rewritten when an
    edit lands in it, and this changes nothing Word displays."""
    for tag in (w("t"), w("delText")):
        for el in root.iter(tag):
            text = views.shown(el)
            if text != (el.text or ""):
                el.text = text
                _preserve(el)


def _preserve(t: ET.Element) -> None:
    text = t.text or ""
    if text != text.strip() or "  " in text:
        t.set(SPACE, "preserve")
    elif SPACE in t.attrib:
        del t.attrib[SPACE]


def _to_deleted(run: ET.Element) -> None:
    for c in run:
        if c.tag == w("t"):
            c.tag = w("delText")
        elif c.tag == w("instrText"):
            c.tag = w("delInstrText")


def _adjacent(parent: ET.Element, a: ET.Element, b: ET.Element) -> bool:
    kids = list(parent)
    i, j = kids.index(a), kids.index(b)
    return j > i and all(local(k.tag) == "proofErr" for k in kids[i + 1:j])


def _cut_at_revision(chain: tuple) -> tuple:
    for k, el in enumerate(chain):
        n = local(el.tag)
        if n in REV_IN or n in REV_OUT or (n == "fldSimple" and not _is_link_field(el)):
            return chain[:k]
    return chain


def _is_link_field(el: ET.Element) -> bool:
    return bool(views.hyperlink_target(" ".join((el.get(w("instr")) or "").split())))


def _is_link_box(el: ET.Element) -> bool:
    n = local(el.tag)
    return n == "hyperlink" or (n == "fldSimple" and _is_link_field(el))


def _in_link(chain) -> bool:
    return any(_is_link_box(el) for el in chain)


def _link_of(atom: Atom | None):
    """Which link an atom's text belongs to: ("field", id) for a HYPERLINK field,
    ("box", element) for a w:hyperlink or a simple HYPERLINK field, else None."""
    if atom is None:
        return None
    if atom.link is not None:
        return ("field", atom.link)
    box = next((el for el in reversed(atom.chain) if _is_link_box(el)), None)
    return ("box", box) if box is not None else None


def _fieldchar(atoms: list[Atom], fid: int, kind: str) -> Atom | None:
    return next((a for a in atoms if a.kind == "fieldchar" and a.field == fid and a.fchar == kind), None)


def _short_text(text: str, n: int = 60) -> str:
    text = " ".join(text.split())
    return text if len(text) <= n else text[: n - 1] + "…"


def _id_order(pid: str):
    m = PARA_ID.match(pid)
    return (m.group(1) or "", int(m.group(2))) if m else (pid, 0)


# -- word diff ------------------------------------------------------------------------------
def diff(old: str, new: str, base: int = 0) -> list[Prim]:
    """Word-level changes from old to new, as deletions and insertions at positions in old.

    Tokens are compared with typography folded, so a straight quote in the edit
    matches a curly one in the document and the document's character is kept.
    One space between two changed words joins them into one change, the way a
    person would mark it up.
    """
    import difflib

    a, b = views.tokens(old), views.tokens(new)
    sm = difflib.SequenceMatcher(None, [norm(t) for t in a], [norm(t) for t in b], autojunk=False)
    starts_a = [0]
    for t in a:
        starts_a.append(starts_a[-1] + len(t))
    starts_b = [0]
    for t in b:
        starts_b.append(starts_b[-1] + len(t))
    regions: list[list[int]] = []
    glue = False  # the last equal stretch was one space between two changes
    for tag, i1, i2, j1, j2 in sm.get_opcodes():
        if tag == "equal":
            glue = bool(regions) and i2 - i1 == 1 and not a[i1].strip()
            continue
        if glue:
            regions[-1][1], regions[-1][3] = i2, j2
        else:
            regions.append([i1, i2, j1, j2])
        glue = False
    prims: list[Prim] = []
    for i1, i2, j1, j2 in regions:
        oa, ob = starts_a[i1], starts_a[i2]
        text = new[starts_b[j1]:starts_b[j2]]
        if ob > oa:
            prims.append(Prim("del", base + oa, base + ob))
        if text:
            prims.append(Prim("ins", base + ob, text=text, mode="replace" if ob > oa else "pure",
                              fmt_at=base + oa if ob > oa else -1))
    return prims


def apply_edits(pkg: Package, edits, author: str | None = None, date: str | None = None, partial: bool = False) -> Result:
    items, file_author = read_edits(edits)
    engine = Engine(pkg, author or file_author or "AI", date)
    return engine.apply(items, partial=partial)
