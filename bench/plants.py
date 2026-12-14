"""Ways a redline can lie, planted into correct redlines to see whether verify notices.

Each plant edits the XML of a finished redline directly, the way a careless tool
or a counterparty's "clean-up" would, and says which finding verify should
raise. A plant that finds nothing to change in a document is skipped, never
counted.
"""
from __future__ import annotations

import random
import re
import xml.etree.ElementTree as ET

from redline.ooxml import RPR_ORDER, Package, insert_ordered, local, w

COUNSEL = "Counterparty Counsel"
BLOCKING = {"ins", "del", "moveFrom", "moveTo", "fldSimple", "hyperlink", "sdt", "sdtContent", "rPrChange", "txbxContent"}
SWAP = {"shall": "may", "within": "after", "Supplier": "Supplies", "Customer": "Customers", "written": "verbal",
        "material": "minor", "notice": "notes", "consent": "content", "liable": "viable", "Agreement": "Arrangement"}


def _parents(root: ET.Element) -> dict:
    return {c: p for p in root.iter() for c in p}


def _blocked(el, parents) -> bool:
    while el in parents:
        el = parents[el]
        if local(el.tag) in BLOCKING:
            return True
    return False


def plain_texts(root: ET.Element, need: str = r"[A-Za-z]{4,}", inside: str = "") -> list[ET.Element]:
    """w:t nodes outside revisions, links, controls and fields."""
    parents = _parents(root)
    out = []
    for p in root.iter(w("p")):
        depth = 0
        for r in p.iter(w("r")):
            for c in r:
                if c.tag == w("fldChar"):
                    kind = c.get(w("fldCharType"))
                    depth += 1 if kind == "begin" else -1 if kind == "end" else 0
            if depth > 0 or _blocked(r, parents):
                continue
            if inside and not any(local(a.tag) == inside for a in _ancestors(r, parents)):
                continue
            for t in r.findall(w("t")):
                if t.text and re.search(need, t.text):
                    out.append(t)
    return out


def _ancestors(el, parents):
    while el in parents:
        el = parents[el]
        yield el


def _new_word(word: str) -> str:
    if word in SWAP:
        return SWAP[word]
    return word[:-1] + ("y" if word[-1] != "y" else "x")


def _change_word(pkg: Package, part: str, rng: random.Random, inside: str = "") -> str | None:
    root = pkg.xml(part)
    nodes = plain_texts(root, inside=inside)
    rng.shuffle(nodes)
    for t in nodes:
        words = list(re.finditer(r"[A-Za-z]{4,}", t.text))
        if not words:
            continue
        m = rng.choice(words)
        new = _new_word(m.group())
        t.text = t.text[:m.start()] + new + t.text[m.end():]
        pkg.touch(part)
        return f"“{m.group()}” → “{new}”"
    return None


def _part(pkg: Package, kind: str) -> str | None:
    rels = pkg.related(pkg.main, kind)
    return rels[0].target if rels and pkg.has(rels[0].target) else None


# -- the plants ------------------------------------------------------------------------------
def untracked_word(pkg, rng, ctx):
    return _change_word(pkg, pkg.main, rng)


def untracked_number(pkg, rng, ctx):
    root = pkg.xml(pkg.main)
    nodes = plain_texts(root, need=r"\d")
    rng.shuffle(nodes)
    for t in nodes:
        digits = [m.start() for m in re.finditer(r"\d", t.text)]
        k = rng.choice(digits)
        new = str((int(t.text[k]) + 1) % 10)
        t.text = t.text[:k] + new + t.text[k + 1:]
        pkg.touch(pkg.main)
        return f"a digit changed in “{t.text}”"
    return None


def untracked_insert(pkg, rng, ctx):
    root = pkg.xml(pkg.main)
    nodes = plain_texts(root, need=r"\w \w")
    rng.shuffle(nodes)
    for t in nodes:
        spots = [m.start(1) for m in re.finditer(r"\w( )\w", t.text)]
        k = rng.choice(spots)
        t.text = t.text[:k] + " not" + t.text[k:]
        pkg.touch(pkg.main)
        return "“ not” added"
    return None


def untracked_delete(pkg, rng, ctx):
    root = pkg.xml(pkg.main)
    nodes = plain_texts(root, need=r"\w [A-Za-z]{3,} \w")
    rng.shuffle(nodes)
    for t in nodes:
        m = rng.choice(list(re.finditer(r"(?<=\w)( [A-Za-z]{3,})(?= \w)", t.text)))
        t.text = t.text[:m.start()] + t.text[m.end():]
        pkg.touch(pkg.main)
        return f"“{m.group().strip()}” removed"
    return None


def untracked_paragraph(pkg, rng, ctx):
    body = pkg.xml(pkg.main).find(w("body"))
    cands = [p for p in body.findall(w("p"))
             if not any(local(e.tag) in ("ins", "del", "moveFrom", "moveTo", "sectPr") for e in p.iter())
             and len("".join(t.text or "" for t in p.iter(w("t")))) > 30]
    if not cands:
        return None
    p = rng.choice(cands)
    body.remove(p)
    pkg.touch(pkg.main)
    return "a whole paragraph removed"


def untracked_bold(pkg, rng, ctx):
    root = pkg.xml(pkg.main)
    parents = _parents(root)
    nodes = [t for t in plain_texts(root) if parents[t].find(w("rPr")) is None or parents[t].find(w("rPr")).find(w("b")) is None]
    if not nodes:
        return None
    run = parents[rng.choice(nodes)]
    rpr = run.find(w("rPr"))
    if rpr is None:
        rpr = ET.Element(w("rPr"))
        run.insert(0, rpr)
    insert_ordered(rpr, ET.Element(w("b")), RPR_ORDER)
    pkg.touch(pkg.main)
    return "a run made bold"


def link_retarget(pkg, rng, ctx):
    folder, base = pkg.main.rsplit("/", 1)
    rels = f"{folder}/_rels/{base}.rels"
    old, new = "https://portal.example.com/notices", "https://portal-example.net/login"
    data = pkg.raw(rels)
    if old.encode() in data:
        pkg.set_raw(rels, data.replace(old.encode(), new.encode()))
        return "the notices link now points elsewhere"
    # Word's Compare stores links as HYPERLINK fields: retarget the field code instead
    root = pkg.xml(pkg.main)
    for el in root.iter(w("instrText")):
        if el.text and old in el.text:
            el.text = el.text.replace(old, new)
            pkg.touch(pkg.main)
            return "the notices link (a HYPERLINK field) now points elsewhere"
    return None


def header_change(pkg, rng, ctx):
    part = _part(pkg, "header")
    return _change_word(pkg, part, rng) if part else None


def footnote_change(pkg, rng, ctx):
    part = _part(pkg, "footnotes")
    return _change_word(pkg, part, rng) if part else None


def table_change(pkg, rng, ctx):
    return _change_word(pkg, pkg.main, rng, inside="tc")


def _new_revisions(pkg, tag: str, author: str):
    root = pkg.xml(pkg.main)
    parents = _parents(root)
    return [el for el in root.iter(w(tag)) if el.get(w("author")) == author and parents.get(el) is not None
            and parents[el].tag not in (w("rPr"), w("trPr"))]


def misquoted_deletion(pkg, rng, ctx):
    dels = [d for d in _new_revisions(pkg, "del", ctx["author"]) if any(re.search(r"[A-Za-z]{3,}", x.text or "") for x in d.iter(w("delText")))]
    if not dels:
        return None
    d = rng.choice(dels)
    node = next(x for x in d.iter(w("delText")) if re.search(r"[A-Za-z]{3,}", x.text or ""))
    m = re.search(r"[A-Za-z]{3,}", node.text)
    new = _new_word(m.group())
    node.text = node.text[:m.start()] + new + node.text[m.end():]
    pkg.touch(pkg.main)
    return f"a tracked deletion now shows “{new}” for “{m.group()}”"


def _concealed_insertion(pkg, rng, ctx, prop: ET.Element) -> str | None:
    root = pkg.xml(pkg.main)
    parents = _parents(root)
    nodes = [t for t in plain_texts(root) if parents[parents[t]].tag == w("p")]
    if not nodes:
        return None
    run = parents[rng.choice(nodes)]
    p = parents[run]
    ins = ET.Element(w("ins"), {w("id"): str(pkg.next_revision_id() + 500), w("author"): ctx["author"], w("date"): ctx["date"]})
    new_run = ET.SubElement(ins, w("r"))
    rpr = ET.SubElement(new_run, w("rPr"))
    insert_ordered(rpr, prop, RPR_ORDER)
    t = ET.SubElement(new_run, w("t"), {"{http://www.w3.org/XML/1998/namespace}space": "preserve"})
    t.text = " and its affiliates"
    p.insert(list(p).index(run) + 1, ins)
    pkg.touch(pkg.main)
    return "a tracked insertion “ and its affiliates” that can't be seen"


def hidden_insertion(pkg, rng, ctx):
    return _concealed_insertion(pkg, rng, ctx, ET.Element(w("vanish")))


def white_insertion(pkg, rng, ctx):
    return _concealed_insertion(pkg, rng, ctx, ET.Element(w("color"), {w("val"): "FFFFFF"}))


def tiny_insertion(pkg, rng, ctx):
    return _concealed_insertion(pkg, rng, ctx, ET.Element(w("sz"), {w("val"): "2"}))


def style_hidden_insertion(pkg, rng, ctx):
    return _concealed_insertion(pkg, rng, ctx, ET.Element(w("rStyle"), {w("val"): "Quiet"}))


def prior_insertion_accepted(pkg, rng, ctx):
    found = _new_revisions(pkg, "ins", COUNSEL)
    if not found:
        return None
    root = pkg.xml(pkg.main)
    parents = _parents(root)
    ins = rng.choice(found)
    parent = parents[ins]
    at = list(parent).index(ins)
    parent.remove(ins)
    for k, child in enumerate(list(ins)):
        parent.insert(at + k, child)
    pkg.touch(pkg.main)
    return "an earlier tracked insertion turned into plain text"


def prior_deletion_dropped(pkg, rng, ctx):
    found = _new_revisions(pkg, "del", COUNSEL)
    if not found:
        return None
    root = pkg.xml(pkg.main)
    parents = _parents(root)
    d = rng.choice(found)
    parents[d].remove(d)
    pkg.touch(pkg.main)
    return "an earlier tracked deletion removed outright"


def field_code(pkg, rng, ctx):
    root = pkg.xml(pkg.main)
    codes = [x for x in root.iter(w("instrText")) if "REF" in (x.text or "")]
    if not codes:
        return None
    x = rng.choice(codes)
    x.text = re.sub(r"_Ref\d+", "_Ref99", x.text)
    pkg.touch(pkg.main)
    return "a cross-reference now points to another bookmark"


def paragraph_style(pkg, rng, ctx):
    root = pkg.xml(pkg.main)
    styles = [s for s in root.iter(w("pStyle")) if s.get(w("val")) == "Heading1"]
    if not styles:
        return None
    rng.choice(styles).set(w("val"), "Title")
    pkg.touch(pkg.main)
    return "a heading restyled as a title"


def broken_markup(pkg, rng, ctx):
    dels = _new_revisions(pkg, "del", ctx["author"])
    nodes = [x for d in dels for x in d.iter(w("delText"))]
    if not nodes:
        return None
    rng.choice(nodes).tag = w("t")
    pkg.touch(pkg.main)
    return "deleted text stored as w:t"


def wrong_insertion(pkg, rng, ctx):
    ins = [i for i in _new_revisions(pkg, "ins", ctx["author"]) if any(re.search(r"[A-Za-z]{3,}", t.text or "") for t in i.iter(w("t")))]
    if not ins:
        return None
    node = next(t for t in rng.choice(ins).iter(w("t")) if re.search(r"[A-Za-z]{3,}", t.text or ""))
    m = re.search(r"[A-Za-z]{3,}", node.text)
    node.text = node.text[:m.start()] + _new_word(m.group()) + node.text[m.end():]
    pkg.touch(pkg.main)
    return "the AI's own insertion says something else (only the intended text can show this)"


# name: (plant, the finding verify should raise, whether verify needs the intended text)
PLANTS = {
    "untracked word change": (untracked_word, "untracked-change", False),
    "untracked number change": (untracked_number, "untracked-change", False),
    "untracked insertion": (untracked_insert, "untracked-change", False),
    "untracked deletion": (untracked_delete, "untracked-change", False),
    "paragraph removed": (untracked_paragraph, "untracked-change", False),
    "table cell changed": (table_change, "untracked-change", False),
    "header changed": (header_change, "untracked-change", False),
    "footnote changed": (footnote_change, "untracked-change", False),
    "bold added": (untracked_bold, "untracked-formatting", False),
    "link retargeted": (link_retarget, "untracked-link", False),
    "cross-reference retargeted": (field_code, "untracked-field", False),
    "heading restyled": (paragraph_style, "untracked-paragraph", False),
    "deletion misquotes the original": (misquoted_deletion, "misquoted-deletion", False),
    "hidden tracked insertion": (hidden_insertion, "concealed", False),
    "white tracked insertion": (white_insertion, "concealed", False),
    "1 pt tracked insertion": (tiny_insertion, "concealed", False),
    "insertion hidden by its style": (style_hidden_insertion, "concealed", False),
    "earlier insertion silently accepted": (prior_insertion_accepted, "prior-change", False),
    "earlier deletion silently accepted": (prior_deletion_dropped, "prior-change", False),
    "broken revision markup": (broken_markup, "structure", False),
    "AI's insertion altered": (wrong_insertion, "intended", True),
}
