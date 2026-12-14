"""Edits of every kind the benchmark measures, with the text each one should produce.

The expected text is worked out here with plain string operations on the
content model, so it doesn't come from the engine or the reader under test.
"""
from __future__ import annotations

import random
import re
from collections import defaultdict
from dataclasses import dataclass, field

from docgen import NEW_CLAUSES, NUMBERS, OBJECT, WORDS, Model

FOLD = str.maketrans({
    "‘": "'", "’": "'", "“": '"', "”": '"', "–": "-", "—": "-", "‑": "-",
    " ": " ",
})
STRAIGHT = FOLD

POSITIVE = [
    "word", "number", "insert words", "delete words", "rewrite a sentence", "across formatting",
    "inside an earlier insertion", "around an earlier deletion", "link text", "next to a field",
    "whole paragraph", "new paragraph", "delete paragraph", "replace all", "curly quotes in the document",
    "footnote", "header", "table cell", "content control",
]
REFUSED = ["field result", "ambiguous", "not found", "crosses paragraphs", "deletes an object"]
FMT_MAP = {"not": "never", "all": "every", "sole": "exclusive", "at once": "immediately", "only": "solely"}
PRIOR_MAP = {"reasonably": "fairly", "promptly": "quickly", "faith": "conscience", "writing": "email", "request": "ask for",
             "additional": "extra", "change": "variation", "record": "log", "changes": "updates", "appoint": "name",
             "manager": "lead", "review": "assess", "performance": "delivery", "acting": "behaving", "meet": "confer"}
TYPO_MAP = {"prior": "advance", "project": "programme", "total": "aggregate", "documented": "written", "consent": "approval",
            "Confidential": "Secret", "notice": "warning"}
FOOT_MAP = {"amended": "varied", "current": "latest", "exclude": "do not include", "public": "official"}
CELL_MAP = {"monthly": "quarterly", "business": "office", "session": "workshop", "billed": "invoiced"}


def fold(text: str) -> str:
    return text.translate(FOLD)


@dataclass
class Edit:
    kind: str
    spec: dict
    changes: list[tuple[int, int, int, str]] = field(default_factory=list)  # (paragraph, start, end, new)
    claims: list[tuple[int, int, int]] = field(default_factory=list)
    structural: str = ""  # insert-after or delete
    para: int = -1
    new: str = ""
    expect: str = ""  # for refusals: a word the reason must contain


class Planner:
    def __init__(self, model: Model, rng: random.Random):
        self.m = model
        self.rng = rng
        self.texts = [p.current() for p in model.paras]
        self.ids = {}
        counts: dict[str, int] = defaultdict(int)
        for i, p in enumerate(model.paras):
            counts[p.story] += 1
            n = counts[p.story]
            if p.story == "body":
                self.ids[i] = f"p{n}"
            else:
                short = p.story.replace(" (section 1)", "1").replace(" ", "")
                self.ids[i] = f"{short}.p{n}"
        self.claimed: dict[int, list[tuple[int, int]]] = defaultdict(list)
        self.whole: set[int] = set()  # paragraphs deleted, rewritten or used as anchors

    # -- helpers
    def spans(self, i: int):
        out, at = [], 0
        for x in self.m.paras[i].pieces:
            if x.rev == "del":
                continue
            s = x.shown()
            out.append((at, at + len(s), x))
            at += len(s)
        return out

    def count(self, needle: str) -> int:
        needle, n = fold(needle), 0
        if not needle:
            return 0
        for t in self.texts:
            hay = fold(t)
            at = hay.find(needle)
            while at >= 0:
                n += 1
                at = hay.find(needle, at + len(needle))
        return n

    def free(self, i: int, s: int, e: int) -> bool:
        if i in self.whole:
            return False
        return all(e <= a or s >= b for a, b in self.claimed[i])

    def widen(self, i: int, a: int, b: int, min_len: int = 10):
        t = self.texts[i]
        while a > 0 and not t[a - 1].isspace():
            a -= 1
        while b < len(t) and not t[b].isspace():
            b += 1
        for _ in range(40):
            if self.count(t[a:b]) == 1 and b - a >= min_len:
                return a, b
            grew = False
            if b < len(t):
                while b < len(t) and t[b].isspace():
                    b += 1
                while b < len(t) and not t[b].isspace():
                    b += 1
                grew = True
            if (self.count(t[a:b]) != 1 or b - a < min_len) and a > 0:
                while a > 0 and t[a - 1].isspace():
                    a -= 1
                while a > 0 and not t[a - 1].isspace():
                    a -= 1
                grew = True
            if not grew:
                break
        return (a, b) if self.count(t[a:b]) == 1 else None

    def text_edit(self, kind: str, i: int, a: int, b: int, new: str, straighten: bool = False, must: str = ""):
        w = self.widen(i, a, b)
        if not w:
            return None
        s, e = w
        t = self.texts[i]
        if must and must not in t[s:e]:
            return None
        if not self.free(i, s, e) or OBJECT in t[s:e] and kind != "deletes an object":
            return None
        find, replace = t[s:e], t[s:a] + new + t[b:e]
        if straighten:
            find, replace = find.translate(STRAIGHT), replace.translate(STRAIGHT)
            if find == t[s:e]:
                return None
        self.claimed[i].append((s, e))
        return Edit(kind, {"find": find, "replace": replace}, [(i, a, b, new)], [(i, s, e)])

    def paras(self, *roles: str, story: str = "body", plain: bool = False):
        out = []
        for i, p in enumerate(self.m.paras):
            if p.role in roles and p.story == story and p.mark != "del":
                if plain and (p.mark or any(x.rev for x in p.pieces)):
                    continue
                out.append(i)
        self.rng.shuffle(out)
        return out

    def pieces(self, i: int, kind: str = "text", rev: str = ""):
        return [(s, e, x) for s, e, x in self.spans(i) if x.kind == kind and x.rev == rev]

    def first(self, tries):
        for attempt in tries:
            edit = attempt()
            if edit is not None:
                return edit
        return None

    # -- edits that should go through -------------------------------------------------------
    def word(self, kind="word", table=None, roles=("clause", "parties")):
        table = table or WORDS
        cands = []
        for i in self.paras(*roles):
            for s, e, x in self.pieces(i):
                for m in re.finditer(r"\b(" + "|".join(map(re.escape, table)) + r")\b", x.text):
                    cands.append((i, s + m.start(), s + m.end(), table[m.group()]))
        self.rng.shuffle(cands)
        return self.first(lambda c=c: self.text_edit(kind, *c) for c in cands)

    def number(self):
        cands = []
        for i in self.paras("clause"):
            for s, e, x in self.pieces(i):
                for key, new in NUMBERS.items():
                    at = x.text.find(key)
                    if at >= 0:
                        cands.append((i, s + at, s + at + len(key), new))
        self.rng.shuffle(cands)
        return self.first(lambda c=c: self.text_edit("number", *c) for c in cands)

    def insert_words(self):
        cands = []
        for i in self.paras("clause"):
            for s, e, x in self.pieces(i):
                for m in re.finditer(r"\w( )\w", x.text):
                    cands.append((i, s + m.start(1), s + m.start(1), " " + self.rng.choice(["promptly", "fully", "properly", "duly"])))
        self.rng.shuffle(cands)
        return self.first(lambda c=c: self.text_edit("insert words", *c) for c in cands[:40])

    def delete_words(self):
        cands = []
        for i in self.paras("clause"):
            for s, e, x in self.pieces(i):
                for m in re.finditer(r" [a-z]{3,}(?: [a-z]{3,})?(?= )", x.text):
                    if s + m.start() > 0:
                        cands.append((i, s + m.start(), s + m.end(), ""))
        self.rng.shuffle(cands)
        return self.first(lambda c=c: self.text_edit("delete words", *c) for c in cands[:40])

    def rewrite(self):
        for i in self.paras("clause"):
            hits = []
            for s, e, x in self.pieces(i):
                for m in re.finditer(r"\b(" + "|".join(WORDS) + r")\b", x.text):
                    hits.append((s + m.start(), s + m.end(), WORDS[m.group()]))
            if len(hits) < 2:
                continue
            hits = sorted(self.rng.sample(hits, min(3, len(hits))))
            a, b = hits[0][0], hits[-1][1]
            t = self.texts[i]
            new = t[a:b]
            for ha, hb, word in reversed(hits):
                new = new[:ha - a] + word + new[hb - a:]
            edit = self.text_edit("rewrite a sentence", i, a, b, new)
            if edit:
                return edit
        return None

    def across_formatting(self):
        cands = []
        for i in self.paras("clause"):
            sp = self.spans(i)
            for k, (s, e, x) in enumerate(sp[:-1]):
                if x.kind == "text" and x.fmt and not x.rev and x.text in FMT_MAP:
                    s2, e2, nxt = sp[k + 1]
                    m = re.match(r" (\w+)", nxt.text) if nxt.kind == "text" and not nxt.rev else None
                    if m:
                        word = m.group(1)
                        new = FMT_MAP[x.text] + " " + WORDS.get(word, word)
                        cands.append((i, s, s2 + m.end(), new))
        self.rng.shuffle(cands)
        return self.first(lambda c=c: self.text_edit("across formatting", *c) for c in cands)

    def inside_earlier_insertion(self):
        cands = []
        for i in self.paras("clause"):
            for s, e, x in self.pieces(i, rev="ins"):
                for m in re.finditer(r"\b(" + "|".join(PRIOR_MAP) + r")\b", x.text):
                    cands.append((i, s + m.start(), s + m.end(), PRIOR_MAP[m.group()]))
        self.rng.shuffle(cands)
        return self.first(lambda c=c: self.text_edit("inside an earlier insertion", *c) for c in cands)

    def around_earlier_deletion(self):
        cands = []
        for i in self.paras("clause"):
            at = 0
            pieces = self.m.paras[i].pieces
            for k, x in enumerate(pieces):
                if x.rev == "del" and k + 1 < len(pieces) and pieces[k + 1].kind == "text" and not pieces[k + 1].rev:
                    m = re.match(r" (\w+)", pieces[k + 1].text)
                    if m:
                        word = m.group(1)
                        cands.append((i, at, at + m.end(), " " + WORDS.get(word, word + "s")))
                if x.rev != "del":
                    at += len(x.shown())
        self.rng.shuffle(cands)
        return self.first(lambda c=c: self.text_edit("around an earlier deletion", *c) for c in cands)

    def link_text(self):
        for i in self.paras("clause"):
            for s, e, x in self.pieces(i, kind="link"):
                at = x.text.find("portal")
                return self.text_edit("link text", i, s + at, s + at + 6, "website")
        return None

    def next_to_field(self):
        cands = []
        for i in self.paras("clause"):
            sp = self.spans(i)
            for k, (s, e, x) in enumerate(sp[:-1]):
                if x.kind == "ref" and sp[k + 1][2].kind == "text":
                    cands.append((i, e, e, " above"))
        self.rng.shuffle(cands)
        return self.first(lambda c=c: self.text_edit("next to a field", *c) for c in cands)

    def whole_paragraph(self):
        for i in self.paras("clause"):
            if self.claimed[i] or i in self.whole:
                continue
            t = self.texts[i]
            hits = []
            for s, e, x in self.pieces(i):
                for m in re.finditer(r"\b(" + "|".join(WORDS) + r")\b", x.text):
                    hits.append((s + m.start(), s + m.end(), WORDS[m.group()]))
            if not hits:
                continue
            new = t
            for a, b, word in sorted(self.rng.sample(hits, min(2, len(hits))), reverse=True):
                new = new[:a] + word + new[b:]
            self.whole.add(i)
            return Edit("whole paragraph", {"paragraph": self.ids[i], "text": new}, [(i, 0, len(t), new)], [(i, 0, len(t))])
        return None

    def new_paragraph(self):
        for i in self.paras("clause"):
            if i in self.whole or self.m.paras[i].mark:
                continue
            self.whole.add(i)
            text = self.rng.choice(NEW_CLAUSES)
            return Edit("new paragraph", {"insert_after": self.ids[i], "text": text}, structural="insert-after", para=i, new=text)
        return None

    def delete_paragraph(self):
        paras = self.m.paras
        for i in self.paras("clause", plain=True):
            if self.claimed[i] or i in self.whole or i + 1 >= len(paras):
                continue
            nxt = paras[i + 1]
            if nxt.story != "body" or nxt.role == "cell" or any(x.kind in ("ref", "fnref", "link") for x in paras[i].pieces):
                continue
            if paras[i - 1].role == "cell":
                continue
            self.whole.add(i)
            return Edit("delete paragraph", {"delete_paragraph": self.ids[i]}, structural="delete", para=i)
        return None

    def replace_all(self):
        hits = []
        for i, t in enumerate(self.texts):
            for m in re.finditer("Customer", t):
                if not self.free(i, m.start(), m.end()):
                    return None
                hits.append((i, m.start(), m.end()))
        if len(hits) < 2:
            return None
        for i, a, b in hits:
            self.claimed[i].append((a, b))
        return Edit("replace all", {"find": "Customer", "replace": "Client", "all": True},
                    [(i, a, b, "Client") for i, a, b in hits], [(i, a, b) for i, a, b in hits])

    def curly_quotes(self):
        cands = []
        for i in self.paras("clause"):
            for s, e, x in self.pieces(i):
                for m in re.finditer(r"\w+’s? (\w+)", x.text):
                    word = m.group(1)
                    if word in TYPO_MAP:
                        cands.append((i, s + m.start(1), s + m.end(1), TYPO_MAP[word]))
        self.rng.shuffle(cands)
        return self.first(lambda c=c: self.text_edit("curly quotes in the document", *c, straighten=True, must="’") for c in cands)

    def footnote(self):
        cands = []
        for i, p in enumerate(self.m.paras):
            if p.role == "footnote":
                for s, e, x in self.pieces(i):
                    for m in re.finditer(r"\b(" + "|".join(FOOT_MAP) + r")\b", x.text):
                        cands.append((i, s + m.start(), s + m.end(), FOOT_MAP[m.group()]))
        self.rng.shuffle(cands)
        return self.first(lambda c=c: self.text_edit("footnote", *c) for c in cands)

    def header(self):
        for i, p in enumerate(self.m.paras):
            if p.role == "header":
                at = self.texts[i].find("Draft for discussion")
                if at >= 0:
                    return self.text_edit("header", i, at, at + len("Draft for discussion"), "Final draft")
        return None

    def table_cell(self):
        cands = []
        for i, p in enumerate(self.m.paras):
            if p.role == "cell":
                t = self.texts[i]
                for key, new in {**{k: v for k, v in NUMBERS.items() if k.startswith("$")}, **CELL_MAP}.items():
                    at = t.find(key)
                    if at >= 0:
                        cands.append((i, at, at + len(key), new))
        self.rng.shuffle(cands)
        return self.first(lambda c=c: self.text_edit("table cell", *c) for c in cands)

    def content_control(self):
        for i, p in enumerate(self.m.paras):
            for s, e, x in self.pieces(i, kind="control"):
                return self.text_edit("content control", i, s, s + 1, "15")
        return None

    # -- edits that must be refused ----------------------------------------------------------
    def field_result(self):
        for i in self.paras("clause"):
            for s, e, x in self.pieces(i, kind="ref"):
                digit = x.text[-1]
                edit = self.text_edit("field result", i, e - 1, e, str((int(digit) % 5) + 1) if digit != "1" else "2")
                if edit:
                    edit.expect = "field"
                    return edit
        return None

    def ambiguous(self):
        for phrase in ("this Agreement", "the other party", "the Supplier", "the Customer"):
            if self.count(phrase) >= 2:
                return Edit("ambiguous", {"find": phrase, "replace": phrase.replace("the ", "that ").replace("this ", "that ")}, expect="appears")
        return None

    def not_found(self):
        return Edit("not found", {"find": "The Supplier shall indemnify the Customer against all claims", "replace": "x"}, expect="not found")

    def crosses(self):
        for i in self.paras("clause"):
            if i + 1 < len(self.m.paras) and self.m.paras[i + 1].role == "clause" and self.m.paras[i + 1].mark != "del":
                a, b = self.texts[i].split(), self.texts[i + 1].split()
                if len(a) >= 2 and len(b) >= 2:
                    return Edit("crosses paragraphs", {"find": " ".join(a[-2:]) + "\n" + " ".join(b[:2]), "replace": "x"}, expect="paragraph break")
        return None

    def deletes_object(self):
        for i in self.paras("clause"):
            t = self.texts[i]
            at = t.find(OBJECT)
            if at > 0:
                word_start = t.rfind(" ", 0, at) + 1
                find = t[word_start:at + 2]
                if self.count(find) == 1:
                    return Edit("deletes an object", {"find": find, "replace": find.replace(OBJECT, "")}, expect="object")
        return None


GENERATORS = {
    "word": Planner.word, "number": Planner.number, "insert words": Planner.insert_words,
    "delete words": Planner.delete_words, "rewrite a sentence": Planner.rewrite, "across formatting": Planner.across_formatting,
    "inside an earlier insertion": Planner.inside_earlier_insertion, "around an earlier deletion": Planner.around_earlier_deletion,
    "link text": Planner.link_text, "next to a field": Planner.next_to_field, "whole paragraph": Planner.whole_paragraph,
    "new paragraph": Planner.new_paragraph, "delete paragraph": Planner.delete_paragraph, "replace all": Planner.replace_all,
    "curly quotes in the document": Planner.curly_quotes, "footnote": Planner.footnote, "header": Planner.header,
    "table cell": Planner.table_cell, "content control": Planner.content_control,
    "field result": Planner.field_result, "ambiguous": Planner.ambiguous, "not found": Planner.not_found,
    "crosses paragraphs": Planner.crosses, "deletes an object": Planner.deletes_object,
}


def batch(model: Model, rng: random.Random, size: int) -> tuple[list[Edit], Planner]:
    planner = Planner(model, rng)
    kinds = POSITIVE[:]
    rng.shuffle(kinds)
    edits: list[Edit] = []
    for kind in kinds:
        if len(edits) >= size:
            break
        edit = GENERATORS[kind](planner)
        if edit is not None:
            edits.append(edit)
    return edits, planner


def refusal(model: Model, rng: random.Random, kind: str) -> Edit | None:
    return GENERATORS[kind](Planner(model, rng))


def expected(model: Model, edits: list[Edit]) -> dict[str, list[str]]:
    texts = [p.current() for p in model.paras]
    changes: dict[int, list] = defaultdict(list)
    for e in edits:
        for i, a, b, new in e.changes:
            changes[i].append((a, b, new))
    for i, items in changes.items():
        t = texts[i]
        for a, b, new in sorted(items, reverse=True):
            t = t[:a] + new + t[b:]
        texts[i] = t
    deleted = {e.para for e in edits if e.structural == "delete"}
    inserted: dict[int, list[str]] = defaultdict(list)
    for e in edits:
        if e.structural == "insert-after":
            inserted[e.para].append(e.new)
    out: dict[str, list[str]] = {k: [] for k in model.keys()}
    for i, p in enumerate(model.paras):
        if p.mark != "del" and i not in deleted:
            out[p.story].append(texts[i])
        out[p.story] += inserted[i]
    return out
