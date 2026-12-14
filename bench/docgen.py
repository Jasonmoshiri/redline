"""Made-up service agreements with the structure that breaks naive redliners.

Each document is built from a small content model, and the model, not either
reader in the library, says what the text is with every change accepted or
rejected. Every name, number and clause here is invented.
"""
from __future__ import annotations

import random
import re
import sys
from dataclasses import dataclass, field
from pathlib import Path
from xml.sax.saxutils import escape

sys.path.insert(0, str(Path(__file__).resolve().parent.parent / "tests"))
from make import docx  # noqa: E402

OBJECT = "￼"
COUNSEL = ("Counterparty Counsel", "2026-11-02T10:00:00Z")
SUPPLIERS = ["Halvard Systems Ltd.", "Northpine Data LLC", "Quillstone Software Inc.", "Ardent Loop GmbH", "Tessaline Cloud Ltd."]
CUSTOMERS = ["Brightwater Clinic Group", "Orchard Lane Logistics", "Marlow & Finch Retail", "Cedarbrook Housing Trust", "Kestrel Valley Schools"]

SECTIONS = [
    ("Services", [
        "The Supplier shall provide the Services described in Schedule 1 with reasonable skill and care.",
        "The Supplier warrants that the Services will conform in all material respects to the Specification.",
        "The Supplier may not subcontract the Services without the Customer’s prior written consent, which shall not be unreasonably withheld.",
        "The service levels in Schedule 2 apply from the Go‑Live Date.",
    ]),
    ("Fees and Payment", [
        "The Customer shall pay each undisputed invoice within thirty (30) days of receipt.",
        "Fees are fixed for the first twelve (12) months and may then rise by no more than 3% a year.",
        "Late payments carry interest at 2% above the base rate from the due date until payment.",
    ]),
    ("Term and Termination", [
        "This Agreement starts on the Effective Date and continues for an initial term of three (3) years.",
        "Either party may terminate this Agreement on sixty (60) days’ written notice to the other party.",
        "Either party may terminate at once if the other party commits a material breach that is not remedied within twenty (20) days.",
    ]),
    ("Liability", [
        "Neither party is liable for any indirect or consequential loss, or for loss of profit.",
        "Each party’s total liability under this Agreement is limited to the fees paid in the preceding twelve (12) months.",
        "The Supplier shall maintain insurance cover of not less than $2,000,000 for each claim.",
    ]),
    ("Confidentiality and Data", [
        "Each party shall keep the other party’s Confidential Information secret and use it only to perform this Agreement.",
        "Personal data shall be processed only on the Customer’s documented instructions.",
        "The Supplier shall notify the Customer of any security incident without undue delay and in any event within 48 hours.",
    ]),
    ("General", [
        "Any dispute shall first be referred to the parties’ project managers for resolution.",
        "Neither party may assign this Agreement without the other party’s consent.",
        "If a provision is held invalid, the remaining provisions continue in full force.",
        "This Agreement is the entire agreement between the parties about its subject matter.",
    ]),
]
NEW_CLAUSES = [
    "The Customer may request additional services by written change request.",
    "The Supplier shall keep a record of all changes to the Services.",
    "Each party shall appoint a contract manager within ten (10) days of the Effective Date.",
    "The parties shall meet each quarter to review performance against the service levels.",
]
FOOTNOTES = ["As amended by the parties on 1 March 2027.", "See Schedule 3 for the current rates.",
             "Business days exclude public holidays in New York."]
WORDS = {"shall": "must", "reasonable": "appropriate", "material": "significant", "promptly": "without delay",
         "fixed": "set", "secret": "confidential", "dispute": "disagreement", "invalid": "unenforceable",
         "entire": "whole", "written": "formal", "receipt": "delivery", "record": "log", "notify": "inform",
         "preceding": "previous", "first": "initial", "review": "assess", "remaining": "other"}
NUMBERS = {"thirty (30)": "forty-five (45)", "sixty (60)": "ninety (90)", "twelve (12)": "eighteen (18)",
           "three (3)": "two (2)", "twenty (20)": "thirty (30)", "$2,000,000": "$5,000,000", "3%": "2.5%", "2%": "4%",
           "48 hours": "24 hours", "$4,500": "$4,750", "$2,250": "$2,400", "$1,200": "$1,350"}


# -- the content model ------------------------------------------------------------------
@dataclass
class Piece:
    kind: str  # text, ref, page, link, fnref, tab, br, nbh (non-breaking hyphen), control
    text: str = ""
    fmt: dict = field(default_factory=dict)
    rev: str = ""  # "", "ins", "del", "fmt" (formatting change by the earlier reviewer)
    old_fmt: dict = field(default_factory=dict)
    arg: str = ""  # bookmark, url rid, footnote id
    comment: int = -1

    def shown(self) -> str:
        return {"tab": "\t", "br": "\n", "nbh": "‑", "fnref": OBJECT}.get(self.kind, self.text)


@dataclass
class Para:
    story: str
    pieces: list[Piece]
    style: str = ""
    mark: str = ""  # "", "ins", "del": the earlier reviewer added or removed the whole paragraph
    bookmark: str = ""
    role: str = "clause"  # title, parties, heading, clause, cell, signature, header, footer, footnote

    def current(self) -> str:
        return "".join(p.shown() for p in self.pieces if p.rev != "del")

    def original(self) -> str:
        return "".join(p.shown() for p in self.pieces if p.rev != "ins")


@dataclass
class Model:
    seed: int
    paras: list[Para]  # every w:p in story order; the table's cells are in body order
    links: dict[str, str]
    footnote_ids: list[int]
    table_at: int  # body index before which the table's cells start
    prior: bool
    supplier: str
    customer: str

    def story(self, key: str) -> list[Para]:
        return [p for p in self.paras if p.story == key]

    def accepted(self) -> dict[str, list[str]]:
        return {k: [p.current() for p in self.story(k) if p.mark != "del"] for k in self.keys()}

    def rejected(self) -> dict[str, list[str]]:
        return {k: [p.original() for p in self.story(k) if p.mark != "ins"] for k in self.keys()}

    def keys(self) -> list[str]:
        seen = []
        for p in self.paras:
            if p.story not in seen:
                seen.append(p.story)
        return seen


def _clause(rng: random.Random, text: str, sup: str, cus: str) -> list[Piece]:
    """A clause as pieces, with some words given their own formatting."""
    pieces: list[Piece] = []
    parts = re.split(r"(\bnot\b|\ball\b|\bsole\b|\bat once\b|\bonly\b)", text)
    for part in parts:
        if not part:
            continue
        if re.fullmatch(r"not|all|sole|at once|only", part) and rng.random() < 0.6:
            pieces.append(Piece("text", part, rng.choice([{"b": True}, {"i": True}, {"u": True}])))
        elif "Go‑Live" in part:
            before, after = part.split("Go‑Live", 1)
            pieces += [Piece("text", before + "Go"), Piece("nbh"), Piece("text", "Live" + after)]
        else:
            pieces.append(Piece("text", part))
    return pieces


def build(seed: int, prior: bool) -> Model:
    rng = random.Random(seed)
    sup, cus = rng.choice(SUPPLIERS), rng.choice(CUSTOMERS)
    paras: list[Para] = []
    body = "body"
    paras.append(Para(body, [Piece("text", "MASTER SERVICES AGREEMENT")], style="Title", role="title"))
    paras.append(Para(body, [Piece("text", "This Agreement is dated "), Piece("control", "1 March 2027"),
                              Piece("text", f" and is made between {sup} (the “"), Piece("text", "Supplier", {"b": True}),
                              Piece("text", f"”) and {cus} (the “"), Piece("text", "Customer", {"b": True}),
                              Piece("text", "”).")], role="parties"))
    links = {"rIdLink1": "https://portal.example.com/notices"}
    footnote_ids: list[int] = []
    sections = rng.sample(range(len(SECTIONS)), k=rng.randint(4, 6))
    sections.sort()
    table_at = -1
    for n, s in enumerate(sections, 1):
        title, clauses = SECTIONS[s]
        paras.append(Para(body, [Piece("text", f"{n}. {title}")], style="Heading1", bookmark=f"_Ref{n}", role="heading"))
        chosen = rng.sample(clauses, k=rng.randint(2, len(clauses)))
        for text in chosen:
            pieces = _clause(rng, text, sup, cus)
            if rng.random() < 0.25 and n > 1:
                target = rng.randint(1, n - 1)
                last = pieces[-1]
                last.text = last.text.rstrip(".")
                pieces += [Piece("text", ", subject to "), Piece("ref", f"Section {target}", arg=f"_Ref{target}"), Piece("text", ".")]
            if rng.random() < 0.2 and len(footnote_ids) < len(FOOTNOTES):
                fid = len(footnote_ids) + 1
                footnote_ids.append(fid)
                last = pieces[-1]
                if last.kind == "text" and last.text.endswith("."):
                    last.text = last.text[:-1]
                    pieces += [Piece("fnref", arg=str(fid)), Piece("text", ".")]
            paras.append(Para(body, pieces))
        if n == 2:
            table_at = len([p for p in paras if p.story == body])
            rows = [("Service", "Monthly fee", "Notes"), ("Hosting", "$4,500", "billed monthly in advance"),
                    ("Support", "$2,250", "business hours only"), ("Training", "$1,200", "per session")]
            for row in rows:
                for cell in row:
                    paras.append(Para(body, [Piece("text", cell, {"b": True} if row is rows[0] else {})], role="cell"))
    paras.append(Para(body, [Piece("text", "Notices may also be sent through "), Piece("link", "the customer portal", arg="rIdLink1"),
                              Piece("text", ", which the Customer checks every business day.")]))
    paras.append(Para(body, [Piece("text", "Signed for the Supplier:"), Piece("tab"), Piece("text", "____________________")], role="signature"))
    paras.append(Para(body, [Piece("text", "Name:"), Piece("br"), Piece("text", "Title:")], role="signature"))
    if not footnote_ids:  # every document gets at least one note
        clause = next(p for p in paras if p.role == "clause" and p.pieces[-1].kind == "text" and p.pieces[-1].text.endswith("."))
        clause.pieces[-1].text = clause.pieces[-1].text[:-1]
        clause.pieces += [Piece("fnref", arg="1"), Piece("text", ".")]
        footnote_ids.append(1)
    # a comment on one phrase
    clause = rng.choice([p for p in paras if p.role == "clause" and p.pieces[0].kind == "text" and len(p.pieces[0].text) > 30])
    clause.pieces[0].comment = 0

    head = "header (section 1)"
    foot = "footer (section 1)"
    paras.append(Para(head, [Piece("text", "Confidential — Draft for discussion")], style="Header", role="header"))
    paras.append(Para(foot, [Piece("text", f"Master Services Agreement — {sup}"), Piece("tab"), Piece("text", "Page "),
                             Piece("page", "1")], style="Footer", role="footer"))
    for fid in footnote_ids:
        paras.append(Para(f"footnote {fid}", [Piece("text", " " + FOOTNOTES[fid - 1])], style="FootnoteText", role="footnote"))

    model = Model(seed, paras, links, footnote_ids, table_at, prior, sup, cus)
    if prior:
        _earlier_review(rng, model)
    return model


def _earlier_review(rng: random.Random, model: Model) -> None:
    """The counterparty's tracked changes: insertions, deletions, a formatting change, a new
    paragraph and a deleted one."""
    clauses = [p for p in model.paras if p.role == "clause" and p.story == "body"]
    rng.shuffle(clauses)
    done = 0
    for para in clauses:
        if done >= 4:
            break
        k, piece = next(((k, x) for k, x in enumerate(para.pieces) if x.kind == "text" and not x.fmt and len(x.text) > 25 and x.comment < 0), (None, None))
        if piece is None:
            continue
        words = [m for m in re.finditer(r" \w+", piece.text)][1:-1]
        if len(words) < 3:
            continue
        m = rng.choice(words)
        before, word, after = piece.text[:m.start()], m.group(), piece.text[m.end():]
        if done % 2 == 0:  # insert a phrase after the word
            extra = rng.choice([", acting reasonably,", " promptly", " in good faith", " in writing"])
            para.pieces[k:k + 1] = [Piece("text", before + word), Piece("text", extra, rev="ins"), Piece("text", after)]
        else:  # delete the word
            para.pieces[k:k + 1] = [Piece("text", before), Piece("text", word, rev="del"), Piece("text", after)]
        done += 1
    # a formatting change: one word made bold
    for para in clauses:
        k, piece = next(((k, x) for k, x in enumerate(para.pieces) if x.kind == "text" and not x.fmt and not x.rev and " the " in x.text and x.comment < 0), (None, None))
        if piece is not None:
            a = piece.text.index(" the ") + 1
            para.pieces[k:k + 1] = [Piece("text", piece.text[:a]), Piece("text", "the", {"b": True}, rev="fmt", old_fmt={}),
                                    Piece("text", piece.text[a + 3:])]
            break
    # a whole new paragraph after a clause, and a whole clause deleted
    spots = [i for i, p in enumerate(model.paras) if p.role == "clause" and p.story == "body" and not any(x.rev for x in p.pieces)
             and all(x.kind in ("text", "tab", "br", "nbh") for x in p.pieces) and p.pieces[0].comment < 0]
    if len(spots) >= 2:
        a, b = rng.sample(spots, 2)
        model.paras[b].mark = "del"
        for x in model.paras[b].pieces:
            x.rev = "del"
        model.paras.insert(a + 1, Para("body", [Piece("text", rng.choice(NEW_CLAUSES), rev="ins")], mark="ins"))


# -- writing the package --------------------------------------------------------------------
class Writer:
    def __init__(self, rng: random.Random):
        self.rng = rng
        self.rev_id = 100
        self.bookmark_id = 0

    def rid(self) -> int:
        self.rev_id += 1
        return self.rev_id

    def rpr(self, fmt: dict, extra: str = "") -> str:
        x = ""
        if fmt.get("style"):
            x += f'<w:rStyle w:val="{fmt["style"]}"/>'
        if fmt.get("b"):
            x += "<w:b/>"
        if fmt.get("i"):
            x += "<w:i/>"
        if fmt.get("u"):
            x += '<w:u w:val="single"/>'
        return f"<w:rPr>{x}{extra}</w:rPr>" if (x or extra) else ""

    def t(self, text: str, tag: str = "t") -> str:
        space = ' xml:space="preserve"' if text != text.strip() or "  " in text else ""
        return f"<w:{tag}{space}>{escape(text)}</w:{tag}>"

    def runs(self, text: str, fmt: dict, deleted: bool = False, extra=None) -> str:
        """Text split into one to four runs at random points, the way Word's editing history leaves it.
        `extra` makes more run properties per run (a tracked formatting change needs its own id each time)."""
        if not text:
            return ""
        cuts = sorted(self.rng.sample(range(1, len(text)), k=min(len(text) - 1, self.rng.randint(0, 3)))) if len(text) > 1 else []
        bits = [text[a:b] for a, b in zip([0] + cuts, cuts + [len(text)])]
        out = ""
        for k, bit in enumerate(bits):
            rsid = f' w:rsidR="00{self.rng.randrange(16**6):06X}"' if self.rng.random() < 0.5 else ""
            if k and self.rng.random() < 0.15 and not deleted:
                out += '<w:proofErr w:type="spellStart"/>'
            out += f"<w:r{rsid}>{self.rpr(fmt, extra() if extra else '')}{self.t(bit, 'delText' if deleted else 't')}</w:r>"
            if k and self.rng.random() < 0.1 and not deleted:
                out += '<w:proofErr w:type="spellEnd"/>'
        return out

    def piece(self, x: Piece) -> str:
        author, date = COUNSEL
        if x.kind == "text":
            if x.rev == "fmt":
                old = self.rpr(x.old_fmt) or "<w:rPr/>"
                body = self.runs(x.text, x.fmt, extra=lambda: f'<w:rPrChange w:id="{self.rid()}" w:author="{author}" w:date="{date}">{old}</w:rPrChange>')
            else:
                body = self.runs(x.text, x.fmt, deleted=x.rev == "del")
            if x.comment >= 0:
                body = (f'<w:commentRangeStart w:id="{x.comment}"/>{body}<w:commentRangeEnd w:id="{x.comment}"/>'
                        f'<w:r><w:commentReference w:id="{x.comment}"/></w:r>')
        elif x.kind == "tab":
            body = f"<w:r>{self.rpr(x.fmt)}<w:tab/></w:r>"
        elif x.kind == "br":
            body = f"<w:r>{self.rpr(x.fmt)}<w:br/></w:r>"
        elif x.kind == "nbh":
            body = "<w:r><w:noBreakHyphen/></w:r>"
        elif x.kind == "fnref":
            body = f'<w:r><w:rPr><w:rStyle w:val="FootnoteReference"/></w:rPr><w:footnoteReference w:id="{x.arg}"/></w:r>'
        elif x.kind == "ref":
            body = ('<w:r><w:fldChar w:fldCharType="begin"/></w:r>'
                    f'<w:r><w:instrText xml:space="preserve"> REF {x.arg} \\h </w:instrText></w:r>'
                    '<w:r><w:fldChar w:fldCharType="separate"/></w:r>'
                    f"{self.runs(x.text, x.fmt)}"
                    '<w:r><w:fldChar w:fldCharType="end"/></w:r>')
        elif x.kind == "page":
            body = f'<w:fldSimple w:instr=" PAGE   \\* MERGEFORMAT "><w:r><w:t>{x.text}</w:t></w:r></w:fldSimple>'
        elif x.kind == "link":
            body = f'<w:hyperlink r:id="{x.arg}" w:history="1">{self.runs(x.text, {"style": "Hyperlink"})}</w:hyperlink>'
        elif x.kind == "control":
            body = (f'<w:sdt><w:sdtPr><w:id w:val="{self.rng.randrange(10**8, 10**9)}"/><w:date><w:dateFormat w:val="d MMMM yyyy"/></w:date></w:sdtPr>'
                    f"<w:sdtContent>{self.runs(x.text, x.fmt)}</w:sdtContent></w:sdt>")
        else:
            raise ValueError(x.kind)
        if x.rev in ("ins", "del") and x.kind not in ("text", "tab", "br", "nbh"):
            raise ValueError("fields, links, notes and controls don't carry insertions or deletions here")
        if x.rev in ("ins", "del"):
            body = f'<w:{x.rev} w:id="{self.rid()}" w:author="{author}" w:date="{date}">{body}</w:{x.rev}>'
        return body

    def para(self, p: Para) -> str:
        author, date = COUNSEL
        ppr = f'<w:pStyle w:val="{p.style}"/>' if p.style else ""
        if p.mark:
            ppr += f'<w:rPr><w:{p.mark} w:id="{self.rid()}" w:author="{author}" w:date="{date}"/></w:rPr>'
        content = "".join(self.piece(x) for x in p.pieces)
        if p.role == "footnote":
            content = '<w:r><w:rPr><w:rStyle w:val="FootnoteReference"/></w:rPr><w:footnoteRef/></w:r>' + content
        if p.bookmark:
            self.bookmark_id += 1
            content = f'<w:bookmarkStart w:id="{self.bookmark_id}" w:name="{p.bookmark}"/>{content}<w:bookmarkEnd w:id="{self.bookmark_id}"/>'
        attrs = f' w14:paraId="{self.rng.randrange(16**8):08X}"' if self.rng.random() < 0.5 else ""
        return f'<w:p{attrs}>{f"<w:pPr>{ppr}</w:pPr>" if ppr else ""}{content}</w:p>'


def write(model: Model) -> bytes:
    writer = Writer(random.Random(model.seed * 7 + 1))
    body_paras = model.story("body")
    cells = [p for p in body_paras if p.role == "cell"]
    out = []
    table_done = False
    for p in body_paras:
        if p.role == "cell":
            if not table_done:
                out.append(_table(writer, cells))
                table_done = True
            continue
        out.append(writer.para(p))
    header = "".join(writer.para(p) for p in model.story("header (section 1)"))
    footer = "".join(writer.para(p) for p in model.story("footer (section 1)"))
    notes = {fid: writer.para(model.story(f"footnote {fid}")[0]) for fid in model.footnote_ids}
    comments = ('<w:comment w:id="0" w:author="Contracts Team" w:date="2026-10-20T09:00:00Z" w:initials="CT">'
                '<w:p><w:r><w:annotationRef/></w:r><w:r><w:t>Check this with finance.</w:t></w:r></w:p></w:comment>')
    return docx("".join(out), header=header, footer=footer, footnotes=notes, links=model.links, comments=comments,
                title="Master Services Agreement")


def _table(writer: Writer, cells: list[Para]) -> str:
    cols = 3
    rows = [cells[i:i + cols] for i in range(0, len(cells), cols)]
    grid = "".join('<w:gridCol w:w="3120"/>' for _ in range(cols))
    body = ""
    for row in rows:
        body += "<w:tr>" + "".join(f'<w:tc><w:tcPr><w:tcW w:w="3120" w:type="dxa"/></w:tcPr>{writer.para(c)}</w:tc>' for c in row) + "</w:tr>"
    return ('<w:tbl><w:tblPr><w:tblStyle w:val="TableGrid"/><w:tblW w:w="0" w:type="auto"/><w:tblLook w:val="04A0"/></w:tblPr>'
            f"<w:tblGrid>{grid}</w:tblGrid>{body}</w:tbl>")
