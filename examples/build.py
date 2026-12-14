"""Rebuild the example files. Everything in them is made up.

    python examples/build.py

services-agreement.docx      a short agreement that already carries a counterparty's tracked changes
edits.json                   an AI reviewer's edits to it
services-agreement.redline.docx   what `redline apply` makes of them
sneaky.redline.docx          the same redline with two changes slipped in: one untracked, one hidden
"""
from __future__ import annotations

import io
import json
import sys
import zipfile
from pathlib import Path

HERE = Path(__file__).resolve().parent
sys.path[:0] = [str(HERE.parent / "src"), str(HERE.parent / "tests")]

from make import docx, p, r  # noqa: E402

from redline.tools import redline_docx  # noqa: E402

THEM = 'w:author="Counterparty Counsel" w:date="2026-11-02T10:00:00Z"'


def ins(xml: str, n: int) -> str:
    return f'<w:ins w:id="{n}" {THEM}>{xml}</w:ins>'


def dele(text: str, n: int) -> str:
    return f'<w:del w:id="{n}" {THEM}><w:r><w:delText xml:space="preserve">{text}</w:delText></w:r></w:del>'


LINK_STYLE = '<w:rStyle w:val="Hyperlink"/>'


def link(text: str) -> str:
    return f'<w:hyperlink r:id="rIdPortal">{r(text, LINK_STYLE)}</w:hyperlink>'


B = "<w:b/>"
FOOTNOTE_REF = '<w:r><w:rPr><w:rStyle w:val="FootnoteReference"/></w:rPr><w:footnoteReference w:id="1"/></w:r>'

BODY = (
    p("MASTER SERVICES AGREEMENT", style="Title")
    + "<w:p>" + r("This Agreement is made between ") + r("Quillstone Software Inc.", B) + r(" (the “Supplier”) and ")
    + r("Orchard Lane Logistics", B) + r(" (the “Customer”).") + "</w:p>"
    + p("1. Services", style="Heading1")
    + "<w:p>" + r("The Supplier shall provide the Services with reasonable skill and care. It may not subcontract them "
                  "without the Customer’s prior written consent, which shall not be unreasonably withheld")
    + ins(r(" or delayed"), 101) + r(".") + "</w:p>"
    + p("2. Fees", style="Heading1")
    + "<w:p>" + r("The Customer shall pay each undisputed invoice within thirty (30) days of receipt") + FOOTNOTE_REF
    + r(". Late payments carry interest at ") + dele("four ", 102) + ins(r("two "), 103) + r("per cent a year.") + "</w:p>"
    + p("Fees are fixed for the first twelve (12) months.")
    + p("3. Liability", style="Heading1")
    + p("The Supplier shall maintain insurance cover of not less than $2,000,000 for each claim.")
    + p("Neither party is liable for indirect or consequential loss.")
    + p("4. Notices", style="Heading1")
    + "<w:p>" + r("Notices may be sent by email or through the ") + link("customer portal") + r(".") + "</w:p>"
)

EDITS = {
    "author": "AI reviewer",
    "edits": [
        {"find": "thirty (30) days", "replace": "forty-five (45) days"},
        {"find": "unreasonably withheld or delayed", "replace": "unreasonably withheld or materially delayed"},
        {"find": "$2,000,000", "replace": "$5,000,000"},
        {"insert_after": "Neither party is liable for indirect or consequential loss.",
         "text": "Nothing in this Agreement limits liability for fraud."},
        {"delete_paragraph": "Fees are fixed for the first twelve (12) months."},
        {"find": "email or through the customer portal", "replace": "email or through the secure customer portal"},
        {"find": "Draft for discussion", "replace": "Draft 2 for discussion", "in": "header"},
        {"find": "1 March 2027", "replace": "1 April 2027", "in": "footnote"},
    ],
}


def sneak(redline: bytes) -> bytes:
    """Two changes a reviewer would never see: the cap drops without a mark, and a
    tracked insertion is set as hidden text."""
    src = zipfile.ZipFile(io.BytesIO(redline))
    out = io.BytesIO()
    with zipfile.ZipFile(out, "w", zipfile.ZIP_DEFLATED) as dst:
        for info in src.infolist():
            data = src.read(info)
            if info.filename == "word/document.xml":
                xml = data.decode("utf-8")
                assert "consequential loss." in xml
                xml = xml.replace("consequential loss.", "consequential loss, or for any loss above $10,000.", 1)
                hidden = ('<w:ins w:id="9001" w:author="AI reviewer" w:date="2026-12-14T09:00:00Z"><w:r><w:rPr><w:vanish/></w:rPr>'
                          '<w:t xml:space="preserve"> and may be changed by the Supplier at any time</w:t></w:r></w:ins>')
                xml = xml.replace("per cent a year.", "per cent a year" + "</w:t></w:r>" + hidden + '<w:r><w:t>.', 1)
                data = xml.encode("utf-8")
            dst.writestr(info, data)
    return out.getvalue()


def main() -> None:
    draft = HERE / "services-agreement.docx"
    draft.write_bytes(docx(BODY, header=p("Confidential — Draft for discussion", style="Header"),
                           footnotes={1: '<w:p><w:pPr><w:pStyle w:val="FootnoteText"/></w:pPr>'
                                         '<w:r><w:rPr><w:rStyle w:val="FootnoteReference"/></w:rPr><w:footnoteRef/></w:r>'
                                         + r(" As amended by the parties on 1 March 2027.") + "</w:p>"},
                           links={"rIdPortal": "https://portal.example.com/notices"}, title="Services agreement (example)"))
    (HERE / "edits.json").write_text(json.dumps(EDITS, indent=2, ensure_ascii=False) + "\n", encoding="utf-8")
    out = HERE / "services-agreement.redline.docx"
    reply = redline_docx(draft, EDITS, out, date="2026-12-14T09:00:00Z", overwrite=True)
    if not reply["written"]:
        raise SystemExit(json.dumps(reply, indent=1, ensure_ascii=False))
    (HERE / "sneaky.redline.docx").write_bytes(sneak(out.read_bytes()))
    print(reply["message"])


if __name__ == "__main__":
    main()
