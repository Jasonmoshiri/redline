"""Small builders shared by the tests."""
from __future__ import annotations

import io
import sys
import zipfile
from pathlib import Path
from xml.sax.saxutils import escape

HERE = Path(__file__).resolve().parent
sys.path[:0] = [str(HERE.parent / "src"), str(HERE)]

from make import docx, p, r  # noqa: E402,F401

from redline import Package, apply_edits, verify, views  # noqa: E402,F401

THEM, THEN = "Counterparty Counsel", "2026-11-02T10:00:00Z"
AI, NOW = "AI reviewer", "2026-12-14T09:00:00Z"
_ids = iter(range(500, 100000))


def ins(xml: str, author: str = THEM, date: str = THEN) -> str:
    return f'<w:ins w:id="{next(_ids)}" w:author="{author}" w:date="{date}">{xml}</w:ins>'


def dele(text: str, author: str = THEM, date: str = THEN, rpr: str = "") -> str:
    props = f"<w:rPr>{rpr}</w:rPr>" if rpr else ""
    return (f'<w:del w:id="{next(_ids)}" w:author="{author}" w:date="{date}">'
            f'<w:r>{props}<w:delText xml:space="preserve">{escape(text)}</w:delText></w:r></w:del>')


def para(*runs: str, ppr: str = "") -> str:
    return f'<w:p>{f"<w:pPr>{ppr}</w:pPr>" if ppr else ""}{"".join(runs)}</w:p>'


def field(code: str, result: str) -> str:
    return ('<w:r><w:fldChar w:fldCharType="begin"/></w:r>'
            f'<w:r><w:instrText xml:space="preserve"> {code} </w:instrText></w:r>'
            '<w:r><w:fldChar w:fldCharType="separate"/></w:r>' + result +
            '<w:r><w:fldChar w:fldCharType="end"/></w:r>')


def link_run(text: str) -> str:
    return r(text, '<w:rStyle w:val="Hyperlink"/>')


def edit(data: bytes, edits, partial: bool = False):
    """Apply edits; returns (result, redline bytes)."""
    pkg = Package(data)
    result = apply_edits(pkg, {"edits": edits}, author=AI, date=NOW, partial=partial)
    return result, pkg.save()


def body(data: bytes, decide=views.accept_all) -> list[str]:
    return views.texts(Package(data), decide)["body"]


def parts(data: bytes) -> dict[str, bytes]:
    with zipfile.ZipFile(io.BytesIO(data)) as zf:
        return {n: zf.read(n) for n in zf.namelist()}


def document_xml(data: bytes) -> str:
    return parts(data)["word/document.xml"].decode("utf-8")
