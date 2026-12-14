"""Reading and writing .docx packages.

Only the parts an edit changes are written again; every other entry in the zip
keeps its exact bytes, name, order and compression. Changed XML keeps the
original namespace prefixes and declarations, because Word looks up the
prefixes named in mc:Ignorable and refuses the file if one is missing.
"""
from __future__ import annotations

import io
import posixpath
import re
import zipfile
import xml.etree.ElementTree as ET
from dataclasses import dataclass

W = "http://schemas.openxmlformats.org/wordprocessingml/2006/main"
R = "http://schemas.openxmlformats.org/officeDocument/2006/relationships"
PKG_REL = "http://schemas.openxmlformats.org/package/2006/relationships"
XML_NS = "http://www.w3.org/XML/1998/namespace"
REL_TYPES = R  # relationship types start with this
MAIN_TYPES = (
    "http://schemas.openxmlformats.org/officeDocument/2006/relationships/officeDocument",
    "http://purl.oclc.org/ooxml/officeDocument/relationships/officeDocument",
)
XML_DECL = '<?xml version="1.0" encoding="UTF-8" standalone="yes"?>\r\n'


def w(tag: str) -> str:
    return f"{{{W}}}{tag}"


def local(tag: str) -> str:
    return tag.rsplit("}", 1)[-1]


def wattr(el: ET.Element, name: str, default: str | None = None) -> str | None:
    return el.get(w(name), default)


MAX_UNPACKED = 512 * 1024 * 1024  # a guard against zip bombs


class DocxError(Exception):
    """The file is not a Word document this tool can read."""


@dataclass
class Rel:
    id: str
    type: str
    target: str
    external: bool


class Package:
    def __init__(self, data: bytes, name: str = "document.docx"):
        self.name = name
        try:
            zf = zipfile.ZipFile(io.BytesIO(data))
        except zipfile.BadZipFile as e:
            raise DocxError(f"{name}: not a .docx file (not a zip package)") from e
        with zf:
            infos = zf.infolist()
            if sum(i.file_size for i in infos) > MAX_UNPACKED:
                raise DocxError(f"{name}: unpacks to more than {MAX_UNPACKED // (1024 * 1024)} MB")
            try:
                self.entries = [(info, zf.read(info)) for info in infos]
            except (zipfile.BadZipFile, NotImplementedError, OSError) as e:
                raise DocxError(f"{name}: a part of the package can't be read ({e})") from e
        self._names = {info.filename: i for i, (info, _) in enumerate(self.entries)}
        self._xml: dict[str, tuple[ET.Element, list[tuple[str, str]]]] = {}
        self._dirty: set[str] = set()
        self.main = self._main_part()

    @classmethod
    def open(cls, path) -> "Package":
        with open(path, "rb") as f:
            return cls(f.read(), str(path))

    # -- parts -------------------------------------------------------------------
    def has(self, part: str) -> bool:
        return part in self._names

    def raw(self, part: str) -> bytes:
        return self.entries[self._names[part]][1]

    def parts(self) -> list[str]:
        return [info.filename for info, _ in self.entries]

    def xml(self, part: str) -> ET.Element:
        if part not in self._xml:
            if part not in self._names:
                raise DocxError(f"{self.name}: missing part {part}")
            self._xml[part] = parse(self.raw(part), f"{self.name}:{part}")
        return self._xml[part][0]

    def touch(self, part: str) -> None:
        """Mark a parsed part as changed, so save() writes it again."""
        self.xml(part)
        self._dirty.add(part)

    def set_raw(self, part: str, data: bytes) -> None:
        info, _ = self.entries[self._names[part]]
        self.entries[self._names[part]] = (info, data)
        self._xml.pop(part, None)
        self._dirty.discard(part)

    def save(self) -> bytes:
        out = io.BytesIO()
        with zipfile.ZipFile(out, "w") as zf:
            for info, data in self.entries:
                if info.filename in self._dirty:
                    root, decls = self._xml[info.filename]
                    data = dump(root, decls)
                zf.writestr(info, data, compress_type=info.compress_type)
        return out.getvalue()

    def write(self, path) -> None:
        data = self.save()
        with open(path, "wb") as f:
            f.write(data)

    # -- relationships -------------------------------------------------------------
    def rels(self, part: str) -> dict[str, Rel]:
        folder, base = posixpath.split(part)
        rel_part = posixpath.join(folder, "_rels", base + ".rels")
        if not self.has(rel_part):
            return {}
        out = {}
        for el in ET.fromstring(self.raw(rel_part)):
            if local(el.tag) != "Relationship":
                continue
            external = el.get("TargetMode") == "External"
            target = el.get("Target", "")
            if not external:
                target = target.lstrip("/") if target.startswith("/") else posixpath.normpath(posixpath.join(folder, target))
            out[el.get("Id", "")] = Rel(el.get("Id", ""), el.get("Type", ""), target, external)
        return out

    def related(self, part: str, kind: str) -> list[Rel]:
        """Relationships of one kind (the last segment of the type, such as 'header')."""
        return [r for r in self.rels(part).values() if r.type.rsplit("/", 1)[-1] == kind and not r.external]

    def _main_part(self) -> str:
        for rel in self.rels("").values() if self.has("_rels/.rels") else []:
            if rel.type in MAIN_TYPES or rel.type.endswith("/officeDocument"):
                if self.has(rel.target):
                    return rel.target
        if self.has("word/document.xml"):
            return "word/document.xml"
        raise DocxError(f"{self.name}: no main document part; is this a Word file?")

    def next_revision_id(self) -> int:
        """One more than the largest w:id in any document story, so new ids never clash."""
        biggest = 0
        for name in self.parts():
            if not (name.startswith("word/") and name.endswith(".xml")) or "/_rels/" in name:
                continue
            if name in self._xml:
                values = (el.get(w("id")) for el in self._xml[name][0].iter())
            else:
                values = (m.decode() for m in re.findall(rb'w:id="(-?\d+)"', self.raw(name)))
            for v in values:
                if v and v.lstrip("-").isdigit():
                    biggest = max(biggest, int(v))
        return biggest + 1


def parse(data: bytes, label: str = "") -> tuple[ET.Element, list[tuple[str, str]]]:
    """Parse XML, registering its prefixes so they are written back unchanged."""
    decls: list[tuple[str, str]] = []
    root = None
    try:
        for event, item in ET.iterparse(io.BytesIO(data), events=("start-ns", "start")):
            if event == "start-ns":
                prefix, uri = item
                if root is None:
                    decls.append((prefix, uri))
                if prefix and not re.fullmatch(r"ns\d+", prefix):
                    try:
                        ET.register_namespace(prefix, uri)
                    except ValueError:
                        pass
            elif root is None:
                root = item
    except ET.ParseError as e:
        raise DocxError(f"{label}: broken XML ({e})") from e
    if root is None:
        raise DocxError(f"{label}: empty XML part")
    return root, decls


_ROOT_TAG = re.compile(r"<([^\s>/]+)([^>]*?)(/?)>")


def dump(root: ET.Element, decls: list[tuple[str, str]]) -> bytes:
    body = ET.tostring(root, encoding="unicode", short_empty_elements=True)
    m = _ROOT_TAG.match(body)
    if m and decls:
        present = set(re.findall(r'\sxmlns(?::([\w.\-]+))?="', m.group(2)))
        extra = "".join(
            f' xmlns{":" + p if p else ""}="{u}"' for p, u in decls if (p or "") not in present and p
        )
        if extra:
            body = body[: m.end(2)] + extra + body[m.end(2):]
    return (XML_DECL + body).encode("utf-8")


# -- run properties in schema order (Word rejects some files with elements out of order)
RPR_ORDER = [
    "ins", "del", "moveFrom", "moveTo",
    "rStyle", "rFonts", "b", "bCs", "i", "iCs", "caps", "smallCaps", "strike", "dstrike", "outline", "shadow",
    "emboss", "imprint", "noProof", "snapToGrid", "vanish", "webHidden", "color", "spacing", "w", "kern", "position",
    "sz", "szCs", "highlight", "u", "effect", "bdr", "shd", "fitText", "vertAlign", "rtl", "cs", "em", "lang",
    "eastAsianLayout", "specVanish", "oMath", "rPrChange",
]
PPR_ORDER = [
    "pStyle", "keepNext", "keepLines", "pageBreakBefore", "framePr", "widowControl", "numPr", "suppressLineNumbers",
    "pBdr", "shd", "tabs", "suppressAutoHyphens", "kinsoku", "wordWrap", "overflowPunct", "topLinePunct",
    "autoSpaceDE", "autoSpaceDN", "bidi", "adjustRightInd", "snapToGrid", "spacing", "ind", "contextualSpacing",
    "mirrorIndents", "suppressOverlap", "jc", "textDirection", "textAlignment", "textboxTightWrap", "outlineLvl",
    "divId", "cnfStyle", "rPr", "sectPr", "pPrChange",
]


def insert_ordered(parent: ET.Element, child: ET.Element, order: list[str]) -> ET.Element:
    """Put child into parent where the schema's sequence wants it, replacing one of the same name."""
    name = local(child.tag)
    rank = order.index(name) if name in order else len(order)
    for i, existing in enumerate(list(parent)):
        ename = local(existing.tag)
        if ename == name and existing.tag == child.tag:
            parent.remove(existing)
            parent.insert(i, child)
            return child
        erank = order.index(ename) if ename in order else len(order)
        if erank > rank:
            parent.insert(i, child)
            return child
    parent.append(child)
    return child


def set_prop(props: ET.Element, name: str, order: list[str], **attrs: str) -> ET.Element:
    el = ET.Element(w(name), {w(k): v for k, v in attrs.items()})
    return insert_ordered(props, el, order)
