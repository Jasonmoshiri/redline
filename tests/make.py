"""Build small but valid .docx files from WordprocessingML snippets, for tests and the benchmark."""
from __future__ import annotations

import io
import zipfile
from xml.sax.saxutils import escape

W_NS = "http://schemas.openxmlformats.org/wordprocessingml/2006/main"
R_NS = "http://schemas.openxmlformats.org/officeDocument/2006/relationships"
ROOT_NS = (
    f'xmlns:wpc="http://schemas.microsoft.com/office/word/2010/wordprocessingCanvas" '
    f'xmlns:mc="http://schemas.openxmlformats.org/markup-compatibility/2006" '
    f'xmlns:o="urn:schemas-microsoft-com:office:office" '
    f'xmlns:r="{R_NS}" '
    f'xmlns:m="http://schemas.openxmlformats.org/officeDocument/2006/math" '
    f'xmlns:v="urn:schemas-microsoft-com:vml" '
    f'xmlns:w10="urn:schemas-microsoft-com:office:word" '
    f'xmlns:w="{W_NS}" '
    f'xmlns:w14="http://schemas.microsoft.com/office/word/2010/wordml" '
    f'xmlns:w15="http://schemas.microsoft.com/office/word/2012/wordml" '
    f'xmlns:wne="http://schemas.microsoft.com/office/word/2006/wordml" '
    f'mc:Ignorable="w14 w15"'
)
DECL = '<?xml version="1.0" encoding="UTF-8" standalone="yes"?>\r\n'
REL = "http://schemas.openxmlformats.org/officeDocument/2006/relationships"
CT_MAIN = "application/vnd.openxmlformats-officedocument.wordprocessingml"

STYLES = f"""{DECL}<w:styles {ROOT_NS}>
<w:docDefaults><w:rPrDefault><w:rPr><w:rFonts w:ascii="Calibri" w:hAnsi="Calibri" w:eastAsia="Calibri" w:cs="Times New Roman"/><w:sz w:val="22"/><w:szCs w:val="22"/><w:lang w:val="en-US" w:eastAsia="en-US" w:bidi="ar-SA"/></w:rPr></w:rPrDefault><w:pPrDefault><w:pPr><w:spacing w:after="160" w:line="259" w:lineRule="auto"/></w:pPr></w:pPrDefault></w:docDefaults>
<w:style w:type="paragraph" w:default="1" w:styleId="Normal"><w:name w:val="Normal"/><w:qFormat/></w:style>
<w:style w:type="paragraph" w:styleId="Title"><w:name w:val="Title"/><w:basedOn w:val="Normal"/><w:next w:val="Normal"/><w:qFormat/><w:pPr><w:jc w:val="center"/></w:pPr><w:rPr><w:b/><w:caps/><w:sz w:val="32"/></w:rPr></w:style>
<w:style w:type="paragraph" w:styleId="Heading1"><w:name w:val="heading 1"/><w:basedOn w:val="Normal"/><w:next w:val="Normal"/><w:qFormat/><w:pPr><w:keepNext/><w:spacing w:before="240"/><w:outlineLvl w:val="0"/></w:pPr><w:rPr><w:b/><w:sz w:val="26"/></w:rPr></w:style>
<w:style w:type="paragraph" w:styleId="ListParagraph"><w:name w:val="List Paragraph"/><w:basedOn w:val="Normal"/><w:pPr><w:ind w:left="720"/></w:pPr></w:style>
<w:style w:type="paragraph" w:styleId="FootnoteText"><w:name w:val="footnote text"/><w:basedOn w:val="Normal"/><w:pPr><w:spacing w:after="0" w:line="240" w:lineRule="auto"/></w:pPr><w:rPr><w:sz w:val="20"/></w:rPr></w:style>
<w:style w:type="paragraph" w:styleId="Header"><w:name w:val="header"/><w:basedOn w:val="Normal"/></w:style>
<w:style w:type="paragraph" w:styleId="Footer"><w:name w:val="footer"/><w:basedOn w:val="Normal"/></w:style>
<w:style w:type="character" w:default="1" w:styleId="DefaultParagraphFont"><w:name w:val="Default Paragraph Font"/><w:uiPriority w:val="1"/><w:semiHidden/></w:style>
<w:style w:type="character" w:styleId="Hyperlink"><w:name w:val="Hyperlink"/><w:basedOn w:val="DefaultParagraphFont"/><w:rPr><w:color w:val="0563C1"/><w:u w:val="single"/></w:rPr></w:style>
<w:style w:type="character" w:styleId="FootnoteReference"><w:name w:val="footnote reference"/><w:basedOn w:val="DefaultParagraphFont"/><w:rPr><w:vertAlign w:val="superscript"/></w:rPr></w:style>
<w:style w:type="character" w:styleId="DefinedTerm"><w:name w:val="Defined Term"/><w:basedOn w:val="DefaultParagraphFont"/><w:rPr><w:b/></w:rPr></w:style>
<w:style w:type="character" w:styleId="Quiet"><w:name w:val="Quiet"/><w:basedOn w:val="DefaultParagraphFont"/><w:rPr><w:vanish/></w:rPr></w:style>
<w:style w:type="table" w:default="1" w:styleId="TableNormal"><w:name w:val="Normal Table"/><w:tblPr><w:tblInd w:w="0" w:type="dxa"/><w:tblCellMar><w:top w:w="0" w:type="dxa"/><w:left w:w="108" w:type="dxa"/><w:bottom w:w="0" w:type="dxa"/><w:right w:w="108" w:type="dxa"/></w:tblCellMar></w:tblPr></w:style>
<w:style w:type="table" w:styleId="TableGrid"><w:name w:val="Table Grid"/><w:basedOn w:val="TableNormal"/><w:tblPr><w:tblBorders><w:top w:val="single" w:sz="4" w:space="0" w:color="auto"/><w:left w:val="single" w:sz="4" w:space="0" w:color="auto"/><w:bottom w:val="single" w:sz="4" w:space="0" w:color="auto"/><w:right w:val="single" w:sz="4" w:space="0" w:color="auto"/><w:insideH w:val="single" w:sz="4" w:space="0" w:color="auto"/><w:insideV w:val="single" w:sz="4" w:space="0" w:color="auto"/></w:tblBorders></w:tblPr></w:style>
</w:styles>"""

SETTINGS = f"""{DECL}<w:settings {ROOT_NS}><w:zoom w:percent="100"/><w:defaultTabStop w:val="720"/><w:characterSpacingControl w:val="doNotCompress"/><w:footnotePr><w:footnote w:id="-1"/><w:footnote w:id="0"/></w:footnotePr><w:endnotePr><w:endnote w:id="-1"/><w:endnote w:id="0"/></w:endnotePr><w:compat><w:compatSetting w:name="compatibilityMode" w:uri="http://schemas.microsoft.com/office/word" w:val="15"/></w:compat></w:settings>"""

SEPARATORS = {
    "footnote": '<w:footnote w:type="separator" w:id="-1"><w:p><w:pPr><w:spacing w:after="0" w:line="240" w:lineRule="auto"/></w:pPr><w:r><w:separator/></w:r></w:p></w:footnote>'
                '<w:footnote w:type="continuationSeparator" w:id="0"><w:p><w:pPr><w:spacing w:after="0" w:line="240" w:lineRule="auto"/></w:pPr><w:r><w:continuationSeparator/></w:r></w:p></w:footnote>',
    "endnote": '<w:endnote w:type="separator" w:id="-1"><w:p><w:pPr><w:spacing w:after="0" w:line="240" w:lineRule="auto"/></w:pPr><w:r><w:separator/></w:r></w:p></w:endnote>'
               '<w:endnote w:type="continuationSeparator" w:id="0"><w:p><w:pPr><w:spacing w:after="0" w:line="240" w:lineRule="auto"/></w:pPr><w:r><w:continuationSeparator/></w:r></w:p></w:endnote>',
}


def p(text: str = "", style: str = "", rpr: str = "", ppr: str = "") -> str:
    """One paragraph with one run of plain text."""
    props = (f'<w:pStyle w:val="{style}"/>' if style else "") + ppr
    run = f'<w:r>{f"<w:rPr>{rpr}</w:rPr>" if rpr else ""}<w:t xml:space="preserve">{escape(text)}</w:t></w:r>' if text else ""
    return f'<w:p>{f"<w:pPr>{props}</w:pPr>" if props else ""}{run}</w:p>'


def r(text: str, rpr: str = "") -> str:
    return f'<w:r>{f"<w:rPr>{rpr}</w:rPr>" if rpr else ""}<w:t xml:space="preserve">{escape(text)}</w:t></w:r>'


def docx(body: str, *, header: str = "", footer: str = "", footnotes: dict[int, str] | None = None,
         links: dict[str, str] | None = None, comments: str = "", title: str = "Sample") -> bytes:
    """A package Word opens: body, styles, settings, notes, and optional header, footer and links."""
    footnotes = footnotes or {}
    links = links or {}
    rels = [
        ("rIdStyles", f"{REL}/styles", "styles.xml", ""),
        ("rIdSettings", f"{REL}/settings", "settings.xml", ""),
        ("rIdFootnotes", f"{REL}/footnotes", "footnotes.xml", ""),
        ("rIdEndnotes", f"{REL}/endnotes", "endnotes.xml", ""),
    ]
    overrides = [
        ("/word/document.xml", f"{CT_MAIN}.document.main+xml"),
        ("/word/styles.xml", f"{CT_MAIN}.styles+xml"),
        ("/word/settings.xml", f"{CT_MAIN}.settings+xml"),
        ("/word/footnotes.xml", f"{CT_MAIN}.footnotes+xml"),
        ("/word/endnotes.xml", f"{CT_MAIN}.endnotes+xml"),
        ("/docProps/core.xml", "application/vnd.openxmlformats-package.core-properties+xml"),
    ]
    parts: dict[str, str] = {}
    sect_refs = ""
    if header:
        rels.append(("rIdHeader1", f"{REL}/header", "header1.xml", ""))
        overrides.append(("/word/header1.xml", f"{CT_MAIN}.header+xml"))
        parts["word/header1.xml"] = f"{DECL}<w:hdr {ROOT_NS}>{header}</w:hdr>"
        sect_refs += '<w:headerReference w:type="default" r:id="rIdHeader1"/>'
    if footer:
        rels.append(("rIdFooter1", f"{REL}/footer", "footer1.xml", ""))
        overrides.append(("/word/footer1.xml", f"{CT_MAIN}.footer+xml"))
        parts["word/footer1.xml"] = f"{DECL}<w:ftr {ROOT_NS}>{footer}</w:ftr>"
        sect_refs += '<w:footerReference w:type="default" r:id="rIdFooter1"/>'
    if comments:
        rels.append(("rIdComments", f"{REL}/comments", "comments.xml", ""))
        overrides.append(("/word/comments.xml", f"{CT_MAIN}.comments+xml"))
        parts["word/comments.xml"] = f"{DECL}<w:comments {ROOT_NS}>{comments}</w:comments>"
    for rid, url in links.items():
        rels.append((rid, f"{REL}/hyperlink", url, "External"))
    notes = "".join(f'<w:footnote w:id="{n}">{xml}</w:footnote>' for n, xml in sorted(footnotes.items()))
    parts["word/footnotes.xml"] = f"{DECL}<w:footnotes {ROOT_NS}>{SEPARATORS['footnote']}{notes}</w:footnotes>"
    parts["word/endnotes.xml"] = f"{DECL}<w:endnotes {ROOT_NS}>{SEPARATORS['endnote']}</w:endnotes>"
    sect = (f'<w:sectPr>{sect_refs}<w:pgSz w:w="12240" w:h="15840"/>'
            '<w:pgMar w:top="1440" w:right="1440" w:bottom="1440" w:left="1440" w:header="720" w:footer="720" w:gutter="0"/>'
            '<w:cols w:space="720"/></w:sectPr>')
    parts["word/document.xml"] = f"{DECL}<w:document {ROOT_NS}><w:body>{body}{sect}</w:body></w:document>"
    parts["word/styles.xml"] = STYLES
    parts["word/settings.xml"] = SETTINGS
    parts["docProps/core.xml"] = (
        f'{DECL}<cp:coreProperties xmlns:cp="http://schemas.openxmlformats.org/package/2006/metadata/core-properties" '
        'xmlns:dc="http://purl.org/dc/elements/1.1/" xmlns:dcterms="http://purl.org/dc/terms/" '
        'xmlns:xsi="http://www.w3.org/2001/XMLSchema-instance">'
        f"<dc:title>{escape(title)}</dc:title></cp:coreProperties>"
    )
    content_types = (
        f'{DECL}<Types xmlns="http://schemas.openxmlformats.org/package/2006/content-types">'
        '<Default Extension="rels" ContentType="application/vnd.openxmlformats-package.relationships+xml"/>'
        '<Default Extension="xml" ContentType="application/xml"/>'
        + "".join(f'<Override PartName="{n}" ContentType="{t}"/>' for n, t in overrides)
        + "</Types>"
    )
    root_rels = (
        f'{DECL}<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships">'
        f'<Relationship Id="rId1" Type="{REL}/officeDocument" Target="word/document.xml"/>'
        '<Relationship Id="rId2" Type="http://schemas.openxmlformats.org/package/2006/relationships/metadata/core-properties" Target="docProps/core.xml"/>'
        "</Relationships>"
    )
    doc_rels = (
        f'{DECL}<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships">'
        + "".join(f'<Relationship Id="{i}" Type="{t}" Target="{escape(tg)}"' + (f' TargetMode="{m}"' if m else "") + "/>" for i, t, tg, m in rels)
        + "</Relationships>"
    )
    out = io.BytesIO()
    files = {"[Content_Types].xml": content_types, "_rels/.rels": root_rels, "word/_rels/document.xml.rels": doc_rels, **parts}
    with zipfile.ZipFile(out, "w", zipfile.ZIP_DEFLATED) as zf:
        for name, xml in files.items():
            # a fixed timestamp, so the same input always builds the same bytes
            zf.writestr(zipfile.ZipInfo(name, date_time=(2026, 1, 1, 0, 0, 0)), xml, compress_type=zipfile.ZIP_DEFLATED)
    return out.getvalue()
