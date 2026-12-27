"""Minimal Word (.docx) writer, standard library only.

Supports what Granola notes need: headings, paragraphs, nested bullet and
numbered lists, bold/italic text and hyperlinks. Output is deterministic (same
content gives identical bytes), so unchanged notes can be detected by comparing
files.
"""

import io
import re
import zipfile
from xml.sax.saxutils import escape

FONT = "Calibri"
# Control characters that are not allowed in XML.
INVALID_XML_RE = re.compile(r"[\x00-\x08\x0b\x0c\x0e-\x1f]")
ZIP_DATE = (2020, 1, 1, 0, 0, 0)

NS = ('xmlns:w="http://schemas.openxmlformats.org/wordprocessingml/2006/main" '
      'xmlns:r="http://schemas.openxmlformats.org/officeDocument/2006/relationships"')
REL_NS = "http://schemas.openxmlformats.org/officeDocument/2006/relationships"
PKG_REL_NS = "http://schemas.openxmlformats.org/package/2006/relationships"

BULLETS = ["•", "◦", "▪"]  # • ◦ ▪, repeating by level


def _text(s):
    return escape(INVALID_XML_RE.sub("", s))


class Document:
    """Build a document block by block, then call to_bytes()."""

    def __init__(self, title):
        self.title = title
        self.body = []
        self.links = []          # hyperlink targets; index -> rId
        self.ordered_lists = 0   # each numbered list restarts at 1

    # -- runs ---------------------------------------------------------------

    def _runs(self, runs):
        """runs: list of (text, {"bold", "italic", "link", "color"})."""
        out = []
        for text, fmt in runs:
            props = ""
            if fmt.get("link"):
                props += '<w:rStyle w:val="Hyperlink"/>'
            if fmt.get("bold"):
                props += "<w:b/>"
            if fmt.get("italic"):
                props += "<w:i/>"
            if fmt.get("color"):
                props += f'<w:color w:val="{fmt["color"]}"/>'
            run = (f"<w:r>{f'<w:rPr>{props}</w:rPr>' if props else ''}"
                   f'<w:t xml:space="preserve">{_text(text)}</w:t></w:r>')
            if fmt.get("link"):
                self.links.append(fmt["link"])
                run = f'<w:hyperlink r:id="rIdLink{len(self.links)}">{run}</w:hyperlink>'
            out.append(run)
        return "".join(out)

    def _para(self, runs, props=""):
        self.body.append(f"<w:p>{f'<w:pPr>{props}</w:pPr>' if props else ''}"
                         f"{self._runs(runs)}</w:p>")

    # -- blocks -------------------------------------------------------------

    def heading(self, runs, level):
        self._para(runs, f'<w:pStyle w:val="Heading{max(1, min(level, 6))}"/>')

    def paragraph(self, runs, style=None):
        self._para(runs, f'<w:pStyle w:val="{style}"/>' if style else "")

    def list_item(self, runs, depth, ordered, list_id):
        num_id = list_id + 1 if ordered else 1
        self._para(runs, '<w:pStyle w:val="ListParagraph"/>'
                         f'<w:numPr><w:ilvl w:val="{min(depth, 8)}"/>'
                         f'<w:numId w:val="{num_id}"/></w:numPr>')

    def list_continuation(self, runs, depth):
        self._para(runs, '<w:pStyle w:val="ListParagraph"/>'
                         f'<w:ind w:left="{720 * (min(depth, 8) + 1)}"/>')

    def new_ordered_list(self):
        self.ordered_lists += 1
        return self.ordered_lists

    # -- package ------------------------------------------------------------

    def _numbering(self):
        def levels(ordered):
            out = []
            for i in range(9):
                fmt, text = (("decimal", f"%{i + 1}.") if ordered
                             else ("bullet", BULLETS[i % 3]))
                font = "" if ordered else f'<w:rPr><w:rFonts w:ascii="{FONT}" w:hAnsi="{FONT}"/></w:rPr>'
                out.append(
                    f'<w:lvl w:ilvl="{i}"><w:start w:val="1"/><w:numFmt w:val="{fmt}"/>'
                    f'<w:lvlText w:val="{text}"/><w:lvlJc w:val="left"/>'
                    f'<w:pPr><w:ind w:left="{720 * (i + 1)}" w:hanging="360"/></w:pPr>'
                    f"{font}</w:lvl>")
            return "".join(out)

        nums = ['<w:num w:numId="1"><w:abstractNumId w:val="0"/></w:num>']
        for i in range(1, self.ordered_lists + 1):
            nums.append(f'<w:num w:numId="{i + 1}"><w:abstractNumId w:val="1"/>'
                        '<w:lvlOverride w:ilvl="0"><w:startOverride w:val="1"/>'
                        "</w:lvlOverride></w:num>")
        return ('<?xml version="1.0" encoding="UTF-8" standalone="yes"?>'
                f"<w:numbering {NS}>"
                f'<w:abstractNum w:abstractNumId="0"><w:multiLevelType w:val="hybridMultilevel"/>{levels(False)}</w:abstractNum>'
                f'<w:abstractNum w:abstractNumId="1"><w:multiLevelType w:val="hybridMultilevel"/>{levels(True)}</w:abstractNum>'
                f"{''.join(nums)}</w:numbering>")

    @staticmethod
    def _styles():
        def heading(n, size, before, color="1F3864"):
            return (f'<w:style w:type="paragraph" w:styleId="Heading{n}">'
                    f'<w:name w:val="heading {n}"/><w:basedOn w:val="Normal"/>'
                    '<w:next w:val="Normal"/><w:qFormat/>'
                    f'<w:pPr><w:keepNext/><w:spacing w:before="{before}" w:after="80"/>'
                    f'<w:outlineLvl w:val="{n - 1}"/></w:pPr>'
                    f'<w:rPr><w:b/><w:color w:val="{color}"/><w:sz w:val="{size}"/>'
                    f'<w:szCs w:val="{size}"/></w:rPr></w:style>')

        return ('<?xml version="1.0" encoding="UTF-8" standalone="yes"?>'
                f"<w:styles {NS}>"
                "<w:docDefaults><w:rPrDefault><w:rPr>"
                f'<w:rFonts w:ascii="{FONT}" w:hAnsi="{FONT}" w:eastAsia="{FONT}" w:cs="{FONT}"/>'
                '<w:sz w:val="22"/><w:szCs w:val="22"/><w:lang w:val="en-US"/>'
                "</w:rPr></w:rPrDefault><w:pPrDefault><w:pPr>"
                '<w:spacing w:after="120" w:line="264" w:lineRule="auto"/>'
                "</w:pPr></w:pPrDefault></w:docDefaults>"
                '<w:style w:type="paragraph" w:default="1" w:styleId="Normal">'
                '<w:name w:val="Normal"/><w:qFormat/></w:style>'
                + heading(1, 36, 0)
                + heading(2, 28, 360)
                + heading(3, 24, 240, "2F5496")
                + heading(4, 22, 200, "2F5496")
                + heading(5, 22, 160, "404040")
                + heading(6, 22, 160, "404040")
                + '<w:style w:type="paragraph" w:styleId="ListParagraph">'
                '<w:name w:val="List Paragraph"/><w:basedOn w:val="Normal"/><w:qFormat/>'
                '<w:pPr><w:spacing w:after="40"/><w:contextualSpacing/></w:pPr></w:style>'
                '<w:style w:type="paragraph" w:styleId="Details">'
                '<w:name w:val="Details"/><w:basedOn w:val="Normal"/>'
                '<w:pPr><w:spacing w:after="20"/></w:pPr>'
                '<w:rPr><w:color w:val="595959"/><w:sz w:val="20"/><w:szCs w:val="20"/></w:rPr></w:style>'
                '<w:style w:type="character" w:styleId="Hyperlink">'
                '<w:name w:val="Hyperlink"/><w:rPr><w:color w:val="0563C1"/>'
                '<w:u w:val="single"/></w:rPr></w:style>'
                "</w:styles>")

    def to_bytes(self):
        document = ('<?xml version="1.0" encoding="UTF-8" standalone="yes"?>'
                    f"<w:document {NS}><w:body>{''.join(self.body)}"
                    '<w:sectPr><w:pgSz w:w="12240" w:h="15840"/>'
                    '<w:pgMar w:top="1440" w:right="1440" w:bottom="1440" w:left="1440" '
                    'w:header="720" w:footer="720" w:gutter="0"/></w:sectPr>'
                    "</w:body></w:document>")
        doc_rels = [
            f'<Relationship Id="rIdStyles" Type="{REL_NS}/styles" Target="styles.xml"/>',
            f'<Relationship Id="rIdNumbering" Type="{REL_NS}/numbering" Target="numbering.xml"/>',
        ]
        for i, url in enumerate(self.links, 1):
            doc_rels.append(f'<Relationship Id="rIdLink{i}" Type="{REL_NS}/hyperlink" '
                            f'Target="{escape(url, {chr(34): "&quot;"})}" TargetMode="External"/>')
        parts = {
            "[Content_Types].xml":
                '<?xml version="1.0" encoding="UTF-8" standalone="yes"?>'
                '<Types xmlns="http://schemas.openxmlformats.org/package/2006/content-types">'
                '<Default Extension="rels" ContentType="application/vnd.openxmlformats-package.relationships+xml"/>'
                '<Default Extension="xml" ContentType="application/xml"/>'
                '<Override PartName="/word/document.xml" ContentType="application/vnd.openxmlformats-officedocument.wordprocessingml.document.main+xml"/>'
                '<Override PartName="/word/styles.xml" ContentType="application/vnd.openxmlformats-officedocument.wordprocessingml.styles+xml"/>'
                '<Override PartName="/word/numbering.xml" ContentType="application/vnd.openxmlformats-officedocument.wordprocessingml.numbering+xml"/>'
                '<Override PartName="/docProps/core.xml" ContentType="application/vnd.openxmlformats-package.core-properties+xml"/>'
                "</Types>",
            "_rels/.rels":
                '<?xml version="1.0" encoding="UTF-8" standalone="yes"?>'
                f'<Relationships xmlns="{PKG_REL_NS}">'
                f'<Relationship Id="rId1" Type="{REL_NS}/officeDocument" Target="word/document.xml"/>'
                '<Relationship Id="rId2" Type="http://schemas.openxmlformats.org/package/2006/relationships/metadata/core-properties" Target="docProps/core.xml"/>'
                "</Relationships>",
            "docProps/core.xml":
                '<?xml version="1.0" encoding="UTF-8" standalone="yes"?>'
                '<cp:coreProperties xmlns:cp="http://schemas.openxmlformats.org/package/2006/metadata/core-properties" '
                'xmlns:dc="http://purl.org/dc/elements/1.1/">'
                f"<dc:title>{_text(self.title)}</dc:title><dc:creator>Granola Backup</dc:creator>"
                "</cp:coreProperties>",
            "word/_rels/document.xml.rels":
                '<?xml version="1.0" encoding="UTF-8" standalone="yes"?>'
                f'<Relationships xmlns="{PKG_REL_NS}">{"".join(doc_rels)}</Relationships>',
            "word/document.xml": document,
            "word/styles.xml": self._styles(),
            "word/numbering.xml": self._numbering(),
        }
        buf = io.BytesIO()
        with zipfile.ZipFile(buf, "w") as z:
            for name, xml in parts.items():
                info = zipfile.ZipInfo(name, date_time=ZIP_DATE)
                info.compress_type = zipfile.ZIP_DEFLATED
                z.writestr(info, xml.encode("utf-8"))
        return buf.getvalue()


# ---------------------------------------------------------------------------
# Markdown (the subset Granola produces) -> Document

INLINE_RE = re.compile(
    r"\[(?P<ltext>[^\]]+)\]\((?P<url>[^)\s]+)\)"
    r"|\*\*(?P<bold>.+?)\*\*"
    r"|(?<![*\w])\*(?!\s)(?P<italic>.+?)(?<!\s)\*(?![*\w])")
LIST_ITEM_RE = re.compile(r"^(\s*)([-*+]|\d+[.)])\s+(.*)$")
HEADING_RE = re.compile(r"^(#{1,6})\s+(.*)$")


def inline_runs(text):
    runs, pos = [], 0
    for m in INLINE_RE.finditer(text):
        if m.start() > pos:
            runs.append((text[pos:m.start()], {}))
        if m.group("url"):
            runs.append((m.group("ltext"), {"link": m.group("url")}))
        elif m.group("bold"):
            runs.append((m.group("bold"), {"bold": True}))
        else:
            runs.append((m.group("italic"), {"italic": True}))
        pos = m.end()
    if pos < len(text):
        runs.append((text[pos:], {}))
    return runs


def add_markdown(doc, md, top_heading_level):
    """Append Markdown to doc. The largest heading in md becomes top_heading_level."""
    lines = md.splitlines()
    used = sorted({len(m.group(1)) for m in (HEADING_RE.match(l.strip()) for l in lines) if m})
    level_for = {n: top_heading_level + i for i, n in enumerate(used)}

    lists = []  # stack of (indent, ordered, list_id)
    para = []

    def flush_para():
        if para:
            doc.paragraph(inline_runs(" ".join(para)))
            para.clear()

    for line in lines:
        if not line.strip():
            flush_para()
            continue
        heading = HEADING_RE.match(line.strip())
        item = LIST_ITEM_RE.match(line)
        if heading:
            flush_para()
            lists.clear()
            doc.heading(inline_runs(heading.group(2)), level_for[len(heading.group(1))])
        elif item:
            flush_para()
            indent = len(item.group(1).expandtabs(4))
            ordered = item.group(2)[0].isdigit()
            while lists and lists[-1][0] > indent:
                lists.pop()
            if lists and lists[-1][0] == indent and lists[-1][1] != ordered:
                lists.pop()
            if not lists or lists[-1][0] < indent:
                lists.append((indent, ordered, doc.new_ordered_list() if ordered else 0))
            doc.list_item(inline_runs(item.group(3)), len(lists) - 1, ordered, lists[-1][2])
        elif lists and line[:1].isspace():
            # Indented text under a list item belongs to that item.
            doc.list_continuation(inline_runs(line.strip()), len(lists) - 1)
        else:
            lists.clear()
            para.append(line.strip())
    flush_para()
