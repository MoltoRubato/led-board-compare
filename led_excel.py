"""A small Excel (.xlsx) writer: text, numbers, a few cell styles, links and one picture per sheet.

The offline Windows package has no spreadsheet library, and the report needs only this much.
Excel and WPS both open the result.
"""
import math
import os
import re
import zipfile
from pathlib import Path
from xml.sax.saxutils import escape, quoteattr

FONT = "等线"  # the default font of Chinese Excel; other programs fall back to their own

# Cell styles by name. The order matches <cellXfs> in STYLES_XML.
STYLE = {name: i for i, name in enumerate(
    ["text", "head", "pass", "warn", "fail", "wrap", "title", "link", "number", "label"])}

STYLES_XML = f"""<?xml version="1.0" encoding="UTF-8" standalone="yes"?>
<styleSheet xmlns="http://schemas.openxmlformats.org/spreadsheetml/2006/main">
<numFmts count="1"><numFmt numFmtId="164" formatCode="0.00"/></numFmts>
<fonts count="7">
<font><sz val="11"/><name val="{FONT}"/></font>
<font><b/><sz val="11"/><name val="{FONT}"/></font>
<font><b/><sz val="11"/><color rgb="FF1E7B34"/><name val="{FONT}"/></font>
<font><b/><sz val="11"/><color rgb="FF9A5B00"/><name val="{FONT}"/></font>
<font><b/><sz val="11"/><color rgb="FFC0392B"/><name val="{FONT}"/></font>
<font><b/><sz val="14"/><name val="{FONT}"/></font>
<font><u/><sz val="11"/><color rgb="FF1F5FA8"/><name val="{FONT}"/></font>
</fonts>
<fills count="6">
<fill><patternFill patternType="none"/></fill>
<fill><patternFill patternType="gray125"/></fill>
<fill><patternFill patternType="solid"><fgColor rgb="FFEEF1F3"/></patternFill></fill>
<fill><patternFill patternType="solid"><fgColor rgb="FFE6F4EA"/></patternFill></fill>
<fill><patternFill patternType="solid"><fgColor rgb="FFFDF1DC"/></patternFill></fill>
<fill><patternFill patternType="solid"><fgColor rgb="FFFBE4E1"/></patternFill></fill>
</fills>
<borders count="2">
<border/>
<border><bottom style="thin"><color rgb="FFB8C2C7"/></bottom></border>
</borders>
<cellStyleXfs count="1"><xf/></cellStyleXfs>
<cellXfs count="{len(STYLE)}">
<xf fontId="0" fillId="0" borderId="0"><alignment vertical="top"/></xf>
<xf fontId="1" fillId="2" borderId="1" applyFont="1" applyFill="1" applyBorder="1"><alignment vertical="center"/></xf>
<xf fontId="2" fillId="3" borderId="0" applyFont="1" applyFill="1"><alignment vertical="top"/></xf>
<xf fontId="3" fillId="4" borderId="0" applyFont="1" applyFill="1"><alignment vertical="top"/></xf>
<xf fontId="4" fillId="5" borderId="0" applyFont="1" applyFill="1"><alignment vertical="top"/></xf>
<xf fontId="0" fillId="0" borderId="0" applyAlignment="1"><alignment vertical="top" wrapText="1"/></xf>
<xf fontId="5" fillId="0" borderId="0" applyFont="1"/>
<xf fontId="6" fillId="0" borderId="0" applyFont="1"><alignment vertical="top"/></xf>
<xf fontId="0" fillId="0" borderId="0" numFmtId="164" applyNumberFormat="1"><alignment vertical="top"/></xf>
<xf fontId="1" fillId="0" borderId="0" applyFont="1"><alignment vertical="top"/></xf>
</cellXfs>
<cellStyles count="1"><cellStyle name="Normal" xfId="0" builtinId="0"/></cellStyles>
</styleSheet>"""

NS = ('xmlns="http://schemas.openxmlformats.org/spreadsheetml/2006/main" '
      'xmlns:r="http://schemas.openxmlformats.org/officeDocument/2006/relationships"')
REL = "http://schemas.openxmlformats.org/officeDocument/2006/relationships"
NOT_XML = re.compile("[\x00-\x08\x0b\x0c\x0e-\x1f]")
EMU = 9525  # English Metric Units in one screen pixel


def column(index):
    """0 -> A, 26 -> AA."""
    name = ""
    index += 1
    while index:
        index, rest = divmod(index - 1, 26)
        name = chr(65 + rest) + name
    return name


def number(text):
    """A CSV value as a number when it is one, so Excel can sort and add it."""
    try:
        value = float(text)
    except (TypeError, ValueError):
        return text
    if not math.isfinite(value):
        return text
    return int(value) if value.is_integer() and "." not in str(text) else round(value, 2)


class Sheet:
    def __init__(self, name, widths=(), freeze=0):
        self.name, self.widths, self.freeze = name, list(widths), freeze
        self.rows, self.links, self.filter, self.picture = [], {}, None, None

    def add(self, values, style="text", styles=None):
        """Append a row and return its number (from 1). `styles` maps a column to its own style."""
        styles = styles or {}
        self.rows.append([(value, styles.get(c, style)) for c, value in enumerate(values)])
        return len(self.rows)

    def link(self, row, col, target):
        self.links[(row, col)] = target

    def table(self, first_row, last_row, columns):
        """Filter buttons on a header row and the rows below it."""
        self.filter = f"A{first_row}:{column(columns - 1)}{max(last_row, first_row)}"

    def place(self, png, width, height, col, row):
        """One picture with its top left corner in a cell, `width` x `height` screen pixels."""
        self.picture = (png, width, height, col, row)

    def xml(self):
        out = [f'<?xml version="1.0" encoding="UTF-8" standalone="yes"?><worksheet {NS}>']
        if self.freeze:
            out.append(f'<sheetViews><sheetView workbookViewId="0"><pane ySplit="{self.freeze}" '
                       f'topLeftCell="A{self.freeze + 1}" activePane="bottomLeft" state="frozen"/></sheetView></sheetViews>')
        if self.widths:
            out.append("<cols>" + "".join(f'<col min="{i + 1}" max="{i + 1}" width="{w}" customWidth="1"/>'
                                          for i, w in enumerate(self.widths)) + "</cols>")
        out.append("<sheetData>")
        for r, row in enumerate(self.rows, 1):
            cells = "".join(self.cell(f"{column(c)}{r}", value, style) for c, (value, style) in enumerate(row))
            out.append(f'<row r="{r}">{cells}</row>')
        out.append("</sheetData>")
        if self.filter:
            out.append(f'<autoFilter ref="{self.filter}"/>')
        if self.links:
            out.append("<hyperlinks>" + "".join(f'<hyperlink ref="{column(c)}{r}" r:id="rIdL{i}"/>'
                                                for i, (r, c) in enumerate(self.links)) + "</hyperlinks>")
        out.append('<pageMargins left="0.5" right="0.5" top="0.6" bottom="0.6" header="0.3" footer="0.3"/>')
        if self.picture:
            out.append('<drawing r:id="rIdD"/>')
        out.append("</worksheet>")
        return "".join(out)

    @staticmethod
    def cell(ref, value, style):
        s = STYLE[style]
        if value is None or value == "":
            return f'<c r="{ref}" s="{s}"/>' if s else ""
        if isinstance(value, (int, float)) and not isinstance(value, bool):
            if not math.isfinite(value):
                return ""
            if isinstance(value, float) and style == "text":
                s = STYLE["number"]
            return f'<c r="{ref}" s="{s}"><v>{value}</v></c>'
        text = escape(NOT_XML.sub("", str(value)))
        return f'<c r="{ref}" s="{s}" t="inlineStr"><is><t xml:space="preserve">{text}</t></is></c>'

    def rels(self, drawing):
        links = "".join(f'<Relationship Id="rIdL{i}" Type="{REL}/hyperlink" Target={quoteattr(target)} TargetMode="External"/>'
                        for i, target in enumerate(self.links.values()))
        picture = f'<Relationship Id="rIdD" Type="{REL}/drawing" Target="../drawings/drawing{drawing}.xml"/>' if self.picture else ""
        return f'<?xml version="1.0" encoding="UTF-8" standalone="yes"?><Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships">{links}{picture}</Relationships>'


def drawing_xml(sheet):
    _, width, height, col, row = sheet.picture
    cx, cy = width * EMU, height * EMU
    return ('<?xml version="1.0" encoding="UTF-8" standalone="yes"?>'
            '<xdr:wsDr xmlns:xdr="http://schemas.openxmlformats.org/drawingml/2006/spreadsheetDrawing" '
            'xmlns:a="http://schemas.openxmlformats.org/drawingml/2006/main" '
            f'xmlns:r="{REL}"><xdr:oneCellAnchor>'
            f'<xdr:from><xdr:col>{col}</xdr:col><xdr:colOff>0</xdr:colOff><xdr:row>{row}</xdr:row><xdr:rowOff>0</xdr:rowOff></xdr:from>'
            f'<xdr:ext cx="{cx}" cy="{cy}"/><xdr:pic><xdr:nvPicPr><xdr:cNvPr id="2" name="picture"/>'
            '<xdr:cNvPicPr><a:picLocks noChangeAspect="1"/></xdr:cNvPicPr></xdr:nvPicPr>'
            '<xdr:blipFill><a:blip r:embed="rId1"/><a:stretch><a:fillRect/></a:stretch></xdr:blipFill>'
            f'<xdr:spPr><a:xfrm><a:off x="0" y="0"/><a:ext cx="{cx}" cy="{cy}"/></a:xfrm>'
            '<a:prstGeom prst="rect"><a:avLst/></a:prstGeom></xdr:spPr></xdr:pic><xdr:clientData/></xdr:oneCellAnchor></xdr:wsDr>')


def write(path, sheets):
    """Write the sheets, in order, as one workbook at `path`.

    The workbook is written to a temporary file first and then renamed, so a program that opens `path`
    never sees half a workbook. On Windows the rename fails with PermissionError while Excel has `path` open.
    """
    path = Path(path)
    temporary = path.with_name(f".{path.stem}.tmp{path.suffix}")
    try:
        write_zip(temporary, sheets)
        os.replace(temporary, path)
    finally:
        temporary.unlink(missing_ok=True)


def write_zip(path, sheets):
    pictures = [s for s in sheets if s.picture]
    types = ['<Override PartName="/xl/workbook.xml" ContentType="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet.main+xml"/>',
             '<Override PartName="/xl/styles.xml" ContentType="application/vnd.openxmlformats-officedocument.spreadsheetml.styles+xml"/>']
    types += [f'<Override PartName="/xl/worksheets/sheet{i}.xml" ContentType="application/vnd.openxmlformats-officedocument.spreadsheetml.worksheet+xml"/>'
              for i in range(1, len(sheets) + 1)]
    types += [f'<Override PartName="/xl/drawings/drawing{i}.xml" ContentType="application/vnd.openxmlformats-officedocument.drawing+xml"/>'
              for i in range(1, len(pictures) + 1)]
    with zipfile.ZipFile(path, "w", zipfile.ZIP_DEFLATED) as z:
        z.writestr("[Content_Types].xml",
                   '<?xml version="1.0" encoding="UTF-8" standalone="yes"?><Types xmlns="http://schemas.openxmlformats.org/package/2006/content-types">'
                   '<Default Extension="rels" ContentType="application/vnd.openxmlformats-package.relationships+xml"/>'
                   '<Default Extension="xml" ContentType="application/xml"/><Default Extension="png" ContentType="image/png"/>'
                   + "".join(types) + "</Types>")
        z.writestr("_rels/.rels",
                   '<?xml version="1.0" encoding="UTF-8" standalone="yes"?><Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships">'
                   f'<Relationship Id="rId1" Type="{REL}/officeDocument" Target="xl/workbook.xml"/></Relationships>')
        z.writestr("xl/workbook.xml",
                   f'<?xml version="1.0" encoding="UTF-8" standalone="yes"?><workbook {NS}><sheets>'
                   + "".join(f'<sheet name={quoteattr(s.name[:31])} sheetId="{i}" r:id="rId{i}"/>' for i, s in enumerate(sheets, 1))
                   + "</sheets></workbook>")
        z.writestr("xl/_rels/workbook.xml.rels",
                   '<?xml version="1.0" encoding="UTF-8" standalone="yes"?><Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships">'
                   + "".join(f'<Relationship Id="rId{i}" Type="{REL}/worksheet" Target="worksheets/sheet{i}.xml"/>' for i in range(1, len(sheets) + 1))
                   + f'<Relationship Id="rId{len(sheets) + 1}" Type="{REL}/styles" Target="styles.xml"/></Relationships>')
        z.writestr("xl/styles.xml", STYLES_XML)
        drawing = 0
        for i, sheet in enumerate(sheets, 1):
            z.writestr(f"xl/worksheets/sheet{i}.xml", sheet.xml())
            if sheet.picture:
                drawing += 1
                z.writestr(f"xl/drawings/drawing{drawing}.xml", drawing_xml(sheet))
                z.writestr(f"xl/drawings/_rels/drawing{drawing}.xml.rels",
                           '<?xml version="1.0" encoding="UTF-8" standalone="yes"?><Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships">'
                           f'<Relationship Id="rId1" Type="{REL}/image" Target="../media/image{drawing}.png"/></Relationships>')
                z.writestr(f"xl/media/image{drawing}.png", sheet.picture[0])
            if sheet.picture or sheet.links:
                z.writestr(f"xl/worksheets/_rels/sheet{i}.xml.rels", sheet.rels(drawing))
