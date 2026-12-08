"""Add one formatted sheet to an existing .xlsx WITHOUT re-saving the workbook.

The CombinedSalesData file carries an Excel Data Model (xl/model/item.data + connections.xml) behind
his distinct-count pivots. openpyxl drops those parts on save, which would break his
pivots. So here every original part is copied byte for byte, and only these are edited
as text: workbook.xml (+ its rels), [Content_Types].xml, docProps/app.xml, styles.xml
(new styles appended, existing ones untouched) and the tabSelected flag of the other
sheets. The new sheet is written as plain SpreadsheetML with inline strings.
"""
import datetime as dt
import os
import re
import zipfile
from xml.sax.saxutils import escape

MAIN_NS = "http://schemas.openxmlformats.org/spreadsheetml/2006/main"
REL_NS = "http://schemas.openxmlformats.org/officeDocument/2006/relationships"
WS_TYPE = REL_NS + "/worksheet"
WS_CT = "application/vnd.openxmlformats-officedocument.spreadsheetml.worksheet+xml"
BUILTIN_FMT = {"General": 0, "0": 1, "0.00": 2, "#,##0": 3, "#,##0.00": 4, "0%": 9, "0.00%": 10}


def col_letter(c):
    s = ""
    while c:
        c, rem = divmod(c - 1, 26)
        s = chr(65 + rem) + s
    return s


def ref(r, c):
    return f"{col_letter(c)}{r}"


def attr(v):
    return escape(str(v), {'"': "&quot;"})


# ---------------------------------------------------------------- styles
class Styles:
    """Appends fonts/fills/borders/numFmts/cellXfs to an existing styles.xml."""

    def __init__(self, styles_xml):
        self.src = styles_xml
        self.base = {k: self._count(k) for k in ("fonts", "fills", "borders", "cellXfs")}
        ids = [int(x) for x in re.findall(r'<numFmt numFmtId="(\d+)"', styles_xml)]
        self.next_fmt = max(ids + [163]) + 1
        self.new = {"fonts": [], "fills": [], "borders": [], "cellXfs": [], "numFmts": []}
        self.cache = {}

    def _count(self, tag):
        m = re.search(rf"<{tag} count=\"(\d+)\"", self.src)
        if not m:
            raise ValueError(f"styles.xml has no <{tag} count=...>")
        n = int(m.group(1))
        body = re.search(rf"<{tag} [^>]*>(.*?)</{tag}>", self.src, re.S).group(1)
        child = {"fonts": "font", "fills": "fill", "borders": "border", "cellXfs": "xf"}[tag]
        real = len(re.findall(rf"<{child}[ >/]", body))
        if real != n:
            raise ValueError(f"styles.xml <{tag}> count={n} but holds {real}")
        return n

    def _add(self, kind, xml):
        key = (kind, xml)
        if key not in self.cache:
            self.new[kind].append(xml)
            self.cache[key] = self.base.get(kind, 0) + len(self.new[kind]) - 1
        return self.cache[key]

    def font(self, size=11, bold=False, italic=False, color="000000", name="Calibri"):
        xml = ("<font>" + ("<b/>" if bold else "") + ("<i/>" if italic else "")
               + f'<sz val="{size}"/><color rgb="FF{color}"/><name val="{name}"/>'
               + '<family val="2"/><scheme val="minor"/></font>')
        return self._add("fonts", xml)

    def fill(self, rgb):
        if not rgb:
            return 0
        return self._add("fills", f'<fill><patternFill patternType="solid"><fgColor rgb="FF{rgb}"/>'
                                  f'<bgColor indexed="64"/></patternFill></fill>')

    def border(self, sides=None):
        """sides: dict side -> (style, rgb) for left/right/top/bottom."""
        if not sides:
            return 0
        parts = []
        for s in ("left", "right", "top", "bottom"):
            if s in sides:
                st, rgb = sides[s]
                parts.append(f'<{s} style="{st}"><color rgb="FF{rgb}"/></{s}>')
            else:
                parts.append(f"<{s}/>")
        return self._add("borders", "<border>" + "".join(parts) + "<diagonal/></border>")

    def numfmt(self, code):
        if code in BUILTIN_FMT:
            return BUILTIN_FMT[code]
        key = ("numFmts", code)
        if key not in self.cache:
            fid = self.next_fmt
            self.next_fmt += 1
            self.new["numFmts"].append(f'<numFmt numFmtId="{fid}" formatCode="{attr(code)}"/>')
            self.cache[key] = fid
        return self.cache[key]

    def xf(self, size=11, bold=False, italic=False, color="000000", fill=None, border=None,
           fmt="General", h=None, v="center", wrap=False, indent=0):
        f = self.font(size, bold, italic, color)
        fi = self.fill(fill)
        b = self.border(border)
        n = self.numfmt(fmt)
        al = [f'vertical="{v}"'] if v else []
        if h:
            al.append(f'horizontal="{h}"')
        if wrap:
            al.append('wrapText="1"')
        if indent:
            al.append(f'indent="{indent}"')
        xml = (f'<xf numFmtId="{n}" fontId="{f}" fillId="{fi}" borderId="{b}" xfId="0" '
               f'applyNumberFormat="1" applyFont="1" applyFill="1" applyBorder="1" applyAlignment="1">'
               f'<alignment {" ".join(al)}/></xf>')
        return self._add("cellXfs", xml)

    def patched(self):
        x = self.src
        for tag in ("fonts", "fills", "borders", "cellXfs"):
            if not self.new[tag]:
                continue
            n = self.base[tag] + len(self.new[tag])
            x = re.sub(rf"<{tag} count=\"\d+\"", f'<{tag} count="{n}"', x, count=1)
            x = x.replace(f"</{tag}>", "".join(self.new[tag]) + f"</{tag}>", 1)
        if self.new["numFmts"]:
            if "<numFmts" in x:
                m = re.search(r'<numFmts count="(\d+)"', x)
                n = int(m.group(1)) + len(self.new["numFmts"])
                x = re.sub(r'<numFmts count="\d+"', f'<numFmts count="{n}"', x, count=1)
                x = x.replace("</numFmts>", "".join(self.new["numFmts"]) + "</numFmts>", 1)
            else:
                block = f'<numFmts count="{len(self.new["numFmts"])}">' + "".join(self.new["numFmts"]) + "</numFmts>"
                m = re.search(r"<styleSheet[^>]*>", x)
                x = x[:m.end()] + block + x[m.end():]
        return x


# ---------------------------------------------------------------- sheet
class Sheet:
    def __init__(self):
        self.cells = {}  # (r, c) -> (value, style)
        self.merges = []
        self.heights = {}
        self.widths = {}

    def set(self, r, c, value=None, s=0):
        self.cells[(r, c)] = (value, s)

    def merge(self, r1, c1, r2, c2, value=None, s=0):
        for r in range(r1, r2 + 1):
            for c in range(c1, c2 + 1):
                self.set(r, c, value if (r, c) == (r1, c1) else None, s)
        self.merges.append(f"{ref(r1, c1)}:{ref(r2, c2)}")

    @staticmethod
    def _cell(r, c, value, s):
        a = f'r="{ref(r, c)}"' + (f' s="{s}"' if s else "")
        if value is None:
            return f"<c {a}/>"
        if isinstance(value, bool):
            return f'<c {a} t="b"><v>{int(value)}</v></c>'
        if isinstance(value, dt.datetime):
            value = value.date()
        if isinstance(value, dt.date):
            value = (value - dt.date(1899, 12, 30)).days
        if isinstance(value, (int, float)):
            return f"<c {a}><v>{repr(value) if isinstance(value, float) else value}</v></c>"
        return f'<c {a} t="inlineStr"><is><t xml:space="preserve">{escape(str(value))}</t></is></c>'

    def xml(self, tab_color=None, landscape=True):
        rows = sorted({r for r, _ in self.cells})
        maxc = max(c for _, c in self.cells)
        out = [f'<?xml version="1.0" encoding="UTF-8" standalone="yes"?>\n'
               f'<worksheet xmlns="{MAIN_NS}" xmlns:r="{REL_NS}">',
               "<sheetPr>" + (f'<tabColor rgb="FF{tab_color}"/>' if tab_color else "")
               + '<pageSetUpPr fitToPage="1"/></sheetPr>',
               f'<dimension ref="A1:{ref(rows[-1], maxc)}"/>',
               '<sheetViews><sheetView showGridLines="0" tabSelected="1" workbookViewId="0">'
               '<selection activeCell="A1" sqref="A1"/></sheetView></sheetViews>',
               '<sheetFormatPr defaultRowHeight="15"/>']
        if self.widths:
            out.append("<cols>" + "".join(
                f'<col min="{c}" max="{c}" width="{w}" customWidth="1"/>' for c, w in sorted(self.widths.items()))
                + "</cols>")
        out.append("<sheetData>")
        for r in rows:
            ht = self.heights.get(r)
            out.append(f'<row r="{r}"' + (f' ht="{ht}" customHeight="1"' if ht else "") + ">")
            for c in sorted(c for rr, c in self.cells if rr == r):
                out.append(self._cell(r, c, *self.cells[(r, c)]))
            out.append("</row>")
        out.append("</sheetData>")
        if self.merges:
            out.append(f'<mergeCells count="{len(self.merges)}">'
                       + "".join(f'<mergeCell ref="{m}"/>' for m in self.merges) + "</mergeCells>")
        out.append('<pageMargins left="0.4" right="0.4" top="0.5" bottom="0.5" header="0.3" footer="0.3"/>')
        out.append(f'<pageSetup paperSize="9" orientation="{"landscape" if landscape else "portrait"}" '
                   'fitToWidth="1" fitToHeight="0"/>')
        out.append("</worksheet>")
        return "".join(out)


# ---------------------------------------------------------------- package
def read_parts(path):
    with zipfile.ZipFile(path) as z:
        return [(i, z.read(i.filename)) for i in z.infolist()]


def inject(src, dst, sheet_name, sheet_xml, styles_xml, position=0):
    """Write dst = src + one new sheet at tab `position`. src is never modified."""
    if os.path.abspath(src) == os.path.abspath(dst):
        raise ValueError("dst must differ from src")
    parts = read_parts(src)
    data = {i.filename: b for i, b in parts}
    wb = data["xl/workbook.xml"].decode("utf-8")
    rels = data["xl/_rels/workbook.xml.rels"].decode("utf-8")
    ct = data["[Content_Types].xml"].decode("utf-8")
    app = data.get("docProps/app.xml", b"").decode("utf-8")

    sheets = re.findall(r"<sheet [^>]*/>", re.search(r"<sheets>(.*?)</sheets>", wb, re.S).group(1))
    names = [re.search(r'name="([^"]*)"', s).group(1) for s in sheets]
    if escape(sheet_name) in names:
        raise ValueError(f"tab {sheet_name!r} already exists in {src}")
    sheet_id = max(int(re.search(r'sheetId="(\d+)"', s).group(1)) for s in sheets) + 1
    rid = "rId" + str(max(int(x) for x in re.findall(r'Id="rId(\d+)"', rels)) + 1)
    n = 1
    while f"xl/worksheets/sheet{n}.xml" in data:
        n += 1
    part = f"xl/worksheets/sheet{n}.xml"

    new_tag = f'<sheet name="{attr(sheet_name)}" sheetId="{sheet_id}" r:id="{rid}"/>'
    sheets.insert(position, new_tag)
    wb = re.sub(r"<sheets>.*?</sheets>", lambda m: "<sheets>" + "".join(sheets) + "</sheets>", wb, flags=re.S)
    # sheet-scoped names (filters) point at tab positions: shift those at/after the new tab
    wb = re.sub(r'localSheetId="(\d+)"',
                lambda m: f'localSheetId="{int(m.group(1)) + (int(m.group(1)) >= position)}"', wb)
    if "activeTab=" in wb:
        wb = re.sub(r'activeTab="\d+"', f'activeTab="{position}"', wb, count=1)
    else:
        wb = wb.replace("<workbookView ", f'<workbookView activeTab="{position}" ', 1)
    wb = re.sub(r'firstSheet="\d+"', 'firstSheet="0"', wb)

    rels = rels.replace("</Relationships>",
                        f'<Relationship Id="{rid}" Type="{WS_TYPE}" Target="worksheets/sheet{n}.xml"/></Relationships>')
    ct = ct.replace("</Types>", f'<Override PartName="/{part}" ContentType="{WS_CT}"/></Types>')

    if app and "<vt:lpstr>Worksheets</vt:lpstr>" in app:
        app = re.sub(r"(<vt:lpstr>Worksheets</vt:lpstr></vt:variant><vt:variant><vt:i4>)(\d+)(</vt:i4>)",
                     lambda m: m.group(1) + str(int(m.group(2)) + 1) + m.group(3), app)
        m = re.search(r'<TitlesOfParts><vt:vector size="(\d+)" baseType="lpstr">(.*?)</vt:vector>', app, re.S)
        if m:
            items = re.findall(r"<vt:lpstr>.*?</vt:lpstr>", m.group(2), re.S)
            items.insert(position, f"<vt:lpstr>{escape(sheet_name)}</vt:lpstr>")
            app = (app[:m.start()] + f'<TitlesOfParts><vt:vector size="{len(items)}" baseType="lpstr">'
                   + "".join(items) + "</vt:vector>" + app[m.end():])

    edited = {"xl/workbook.xml": wb, "xl/_rels/workbook.xml.rels": rels, "[Content_Types].xml": ct,
              "xl/styles.xml": styles_xml}
    if app:
        edited["docProps/app.xml"] = app
    # only one tab may be selected, or Excel opens with the tabs grouped
    for t in re.findall(r'Target="(worksheets/[^"]+)"', rels):
        p = "xl/" + t
        if p in data and p != part:
            x = data[p].decode("utf-8")
            if 'tabSelected="1"' in x:
                edited[p] = x.replace(' tabSelected="1"', "")

    tmp = dst + ".tmp"
    with zipfile.ZipFile(tmp, "w") as z:
        for info, b in parts:
            body = edited[info.filename].encode("utf-8") if info.filename in edited else b
            zi = zipfile.ZipInfo(info.filename, date_time=info.date_time)
            zi.compress_type = info.compress_type
            zi.external_attr = info.external_attr
            z.writestr(zi, body)
        zi = zipfile.ZipInfo(part, date_time=dt.datetime.now().timetuple()[:6])
        zi.compress_type = zipfile.ZIP_DEFLATED
        z.writestr(zi, sheet_xml.encode("utf-8"))
    os.replace(tmp, dst)
    return sorted(edited) + [part]


def verify(src, dst, changed):
    """Every part of src is in dst; untouched parts are byte-identical; all XML parses."""
    import xml.etree.ElementTree as ET
    a = dict((i.filename, b) for i, b in read_parts(src))
    b = dict((i.filename, x) for i, x in read_parts(dst))
    missing = [k for k in a if k not in b]
    differ = [k for k in a if k in b and a[k] != b[k] and k not in changed]
    extra = [k for k in b if k not in a and k not in changed]
    for k in changed:
        ET.fromstring(b[k])
    if missing or differ or extra:
        raise AssertionError(f"missing={missing} differ={differ} extra={extra}")
    return len(a), len(b)
