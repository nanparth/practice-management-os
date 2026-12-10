"""Form Control spin buttons and scroll bars for a workbook already saved by openpyxl.

openpyxl cannot write form controls, so this module post-processes the saved
.xlsx (a zip of XML parts) and injects the same parts real Excel 2016 writes
for a legacy "Forms" spin button or scroll bar (not ActiveX):

    xl/worksheets/sheetN.xml          <drawing>, <legacyDrawing>, and an
                                      mc:AlternateContent block holding <controls>
    xl/worksheets/_rels/sheetN.xml.rels   drawing, vmlDrawing, one ctrlProp per control
    xl/drawings/drawingN.xml          one hidden placeholder shape per control
    xl/drawings/vmlDrawingN.vml       the legacy shape, x:ClientData ObjectType="Spin" or "Scroll"
    xl/ctrlProps/ctrlPropN.xml        linked cell, min, max, step, page, value
    [Content_Types].xml               vml default, drawing and ctrlProp overrides

Standard library only. Public API: add_controls, list_controls, and the older
add_scroll_bars, list_scroll_bars.

Run this as the last step of a build. Loading the result with openpyxl and
saving it again drops every control.
"""

import os
import posixpath
import re
import tempfile
import zipfile
from xml.etree import ElementTree as ET
from xml.sax.saxutils import escape, quoteattr

__all__ = ["add_controls", "list_controls", "add_scroll_bars", "list_scroll_bars"]

NS_MAIN = "http://schemas.openxmlformats.org/spreadsheetml/2006/main"
NS_R = "http://schemas.openxmlformats.org/officeDocument/2006/relationships"
NS_PKG_REL = "http://schemas.openxmlformats.org/package/2006/relationships"
NS_MC = "http://schemas.openxmlformats.org/markup-compatibility/2006"
NS_X14 = "http://schemas.microsoft.com/office/spreadsheetml/2009/9/main"
NS_XDR = "http://schemas.openxmlformats.org/drawingml/2006/spreadsheetDrawing"
NS_A = "http://schemas.openxmlformats.org/drawingml/2006/main"
NS_A14 = "http://schemas.microsoft.com/office/drawing/2010/main"
NS_V = "urn:schemas-microsoft-com:vml"
NS_O = "urn:schemas-microsoft-com:office:office"
NS_X = "urn:schemas-microsoft-com:office:excel"

REL_DRAWING = NS_R + "/drawing"
REL_VML = NS_R + "/vmlDrawing"
REL_CTRL = NS_R + "/ctrlProp"

CT_DRAWING = "application/vnd.openxmlformats-officedocument.drawing+xml"
CT_VML = "application/vnd.openxmlformats-officedocument.vmlDrawing"
CT_CTRL = "application/vnd.ms-excel.controlproperties+xml"
CT_PART = "[Content_Types].xml"

LIMIT = 30000  # Excel's ceiling for a control's min, max, step and page
EMU = 12700    # English Metric Units in one point
# kind -> (Excel's object type, the name Excel gives a new one)
KINDS = {"scroll": ("Scroll", "Scroll Bar"), "spin": ("Spin", "Spinner")}
OBJECT_KIND = {object_type: kind for kind, (object_type, _label) in KINDS.items()}
XML_HEAD = '<?xml version="1.0" encoding="UTF-8" standalone="yes"?>\n'

# Children of <worksheet> that may follow <sheetData>, in schema order.
TAIL_ORDER = [
    "sheetCalcPr", "sheetProtection", "protectedRanges", "scenarios", "autoFilter",
    "sortState", "dataConsolidate", "customSheetViews", "mergeCells", "phoneticPr",
    "conditionalFormatting", "dataValidations", "hyperlinks", "printOptions",
    "pageMargins", "pageSetup", "headerFooter", "rowBreaks", "colBreaks",
    "customProperties", "cellWatches", "ignoredErrors", "smartTags", "drawing",
    "legacyDrawing", "legacyDrawingHF", "drawingHF", "picture", "oleObjects",
    "controls", "webPublishItems", "tableParts", "extLst",
]
RANK = {name: i for i, name in enumerate(TAIL_ORDER)}

_TAG = re.compile(r"<(/?)([A-Za-z_][\w:.\-]*)((?:[^<>\"']|\"[^\"]*\"|'[^']*')*?)(/?)>")
_CELL = re.compile(r"^\$?([A-Za-z]{1,3})\$?([0-9]{1,7})$")
_RID = re.compile(r"\b\w+:id=\"([^\"]*)\"")
_VML_SHAPE = re.compile(r"<(\w+):shape\b(?:(?!</\1:shape>).)*</\1:shape>", re.S)
_OURS_PROP = re.compile(r'objectType="(?:Scroll|Spin)"')
_OURS_VML = re.compile(r'ObjectType="(?:Scroll|Spin)"')
_AC_BLOCK = re.compile(
    r"<mc:AlternateContent\b(?:(?!<mc:AlternateContent\b).)*?</mc:AlternateContent>", re.S)


# --------------------------------------------------------------------------
# package access
# --------------------------------------------------------------------------

class _Package:
    """All parts of an .xlsx held in memory, in their original order."""

    def __init__(self, path):
        self.parts = {}
        with zipfile.ZipFile(path) as z:
            for info in z.infolist():
                self.parts[info.filename] = z.read(info.filename)

    def has(self, name):
        return name in self.parts

    def text(self, name):
        return self.parts[name].decode("utf-8")

    def put(self, name, text):
        self.parts[name] = text.encode("utf-8")

    def drop(self, name):
        self.parts.pop(name, None)

    def save(self, path):
        folder = os.path.dirname(os.path.abspath(path))
        fd, tmp = tempfile.mkstemp(suffix=".xlsx.tmp", dir=folder)
        os.close(fd)
        try:
            with zipfile.ZipFile(tmp, "w", zipfile.ZIP_DEFLATED) as z:
                for name, data in self.parts.items():
                    z.writestr(name, data)
            os.replace(tmp, path)
        finally:
            if os.path.exists(tmp):
                os.remove(tmp)


def _rels_name(part):
    return posixpath.join(posixpath.dirname(part), "_rels", posixpath.basename(part) + ".rels")


def _read_rels(pkg, part):
    name = _rels_name(part)
    if not pkg.has(name):
        return []
    root = ET.fromstring(pkg.parts[name])
    return [dict(el.attrib) for el in root if el.tag == "{%s}Relationship" % NS_PKG_REL]


def _write_rels(pkg, part, rels):
    name = _rels_name(part)
    if not rels:
        pkg.drop(name)
        return
    out = [XML_HEAD, '<Relationships xmlns="%s">' % NS_PKG_REL]
    for rel in rels:
        attrs = "".join(" %s=%s" % (k, quoteattr(rel[k]))
                        for k in ("Id", "Type", "Target", "TargetMode") if k in rel)
        out.append("<Relationship%s/>" % attrs)
    out.append("</Relationships>")
    pkg.put(name, "".join(out))


def _resolve(part, target):
    if target.startswith("/"):
        return target.lstrip("/")
    return posixpath.normpath(posixpath.join(posixpath.dirname(part), target))


def _new_rid(rels):
    used = {rel.get("Id") for rel in rels}
    n = 1
    while "rId%d" % n in used:
        n += 1
    return "rId%d" % n


def _free_part(pkg, pattern):
    n = 1
    while pkg.has(pattern % n):
        n += 1
    return pattern % n


def _sheets(pkg):
    """[(sheet name, part name, 1-based position)] in workbook order."""
    root = ET.fromstring(pkg.parts["xl/workbook.xml"])
    targets = {rel["Id"]: rel["Target"] for rel in _read_rels(pkg, "xl/workbook.xml")}
    out = []
    for pos, el in enumerate(root.iter("{%s}sheet" % NS_MAIN), start=1):
        rid = el.get("{%s}id" % NS_R)
        out.append((el.get("name"), _resolve("xl/workbook.xml", targets[rid]), pos))
    return out


def _ct_add_override(pkg, part, content_type):
    ct = pkg.text(CT_PART)
    if 'PartName="/%s"' % part in ct:
        return
    node = '<Override PartName="/%s" ContentType="%s"/>' % (part, content_type)
    pkg.put(CT_PART, ct.replace("</Types>", node + "</Types>"))


def _ct_drop_override(pkg, part):
    ct = pkg.text(CT_PART)
    ct = re.sub(r'<Override\b[^>]*PartName="/%s"[^>]*/>' % re.escape(part), "", ct)
    pkg.put(CT_PART, ct)


def _ct_ensure_vml(pkg):
    ct = pkg.text(CT_PART)
    if re.search(r'<Default\b[^>]*Extension="vml"', ct, re.I):
        return
    m = re.search(r"<Types\b[^>]*>", ct)
    node = '<Default Extension="vml" ContentType="%s"/>' % CT_VML
    pkg.put(CT_PART, ct[:m.end()] + node + ct[m.end():])


# --------------------------------------------------------------------------
# worksheet XML surgery (text based, so the cell data is never re-serialised)
# --------------------------------------------------------------------------

def _children(xml, start, end):
    """Top-level elements inside xml[start:end] as (qualified name, start, end)."""
    out, depth, name, opened = [], 0, None, None
    for m in _TAG.finditer(xml, start, end):
        closing, qname, _attrs, selfclosed = m.groups()
        if closing:
            depth -= 1
            if depth == 0:
                out.append((name, opened, m.end()))
        elif selfclosed:
            if depth == 0:
                out.append((qname, m.start(), m.end()))
        else:
            if depth == 0:
                name, opened = qname, m.start()
            depth += 1
    return out


def _tail(xml):
    """(start, end) of the worksheet children that follow <sheetData>."""
    i = xml.rfind("</sheetData>")
    if i >= 0:
        start = i + len("</sheetData>")
    else:
        m = re.search(r"<sheetData\s*/>", xml)
        if not m:
            raise ValueError("worksheet part has no <sheetData>")
        start = m.end()
    end = xml.rfind("</worksheet>")
    if end < start:
        raise ValueError("worksheet part has no </worksheet>")
    return start, end


def _tail_items(xml):
    """Tail children as (schema name, start, end); wrappers named by what they hold."""
    start, end = _tail(xml)
    items = []
    for qname, s, e in _children(xml, start, end):
        local = qname.split(":")[-1]
        if local == "AlternateContent":
            local = "oleObjects" if "<oleObjects" in xml[s:e] else "controls"
        items.append((local, s, e))
    return items


def _tail_find(xml, local):
    for name, s, e in _tail_items(xml):
        if name == local:
            return s, e
    return None


def _tail_insert(xml, local, fragment):
    for name, s, _e in _tail_items(xml):
        if RANK.get(name, len(RANK)) > RANK[local]:
            return xml[:s] + fragment + xml[s:]
    end = _tail(xml)[1]
    return xml[:end] + fragment + xml[end:]


def _tail_rid(xml, local):
    span = _tail_find(xml, local)
    if not span:
        return None
    m = _RID.search(xml[span[0]:span[1]])
    return m.group(1) if m else None


def _controls_inner(xml):
    """(start, end) of the content of <controls>, or None."""
    span = _tail_find(xml, "controls")
    if not span:
        return None
    block = xml[span[0]:span[1]]
    m = re.search(r"<controls\b[^>]*>", block)
    close = block.rfind("</controls>")
    if not m or close < 0:
        return None
    return span[0] + m.end(), span[0] + close


# --------------------------------------------------------------------------
# geometry
# --------------------------------------------------------------------------

def _col_index(letters):
    n = 0
    for ch in letters.upper():
        n = n * 26 + ord(ch) - 64
    return n - 1


def _col_letters(index):
    index += 1
    out = ""
    while index:
        index, rem = divmod(index - 1, 26)
        out = chr(65 + rem) + out
    return out


def _parse_anchor(text):
    """'N5:N14' -> zero-based (col1, row1, col2, row2), the far corner exclusive."""
    cells = str(text).replace("$", "").split(":")
    if len(cells) == 1:
        cells = cells * 2
    if len(cells) != 2:
        raise ValueError("anchor must look like 'N5:N14', got %r" % (text,))
    found = [_CELL.match(c.strip()) for c in cells]
    if not all(found):
        raise ValueError("anchor must look like 'N5:N14', got %r" % (text,))
    c1, c2 = sorted(_col_index(m.group(1)) for m in found)
    r1, r2 = sorted(int(m.group(2)) - 1 for m in found)
    if r1 < 0:
        raise ValueError("anchor rows start at 1, got %r" % (text,))
    return c1, r1, c2 + 1, r2 + 1


class _Grid:
    """Column widths and row heights of one sheet, in points, read from its XML.

    Row heights are exact wherever the sheet sets them. Column widths follow
    Excel's rule for the default font at 100% display scaling, so on another
    scaling they can be a point or so out. Hidden rows and columns measure zero.
    """

    def __init__(self, xml):
        fmt = re.search(r"<sheetFormatPr\b[^>]*>", xml)
        fmt = fmt.group(0) if fmt else ""
        found = re.search(r'defaultRowHeight="([\d.]+)"', fmt)
        self.row_default = float(found.group(1)) if found else 15.0
        found = re.search(r'defaultColWidth="([\d.]+)"', fmt)
        self.col_default = self._col_pt(float(found.group(1))) if found else 48.0
        self.widths = []
        cols = re.search(r"<cols>.*?</cols>", xml, re.S)
        for m in re.finditer(r"<col\b[^>]*>", cols.group(0) if cols else ""):
            attr = dict(re.findall(r'(\w+)="([^"]*)"', m.group(0)))
            if attr.get("hidden") in ("1", "true"):
                width = 0.0
            elif "width" in attr:
                width = self._col_pt(float(attr["width"]))
            else:
                width = self.col_default
            self.widths.append((int(attr.get("min", 0)) - 1, int(attr.get("max", 0)) - 1, width))
        self.heights = {}
        self._rows = re.finditer(r"<row\b[^>]*>", xml)
        self._seen = -1

    @staticmethod
    def _col_pt(chars):
        return int((256 * chars + 18) / 256 * 7) * 0.75

    def col(self, index):
        for lo, hi, width in self.widths:
            if lo <= index <= hi:
                return width
        return self.col_default

    def row(self, index):
        while self._seen < index and self._rows is not None:
            m = next(self._rows, None)
            if m is None:
                self._rows = None
                break
            attr = dict(re.findall(r'(\w+)="([^"]*)"', m.group(0)))
            self._seen = int(attr.get("r", 0)) - 1
            if attr.get("hidden") in ("1", "true"):
                self.heights[self._seen] = 0.0
            elif "ht" in attr:
                self.heights[self._seen] = float(attr["ht"])
        return self.heights.get(index, self.row_default)

    @staticmethod
    def edge(size, index, offset):
        """(cell index, offset inside it) of the point `offset` points past the start of cell `index`."""
        for _ in range(20000):
            span = size(index)
            if offset < span - 1e-6:
                return index, max(offset, 0.0)
            offset -= span
            index += 1
        raise ValueError("control runs off the sheet")

    def rect(self, start, end):
        """left, top, width, height in points of a box given as two (col, colOff, row, rowOff) corners."""
        c1, x1, r1, y1 = start
        c2, x2, r2, y2 = end
        left = sum(self.col(i) for i in range(c1)) + x1
        top = sum(self.row(i) for i in range(r1)) + y1
        return (left, top, sum(self.col(i) for i in range(c1, c2)) + x2 - x1,
                sum(self.row(i) for i in range(r1, r2)) + y2 - y1)


def _num(value):
    return ("%.2f" % value).rstrip("0").rstrip(".")


# --------------------------------------------------------------------------
# sheet protection and cell locking
# --------------------------------------------------------------------------

def _objects_locked(xml):
    """True when the sheet is protected with its drawing objects locked."""
    span = _tail_find(xml, "sheetProtection")
    if not span:
        return False
    tag = xml[span[0]:span[1]]
    on = ("1", "true")
    sheet = re.search(r'\bsheet="([^"]*)"', tag)
    objects = re.search(r'\bobjects="([^"]*)"', tag)
    return bool(sheet and sheet.group(1) in on and objects and objects.group(1) in on)


def _lock_objects(xml):
    """Set objects="1" on an existing <sheetProtection>, so controls cannot be moved or deleted."""
    span = _tail_find(xml, "sheetProtection")
    if not span:
        return xml
    tag = xml[span[0]:span[1]]
    if re.search(r'\bobjects="', tag):
        tag = re.sub(r'\bobjects="[^"]*"', 'objects="1"', tag, count=1)
    else:
        tag = tag.replace("<sheetProtection", '<sheetProtection objects="1"', 1)
    return xml[:span[0]] + tag + xml[span[1]:]


def _unlocked_styles(pkg):
    """Indexes of the cell formats that leave a cell unlocked."""
    if not pkg.has("xl/styles.xml"):
        return set()
    xfs = ET.fromstring(pkg.parts["xl/styles.xml"]).find("{%s}cellXfs" % NS_MAIN)
    out = set()
    for i, xf in enumerate(xfs if xfs is not None else []):
        prot = xf.find("{%s}protection" % NS_MAIN)
        if prot is not None and prot.get("locked") in ("0", "false"):
            out.add(i)
    return out


def _cell_unlocked(xml, ref, unlocked):
    """True or False for a cell on this sheet; None when the cell has no entry or the link points elsewhere."""
    m = _CELL.match(ref.strip())
    if not m:
        return None
    cell = re.search(r'<c r="%s%s"(?=[\s/>])[^>]*>' % (m.group(1).upper(), m.group(2)), xml)
    if not cell:
        return None
    style = re.search(r'\bs="(\d+)"', cell.group(0))
    return (int(style.group(1)) if style else 0) in unlocked


# --------------------------------------------------------------------------
# removing controls
# --------------------------------------------------------------------------

def _strip_sheet(pkg, part):
    """Remove every Form Control scroll bar and spin button from one worksheet part."""
    rels = _read_rels(pkg, part)
    if not any(rel.get("Type") in (REL_CTRL, REL_VML) for rel in rels):
        return  # nothing a control could hang from; skip decoding a large sheet
    gone_rids = set()
    for rel in list(rels):
        if rel.get("Type") != REL_CTRL:
            continue
        target = _resolve(part, rel["Target"])
        if pkg.has(target) and _OURS_PROP.search(pkg.text(target)):
            gone_rids.add(rel["Id"])
            pkg.drop(target)
            _ct_drop_override(pkg, target)
            rels.remove(rel)
    xml = pkg.text(part)
    vml_rid = _tail_rid(xml, "legacyDrawing")
    drawing_rid = _tail_rid(xml, "drawing")
    by_id = {rel["Id"]: rel for rel in rels}
    vml_part = _resolve(part, by_id[vml_rid]["Target"]) if vml_rid in by_id else None
    drawing_part = _resolve(part, by_id[drawing_rid]["Target"]) if drawing_rid in by_id else None

    removed_ids = set()
    if vml_part and pkg.has(vml_part):
        vml = pkg.text(vml_part)

        def cut(m):
            if not _OURS_VML.search(m.group(0)):
                return m.group(0)
            sid = re.search(r'\bid="_x0000_s(\d+)"', m.group(0))
            if sid:
                removed_ids.add(sid.group(1))
            return ""

        stripped = _VML_SHAPE.sub(cut, vml)
        if stripped != vml:
            if re.search(r"<\w+:shape\b", stripped):
                pkg.put(vml_part, stripped)
            else:
                pkg.drop(vml_part)
                rels.remove(by_id[vml_rid])
                s, e = _tail_find(xml, "legacyDrawing")
                xml = xml[:s] + xml[e:]

    if not gone_rids and not removed_ids:
        return

    inner = _controls_inner(xml)
    if inner:
        for _name, s, e in reversed(_children(xml, inner[0], inner[1])):
            m = re.search(r"<control\b[^>]*>", xml[s:e])
            rid = _RID.search(m.group(0)) if m else None
            if rid and rid.group(1) in gone_rids:
                xml = xml[:s] + xml[e:]
        inner = _controls_inner(xml)
        if inner and not _children(xml, inner[0], inner[1]):
            s, e = _tail_find(xml, "controls")
            xml = xml[:s] + xml[e:]

    if drawing_part and pkg.has(drawing_part) and removed_ids:
        drawing = pkg.text(drawing_part)

        def cut_block(m):
            sid = re.search(r'spid="_x0000_s(\d+)"', m.group(0))
            return "" if sid and sid.group(1) in removed_ids else m.group(0)

        stripped = _AC_BLOCK.sub(cut_block, drawing)
        if re.search(r"<(?:\w+:)?(?:twoCellAnchor|oneCellAnchor|absoluteAnchor)\b", stripped):
            pkg.put(drawing_part, stripped)
        else:
            pkg.drop(drawing_part)
            pkg.drop(_rels_name(drawing_part))
            _ct_drop_override(pkg, drawing_part)
            rels.remove(by_id[drawing_rid])
            s, e = _tail_find(xml, "drawing")
            xml = xml[:s] + xml[e:]

    pkg.put(part, xml)
    _write_rels(pkg, part, rels)


# --------------------------------------------------------------------------
# adding controls
# --------------------------------------------------------------------------

def _int(spec, key, default=None):
    value = spec.get(key, default)
    if isinstance(value, bool) or not isinstance(value, int):
        raise ValueError("control %r must be a whole number, got %r" % (key, value))
    if not 0 <= value <= LIMIT:
        raise ValueError("control %r must be between 0 and %d, got %r" % (key, LIMIT, value))
    return value


def _length(spec, key):
    value = spec.get(key)
    if value is None:
        return None
    if isinstance(value, bool) or not isinstance(value, (int, float)) or value < 0:
        raise ValueError("control %r must be a number of points, zero or more, got %r" % (key, value))
    return float(value)


def _cell_number(xml, ref):
    """Cached whole-number value of a plain cell reference on this sheet, or None."""
    m = _CELL.match(ref.strip())
    if not m:
        return None
    cell = m.group(1).upper() + m.group(2)
    found = re.search(r'<c r="%s"[^>]*>(?:<f\b[^>]*>[^<]*</f>|<f\b[^>]*/>)?<v>(-?\d+)(?:\.0+)?</v>'
                      % cell, xml)
    return int(found.group(1)) if found else None


def _normalise(spec, sheet_xml, grid):
    kind = spec.get("kind")
    if kind not in KINDS:
        raise ValueError("control kind must be one of %s, got %r" % (sorted(KINDS), kind))
    needed = ("sheet", "anchor", "linked_cell", "min", "max") + (("page",) if kind == "scroll" else ())
    for key in needed:
        if key not in spec:
            raise ValueError("%s spec is missing %r: %r" % (kind, key, spec))
    c1, r1, c2, r2 = _parse_anchor(spec["anchor"])
    linked = str(spec["linked_cell"]).strip()
    if not linked:
        raise ValueError("control linked_cell is empty: %r" % (spec,))
    low, high = _int(spec, "min"), _int(spec, "max")
    if low > high:
        raise ValueError("control min %d is above max %d" % (low, high))
    if spec.get("value") is None:
        value = _cell_number(sheet_xml, linked)
        value = low if value is None else value
    else:
        value = _int(spec, "value")

    # the box: the whole anchor, or a given size in points measured from its top left corner
    width, height = _length(spec, "width"), _length(spec, "height")
    dx, dy = _length(spec, "dx") or 0.0, _length(spec, "dy") or 0.0
    col1, x1 = grid.edge(grid.col, c1, dx) if dx else (c1, 0.0)
    row1, y1 = grid.edge(grid.row, r1, dy) if dy else (r1, 0.0)
    col2, x2 = (c2, 0.0) if width is None else grid.edge(grid.col, c1, dx + width)
    row2, y2 = (r2, 0.0) if height is None else grid.edge(grid.row, r1, dy + height)
    start, end = (col1, x1, row1, y1), (col2, x2, row2, y2)
    points = grid.rect(start, end)

    # Direction is a stored flag, not a matter of shape: without it Excel draws up and down
    # arrows even in a wide box. Unless told, wider than tall means left-right, as when one is
    # drawn by hand in Excel.
    horizontal = spec.get("horizontal")
    if horizontal is None:
        horizontal = points[2] > points[3]
    return {
        "kind": kind, "start": start, "end": end, "points": points, "linked_cell": linked,
        "min": low, "max": high, "step": _int(spec, "step", 1), "page": _int(spec, "page", 10),
        "value": min(max(value, low), high), "horizontal": bool(horizontal),
        "name": spec.get("name"),
    }


def _used_shape_ids(pkg):
    used = set()
    for name in pkg.parts:
        if name.endswith(".vml"):
            used.update(int(n) for n in re.findall(r'_x0000_s(\d+)', pkg.text(name)))
        elif name.startswith("xl/drawings/") and name.endswith(".xml"):
            used.update(int(n) for n in re.findall(r'<(?:\w+:)?cNvPr\b[^>]*\bid="(\d+)"',
                                                   pkg.text(name)))
    return used


def _px(points):
    return int(round(points * 96 / 72))


def _vml_shape(bar):
    left, top, width, height = bar["points"]
    (c1, x1, r1, y1), (c2, x2, r2, y2) = bar["start"], bar["end"]
    scroll = bar["kind"] == "scroll"
    return (
        '<v:shape xmlns:v="%s" xmlns:o="%s" xmlns:x="%s" id="_x0000_s%d" type="#_x0000_t201" '
        'style="position:absolute;margin-left:%spt;margin-top:%spt;width:%spt;height:%spt;'
        'z-index:%d" o:insetmode="auto">'
        '<o:lock v:ext="edit" rotation="t" text="t"/>'
        '<x:ClientData ObjectType="%s">%s'
        '<x:Anchor>%d, %d, %d, %d, %d, %d, %d, %d</x:Anchor>'
        '<x:FmlaLink>%s</x:FmlaLink><x:Val>%d</x:Val><x:Min>%d</x:Min><x:Max>%d</x:Max>'
        '<x:Inc>%d</x:Inc><x:Page>%d</x:Page>%s<x:Dx>16</x:Dx></x:ClientData></v:shape>'
    ) % (NS_V, NS_O, NS_X, bar["id"], _num(left), _num(top), _num(width), _num(height),
         bar["z"], KINDS[bar["kind"]][0], "<x:SizeWithCells/>" if scroll else "",
         c1, _px(x1), r1, _px(y1), c2, _px(x2), r2, _px(y2),
         escape(bar["linked_cell"]), bar["value"], bar["min"], bar["max"], bar["step"],
         bar["page"], "<x:Horiz/>" if bar["horizontal"] else "")


VML_SHAPETYPE = (
    '<v:shapetype xmlns:v="%s" xmlns:o="%s" id="_x0000_t201" coordsize="21600,21600" '
    'o:spt="201" path="m,l,21600r21600,l21600,xe"><v:stroke joinstyle="miter"/>'
    '<v:path shadowok="f" o:extrusionok="f" strokeok="f" fillok="f" o:connecttype="rect"/>'
    '<o:lock v:ext="edit" shapetype="t"/></v:shapetype>'
) % (NS_V, NS_O)


def _anchor_xml(bar, prefix):
    (c1, x1, r1, y1), (c2, x2, r2, y2) = bar["start"], bar["end"]
    return (
        "<{p}from><xdr:col>%d</xdr:col><xdr:colOff>%d</xdr:colOff><xdr:row>%d</xdr:row>"
        "<xdr:rowOff>%d</xdr:rowOff></{p}from><{p}to><xdr:col>%d</xdr:col>"
        "<xdr:colOff>%d</xdr:colOff><xdr:row>%d</xdr:row><xdr:rowOff>%d</xdr:rowOff></{p}to>"
    ).format(p=prefix) % (c1, round(x1 * EMU), r1, round(y1 * EMU),
                          c2, round(x2 * EMU), r2, round(y2 * EMU))


def _drawing_block(bar):
    # as Excel writes them: a scroll bar's placeholder is editAs="oneCell", a spin button's is not
    edit = ' editAs="oneCell"' if bar["kind"] == "scroll" else ""
    return (
        '<mc:AlternateContent xmlns:mc="%s" xmlns:xdr="%s" xmlns:a="%s">'
        '<mc:Choice xmlns:a14="%s" Requires="a14"><xdr:twoCellAnchor%s>%s'
        '<xdr:sp macro="" textlink=""><xdr:nvSpPr><xdr:cNvPr id="%d" name=%s hidden="1">'
        '<a:extLst><a:ext uri="{63B3BB69-23CF-44E3-9099-C40C66FF867C}">'
        '<a14:compatExt spid="_x0000_s%d"/></a:ext></a:extLst></xdr:cNvPr><xdr:cNvSpPr/>'
        '</xdr:nvSpPr><xdr:spPr bwMode="auto"><a:xfrm><a:off x="0" y="0"/>'
        '<a:ext cx="0" cy="0"/></a:xfrm><a:prstGeom prst="rect"><a:avLst/></a:prstGeom>'
        '<a:noFill/><a:ln w="9525"><a:miter lim="800000"/><a:headEnd/><a:tailEnd/></a:ln>'
        '</xdr:spPr></xdr:sp><xdr:clientData/></xdr:twoCellAnchor></mc:Choice><mc:Fallback/>'
        '</mc:AlternateContent>'
    ) % (NS_MC, NS_XDR, NS_A, NS_A14, edit, _anchor_xml(bar, "xdr:"), bar["id"],
         quoteattr(bar["name"]), bar["id"])


def _control_entry(bar):
    sizing = "" if bar["kind"] == "scroll" else ' sizeWithCells="1"'
    return (
        '<mc:AlternateContent xmlns:mc="%s"><mc:Choice Requires="x14">'
        '<control shapeId="%d" r:id="%s" name=%s><controlPr defaultSize="0" autoPict="0">'
        '<anchor moveWithCells="1"%s>%s</anchor></controlPr></control></mc:Choice>'
        '</mc:AlternateContent>'
    ) % (NS_MC, bar["id"], bar["rid"], quoteattr(bar["name"]), sizing, _anchor_xml(bar, ""))


def _ctrl_prop(bar):
    horiz = ' horiz="1"' if bar["horizontal"] else ""
    return (
        '%s<formControlPr xmlns="%s" objectType="%s" dx="16" fmlaLink=%s%s inc="%d" '
        'max="%d" min="%d" page="%d" val="%d"/>'
    ) % (XML_HEAD, NS_X14, KINDS[bar["kind"]][0], quoteattr(bar["linked_cell"]), horiz,
         bar["step"], bar["max"], bar["min"], bar["page"], bar["value"])


def _add_to_sheet(pkg, part, position, bars, used_ids, lock_objects):
    xml = pkg.text(part)
    rels = _read_rels(pkg, part)
    by_id = {rel["Id"]: rel for rel in rels}
    if lock_objects:
        xml = _lock_objects(xml)

    taken = set(re.findall(r'<control\b[^>]*\bname="([^"]*)"', xml))
    next_id, serial = position * 1024, {}
    for z, bar in enumerate(bars, start=1):
        next_id += 1
        while next_id in used_ids:
            next_id += 1
        used_ids.add(next_id)
        bar["id"], bar["z"] = next_id, z
        if not bar["name"]:
            label = KINDS[bar["kind"]][1]
            n = serial.get(label, 0) + 1
            while "%s %d" % (label, n) in taken:
                n += 1
            serial[label] = n
            bar["name"] = "%s %d" % (label, n)
        taken.add(bar["name"])

    # DrawingML placeholder shapes
    blocks = "".join(_drawing_block(bar) for bar in bars)
    drawing_rid = _tail_rid(xml, "drawing")
    if drawing_rid in by_id:
        drawing_part = _resolve(part, by_id[drawing_rid]["Target"])
        drawing = pkg.text(drawing_part)
        close = re.search(r"</(?:\w+:)?wsDr>\s*$", drawing)
        if not close:
            raise ValueError("%s has no closing wsDr element" % drawing_part)
        pkg.put(drawing_part, drawing[:close.start()] + blocks + drawing[close.start():])
    else:
        drawing_part = _free_part(pkg, "xl/drawings/drawing%d.xml")
        pkg.put(drawing_part, '%s<xdr:wsDr xmlns:xdr="%s" xmlns:a="%s">%s</xdr:wsDr>'
                % (XML_HEAD, NS_XDR, NS_A, blocks))
        _ct_add_override(pkg, drawing_part, CT_DRAWING)
        rid = _new_rid(rels)
        rels.append({"Id": rid, "Type": REL_DRAWING, "Target": "/" + drawing_part})
        xml = _tail_insert(xml, "drawing", '<drawing xmlns:r="%s" r:id="%s"/>' % (NS_R, rid))

    # legacy VML shapes
    shapes = "".join(_vml_shape(bar) for bar in bars)
    cluster = str(position)
    vml_rid = _tail_rid(xml, "legacyDrawing")
    if vml_rid in by_id:
        vml_part = _resolve(part, by_id[vml_rid]["Target"])
        vml = pkg.text(vml_part)
        if '"_x0000_t201"' not in vml:
            shapes = VML_SHAPETYPE + shapes
        idmap = re.search(r'(<\w+:idmap\b[^>]*\bdata=")([^"]*)(")', vml)
        if idmap and cluster not in [c.strip() for c in idmap.group(2).split(",")]:
            vml = (vml[:idmap.start(2)] + idmap.group(2) + "," + cluster + vml[idmap.end(2):])
        close = vml.rfind("</xml>")
        if close < 0:
            raise ValueError("%s has no closing xml element" % vml_part)
        pkg.put(vml_part, vml[:close] + shapes + vml[close:])
    else:
        vml_part = _free_part(pkg, "xl/drawings/vmlDrawing%d.vml")
        pkg.put(vml_part, (
            '<xml xmlns:v="%s" xmlns:o="%s" xmlns:x="%s"><o:shapelayout v:ext="edit">'
            '<o:idmap v:ext="edit" data="%s"/></o:shapelayout>%s%s</xml>'
        ) % (NS_V, NS_O, NS_X, cluster, VML_SHAPETYPE, shapes))
        rid = _new_rid(rels)
        rels.append({"Id": rid, "Type": REL_VML, "Target": "/" + vml_part})
        xml = _tail_insert(xml, "legacyDrawing",
                           '<legacyDrawing xmlns:r="%s" r:id="%s"/>' % (NS_R, rid))
    _ct_ensure_vml(pkg)

    # control properties and the worksheet <controls> list
    for bar in bars:
        prop_part = _free_part(pkg, "xl/ctrlProps/ctrlProp%d.xml")
        pkg.put(prop_part, _ctrl_prop(bar))
        _ct_add_override(pkg, prop_part, CT_CTRL)
        bar["rid"] = _new_rid(rels)
        rels.append({"Id": bar["rid"], "Type": REL_CTRL, "Target": "/" + prop_part})
    entries = "".join(_control_entry(bar) for bar in bars)
    inner = _controls_inner(xml)
    if inner:
        xml = xml[:inner[1]] + entries + xml[inner[1]:]
    else:
        xml = _tail_insert(xml, "controls", (
            '<mc:AlternateContent xmlns:mc="%s" xmlns:x14="%s" xmlns:xdr="%s" xmlns:r="%s">'
            '<mc:Choice Requires="x14"><controls>%s</controls></mc:Choice>'
            '</mc:AlternateContent>') % (NS_MC, NS_X14, NS_XDR, NS_R, entries))

    pkg.put(part, xml)
    _write_rels(pkg, part, rels)


# --------------------------------------------------------------------------
# reading back
# --------------------------------------------------------------------------

def _list(pkg):
    found = []
    unlocked = None
    for sheet, part, _pos in _sheets(pkg):
        rels = {rel["Id"]: rel for rel in _read_rels(pkg, part)}
        props = {}
        for rid, rel in rels.items():
            if rel.get("Type") != REL_CTRL:
                continue
            target = _resolve(part, rel["Target"])
            if pkg.has(target):
                node = ET.fromstring(pkg.parts[target])
                if node.get("objectType") in OBJECT_KIND:
                    props[rid] = node
        if not props:
            continue
        if unlocked is None:
            unlocked = _unlocked_styles(pkg)
        xml = pkg.text(part)
        grid = _Grid(xml)
        objects_locked = _objects_locked(xml)
        vml_rid, drawing_rid = _tail_rid(xml, "legacyDrawing"), _tail_rid(xml, "drawing")
        vml = drawing = ""
        if vml_rid in rels and pkg.has(_resolve(part, rels[vml_rid]["Target"])):
            vml = pkg.text(_resolve(part, rels[vml_rid]["Target"]))
        if drawing_rid in rels and pkg.has(_resolve(part, rels[drawing_rid]["Target"])):
            drawing = pkg.text(_resolve(part, rels[drawing_rid]["Target"]))
        inner = _controls_inner(xml)
        for _name, s, e in (_children(xml, inner[0], inner[1]) if inner else []):
            entry = xml[s:e]
            head = re.search(r"<control\b[^>]*>", entry)
            rid = _RID.search(head.group(0)) if head else None
            if not rid or rid.group(1) not in props:
                continue
            node = props[rid.group(1)]
            object_type = node.get("objectType")
            kind = OBJECT_KIND[object_type]
            shape_id = int(re.search(r'shapeId="(\d+)"', head.group(0)).group(1))
            name = re.search(r'\bname="([^"]*)"', head.group(0))
            nums = [int(n) for n in re.findall(r"<(?:\w+:)?(?:col|colOff|row|rowOff)>(\d+)</", entry)]
            anchor = size = None
            horizontal = node.get("horiz") in ("1", "true")
            if len(nums) == 8:
                c1, x1, r1, y1, c2, x2, r2, y2 = nums
                anchor = "%s%d:%s%d" % (_col_letters(c1), r1 + 1,
                                        _col_letters(c2 if x2 else max(c2 - 1, c1)),
                                        r2 + 1 if y2 else max(r2, r1 + 1))
                rect = grid.rect((c1, x1 / EMU, r1, y1 / EMU), (c2, x2 / EMU, r2, y2 / EMU))
                size = (round(rect[2], 2), round(rect[3], 2))
            in_vml = any('id="_x0000_s%d"' % shape_id in m.group(0)
                         and 'ObjectType="%s"' % object_type in m.group(0)
                         for m in _VML_SHAPE.finditer(vml))
            linked = node.get("fmlaLink")
            found.append({
                "kind": kind,
                "sheet": sheet,
                "name": name.group(1) if name else None,
                "shape_id": shape_id,
                "anchor": anchor,
                "size": size,
                "linked_cell": linked,
                "min": int(node.get("min", 0)),
                "max": int(node.get("max", 0)),
                "step": int(node.get("inc", 1)),
                "page": int(node.get("page", 0)),
                "value": int(node.get("val", 0)),
                "horizontal": horizontal,
                "complete": in_vml and ('spid="_x0000_s%d"' % shape_id) in drawing,
                "linked_unlocked": _cell_unlocked(xml, linked or "", unlocked),
                "objects_locked": objects_locked,
            })
    return found


# --------------------------------------------------------------------------
# public API
# --------------------------------------------------------------------------

def add_controls(xlsx_path, specs, out_path=None, lock_objects=False):
    """Make the workbook's Form Control scroll bars and spin buttons exactly `specs`.

    Each spec is a dict:
        kind         "spin" (two arrows) or "scroll"
        sheet        worksheet name
        anchor       cell range the control covers, e.g. "N5:N14"
        linked_cell  cell the control writes to, e.g. "O4". It must be unlocked
                     if the sheet is protected, or Excel refuses the click.
        min, max     whole numbers, 0 to 30000, min <= max
        step         what one arrow click adds or takes away (default 1)
        page         scroll bars only, required for them: the large change
    Optional keys:
        width, height  size in points, measured from the anchor's top left corner,
                       instead of filling the anchor in that direction
        dx, dy         points to shift that corner right and down
        value          starting value; default is the linked cell's saved whole
                       number, else min. Excel shows the cell's value on open.
        horizontal     true for left and right arrows (a spin button) or a bar lying
                       flat; default true when the control is wider than tall.
                       It is a stored setting: a wide spin button without it still
                       shows up and down arrows.
        name           default "Spinner 1", "Scroll Bar 1", numbered per sheet

    lock_objects=True also sets objects="1" on the sheet protection of every sheet
    that receives a control, so a protected sheet's controls cannot be moved,
    resized or deleted (they still work). It is left set by later calls.

    The file is rewritten in place unless out_path is given. Every scroll bar and
    spin button already in the workbook is removed first, so a second call with the
    same specs gives the same result and an empty list removes them all. Other
    drawings, comments and controls are left alone. Returns list_controls() for the
    written file.
    """
    pkg = _Package(xlsx_path)
    sheets = {name: (part, pos) for name, part, pos in _sheets(pkg)}
    for spec in specs:
        if spec.get("sheet") not in sheets:
            raise ValueError("no worksheet named %r" % (spec.get("sheet"),))
    for part, _pos in sheets.values():
        if part.startswith("xl/worksheets/"):
            _strip_sheet(pkg, part)
    grouped, grids = {}, {}
    for spec in specs:
        part = sheets[spec["sheet"]][0]
        xml = pkg.text(part)
        if not re.match(r"\s*(?:<\?xml[^>]*\?>\s*)?<worksheet\b", xml):
            raise ValueError("%s is not a plain <worksheet> part" % part)
        if part not in grids:
            grids[part] = _Grid(xml)
        grouped.setdefault(spec["sheet"], []).append(_normalise(spec, xml, grids[part]))
    used_ids = _used_shape_ids(pkg)
    for sheet, bars in grouped.items():
        part, pos = sheets[sheet]
        _add_to_sheet(pkg, part, pos, bars, used_ids, lock_objects)
    pkg.save(out_path or xlsx_path)
    return _list(pkg)


def list_controls(xlsx_path):
    """Scroll bars and spin buttons present in the workbook, one dict each, in sheet order.

    Keys: kind, sheet, name, shape_id, anchor (the cells it touches), size (width,
    height in points), linked_cell, min, max, step, page, value, horizontal,
    complete, linked_unlocked, objects_locked.
    `complete` is true when the worksheet entry, the control properties part, the
    VML shape and the drawing placeholder all agree. `linked_unlocked` is the lock
    state of the linked cell as saved (None when the cell has no entry on that
    sheet). `objects_locked` is true when the sheet is protected with its objects
    locked.
    """
    return _list(_Package(xlsx_path))


def add_scroll_bars(xlsx_path, specs, out_path=None):
    """add_controls() for scroll bars only: every spec is taken as kind "scroll".

    Like add_controls it replaces every control in the workbook, spin buttons
    included. Returns the scroll bars written.
    """
    return add_controls(xlsx_path, [dict(spec, kind="scroll") for spec in specs], out_path)


def list_scroll_bars(xlsx_path):
    """The scroll bars among list_controls()."""
    return [c for c in list_controls(xlsx_path) if c["kind"] == "scroll"]
