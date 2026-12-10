# -*- coding: utf-8 -*-
"""Excel 抬头 / LOGO / 印章替换。

直接修改 xlsx/xlsm 包内的 XML 部件（zip 级别），不经过 openpyxl 重新保存，
图表、文本框、宏、条件格式等原有内容原样保留。

- 抬头：按文字内容替换（共享字符串、内联字符串、文本框、页眉页脚都覆盖）
- LOGO：替换工作表顶部的图片，位置和显示尺寸不变
- 印章：右下角有红章则替换；没有就在右下角新增一枚
"""

import io
import os
import posixpath
import re
import zipfile
import xml.etree.ElementTree as ET
from xml.sax.saxutils import escape, unescape

import numpy as np
from PIL import Image, ImageDraw, ImageFont

EMU_PX = 9525.0  # 1 px @96dpi

NS_A = "http://schemas.openxmlformats.org/drawingml/2006/main"
NS_R = "http://schemas.openxmlformats.org/officeDocument/2006/relationships"
NS_REL = "http://schemas.openxmlformats.org/package/2006/relationships"
NS_CT = "http://schemas.openxmlformats.org/package/2006/content-types"
NS_XDR = "http://schemas.openxmlformats.org/drawingml/2006/spreadsheetDrawing"

REL_IMAGE = NS_R + "/image"
REL_DRAWING = NS_R + "/drawing"
CT_DRAWING = "application/vnd.openxmlformats-officedocument.drawing+xml"

COMPANY_RE = re.compile(r"(公司|集团|有限|厂|Co\.|Ltd|Inc|LLC|GmbH|Corp|LIMIT|LIMT)", re.I)
EXCEL_EXT = (".xlsx", ".xlsm")

_THEME_RGB = {0: "FFFFFF", 1: "000000", 2: "E7E6E6", 3: "44546A", 4: "4472C4",
              5: "ED7D31", 6: "A5A5A5", 7: "FFC000", 8: "5B9BD5", 9: "70AD47"}
_DATE_FMT_IDS = set(range(14, 23)) | {45, 46, 47}



# ---------------------------------------------------------------- 基础工具

def _local(tag):
    return tag.rsplit("}", 1)[-1]


def _tostring(root):
    """序列化 OOXML 部件时保持默认命名空间，避免出现 ns0: 前缀。"""
    uri = root.tag[1:].split("}", 1)[0] if root.tag.startswith("{") else ""
    if uri in (NS_REL, NS_CT):
        ET.register_namespace("", uri)
    return ET.tostring(root, encoding="utf-8", xml_declaration=True)


def _iter(el, name):
    for node in el.iter():
        if _local(node.tag) == name:
            yield node


def _find(el, name):
    if el is None:
        return None
    for node in el:
        if _local(node.tag) == name:
            return node
    return None


def _texts(el):
    return "".join((t.text or "") for t in _iter(el, "t"))


_CHARREF = re.compile(r"&#(?:x([0-9A-Fa-f]+)|(\d+));")


def _unescape_all(s):
    def rep(m):
        try:
            return chr(int(m.group(1), 16) if m.group(1) else int(m.group(2)))
        except (TypeError, ValueError):
            return m.group(0)
    return unescape(_CHARREF.sub(rep, s))


def _int(v, default=0):
    try:
        return int(float(v))
    except (TypeError, ValueError):
        return default


def _col_index(letters):
    n = 0
    for ch in letters.upper():
        n = n * 26 + (ord(ch) - 64)
    return n - 1


def _px(mm):
    return mm / 25.4 * 96.0


def _red_ratio(data):
    try:
        im = Image.open(io.BytesIO(data)).convert("RGB")
        im.thumbnail((120, 120))
        a = np.asarray(im).astype(np.int16)
        red = (a[:, :, 0] > 110) & (a[:, :, 0] - a[:, :, 1] > 40) & (a[:, :, 0] - a[:, :, 2] > 40)
        return float(red.mean())
    except Exception:
        return 0.0


class _Package:
    def __init__(self, path):
        self.path = path
        with zipfile.ZipFile(path, "r") as z:
            self.infos = z.infolist()
            self.order = [i.filename for i in self.infos]
            self.files = {i.filename: z.read(i.filename) for i in self.infos}
        self.removed = set()

    def text(self, name):
        return self.files[name].decode("utf-8")

    def put(self, name, text):
        self.files[name] = text.encode("utf-8")

    def exists(self, name):
        return name in self.files and name not in self.removed

    def save(self, dst):
        with zipfile.ZipFile(dst, "w") as z:
            for info in self.infos:
                if info.filename in self.removed:
                    continue
                z.writestr(info, self.files[info.filename])
            for name, data in self.files.items():
                if name not in self.order and name not in self.removed:
                    z.writestr(name, data, compress_type=zipfile.ZIP_DEFLATED)


def _rels_part(part):
    d, b = posixpath.split(part)
    return posixpath.join(d, "_rels", b + ".rels")


def _resolve(part, target):
    if target.startswith("/"):
        return target.lstrip("/")
    return posixpath.normpath(posixpath.join(posixpath.dirname(part), target))


class Rel:
    __slots__ = ("id", "type", "target", "resolved", "part")

    def __init__(self, rid, rtype, target, resolved, part):
        self.id, self.type, self.target, self.resolved, self.part = rid, rtype, target, resolved, part


def _read_rels(pkg, part):
    name = _rels_part(part)
    if not pkg.exists(name):
        return {}
    try:
        root = ET.fromstring(pkg.files[name])
    except ET.ParseError:
        return {}
    out = {}
    for el in root:
        if _local(el.tag) != "Relationship":
            continue
        target = el.get("Target") or ""
        out[el.get("Id")] = Rel(el.get("Id"), el.get("Type") or "", target, _resolve(part, target), name)
    return out


def _add_rel(pkg, rels_name, rel_type, target):
    if not pkg.exists(rels_name):
        pkg.put(rels_name, '<Relationships xmlns="%s"></Relationships>' % NS_REL)
    text = pkg.text(rels_name)
    opening = re.search(r"<(\w+:)?Relationships\b", text)
    if opening is None:
        raise ValueError("绘图关系文件格式异常，无法挂接图片。")
    prefix = opening.group(1) or ""
    close = "</%sRelationships>" % prefix
    if close not in text:
        text = re.sub(r"<%sRelationships([^>]*)/>" % re.escape(prefix),
                      r"<%sRelationships\1></%sRelationships>" % (prefix, prefix), text, count=1)
    if close not in text:
        raise ValueError("绘图关系文件格式异常，无法挂接图片。")
    nums = [int(x) for x in re.findall(r'Id="rId(\d+)"', text)]
    rid = "rId%d" % (max(nums) + 1 if nums else 1)
    tag = '<%sRelationship Id="%s" Type="%s" Target="%s"/>' % (prefix, rid, rel_type, target)
    pkg.put(rels_name, text.replace(close, tag + close))
    return rid


def _set_rel_target(pkg, rels_name, rid, new_target):
    text = pkg.text(rels_name)
    found = []

    def repl(m):
        tag = m.group(0)
        if ('Id="%s"' % rid) not in tag:
            return tag
        found.append(tag)
        return re.sub(r'(\bTarget=")([^"]*)(")', lambda mm: mm.group(1) + new_target + mm.group(3),
                      tag, count=1)

    updated = re.sub(r"<(?:\w+:)?Relationship\b[^>]*/>", repl, text)
    if not found:
        raise ValueError("找不到图片的关系记录（%s），无法替换。" % rid)
    pkg.put(rels_name, updated)


def _ensure_default_ct(pkg, ext, ctype):
    name = "[Content_Types].xml"
    text = pkg.text(name)
    if re.search(r'<Default\b[^>]*Extension="%s"' % re.escape(ext), text):
        return
    pkg.put(name, text.replace("</Types>", '<Default Extension="%s" ContentType="%s"/></Types>' % (ext, ctype)))


def _ensure_override_ct(pkg, part, ctype):
    name = "[Content_Types].xml"
    text = pkg.text(name)
    if ('PartName="/%s"' % part) in text:
        return
    pkg.put(name, text.replace("</Types>", '<Override PartName="/%s" ContentType="%s"/></Types>' % (part, ctype)))


# ---------------------------------------------------------------- 工作簿结构

def _sheet_parts(pkg):
    out = []
    if not pkg.exists("xl/workbook.xml"):
        return out
    root = ET.fromstring(pkg.files["xl/workbook.xml"])
    rels = _read_rels(pkg, "xl/workbook.xml")
    for sh in _iter(root, "sheet"):
        rid = None
        for k, v in sh.attrib.items():
            if _local(k) == "id":
                rid = v
        rel = rels.get(rid)
        if rel and rel.resolved.endswith(".xml"):
            out.append((sh.get("name") or "Sheet", rel.resolved))
    return out


def sheet_count(path):
    with zipfile.ZipFile(path, "r") as z:
        if "xl/workbook.xml" not in z.namelist():
            return 0
        root = ET.fromstring(z.read("xl/workbook.xml"))
        return sum(1 for _ in _iter(root, "sheet"))


class SheetGeom:
    """行列像素换算。列宽字符数按 Excel 默认字体近似为 px = round(w*7)+5。"""

    def __init__(self, root):
        fmt = _find(root, "sheetFormatPr") if root is not None else None
        chars = _int(fmt.get("defaultColWidth"), 0) if fmt is not None else 0
        if not chars:
            chars = 8.43
        self.default_col = int(round(chars * 7)) + 5
        row_pt = 15.0
        if fmt is not None and fmt.get("defaultRowHeight"):
            try:
                row_pt = float(fmt.get("defaultRowHeight"))
            except ValueError:
                pass
        self.default_row = row_pt * 4.0 / 3.0
        self.cols = {}
        self.rows = {}
        for c in _iter(root, "col"):
            if c.get("hidden") in ("1", "true"):
                w = 0
            else:
                w = int(round(float(c.get("width") or 0) * 7)) + 5
            for i in range(_int(c.get("min"), 1), _int(c.get("max"), 1) + 1):
                self.cols[i - 1] = w
        for r in _iter(root, "row"):
            i = _int(r.get("r"), 1) - 1
            if r.get("hidden") in ("1", "true"):
                self.rows[i] = 0
            elif r.get("ht"):
                try:
                    self.rows[i] = float(r.get("ht")) * 4.0 / 3.0
                except ValueError:
                    pass
        self._cx = {}
        self._cy = {}

    def col_w(self, i):
        return self.cols.get(i, self.default_col)

    def row_h(self, i):
        return self.rows.get(i, self.default_row)

    def x(self, col):
        col = min(col, 3000)
        if col not in self._cx:
            self._cx[col] = sum(self.col_w(i) for i in range(col))
        return self._cx[col]

    def y(self, row):
        row = min(row, 10000)
        if row not in self._cy:
            self._cy[row] = sum(self.row_h(i) for i in range(row))
        return self._cy[row]


def _marker(el):
    col = _int(_child_text(el, "col"))
    row = _int(_child_text(el, "row"))
    co = _int(_child_text(el, "colOff"))
    ro = _int(_child_text(el, "rowOff"))
    return col, row, co, ro


def _child_text(el, name):
    for ch in el:
        if _local(ch.tag) == name:
            return ch.text or ""
    return ""


def _anchor_geom(anchor, geom):
    kind = _local(anchor.tag)
    try:
        if kind == "oneCellAnchor":
            col, row, co, ro = _marker(_find(anchor, "from"))
            ext = _find(anchor, "ext")
            cx = _int(ext.get("cx")) if ext is not None else 0
            cy = _int(ext.get("cy")) if ext is not None else 0
            return geom.x(col) + co / EMU_PX, geom.y(row) + ro / EMU_PX, cx / EMU_PX, cy / EMU_PX
        if kind == "twoCellAnchor":
            c0, r0, co0, ro0 = _marker(_find(anchor, "from"))
            c1, r1, co1, ro1 = _marker(_find(anchor, "to"))
            x0 = geom.x(c0) + co0 / EMU_PX
            y0 = geom.y(r0) + ro0 / EMU_PX
            x1 = geom.x(c1) + co1 / EMU_PX
            y1 = geom.y(r1) + ro1 / EMU_PX
            return x0, y0, max(0.0, x1 - x0), max(0.0, y1 - y0)
        if kind == "absoluteAnchor":
            pos = _find(anchor, "pos")
            ext = _find(anchor, "ext")
            x = _int(pos.get("x")) / EMU_PX if pos is not None else 0.0
            y = _int(pos.get("y")) / EMU_PX if pos is not None else 0.0
            cx = _int(ext.get("cx")) / EMU_PX if ext is not None else 0.0
            cy = _int(ext.get("cy")) / EMU_PX if ext is not None else 0.0
            return x, y, cx, cy
    except Exception:
        pass
    return None


def _is_standalone_picture(anchor, pic, blip):
    crop = _find(pic, "srcRect")
    transform = _find(pic, "xfrm")
    return (
        pic in anchor
        and len(list(_iter(pic, "blip"))) == 1
        and (crop is None or all(_int(v) == 0 for v in crop.attrib.values()))
        and (transform is None or not any(
            transform.get(key) not in (None, "0", "false") for key in ("rot", "flipH", "flipV")
        ))
        and all(_local(node.tag) == "extLst" for node in blip)
        and not any(_local(attr) in ("embed", "link") for node in blip.iter()
                    if node is not blip for attr in node.attrib)
    )


def _sheet_pics(pkg, sheet_part, geom, *, measure_red=True):
    """收集工作表里所有图片：位置、尺寸、引用关系、红色占比。"""
    pics = []
    sheet_rels = _read_rels(pkg, sheet_part)
    drawings = [r for r in sheet_rels.values() if r.type.endswith("/drawing")]
    for drel in drawings:
        if not pkg.exists(drel.resolved):
            continue
        try:
            root = ET.fromstring(pkg.files[drel.resolved])
        except ET.ParseError:
            continue
        arels = _read_rels(pkg, drel.resolved)
        anchors = (node for node in root if _local(node.tag) in (
            "oneCellAnchor", "twoCellAnchor", "absoluteAnchor"))
        for anchor_index, anchor in enumerate(anchors):
            pic_el = _find(anchor, "pic")
            if pic_el is None:
                continue
            blip = next(_iter(pic_el, "blip"), None)
            if blip is None:
                continue
            rid = None
            for k, v in blip.attrib.items():
                if _local(k) == "embed":
                    rid = v
            rel = arels.get(rid)
            if rel is None or not rel.type.endswith("/image"):
                continue
            g = _anchor_geom(anchor, geom)
            if g is None or g[2] < 8 or g[3] < 8:
                continue
            data = pkg.files.get(rel.resolved)
            pics.append({
                "drawing": drel.resolved,
                "rels": rel.part,
                "rid": rel.id,
                "target": rel.target,
                "media": rel.resolved,
                "x": g[0], "y": g[1], "w": g[2], "h": g[3],
                "red": _red_ratio(data) if data and measure_red else 0.0,
                "name": _pic_name(pic_el),
                "data": data if data and len(data) <= 1500000 else None,
                "geom": geom,
                "kind": _local(anchor.tag),
                "anchor_index": anchor_index,
                "standalone": _is_standalone_picture(anchor, pic_el, blip),
            })
    return pics


def _pic_name(pic_el):
    nv = _find(pic_el, "nvPicPr")
    if nv is None:
        return ""
    for c in nv:
        if _local(c.tag) == "cNvPr":
            return c.get("name") or ""
    return ""


def _merges(root):
    out = []
    for mc in _iter(root, "mergeCell"):
        ref = (mc.get("ref") or "").strip()
        if ":" not in ref:
            continue
        try:
            a, b = ref.split(":")
            m1 = re.fullmatch(r"([A-Za-z]+)(\d+)", a)
            m2 = re.fullmatch(r"([A-Za-z]+)(\d+)", b)
            if not m1 or not m2:
                continue
            out.append((_col_index(m1.group(1)), int(m1.group(2)) - 1,
                        _col_index(m2.group(1)), int(m2.group(2)) - 1))
        except Exception:
            continue
    return out


def _shared_strings(pkg):
    if not pkg.exists("xl/sharedStrings.xml"):
        return []
    try:
        root = ET.fromstring(pkg.files["xl/sharedStrings.xml"])
    except ET.ParseError:
        return []
    return [_texts(si) for si in root if _local(si.tag) == "si"]


def _cell_text(c, shared):
    t = c.get("t")
    if t == "s":
        idx = _int(_child_text(c, "v"), -1)
        return shared[idx] if 0 <= idx < len(shared) else ""
    if t == "inlineStr":
        el = _find(c, "is")
        return _texts(el) if el is not None else ""
    return _child_text(c, "v")


def _cell_has_value(c, shared, text):
    if _find(c, "f") is not None:
        return True
    return bool(text.strip())


def _content_extent(root, geom, merges, pics, shared):
    max_col = max_row = 0
    found = False
    for c in _iter(root, "c"):
        ref = c.get("r") or ""
        m = re.fullmatch(r"([A-Za-z]+)(\d+)", ref)
        if not m:
            continue
        if not _cell_has_value(c, shared, _cell_text(c, shared)):
            continue
        found = True
        max_col = max(max_col, _col_index(m.group(1)))
        max_row = max(max_row, int(m.group(2)) - 1)
    for c0, r0, c1, r1 in merges:
        max_col = max(max_col, c1)
        max_row = max(max_row, r1)
    w = geom.x(max_col + 1) if found or merges else 0.0
    h = geom.y(max_row + 1) if found or merges else 0.0
    for p in pics:
        w = max(w, p["x"] + p["w"])
        h = max(h, p["y"] + p["h"])
    if not found and not merges and not pics:
        dim = _find(root, "dimension")
        ref = (dim.get("ref") if dim is not None else "") or "A1:H20"
        end = ref.split(":")[-1]
        m = re.fullmatch(r"([A-Za-z]+)(\d+)", end)
        if m:
            w = max(w, geom.x(_col_index(m.group(1)) + 1))
            h = max(h, geom.y(int(m.group(2))))
    return max(w, 200.0), max(h, 120.0)


def _merge_bbox(merges, ref):
    m = re.fullmatch(r"([A-Za-z]+)(\d+)", ref)
    if not m:
        return None
    col, row = _col_index(m.group(1)), int(m.group(2)) - 1
    for c0, r0, c1, r1 in merges:
        if c0 <= col <= c1 and r0 <= row <= r1:
            return c0, r0, c1, r1
    return col, row, col, row


def _style_table(pkg):
    """cellXfs 索引 -> 填充色 / 水平对齐 / 加粗 / 数字格式。"""
    if not pkg.exists("xl/styles.xml"):
        return []
    try:
        root = ET.fromstring(pkg.files["xl/styles.xml"])
    except ET.ParseError:
        return []
    numfmts = {}
    nf = _find(root, "numFmts")
    for f in (nf if nf is not None else []):
        numfmts[_int(f.get("numFmtId"), 0)] = f.get("formatCode") or ""
    fills = []
    fl = _find(root, "fills")
    for f in (fl if fl is not None else []):
        pf = _find(f, "patternFill")
        rgb = None
        if pf is not None and (pf.get("patternType") or "") == "solid":
            fg = _find(pf, "fgColor")
            if fg is not None:
                rgb = fg.get("rgb")
                if not rgb and fg.get("theme") is not None:
                    rgb = _THEME_RGB.get(_int(fg.get("theme")), None)
        fills.append(_color(rgb))
    bolds = []
    fo = _find(root, "fonts")
    for f in (fo if fo is not None else []):
        bolds.append(_find(f, "b") is not None)
    out = []
    cx = _find(root, "cellXfs")
    for xf in (cx if cx is not None else []):
        fid = _int(xf.get("fillId"), 0)
        nid = _int(xf.get("numFmtId"), 0)
        al = _find(xf, "alignment")
        bold = False
        try:
            bold = bolds[_int(xf.get("fontId"), 0)]
        except (IndexError, TypeError):
            pass
        out.append({
            "fill": fills[fid] if 0 <= fid < len(fills) else None,
            "align": (al.get("horizontal") if al is not None else None),
            "bold": bold,
            "fmt": numfmts.get(nid, ""),
            "numfmt": nid,
        })
    return out


def _color(rgb):
    if not rgb:
        return None
    rgb = rgb.strip()
    if len(rgb) == 8:
        rgb = rgb[2:]
    return "#" + rgb.lower() if re.fullmatch(r"[0-9A-Fa-f]{6}", rgb) else None


def _fmt_cell(text, st):
    """把原始单元格值按数字格式粗化为可读文本。"""
    try:
        v = float(text)
    except (TypeError, ValueError):
        return text
    fmt = (st or {}).get("fmt") or ""
    clean = re.sub(r'"[^"]*"', "", re.sub(r"\[[^\]]*\]", "", fmt.split(";")[0]))
    low = clean.lower()
    if "%" in clean:
        s = "%.1f" % (v * 100.0)
        return s.rstrip("0").rstrip(".") + "%"
    is_date = (st or {}).get("numfmt") in _DATE_FMT_IDS or re.search(r"(yy|dd|d/m|m/d|mmm)", low)
    if is_date:
        try:
            import datetime
            dt = datetime.datetime(1899, 12, 30) + datetime.timedelta(days=v)
            if v >= 1:
                return "%04d-%02d-%02d" % (dt.year, dt.month, dt.day)
        except (ValueError, OverflowError):
            pass
    if v == int(v) and abs(v) < 1e15:
        return "%d" % int(v)
    return ("%.3f" % v).rstrip("0").rstrip(".")


def _analyze(pkg):
    shared = _shared_strings(pkg)
    styles = _style_table(pkg)
    sheets = []
    for name, part in _sheet_parts(pkg):
        try:
            root = ET.fromstring(pkg.files[part])
        except ET.ParseError:
            continue
        geom = SheetGeom(root)
        merges = _merges(root)
        pics = _sheet_pics(pkg, part, geom)
        W, H = _content_extent(root, geom, merges, pics, shared)

        def _is_stamp(p):
            w, h = p["w"], p["h"]
            if w < 8 or h < 8 or p["red"] < 0.08:
                return False
            if p["y"] < 0.3 * H:
                return False
            if not 0.45 <= w / h <= 2.4:
                return False
            if w > 0.35 * W or h > 0.5 * H:
                return False
            return True

        stamps = [p for p in pics if _is_stamp(p)]
        stamp = (max(stamps, key=lambda p: p["red"] * 2.0
                     + 0.5 * (p["x"] + p["w"] / 2) / max(W, 1)
                     + 0.5 * (p["y"] + p["h"] / 2) / max(H, 1))
                 if stamps else None)

        def _is_logo(p):
            w, h = p["w"], p["h"]
            if not w or not h or p["y"] > 0.25 * H:
                return False
            if w > max(260.0, 0.25 * W) or h > max(200.0, 0.25 * H):
                return False
            return 0.35 <= w / h <= 3.2

        logos = [p for p in pics if p is not stamp and _is_logo(p)]
        logo = min(logos, key=lambda p: (p["y"], -p["w"] * p["h"])) if logos else None

        titles = []
        seen = set()
        for c in _iter(root, "c"):
            ref = c.get("r") or ""
            m = re.fullmatch(r"([A-Za-z]+)(\d+)", ref)
            if not m:
                continue
            row = int(m.group(2)) - 1
            if row > 8:
                continue
            text = _cell_text(c, shared).strip()
            if len(text) < 4 or text in seen:
                continue
            first = re.split(r"[\r\n]", text, 1)[0].strip() or text
            if not COMPANY_RE.search(first[:120]):
                continue
            bbox = _merge_bbox(merges, ref)
            if bbox is None:
                continue
            c0, r0, c1, r1 = bbox
            x, y = geom.x(c0), geom.y(r0)
            if x > 0.55 * W or y > 0.3 * H:
                continue
            titles.append({
                "ref": ref, "text": text,
                "x": x, "y": y,
                "w": geom.x(c1 + 1) - geom.x(c0),
                "h": geom.y(r1 + 1) - geom.y(r0),
                "s": _int(c.get("s"), 0),
            })
            seen.add(text)
        titles.sort(key=lambda t: (t["y"], t["x"]))

        cells = []
        for c in _iter(root, "c"):
            ref = c.get("r") or ""
            m = re.fullmatch(r"([A-Za-z]+)(\d+)", ref)
            if not m:
                continue
            col, row = _col_index(m.group(1)), int(m.group(2)) - 1
            if col > 200 or row > 400:
                continue
            text = _cell_text(c, shared)
            if not text.strip():
                continue
            bbox = _merge_bbox(merges, ref)
            if bbox is None:
                continue
            c0, r0, c1, r1 = bbox
            x, y = geom.x(c0), geom.y(r0)
            w, h = geom.x(c1 + 1) - x, geom.y(r1 + 1) - y
            if w <= 1 or h <= 1:
                continue
            cells.append({
                "ref": ref, "x": x, "y": y, "w": w, "h": h,
                "c0": c0, "r0": r0, "c1": c1, "r1": r1,
                "text": text if len(text) <= 400 else text[:400] + "…",
                "s": _int(c.get("s"), 0),
            })
            if len(cells) >= 2500:
                break

        sheets.append({
            "name": name, "part": part, "geom": geom,
            "width": W, "height": H,
            "pics": pics, "logo": logo, "stamp": stamp, "titles": titles,
            "cells": cells,
        })
    return sheets


_INSPECT_CACHE = {}


def inspect(path):
    try:
        st = os.stat(path)
        key = (os.path.abspath(path), st.st_mtime_ns, st.st_size)
    except OSError:
        key = None
    if key is not None and key in _INSPECT_CACHE:
        return _INSPECT_CACHE[key]
    pkg = _Package(path)
    info = {"sheet_count": len(_sheet_parts(pkg)),
            "sheets": _analyze(pkg), "styles": _style_table(pkg)}
    if key is not None:
        if len(_INSPECT_CACHE) > 8:
            _INSPECT_CACHE.clear()
        _INSPECT_CACHE[key] = info
    return info


# ---------------------------------------------------------------- 文字替换

def _norm(s):
    return re.sub(r"\s+", " ", (s or "").replace("\xa0", " ")).strip()


def _first_line(s):
    return re.split(r"[\r\n]", s or "", 1)[0]


def _replace_literal_texts(pkg, old, new):
    """只改纯文本节点，不碰公式（<f>）和数值缓存（<v>）。"""
    tags = ("t", "oddHeader", "oddFooter", "evenHeader", "evenFooter",
            "firstHeader", "firstFooter")
    pat = re.compile(r"<(%s)\b[^>]*>(.*?)</\1>" % "|".join(tags), re.S)
    target = _norm(old)
    total = 0
    for name in list(pkg.files):
        if not name.endswith(".xml") or name == "[Content_Types].xml":
            continue
        if name.startswith("docProps/"):
            continue
        try:
            text = pkg.text(name)
        except UnicodeDecodeError:
            continue

        def repl(m):
            nonlocal total
            if _norm(_unescape_all(m.group(2))) != target:
                return m.group(0)
            total += 1
            return "<%s>%s</%s>" % (m.group(1), escape(new), m.group(1))

        out = pat.sub(repl, text)
        if out != text:
            pkg.put(name, out)
    return total



def _replace_in_shared(pkg, old, new):
    name = "xl/sharedStrings.xml"
    if not pkg.exists(name):
        return 0
    text = pkg.text(name)
    count = 0

    def repl(m):
        nonlocal count
        inner = _unescape_all("".join(re.findall(r"<t[^>]*>(.*?)</t>", m.group(1), re.S)))
        if inner.strip() == old.strip():
            count += 1
            rpr = re.search(r"<r>\s*(<rPr>.*?</rPr>)", m.group(1), re.S)
            return '<si>%s<t xml:space="preserve">%s</t></si>' % (
                rpr.group(1) if rpr else "", escape(new))
        return m.group(0)

    text = re.sub(r"<si\b[^>]*>(.*?)</si>", repl, text, flags=re.S)
    if count:
        pkg.put(name, text)
    return count


def _rewrite_cell(pkg, sheet_part, ref, value, force=False):
    """把单元格直接改成纯文本（去掉公式/共享字符串引用），保留样式。"""
    if not pkg.exists(sheet_part):
        return 0
    text = pkg.text(sheet_part)
    pat = re.compile(r'<c\b[^>]*\br="%s"(?=[\s/>])[^>]*?(?:/>|>.*?</c>)'
                     % re.escape(ref), re.S)
    m = pat.search(text)
    if not m:
        return 0
    cell = m.group(0)
    if not force and "<f" not in cell and re.search(r'\bt="s"', cell):
        return 0
    sm = re.search(r'\bs="(\d+)"', cell)
    attrs = ' r="%s"' % ref + (' s="%s"' % sm.group(1) if sm else "")
    new_cell = '<c%s t="inlineStr"><is><t xml:space="preserve">%s</t></is></c>' % (
        attrs, escape(value))
    pkg.put(sheet_part, text[:m.start()] + new_cell + text[m.end():])
    return 1


def _replace_title(pkg, old, new, sheets):
    total = 0
    o_full = _norm(old)
    o_first = _norm(_first_line(old))
    n_first = _first_line(new).strip()
    done = set()
    for sh in sheets:
        for t in sh["titles"]:
            cur = _norm(t["text"])
            if cur == o_full:
                val, force = new, False
            elif o_first and cur == o_first:
                val, force = n_first, True
            else:
                continue
            key = (sh["part"], t["ref"])
            if key in done:
                continue
            total += _rewrite_cell(pkg, sh["part"], t["ref"], val, force=force)
            done.add(key)
    total += _replace_in_shared(pkg, old, new)
    total += _replace_literal_texts(pkg, old, new)
    return total


# ---------------------------------------------------------------- 图片替换

def _add_media(pkg, data):
    n = 1
    while ("xl/media/image%d.png" % n) in pkg.files:
        n += 1
    name = "xl/media/image%d.png" % n
    pkg.files[name] = data
    _ensure_default_ct(pkg, "png", "image/png")
    return name


_ANCHOR_RE = re.compile(
    r"<(?:[A-Za-z_][\w.-]*:)?(oneCellAnchor|twoCellAnchor|absoluteAnchor)\b[^>]*>"
    r"(?:(?!<(?:[A-Za-z_][\w.-]*:)?(?:oneCellAnchor|twoCellAnchor|absoluteAnchor)\b).)*?"
    r"</(?:[A-Za-z_][\w.-]*:)?\1>", re.S)


def _marker_xml(p, tag, geom, x, y):
    c, co, r, ro = _pos_marker(geom, x, y)
    return ("<{p}{t}><{p}col>{c}</{p}col><{p}colOff>{co}</{p}colOff>"
            "<{p}row>{r}</{p}row><{p}rowOff>{ro}</{p}rowOff></{p}{t}>").format(
        p=p, t=tag, c=c, co=co, r=r, ro=ro)


def _set_anchor_geom(pkg, pic, x, y, w, h):
    """改图片锚点位置/尺寸（保持图片比例后调用）。"""
    name = pic["drawing"]
    if not pkg.exists(name):
        return False
    text = pkg.text(name)
    m = None
    for blk in _ANCHOR_RE.finditer(text):
        if re.search(r'embed="%s"' % re.escape(pic["rid"]), blk.group(0)):
            m = blk
            break
    if m is None:
        return False
    block = m.group(0)
    pm = re.match(r"<([A-Za-z_][\w.-]*:)?(oneCellAnchor|twoCellAnchor|absoluteAnchor)",
                  block)
    p = pm.group(1) or ""
    kind = pm.group(2)
    cx, cy = int(round(w * EMU_PX)), int(round(h * EMU_PX))

    def put_marker(tag, mx, my):
        nonlocal block
        xml = _marker_xml(p, tag, pic["geom"], mx, my)
        pat = r"<%s%s\b[^>]*>.*?</%s%s>" % (re.escape(p), tag, re.escape(p), tag)
        if re.search(pat, block, re.S):
            block = re.sub(pat, lambda _: xml, block, count=1, flags=re.S)
        else:
            block = block.replace("<%s%s/>" % (p, tag), xml, 1)

    if kind == "twoCellAnchor":
        put_marker("from", x, y)
        put_marker("to", x + w, y + h)
    else:
        if kind == "oneCellAnchor":
            put_marker("from", x, y)
        elif kind == "absoluteAnchor":
            block = re.sub(r"<%spos\b[^>]*>" % re.escape(p),
                           '<%spos x="%d" y="%d"/>' % (p, int(round(x * EMU_PX)),
                                                       int(round(y * EMU_PX))),
                           block, count=1)
        block = re.sub(r"<%sext\b[^>]*>" % re.escape(p),
                       '<%sext cx="%d" cy="%d"/>' % (p, cx, cy), block, count=1)
    pkg.put(name, text[:m.start()] + block + text[m.end():])
    return True


def _replace_pic(pkg, pic, png, fit=True):
    media = _add_media(pkg, png)
    target = pic["target"]
    if target.startswith("/"):
        new_target = "/" + media
    else:
        new_target = posixpath.relpath(media, posixpath.dirname(pic["drawing"]))
    _set_rel_target(pkg, pic["rels"], pic["rid"], new_target)
    if fit:
        try:
            im = Image.open(io.BytesIO(png))
            iw, ih = im.size
            bw, bh = pic["w"], pic["h"]
            if iw > 0 and ih > 0 and bw >= 8 and bh >= 8:
                r = min(bw / iw, bh / ih)
                w, h = iw * r, ih * r
                _set_anchor_geom(pkg, pic, pic["x"] + (bw - w) / 2.0,
                                 pic["y"] + (bh - h) / 2.0, w, h)
        except Exception:
            pass


def _owner_of_rels(rels_name):
    d, b = posixpath.split(rels_name)
    if posixpath.basename(d) != "_rels":
        return None
    return posixpath.join(posixpath.dirname(d), b[:-5]) if b.endswith(".rels") else None


def _prune_media(pkg):
    """删掉已没有任何关系引用的图片部件。"""
    referenced = set()
    for name in list(pkg.files):
        if not name.endswith(".rels"):
            continue
        owner = _owner_of_rels(name)
        if owner is None:
            continue
        try:
            text = pkg.text(name)
        except UnicodeDecodeError:
            continue
        for target in re.findall(r'Target="([^"]+)"', text):
            referenced.add(_resolve(owner, target))
    for name in list(pkg.files):
        if name.startswith("xl/media/") and name not in referenced:
            pkg.removed.add(name)


# ---------------------------------------------------------------- 绘制部件

def _ensure_ns(text, uri, preferred):
    """确保 wsDr 根节点声明了 uri 命名空间，返回 (新文本, 前缀)。"""
    m = re.search(r"<((?:[A-Za-z_][\w.-]*:)?)wsDr\b([^>]*)>", text)
    if not m:
        return text, ""
    attrs = m.group(2)
    pm = re.search(r'xmlns:([\w.-]+)="%s"' % re.escape(uri), attrs)
    if pm:
        return text, pm.group(1) + ":"
    if re.search(r'xmlns="%s"' % re.escape(uri), attrs):
        return text, ""
    attrs = attrs + ' xmlns:%s="%s"' % (preferred, uri)
    new_tag = "<%swsDr%s>" % (m.group(1), attrs)
    return text[:m.start()] + new_tag + text[m.end():], preferred + ":"


def _max_pic_id(text):
    ids = [int(x) for x in re.findall(r'<[^>]*cNvPr\b[^>]*\bid="(\d+)"', text)]
    return max(ids) + 1 if ids else 1


def _anchor_xml(p, a, r, col, col_off, row, row_off, cx, cy, rid, pic_id):
    return (
        '<{p}oneCellAnchor><{p}from><{p}col>{col}</{p}col><{p}colOff>{co}</{p}colOff>'
        '<{p}row>{row}</{p}row><{p}rowOff>{ro}</{p}rowOff></{p}from>'
        '<{p}ext cx="{cx}" cy="{cy}"/>'
        '<{p}pic><{p}nvPicPr><{p}cNvPr id="{cid}" name="签章 {cid}"/><{p}cNvPicPr/></{p}nvPicPr>'
        '<{p}blipFill><{a}blip {r}embed="{rid}"/><{a}stretch><{a}fillRect/></{a}stretch></{p}blipFill>'
        '<{p}spPr><{a}prstGeom prst="rect"><{a}avLst/></{a}prstGeom></{p}spPr></{p}pic>'
        '<{p}clientData/></{p}oneCellAnchor>'
    ).format(p=p, a=a, r=r, col=col, co=col_off, row=row, ro=row_off,
             cx=cx, cy=cy, rid=rid, cid=pic_id)


def _create_drawing(pkg):
    n = 1
    while ("xl/drawings/drawing%d.xml" % n) in pkg.files:
        n += 1
    part = "xl/drawings/drawing%d.xml" % n
    pkg.put(part, '<xdr:wsDr xmlns:xdr="%s" xmlns:a="%s" xmlns:r="%s"></xdr:wsDr>' % (NS_XDR, NS_A, NS_R))
    _ensure_override_ct(pkg, part, CT_DRAWING)
    return part


def _attach_drawing(pkg, sheet_part, drawing_part):
    rels_name = _rels_part(sheet_part)
    target = posixpath.relpath(drawing_part, posixpath.dirname(sheet_part))
    rid = _add_rel(pkg, rels_name, REL_DRAWING, target)
    text = pkg.text(sheet_part)
    rm = re.search(r"<worksheet\b([^>]*)>", text)
    if rm is None:
        return
    attrs = rm.group(1)
    pm = re.search(r'xmlns:([\w.-]+)="%s"' % re.escape(NS_R), attrs)
    if pm:
        prefix = pm.group(1) + ":"
    else:
        prefix = "r:"
        attrs += ' xmlns:r="%s"' % NS_R
        text = text[:rm.start()] + "<worksheet" + attrs + ">" + text[rm.end():]
    ref = '<drawing %s:id="%s"/>' % (prefix.rstrip(":"), rid)
    hole = None
    for tag in ("<legacyDrawing", "<legacyDrawingHF", "<picture", "<oleObjects",
                "<controls", "<webPublishItems", "<tableParts", "<extLst"):
        i = text.find(tag)
        if i != -1:
            hole = i if hole is None else min(hole, i)
    if hole is None:
        hole = text.rfind("</worksheet>")
    if hole == -1:
        return
    pkg.put(sheet_part, text[:hole] + ref + text[hole:])


def _pos_marker(geom, x, y):
    col = 0
    while col < 3000 and geom.x(col + 1) <= x:
        col += 1
    col_off = int(round((x - geom.x(col)) * EMU_PX))
    row = 0
    while row < 10000 and geom.y(row + 1) <= y:
        row += 1
    row_off = int(round((y - geom.y(row)) * EMU_PX))
    return col, max(0, col_off), row, max(0, row_off)


def _add_stamp(pkg, sh, png, size_mm, margin_mm):
    geom = sh["geom"]
    im = Image.open(io.BytesIO(png))
    w = _px(size_mm)
    h = w * im.height / max(1, im.width)
    x = max(0.0, sh["width"] - _px(margin_mm) - w)
    y = max(0.0, sh["height"] - _px(margin_mm) - h)
    col, co, row, ro = _pos_marker(geom, x, y)
    cx, cy = int(round(w * EMU_PX)), int(round(h * EMU_PX))

    drawing = None
    for p in sh["pics"]:
        drawing = p["drawing"]
        break
    if drawing is None:
        drawing = _create_drawing(pkg)
        _attach_drawing(pkg, sh["part"], drawing)

    media = _add_media(pkg, png)
    rels_name = _rels_part(drawing)
    target = posixpath.relpath(media, posixpath.dirname(drawing))
    rid = _add_rel(pkg, rels_name, REL_IMAGE, target)

    text = pkg.text(drawing)
    text, a_pref = _ensure_ns(text, NS_A, "a")
    text, r_pref = _ensure_ns(text, NS_R, "r")
    m = re.search(r"<((?:[A-Za-z_][\w.-]*:)?)wsDr\b", text)
    if not m:
        return False
    p_pref = m.group(1)
    anchor = _anchor_xml(p_pref, a_pref, r_pref, col, co, row, ro, cx, cy,
                         rid, _max_pic_id(text))
    close = "</%swsDr>" % p_pref
    if close not in text:
        text = re.sub(r"<(%swsDr)([^>]*)/>" % re.escape(p_pref), r"<\1\2></\1>", text)
    pkg.put(drawing, text.replace(close, anchor + close, 1))
    return True


# ---------------------------------------------------------------- 工作表选择

def parse_sheet_rule(text, total):
    text = (text or "").strip()
    if text in ("", "全部", "ALL", "all"):
        return set(range(1, total + 1))
    if text in ("首个", "第一", "first", "First"):
        return {1} if total else set()
    pages = set()
    for part in re.split(r"[,，;；\s]+", text):
        if not part:
            continue
        m = re.fullmatch(r"(\d+)\s*-\s*(\d+)", part)
        if m:
            a, b = int(m.group(1)), int(m.group(2))
            if a > b:
                a, b = b, a
            pages.update(range(a, b + 1))
        elif part.isdigit():
            pages.add(int(part))
        else:
            raise ValueError("工作表格式不对：%s" % part)
    pages = {p for p in pages if 1 <= p <= total}
    if not pages:
        raise ValueError("工作表超出范围")
    return pages


# ---------------------------------------------------------------- 主流程

def _as_png(img):
    if img.mode not in ("RGBA", "LA"):
        img = img.convert("RGBA")
    buf = io.BytesIO()
    img.save(buf, "PNG")
    return buf.getvalue()


def _apply_opacity(img, opacity):
    if opacity >= 0.999:
        return img
    img = img.convert("RGBA")
    alpha = img.getchannel("A").point(lambda v: int(v * opacity))
    img.putalpha(alpha)
    return img


def process(src, dst, new_title="", old_title="", logo=None, stamp=None,
            stamp_size_mm=40.0, margin_mm=8.0, opacity=0.95, sheet_rule="全部"):
    """src/dst 为 xlsx/xlsm 路径；logo/stamp 为 PIL Image 或 None。"""
    pkg = _Package(src)
    sheets = _analyze(pkg)
    summary = {"title": 0, "logo": 0, "stamp_replaced": 0, "stamp_added": 0}
    warnings = []

    new_title = (new_title or "").strip()
    if new_title:
        old = (old_title or "").strip()
        if not old:
            for sh in sheets:
                if sh["titles"]:
                    old = sh["titles"][0]["text"]
                    break
        if not old:
            warnings.append("没识别到抬头文字，请填写「原抬头」。")
        elif old == new_title:
            warnings.append("新旧抬头相同，已跳过。")
        else:
            n = _replace_title(pkg, old, new_title, sheets)
            summary["title"] = n
            if n == 0:
                warnings.append("文件里没找到「%s」，抬头未替换。" % old)

    if logo is not None:
        png = _as_png(logo)
        for sh in sheets:
            if sh["logo"]:
                _replace_pic(pkg, sh["logo"], png)
                summary["logo"] += 1
        if summary["logo"] == 0:
            warnings.append("没找到顶部 LOGO 图片，未替换。")

    stamp_png = None
    if stamp is not None:
        stamp_png = _as_png(_apply_opacity(stamp, opacity))
    selected = parse_sheet_rule(sheet_rule, len(sheets))
    skipped_no_stamp = 0
    for idx, sh in enumerate(sheets, start=1):
        if idx not in selected:
            continue
        if stamp_png is not None:
            if sh["stamp"]:
                _replace_pic(pkg, sh["stamp"], stamp_png)
                summary["stamp_replaced"] += 1
            elif _add_stamp(pkg, sh, stamp_png, stamp_size_mm, margin_mm):
                summary["stamp_added"] += 1
            else:
                warnings.append("表「%s」没能插入印章。" % sh["name"])
        elif sh["stamp"] is None and sh["pics"]:
            skipped_no_stamp += 1
    if skipped_no_stamp:
        warnings.append("%d 个表没有印章（未选印章图，跳过盖章）" % skipped_no_stamp)

    _prune_media(pkg)
    tmp = dst + ".part"
    pkg.save(tmp)
    os.replace(tmp, dst)
    return summary, warnings


def summary_text(summary):
    parts = []
    if summary["title"]:
        parts.append("抬头 %d 处" % summary["title"])
    if summary["logo"]:
        parts.append("LOGO %d 处" % summary["logo"])
    if summary["stamp_replaced"]:
        parts.append("印章替换 %d" % summary["stamp_replaced"])
    if summary["stamp_added"]:
        parts.append("印章新增 %d" % summary["stamp_added"])
    return " · ".join(parts) if parts else "没有改动"


# ---------------------------------------------------------------- 示意图

FONT_PATHS = [
    r"C:\Windows\Fonts\msyhbd.ttc",
    r"C:\Windows\Fonts\msyh.ttc",
    r"C:\Windows\Fonts\simhei.ttf",
    "/System/Library/Fonts/PingFang.ttc",
    "/System/Library/Fonts/Hiragino Sans GB.ttc",
    "/System/Library/Fonts/STHeiti Medium.ttc",
]


_FONT_CACHE = {}


def _font(size):
    size = max(7, int(size))
    if size not in _FONT_CACHE:
        font = None
        for path in FONT_PATHS:
            if os.path.exists(path):
                try:
                    font = ImageFont.truetype(path, size)
                    break
                except Exception:
                    continue
        _FONT_CACHE[size] = font or ImageFont.load_default()
    return _FONT_CACHE[size]


def _fit_box(w, h, bw, bh):
    s = min(bw / max(w, 1), bh / max(h, 1))
    return max(1, int(w * s)), max(1, int(h * s))


def _ellipsize(text, font, maxw):
    if font.getlength(text) <= maxw:
        return text
    while text and font.getlength(text + "…") > maxw:
        text = text[:-1]
    return text + "…"


def _wrap_px(text, font, maxw):
    lines = []
    for para in text.split("\n"):
        cur = ""
        for ch in para:
            if not cur or font.getlength(cur + ch) <= maxw:
                cur += ch
            else:
                lines.append(cur)
                cur = ch
        lines.append(cur)
    return lines


def _draw_block(canvas, d, x, y, w, h, text, base, color=(31, 39, 51), align="left"):
    """在矩形里折行、按高度缩字号，超出部分裁掉。"""
    w, h = max(10, int(w)), max(10, int(h))
    tile = Image.new("RGBA", (w, h), (0, 0, 0, 0))
    td = ImageDraw.Draw(tile)
    size = max(7, min(int(base), 46))
    while True:
        font = _font(size)
        lines = _wrap_px(text, font, max(8, w - 4))
        lh = size * 1.18
        if lh * len(lines) <= h - 2 or size <= 7:
            break
        size = int(size * 0.92) if size > 12 else size - 1
    ty = max(0.0, (h - lh * len(lines)) / 2.0)
    for line in lines:
        if ty >= h:
            break
        tw = font.getlength(line)
        tx = 2
        if align == "center":
            tx = max(2.0, (w - tw) / 2.0)
        elif align == "right":
            tx = max(2.0, w - tw - 2)
        td.text((tx, ty), line, font=font, fill=color)
        ty += lh
    canvas.paste(tile, (int(x), int(y)), tile)


def _numeric(text):
    try:
        float(text.replace(",", "").replace("%", "").strip())
        return True
    except ValueError:
        return False


def render_preview(path, logo=None, stamp=None, size_mm=40.0, margin_mm=8.0,
                   opacity=0.95, new_title="", old_title="", sheet_rule="全部"):
    """按真实单元格内容绘制预览，返回 (PIL Image, 说明文字)。"""
    info = inspect(path)
    sheets = info["sheets"]
    styles = info.get("styles") or []
    if not sheets:
        raise ValueError("这个 Excel 里没读到工作表。")
    selected = parse_sheet_rule(sheet_rule, len(sheets))
    cand = [sh for i, sh in enumerate(sheets, 1) if i in selected] or sheets

    def _score(sh):
        return ((2.0 if sh["titles"] else 0) + (1.0 if sh["logo"] else 0)
                + (0.4 if sh["stamp"] else 0)
                + 0.3 * min(len(sh["cells"]), 300) / 300.0)

    sheet = max(cand, key=_score)

    return _render_sheet(sheet, styles, logo, stamp, size_mm, margin_mm, opacity, new_title)


def _preview_scale(sheet):
    padded_w = sheet["width"] + 40
    padded_h = sheet["height"] + 40
    return min(2000.0 / padded_w, 2800.0 / padded_h)


def _picture_box(pic, scale):
    x = int((pic["x"] + 20) * scale)
    y = int((pic["y"] + 20) * scale)
    return (x, y, x + max(1, int(pic["w"] * scale)), y + max(1, int(pic["h"] * scale)))


def _render_sheet(sheet, styles, logo=None, stamp=None, size_mm=40.0, margin_mm=8.0,
                  opacity=0.95, new_title="", picture_images=None, skip=None):

    W, H = sheet["width"], sheet["height"]
    pad = 20.0
    scale = _preview_scale(sheet)
    iw, ih = int((W + pad * 2) * scale), int((H + pad * 2) * scale)
    canvas = Image.new("RGB", (max(iw, 320), max(ih, 200)), "#e6ebf2")
    d = ImageDraw.Draw(canvas)
    ox, oy = pad * scale, pad * scale

    def X(v):
        return ox + v * scale

    def Y(v):
        return oy + v * scale

    d.rectangle([X(0), Y(0), X(W), Y(H)], fill="white")
    geom = sheet["geom"]

    for cell in sheet["cells"]:
        st = styles[cell["s"]] if 0 <= cell["s"] < len(styles) else None
        fill = (st or {}).get("fill")
        if fill and fill not in ("#ffffff", "#000000"):
            d.rectangle([X(cell["x"]), Y(cell["y"]),
                         X(cell["x"] + cell["w"]) - 1, Y(cell["y"] + cell["h"]) - 1], fill=fill)

    xcol, col = 0, 0
    while xcol < W - 1 and col < 400:
        xcol = geom.x(col + 1)
        if xcol >= W:
            break
        d.line([X(xcol), Y(0), X(xcol), Y(H)], fill="#e3e8ef")
        col += 1
    yrow, row = 0, 0
    while yrow < H - 1 and row < 400:
        yrow = geom.y(row + 1)
        if yrow >= H:
            break
        d.line([X(0), Y(yrow), X(W), Y(yrow)], fill="#e3e8ef")
        row += 1

    title = sheet["titles"][0] if sheet["titles"] else None
    title_ref = (title["ref"] or "").upper() if title else None

    occ = {}
    for cell in sheet["cells"]:
        for r in range(cell["r0"], cell["r1"] + 1):
            for c in range(cell["c0"], cell["c1"] + 1):
                occ[(r, c)] = cell["x"]

    for cell in sheet["cells"]:
        if title_ref and (cell["ref"] or "").upper() == title_ref:
            continue
        st = styles[cell["s"]] if 0 <= cell["s"] < len(styles) else {}
        text = _fmt_cell(cell["text"], st)
        if not text.strip():
            continue
        x0, y0 = X(cell["x"]), Y(cell["y"])
        w = max(4.0, cell["w"] * scale)
        h = max(4.0, cell["h"] * scale)
        size = max(8, min(30, int(h * 0.62)))
        font = _font(size)
        align = st.get("align") or ("right" if _numeric(text) else "left")
        limit = cell["x"] + cell["w"]
        if align not in ("center", "right"):
            c = cell["c1"] + 1
            while c <= 200 and (cell["r0"], c) not in occ:
                c += 1
            if c <= 200:
                limit = occ[(cell["r0"], c)]
            else:
                limit = W
        maxw = max(6.0, (limit - cell["x"]) * scale - 4)
        one = _ellipsize(text.replace("\n", " "), font, maxw)
        tw = font.getlength(one)
        if align == "center":
            tx = x0 + (cell["w"] * scale - tw) / 2.0
        elif align == "right":
            tx = x0 + w - tw - 2
        else:
            tx = x0 + 2
        ty = y0 + (h - size) / 2.0 - 1
        color = (33, 37, 43)
        if st.get("bold") and size >= 11:
            d.text((tx, ty), one, font=font, fill=color, stroke_width=1, stroke_fill=color)
        else:
            d.text((tx, ty), one, font=font, fill=color)

    if title:
        nlines = max(1, len(title["text"].split("\n")))
        base = (title["h"] * scale) / (nlines * 1.18)
        tst = styles[title["s"]] if 0 <= title["s"] < len(styles) else {}
        talign = tst.get("align") if tst.get("align") in ("center", "right") else "left"
        _draw_block(canvas, d, X(title["x"]), Y(title["y"]),
                    title["w"] * scale, title["h"] * scale,
                    new_title.strip() or title["text"], base, align=talign)
    elif new_title.strip():
        _draw_block(canvas, d, X(0) + 6, Y(0), min(W * scale, 900),
                    max(24.0, H * scale * 0.12), new_title.strip(), 14)

    stamp_box = sheet["stamp"]
    for p in sheet["pics"]:
        if p is sheet["logo"] and logo is not None:
            continue
        if p is stamp_box and stamp is not None:
            continue
        key = (p["drawing"], p["anchor_index"])
        if skip and key in skip:
            continue
        im = picture_images.get(key) if picture_images is not None else None
        data = p.get("data")
        if im is None and (not data or (picture_images is None and p["w"] * p["h"] > 0.55 * W * H)):
            continue
        if im is None:
            try:
                with Image.open(io.BytesIO(data)) as source:
                    im = source.convert("RGBA")
            except Exception:
                continue
        left, top, right, bottom = _picture_box(p, scale)
        tw, th = right - left, bottom - top
        if tw * th > 6000000:
            continue
        im = im.resize((tw, th), Image.LANCZOS)
        canvas.paste(im, (left, top), im)

    logo_box = sheet["logo"]
    if logo is not None and logo_box:
        lw, lh = _fit_box(logo.width, logo.height, logo_box["w"], logo_box["h"])
        lg = logo.convert("RGBA").copy()
        lg.thumbnail((max(1, int(lw * scale)), max(1, int(lh * scale))), Image.LANCZOS)
        lx = X(logo_box["x"] + (logo_box["w"] - lg.width / scale) / 2)
        ly = Y(logo_box["y"] + (logo_box["h"] - lg.height / scale) / 2)
        canvas.paste(lg, (int(lx), int(ly)), lg)

    if stamp is not None:
        sg = _apply_opacity(stamp.convert("RGBA"), opacity)
        if stamp_box:
            lw, lh = _fit_box(sg.width, sg.height, stamp_box["w"], stamp_box["h"])
            bx = stamp_box["x"] + (stamp_box["w"] - lw) / 2
            by = stamp_box["y"] + (stamp_box["h"] - lh) / 2
        else:
            lw = _px(size_mm)
            lh = lw * sg.height / max(1, sg.width)
            bx = max(0.0, W - _px(margin_mm) - lw)
            by = max(0.0, H - _px(margin_mm) - lh)
        tw, th = max(1, int(lw * scale)), max(1, int(lh * scale))
        sg = sg.resize((tw, th), Image.LANCZOS)
        canvas.paste(sg, (int(X(bx)), int(Y(by))), sg)

    bits = ["表「%s」" % sheet["name"]]
    bits.append("抬头 %d 处" % len(sheet["titles"]) if sheet["titles"] else "抬头未定位")
    bits.append("LOGO " + ("替换" if logo is not None and sheet["logo"]
                           else ("有（未换）" if sheet["logo"] else "未找到")))
    if stamp is not None:
        bits.append("印章 " + ("替换" if sheet["stamp"] else "新增"))
    else:
        bits.append("印章 " + ("保留原有" if sheet["stamp"] else "未选"))
    return canvas, "预览 · " + " · ".join(bits) + " · 版式近似"
