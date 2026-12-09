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
NS_XDR = "http://schemas.openxmlformats.org/drawingml/2006/spreadsheetDrawing"

REL_IMAGE = NS_R + "/image"
REL_DRAWING = NS_R + "/drawing"
CT_DRAWING = "application/vnd.openxmlformats-officedocument.drawing+xml"

COMPANY_RE = re.compile(r"(公司|集团|有限|厂|Co\.|Ltd|Inc|LLC|GmbH|Corp|LIMIT|LIMT)", re.I)
EXCEL_EXT = (".xlsx", ".xlsm")


# ---------------------------------------------------------------- 基础工具

def _local(tag):
    return tag.rsplit("}", 1)[-1]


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
    if "</Relationships>" not in text:
        text = re.sub(r"<Relationships([^>]*)/>", r"<Relationships\1></Relationships>", text)
    nums = [int(x) for x in re.findall(r'Id="rId(\d+)"', text)]
    rid = "rId%d" % (max(nums) + 1 if nums else 1)
    tag = '<Relationship Id="%s" Type="%s" Target="%s"/>' % (rid, rel_type, target)
    pkg.put(rels_name, text.replace("</Relationships>", tag + "</Relationships>"))
    return rid


def _set_rel_target(pkg, rels_name, rid, new_target):
    text = pkg.text(rels_name)

    def repl(m):
        tag = m.group(0)
        if ('Id="%s"' % rid) not in tag:
            return tag
        return re.sub(r'(\bTarget=")([^"]*)(")', lambda mm: mm.group(1) + new_target + mm.group(3), tag, count=1)

    pkg.put(rels_name, re.sub(r"<Relationship\b[^>]*/>", repl, text))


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


def _sheet_pics(pkg, sheet_part, geom):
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
        for anchor in root:
            if _local(anchor.tag) not in ("oneCellAnchor", "twoCellAnchor", "absoluteAnchor"):
                continue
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
                "red": _red_ratio(data) if data else 0.0,
                "name": _pic_name(pic_el),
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


def _analyze(pkg):
    shared = _shared_strings(pkg)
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

        stamps = [p for p in pics
                  if p["red"] >= 0.03 and 0.45 < p["w"] / max(p["h"], 1) < 2.2
                  and p["x"] + p["w"] / 2 >= 0.5 * W and p["y"] + p["h"] / 2 >= 0.5 * H]
        stamp = max(stamps, key=lambda p: p["red"]) if stamps else None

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
            })
            seen.add(text)
        titles.sort(key=lambda t: (t["y"], t["x"]))

        sheets.append({
            "name": name, "part": part, "geom": geom,
            "width": W, "height": H,
            "pics": pics, "logo": logo, "stamp": stamp, "titles": titles,
        })
    return sheets


def inspect(path):
    pkg = _Package(path)
    return {"sheet_count": len(_sheet_parts(pkg)), "sheets": _analyze(pkg)}


# ---------------------------------------------------------------- 文字替换

def _literal_replace(pkg, old, new):
    esc_old, esc_new = escape(old), escape(new)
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
        if esc_old in text:
            total += text.count(esc_old)
            pkg.put(name, text.replace(esc_old, esc_new))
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


def _replace_inline_cell(pkg, sheet_part, ref, old, new):
    if not pkg.exists(sheet_part):
        return 0
    text = pkg.text(sheet_part)
    pat = re.compile(r'<c\b[^>]*\br="%s"[^>]*>.*?</c>' % re.escape(ref), re.S)
    m = pat.search(text)
    if not m:
        return 0
    cell = m.group(0)
    is_el = re.search(r"<is>.*?</is>", cell, re.S)
    if not is_el:
        return 0
    current = _unescape_all("".join(re.findall(r"<t[^>]*>(.*?)</t>", is_el.group(0), re.S)))
    if current.strip() != old.strip():
        return 0
    rpr = re.search(r"<r>\s*(<rPr>.*?</rPr>)", is_el.group(0), re.S)
    new_cell = cell[:is_el.start()] + '<is>%s<t xml:space="preserve">%s</t></is>' % (
        rpr.group(1) if rpr else "", escape(new)) + cell[is_el.end():]
    pkg.put(sheet_part, text[:m.start()] + new_cell + text[m.end():])
    return 1


def _replace_title(pkg, old, new, sheets):
    total = _literal_replace(pkg, old, new)
    total += _replace_in_shared(pkg, old, new)
    if total == 0:
        for sh in sheets:
            for t in sh["titles"]:
                if t["text"].strip() == old.strip():
                    total += _replace_inline_cell(pkg, sh["part"], t["ref"], old, new)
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


def _replace_pic(pkg, pic, png):
    media = _add_media(pkg, png)
    target = pic["target"]
    if target.startswith("/"):
        new_target = "/" + media
    else:
        new_target = posixpath.relpath(media, posixpath.dirname(pic["drawing"]))
    _set_rel_target(pkg, pic["rels"], pic["rid"], new_target)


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
            warnings.append("表「%s」没有印章（未选印章图，跳过盖章）。" % sh["name"])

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


def _font(size):
    for path in FONT_PATHS:
        if os.path.exists(path):
            try:
                return ImageFont.truetype(path, max(8, int(size)))
            except Exception:
                continue
    return ImageFont.load_default()


def _fit_box(w, h, bw, bh):
    s = min(bw / max(w, 1), bh / max(h, 1))
    return max(1, int(w * s)), max(1, int(h * s))


def render_preview(path, logo=None, stamp=None, size_mm=40.0, margin_mm=8.0,
                   opacity=0.95, new_title="", old_title="", sheet_rule="全部"):
    """画一张示意图，返回 (PIL Image, 说明文字)。"""
    info = inspect(path)
    sheets = info["sheets"]
    if not sheets:
        raise ValueError("这个 Excel 里没读到工作表。")
    selected = parse_sheet_rule(sheet_rule, len(sheets))
    sheet = next((sh for idx, sh in enumerate(sheets, 1) if idx in selected), sheets[0])

    W, H = sheet["width"], sheet["height"]
    pad = 26.0
    scale = min(1000.0 / (W + pad * 2), 780.0 / (H + pad * 2))
    iw, ih = int((W + pad * 2) * scale), int((H + pad * 2) * scale)
    canvas = Image.new("RGB", (max(iw, 200), max(ih, 160)), "#eef2f7")
    d = ImageDraw.Draw(canvas)
    ox, oy = pad * scale, pad * scale

    def X(v):
        return ox + v * scale

    def Y(v):
        return oy + v * scale

    d.rectangle([X(0), Y(0), X(W), Y(H)], fill="white", outline="#d9e0ea")

    geom = sheet["geom"]
    xcol, col = 0, 0
    while xcol < W - 1 and col < 400:
        xcol = geom.x(col + 1)
        if xcol >= W:
            break
        d.line([X(xcol), Y(0), X(xcol), Y(H)], fill="#edf1f6")
        col += 1
    yrow, row = 0, 0
    while yrow < H - 1 and row < 400:
        yrow = geom.y(row + 1)
        if yrow >= H:
            break
        d.line([X(0), Y(yrow), X(W), Y(yrow)], fill="#edf1f6")
        row += 1

    accent = (176, 42, 48)
    muted = (138, 148, 163)

    title_box = sheet["titles"][0] if sheet["titles"] else None
    if title_box:
        text = new_title.strip() or title_box["text"]
        fsize = max(10, min(40, title_box["h"] * scale * 0.55))
        font = _font(fsize)
        d.text((X(title_box["x"]) + 6, Y(title_box["y"]) + (title_box["h"] * scale - fsize) / 2),
               text, fill=(31, 39, 51), font=font)
        tag_font = _font(max(9, fsize * 0.5))
        tag_y = max(2, Y(title_box["y"]) - fsize * 0.5 - 6)
        d.text((X(title_box["x"]) + 2, tag_y), "抬头", fill=accent, font=tag_font)
    elif new_title.strip():
        font = _font(max(10, 22 * scale * 2))
        d.text((X(0) + 8, Y(0) + 6), new_title.strip(), fill=(31, 39, 51), font=font)
        d.text((X(0) + 8, Y(0) - 18), "抬头（未定位到原单元格）", fill=muted, font=_font(11))

    logo_box = sheet["logo"]
    if logo is not None:
        lw, lh = _fit_box(logo.width, logo.height, logo_box["w"] if logo_box else 150,
                          logo_box["h"] if logo_box else 60)
        lg = logo.convert("RGBA")
        lg.thumbnail((lw, lh), Image.LANCZOS)
        if logo_box:
            lx = X(logo_box["x"] + (logo_box["w"] - lg.width / scale) / 2)
            ly = Y(logo_box["y"] + (logo_box["h"] - lg.height / scale) / 2)
            d.rectangle([X(logo_box["x"]), Y(logo_box["y"]), X(logo_box["x"] + logo_box["w"]),
                         Y(logo_box["y"] + logo_box["h"])], outline=accent)
        else:
            lx, ly = X(0) + 10, Y(0) + 10
        canvas.paste(lg, (int(lx), int(ly)), lg)
        d.text((int(lx), int(ly) - 16), "LOGO", fill=accent, font=_font(11))
    elif not logo_box:
        d.text((X(0) + 10, Y(0) + 10), "未找到顶部 LOGO（不会替换）", fill=muted, font=_font(12))

    if stamp is not None:
        sw = _px(size_mm)
        sh_ = sw * stamp.height / max(1, stamp.width)
        if sheet["stamp"]:
            s = sheet["stamp"]
            bx, by, bw, bh = s["x"], s["y"], s["w"], s["h"]
        else:
            bx = max(0.0, W - _px(margin_mm) - sw)
            by = max(0.0, H - _px(margin_mm) - sh_)
            bw, bh = sw, sh_
        sg = _apply_opacity(stamp.convert("RGBA"), opacity)
        tw, th = max(1, int(bw * scale)), max(1, int(bh * scale))
        sg = sg.resize((tw, th), Image.LANCZOS)
        canvas.paste(sg, (int(X(bx)), int(Y(by))), sg)
        d.rectangle([X(bx), Y(by), X(bx) + tw, Y(by) + th], outline=accent)
        d.text((int(X(bx)), int(Y(by)) - 16), "印章", fill=accent, font=_font(11))
    elif sheet["stamp"]:
        s = sheet["stamp"]
        d.rectangle([X(s["x"]), Y(s["y"]), X(s["x"] + s["w"]), Y(s["y"] + s["h"])], outline=muted)
        d.text((int(X(s["x"])), int(Y(s["y"])) - 16), "已有印章（未选新章，不替换）", fill=muted, font=_font(11))

    bits = ["表「%s」" % sheet["name"]]
    bits.append("抬头 %d 处" % len(sheet["titles"]) if sheet["titles"] else "抬头未定位")
    bits.append("LOGO " + ("有" if sheet["logo"] else "未找到"))
    bits.append("印章 " + ("替换" if sheet["stamp"] else "新增") if stamp is not None
                else ("已有" if sheet["stamp"] else "无"))
    return canvas, "示意图 · " + " · ".join(bits)
