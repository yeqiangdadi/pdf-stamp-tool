# -*- coding: utf-8 -*-
"""Match standalone Excel signature pictures and replace only reviewed objects."""

import hashlib
import io
import math
import os
import posixpath
import re
import tempfile
import xml.etree.ElementTree as ET
import zipfile
from collections import defaultdict
from dataclasses import dataclass

import numpy as np
from PIL import Image, ImageFilter, ImageOps

import excel_stamp as xl


MATCH_THRESHOLD = 0.88
_BLIP = re.compile(r"<(?:[\w.-]+:)?blip(?=\s|/?>)[^>]*>")
_EMBED = re.compile(r"""(?<=\s)((?:[\w.-]+:)?embed\s*=\s*)(["'])([^"']+)\2""")
_ANCHORS = ("oneCellAnchor", "twoCellAnchor", "absoluteAnchor")


@dataclass(frozen=True)
class Match:
    path: str
    revision: tuple
    part: str
    sheet: str
    drawing: str
    anchor: int
    rid: str
    digest: bytes
    score: float


def file_revision(path):
    st = os.stat(path)
    return st.st_dev, st.st_ino, st.st_size, st.st_mtime_ns


def _key(picture):
    return picture["drawing"], picture["anchor_index"]


def _decode(data):
    with Image.open(io.BytesIO(data)) as source:
        return source.convert("RGBA")


def _fingerprint(image):
    """Normalize the shape of the ink, including pale or recolored signatures."""
    thumb = image.copy()
    thumb.thumbnail((512, 512), Image.Resampling.LANCZOS)
    rgba = np.asarray(thumb, dtype=np.float32)
    alpha = rgba[:, :, 3]
    edges = np.concatenate((rgba[0], rgba[-1], rgba[:, 0], rgba[:, -1]))
    if np.median(edges[:, 3]) < 32 and np.median(alpha) < 64:
        ink = alpha
    else:
        background = np.median(edges[:, :3], axis=0)
        ink = np.max(np.abs(rgba[:, :, :3] - background), axis=2) * (alpha / 255)
    ink = np.maximum(0, ink - np.median(ink))
    contrast = np.percentile(ink, 99.5)
    if contrast < 5:
        return None
    ys, xs = np.where(ink >= contrast * 0.19)
    if len(xs) < 16:
        return None
    crop = ink[ys.min():ys.max() + 1, xs.min():xs.max() + 1]
    if min(crop.shape) < 3:
        return None
    normalized = np.uint8(np.clip(crop * (255 / contrast), 0, 255))
    pattern = Image.fromarray(normalized).resize((128, 80), Image.Resampling.LANCZOS)
    pattern = pattern.filter(ImageFilter.GaussianBlur(0.85))
    return crop.shape[1] / crop.shape[0], np.asarray(pattern, dtype=np.float32)


def _similarity(sample, candidate):
    ratio, pattern = sample
    other_ratio, other = candidate
    if abs(math.log(ratio / other_ratio)) > math.log(1.25):
        return 0.0
    # Allow small shifts introduced by resampling and antialiasing.
    padded = np.pad(other, 2)
    norm = float(np.linalg.norm(pattern) * np.linalg.norm(other))
    return min(1.0, max(
        float(np.sum(pattern * padded[y:y + 80, x:x + 128])) / norm
        for y in range(5) for x in range(5)
    ))


def sheet_view(path, part, match=None, replacement=None):
    """Return an unchanged sheet image and picture boxes in its pixel coordinates."""
    if match is not None and file_revision(path) != match.revision:
        raise ValueError("源文件已变动，请重新匹配。")
    info = xl.inspect(path)
    sheet = next((item for item in info["sheets"] if item["part"] == part), None)
    if sheet is None:
        raise ValueError("找不到这个工作表。")
    pictures = sheet["pics"]
    scale = xl._preview_scale(sheet)
    boxes = [(pic, xl._picture_box(pic, scale)) for pic in pictures if pic["standalone"]]
    images = {}
    large = [pic for pic in pictures if pic["data"] is None]
    if large:
        with zipfile.ZipFile(path) as package:
            for pic in large:
                try:
                    images[_key(pic)] = _decode(package.read(pic["media"]))
                except (KeyError, OSError, ValueError, Image.DecompressionBombError):
                    continue
    before, _ = xl._render_sheet(sheet, info["styles"], picture_images=images)
    if match is None:
        return before, boxes

    pic, bounds = next((item for item in boxes if _key(item[0]) == (match.drawing, match.anchor)))
    skip = set()
    if replacement is None:
        skip = {_key(pic)}
    else:
        images[_key(pic)] = _fit_image(replacement, pic["w"] / pic["h"])
    after, _ = xl._render_sheet(sheet, info["styles"], picture_images=images, skip=skip)
    x0, y0, x1, y1 = bounds
    pad_x, pad_y = max(18, (x1 - x0) // 3), max(18, (y1 - y0) // 2)
    region = (max(0, x0 - pad_x), max(0, y0 - pad_y),
              min(before.width, x1 + pad_x), min(before.height, y1 + pad_y))
    if file_revision(path) != match.revision:
        raise ValueError("源文件已变动，请重新匹配。")
    return before.crop(region), after.crop(region)


def pick_sample(path, pictures, bounds):
    """Resolve a drag selection to one embedded picture, never to page pixels."""
    left, top, right, bottom = bounds
    area = (right - left) * (bottom - top)
    if area < 16:
        raise ValueError("请拖动鼠标框住一枚完整的授权签章。")
    candidates = []
    for pic, box in pictures:
        x0, y0, x1, y1 = box
        overlap = max(0, min(right, x1) - max(left, x0)) * max(0, min(bottom, y1) - max(top, y0))
        size = (x1 - x0) * (y1 - y0)
        score = overlap / (area + size - overlap)
        if overlap >= 0.65 * size and score >= 0.32:
            candidates.append((score, pic, box))
    candidates.sort(key=lambda item: item[0], reverse=True)
    if not candidates or (len(candidates) > 1 and candidates[0][0] - candidates[1][0] < 0.16):
        raise ValueError("请只框住一枚完整的独立签章图片，缩小选区后再试。")
    _, pic, box = candidates[0]
    data = pic["data"]
    if data is None:
        with zipfile.ZipFile(path) as package:
            data = package.read(pic["media"])
    image = _decode(data)
    pattern = _fingerprint(image)
    if pattern is None:
        raise ValueError("样本图里没有足够清楚的签章笔迹，请重新框选。")
    return pattern, box


def find_matches(path, sample):
    """Read the workbook without changing it and return candidates for review."""
    revision = file_revision(path)
    pkg = xl._Package(path)
    scores = {}
    matches = []
    for name, part in xl._sheet_parts(pkg):
        geom = xl.SheetGeom(ET.fromstring(pkg.files[part]))
        for pic in xl._sheet_pics(pkg, part, geom, measure_red=False):
            data = pkg.files.get(pic["media"])
            if not pic["standalone"] or not data:
                continue
            if pic["media"] not in scores:
                try:
                    fingerprint = _fingerprint(_decode(data))
                except (OSError, ValueError, Image.DecompressionBombError):
                    fingerprint = None
                scores[pic["media"]] = _similarity(sample, fingerprint) if fingerprint is not None else 0
            score = scores[pic["media"]]
            if score >= MATCH_THRESHOLD:
                matches.append(Match(path, revision, part, name, pic["drawing"], pic["anchor_index"],
                                     pic["rid"], hashlib.sha256(data).digest(), score))
    if file_revision(path) != revision:
        raise ValueError("文件在查找时发生变化，请重新匹配。")
    return matches


def load_replacement(path):
    with Image.open(path) as source:
        image = ImageOps.exif_transpose(source).convert("RGBA")
    if image.getchannel("A").getbbox() is None:
        raise ValueError("新签章图片完全透明。")
    image.thumbnail((1600, 1600), Image.Resampling.LANCZOS)
    return image


def _fit_image(image, aspect):
    # Transparent padding preserves aspect while keeping the anchor exactly in place.
    size = ((1024, max(1, round(1024 / aspect))) if aspect >= 1
            else (max(1, round(1024 * aspect)), 1024))
    fitted = ImageOps.contain(image, size, Image.Resampling.LANCZOS)
    padded = Image.new("RGBA", size)
    padded.alpha_composite(fitted, ((size[0] - fitted.width) // 2, (size[1] - fitted.height) // 2))
    return padded


def _remap_drawing(pkg, drawing, selected, targets):
    """Repoint specific anchors, even when an unselected object shares the old rId."""
    rels_part = xl._rels_part(drawing)
    rels_root = ET.fromstring(pkg.files[rels_part])
    rels = {element.get("Id"): element for element in rels_root}
    rel_tag = rels_root.tag.rsplit("}", 1)[0] + "}Relationship"
    new_rids = {}
    edits = {}
    old_rids = set()
    next_id = 1
    for pic in selected:
        old_id = pic["rid"]
        old_rids.add(old_id)
        target = posixpath.relpath(targets[_key(pic)], posixpath.dirname(drawing))
        if target not in new_rids:
            while "rId%d" % next_id in rels:
                next_id += 1
            rid = "rId%d" % next_id
            rels[rid] = ET.SubElement(rels_root, rel_tag, {
                "Id": rid, "Type": rels[old_id].get("Type"), "Target": target,
            })
            new_rids[target] = rid
        edits[pic["anchor_index"]] = (old_id, new_rids[target])

    xml = pkg.text(drawing)
    anchors = list(xl._ANCHOR_RE.finditer(xml))
    parsed = ET.fromstring(xml)
    if len(anchors) != sum(xl._local(node.tag) in _ANCHORS for node in parsed):
        raise ValueError("此工作表的图片对象结构无法安全替换。")
    for index, (old, new) in sorted(edits.items(), reverse=True):
        anchor = anchors[index]
        blips = list(_BLIP.finditer(anchor.group(0)))
        if len(blips) != 1:
            raise ValueError("匹配图片的图片引用不唯一，请重新匹配。")
        embed = _EMBED.search(blips[0].group(0))
        if embed is None or embed.group(3) != old:
            raise ValueError("匹配图片的位置已变化，请重新匹配。")
        start = anchor.start() + blips[0].start() + embed.start(3)
        xml = xml[:start] + new + xml[start + len(old):]

    referenced = {value for node in ET.fromstring(xml).iter() for value in node.attrib.values()}
    for rid in old_rids - referenced:
        rels_root.remove(rels[rid])
    pkg.put(drawing, xml)
    pkg.files[rels_part] = ET.tostring(rels_root, encoding="utf-8", xml_declaration=True)


def _clean_media(pkg, old_media):
    referenced = set()
    for name, data in pkg.files.items():
        if name in pkg.removed:
            continue
        owner = xl._owner_of_rels(name)
        if owner is None:
            continue
        for rel in ET.fromstring(data):
            if rel.get("Target") and rel.get("TargetMode") != "External":
                referenced.add(xl._resolve(owner, rel.get("Target")))
    removable = {path for path in old_media - referenced if path.startswith("xl/media/")}
    pkg.removed.update(removable)

    content_types = "[Content_Types].xml"
    root = ET.fromstring(pkg.files[content_types])
    changed = False
    for child in list(root):
        if (child.get("PartName") or "").lstrip("/") in removable:
            root.remove(child)
            changed = True
    if not any((child.get("Extension") or "").lower() == "png" for child in root):
        tag = root.tag.rsplit("}", 1)[0] + "}Default"
        ET.SubElement(root, tag, {"Extension": "png", "ContentType": "image/png"})
        changed = True
    if changed:
        pkg.files[content_types] = ET.tostring(root, encoding="utf-8", xml_declaration=True)


def _save_export(pkg, src, revision, suffix="-授权签章已替换"):
    directory, name = os.path.split(src)
    directory = directory or "."
    stem, ext = os.path.splitext(name)
    descriptor, temp = tempfile.mkstemp(dir=directory, prefix=".signature-", suffix=".part")
    os.close(descriptor)
    try:
        pkg.save(temp)
        with zipfile.ZipFile(temp) as saved:
            if saved.testzip() is not None:
                raise ValueError("导出的工作簿校验失败。")
        if file_revision(src) != revision:
            raise ValueError("源文件已变动，请重新匹配。")
        number = 1
        while True:
            ending = "" if number == 1 else " (%d)" % number
            dst = os.path.join(directory, stem + suffix + ending + ext)
            try:
                with open(dst, "xb"):
                    pass
                break
            except FileExistsError:
                number += 1
        try:
            os.replace(temp, dst)
        except OSError:
            os.remove(dst)
            raise
        return dst
    finally:
        if os.path.exists(temp):
            os.remove(temp)


def _reviewed_pictures(src, matches):
    """Open the workbook once and re-verify every reviewed match against it."""
    if not matches:
        raise ValueError("没有要处理的签章。")
    revision = file_revision(src)
    if any(match.path != src or match.revision != revision for match in matches):
        raise ValueError("源文件已变动，请重新匹配。")
    pkg = xl._Package(src)
    parts = {}
    pictures = []
    seen = set()
    for match in matches:
        key = match.drawing, match.anchor
        if key in seen:
            continue
        seen.add(key)
        if match.part not in parts:
            geom = xl.SheetGeom(ET.fromstring(pkg.files[match.part]))
            parts[match.part] = {_key(pic): pic for pic in xl._sheet_pics(
                pkg, match.part, geom, measure_red=False)}
        pic = parts[match.part].get(key)
        if pic is None or not pic["standalone"] or pic["rid"] != match.rid:
            raise ValueError("匹配图片的位置已变化，请重新匹配。")
        if hashlib.sha256(pkg.files[pic["media"]]).digest() != match.digest:
            raise ValueError("匹配图片的内容已变化，请重新匹配。")
        pictures.append(pic)
    return pkg, revision, pictures


def _drop_anchors(pkg, drawing, selected):
    rels_part = xl._rels_part(drawing)
    rels_root = ET.fromstring(pkg.files[rels_part])
    rels = {element.get("Id"): element for element in rels_root}
    xml = pkg.text(drawing)
    anchors = list(xl._ANCHOR_RE.finditer(xml))
    parsed = ET.fromstring(xml)
    if len(anchors) != sum(xl._local(node.tag) in _ANCHORS for node in parsed):
        raise ValueError("此工作表的图片对象结构无法安全删除。")
    old_rids = set()
    for pic in selected:
        block = anchors[pic["anchor_index"]].group(0)
        embeds = [match.group(3) for match in _EMBED.finditer(block)]
        if embeds != [pic["rid"]]:
            raise ValueError("匹配图片的位置已变化，请重新匹配。")
        old_rids.add(pic["rid"])
    for pic in sorted(selected, key=lambda item: item["anchor_index"], reverse=True):
        block = anchors[pic["anchor_index"]]
        xml = xml[:block.start()] + xml[block.end():]
    pkg.put(drawing, xml)
    referenced = {value for node in ET.fromstring(xml).iter() for value in node.attrib.values()}
    for rid in old_rids - referenced:
        rels_root.remove(rels[rid])
    pkg.files[rels_part] = ET.tostring(rels_root, encoding="utf-8", xml_declaration=True)


def _drawing_is_empty(xml):
    return re.search(r"<(?:[A-Za-z_][\w.-]*:)?(?:oneCellAnchor|twoCellAnchor|absoluteAnchor)\b",
                     xml) is None


def _drop_drawing(pkg, drawing):
    """Detach a drawing part that no longer holds any object."""
    targets = []
    for name in list(pkg.files):
        owner = xl._owner_of_rels(name)
        if owner is None or not name.startswith("xl/worksheets/"):
            continue
        try:
            root = ET.fromstring(pkg.files[name])
        except ET.ParseError:
            continue
        for rel in list(root):
            if rel.get("TargetMode") == "External":
                continue
            if xl._resolve(owner, rel.get("Target") or "") == drawing:
                targets.append((owner, name, root, rel))

    for owner, rels_name, root, rel in targets:
        rid = rel.get("Id")
        root.remove(rel)
        pkg.files[rels_name] = ET.tostring(root, encoding="utf-8", xml_declaration=True)
        if owner in pkg.files:
            pkg.put(owner, re.sub(r'<drawing\b[^>]*r:id="%s"[^>]*/>' % re.escape(rid), "",
                                  pkg.text(owner)))

    content_types = "[Content_Types].xml"
    if content_types in pkg.files:
        root = ET.fromstring(pkg.files[content_types])
        for child in list(root):
            if (child.get("PartName") or "").lstrip("/") == drawing:
                root.remove(child)
        pkg.files[content_types] = ET.tostring(root, encoding="utf-8", xml_declaration=True)

    pkg.removed.add(drawing)
    pkg.removed.add(xl._rels_part(drawing))


def delete_reviewed(src, matches):
    """Remove the exact picture locations reviewed by the user and export a copy."""
    pkg, revision, pictures = _reviewed_pictures(src, matches)
    by_drawing = defaultdict(list)
    old_media = set()
    for pic in pictures:
        by_drawing[pic["drawing"]].append(pic)
        old_media.add(pic["media"])
    for drawing, selected in by_drawing.items():
        _drop_anchors(pkg, drawing, selected)
        if drawing in pkg.files and _drawing_is_empty(pkg.text(drawing)):
            _drop_drawing(pkg, drawing)
    _clean_media(pkg, old_media)
    return _save_export(pkg, src, revision, suffix="-签章已删除")


def replace_reviewed(src, matches, replacement):
    """Export one workbook, using only the exact picture locations reviewed by the user."""
    pkg, revision, pictures = _reviewed_pictures(src, matches)
    old_media = set()
    targets = {}
    new_media = {}
    for pic in pictures:
        aspect = round(pic["w"] / pic["h"], 4)
        if aspect not in new_media:
            new_media[aspect] = xl._add_media(pkg, xl._as_png(_fit_image(replacement, aspect)))
        targets[_key(pic)] = new_media[aspect]
        old_media.add(pic["media"])
    by_drawing = defaultdict(list)
    for pic in pictures:
        by_drawing[pic["drawing"]].append(pic)
    for drawing, selected in by_drawing.items():
        _remap_drawing(pkg, drawing, selected, targets)
    _clean_media(pkg, old_media)
    return _save_export(pkg, src, revision)
