"""Shared OOXML utilities for the slide-evidence-adapter Skill.

Only the Python standard library is required.  The functions in this module
are deliberately conservative: template parts are read for analysis, while
generated/mutated parts are produced as small, schema-ordered XML fragments.
"""
from __future__ import annotations

import colorsys
import datetime as _dt
import hashlib
import json
import math
import os
import posixpath
import re
import struct
import subprocess
import sys
import tempfile
import zipfile
from pathlib import PurePosixPath
from typing import Any, Dict, Iterable, Iterator, List, Optional, Sequence, Tuple
from urllib.parse import unquote
from xml.etree import ElementTree as ET


NS = {
    "a": "http://schemas.openxmlformats.org/drawingml/2006/main",
    "p": "http://schemas.openxmlformats.org/presentationml/2006/main",
    "r": "http://schemas.openxmlformats.org/officeDocument/2006/relationships",
    "rel": "http://schemas.openxmlformats.org/package/2006/relationships",
    "ct": "http://schemas.openxmlformats.org/package/2006/content-types",
}
for _prefix, _uri in NS.items():
    ET.register_namespace(_prefix, _uri)

RT = "http://schemas.openxmlformats.org/officeDocument/2006/relationships/"
RT_SLIDE = RT + "slide"
RT_LAYOUT = RT + "slideLayout"
RT_MASTER = RT + "slideMaster"
RT_NOTES = RT + "notesSlide"
RT_NOTES_MASTER = RT + "notesMaster"
RT_THEME = RT + "theme"
RT_IMAGE = RT + "image"

CT_PML = "application/vnd.openxmlformats-officedocument.presentationml."
CT_SLIDE = CT_PML + "slide+xml"
CT_LAYOUT = CT_PML + "slideLayout+xml"
CT_MASTER = CT_PML + "slideMaster+xml"
CT_NOTES = CT_PML + "notesSlide+xml"
CT_NOTES_MASTER = CT_PML + "notesMaster+xml"
CT_PRESENTATION = CT_PML + "presentation.main+xml"
CT_RELS = "application/vnd.openxmlformats-package.relationships+xml"
CT_XML = "application/xml"

EMU_PER_INCH = 914400
EMU_PER_POINT = 12700
PPTKIT_VERSION = "1.0.0"
PPTKIT_SKILL_NAME = "slide-evidence-adapter"


def qn(prefix: str, local: str) -> str:
    return "{%s}%s" % (NS[prefix], local)


def local_name(tag: str) -> str:
    return tag.rsplit("}", 1)[-1] if "}" in tag else tag


def ns_prefix(tag: str) -> str:
    if tag.startswith("{"):
        uri = tag[1:].split("}", 1)[0]
        for k, v in NS.items():
            if v == uri:
                return k
    return ""


def parse_xml(data: bytes) -> ET.Element:
    return ET.fromstring(data)


def xml_bytes(root: ET.Element) -> bytes:
    return ET.tostring(root, encoding="utf-8", xml_declaration=True)


def sub(
    parent: ET.Element,
    tag: str,
    attrib: Optional[Dict[str, Any]] = None,
    text: Optional[str] = None,
) -> ET.Element:
    if ":" in tag and not tag.startswith("{"):
        prefix, local = tag.split(":", 1)
        tag = qn(prefix, local)
    attrs = {}
    if attrib:
        attrs = {k: str(v) for k, v in attrib.items() if v is not None}
    elem = ET.SubElement(parent, tag, attrs)
    if text is not None:
        elem.text = text
    return elem


def utc_now() -> str:
    return _dt.datetime.now(_dt.timezone.utc).replace(microsecond=0).isoformat().replace("+00:00", "Z")


def sha256_bytes(data: bytes) -> str:
    return hashlib.sha256(data).hexdigest()


def sha256_file(path: str | os.PathLike[str]) -> str:
    h = hashlib.sha256()
    with open(path, "rb") as fh:
        for chunk in iter(lambda: fh.read(1024 * 1024), b""):
            h.update(chunk)
    return h.hexdigest()


def read_json(path: str | os.PathLike[str]) -> Any:
    with open(path, "r", encoding="utf-8-sig") as fh:
        return json.load(fh)


def write_json(path: str | os.PathLike[str], obj: Any) -> None:
    parent = os.path.dirname(os.path.abspath(path))
    if parent:
        os.makedirs(parent, exist_ok=True)
    fd, tmp = tempfile.mkstemp(prefix=".pptkit-", suffix=".json", dir=parent)
    try:
        with os.fdopen(fd, "w", encoding="utf-8", newline="\n") as fh:
            json.dump(obj, fh, ensure_ascii=False, indent=2)
            fh.write("\n")
        os.replace(tmp, path)
    finally:
        if os.path.exists(tmp):
            os.unlink(tmp)


def ensure_dir(path: str | os.PathLike[str]) -> str:
    p = os.path.abspath(str(path))
    os.makedirs(p, exist_ok=True)
    return p


def safe_relpath(path: str) -> str:
    """Return a POSIX-style path useful in portable JSON/CSV reports."""
    return str(path).replace("\\", "/")


def emu_to_in(value: Optional[float]) -> Optional[float]:
    if value is None:
        return None
    return round(float(value) / EMU_PER_INCH, 4)


def in_to_emu(value: Any) -> int:
    return int(round(float(value) * EMU_PER_INCH))


def pt_to_emu(value: Any) -> int:
    return int(round(float(value) * EMU_PER_POINT))


def clamp(value: float, low: float, high: float) -> float:
    return max(low, min(high, value))


def normalize_color(value: Any) -> Optional[str]:
    if value is None:
        return None
    if isinstance(value, (tuple, list)) and len(value) == 3:
        return "".join("%02X" % int(clamp(float(x), 0, 255)) for x in value)
    s = str(value).strip().lstrip("#").upper()
    if re.fullmatch(r"[0-9A-F]{3}", s):
        s = "".join(ch * 2 for ch in s)
    if re.fullmatch(r"[0-9A-F]{6}", s):
        return s
    if re.fullmatch(r"[0-9A-F]{8}", s):
        return s[2:]  # ARGB -> RGB
    return None


def hex_to_rgb(color: str) -> Tuple[int, int, int]:
    c = normalize_color(color) or "000000"
    return int(c[0:2], 16), int(c[2:4], 16), int(c[4:6], 16)


def relative_luminance(color: str) -> float:
    r, g, b = [x / 255.0 for x in hex_to_rgb(color)]
    vals = []
    for v in (r, g, b):
        vals.append(v / 12.92 if v <= 0.04045 else ((v + 0.055) / 1.055) ** 2.4)
    return 0.2126 * vals[0] + 0.7152 * vals[1] + 0.0722 * vals[2]


def contrast_ratio(a: str, b: str) -> float:
    la, lb = relative_luminance(a), relative_luminance(b)
    hi, lo = max(la, lb), min(la, lb)
    return (hi + 0.05) / (lo + 0.05)


_PRESET_COLORS = {
    "black": "000000", "white": "FFFFFF", "red": "FF0000", "green": "008000",
    "blue": "0000FF", "yellow": "FFFF00", "gray": "808080", "grey": "808080",
    "orange": "FFA500", "purple": "800080", "navy": "000080", "teal": "008080",
}


def _apply_color_transforms(rgb: Tuple[int, int, int], elem: ET.Element) -> Tuple[int, int, int]:
    r, g, b = [x / 255.0 for x in rgb]
    for child in list(elem):
        tag = local_name(child.tag)
        try:
            val = int(child.get("val", "0")) / 100000.0
        except ValueError:
            continue
        if tag in ("lumMod", "lumOff"):
            h, l, s = colorsys.rgb_to_hls(r, g, b)
            l = clamp(l * val if tag == "lumMod" else l + val, 0.0, 1.0)
            r, g, b = colorsys.hls_to_rgb(h, l, s)
        elif tag == "tint":
            r, g, b = [1.0 - (1.0 - x) * val for x in (r, g, b)]
        elif tag == "shade":
            r, g, b = [x * val for x in (r, g, b)]
        elif tag == "satMod":
            h, l, s = colorsys.rgb_to_hls(r, g, b)
            s = clamp(s * val, 0.0, 1.0)
            r, g, b = colorsys.hls_to_rgb(h, l, s)
        elif tag == "alpha":
            # RGB is unaffected; alpha is intentionally not represented in hex.
            pass
    return tuple(int(round(clamp(x, 0.0, 1.0) * 255)) for x in (r, g, b))  # type: ignore[return-value]


def color_from_elem(
    elem: Optional[ET.Element],
    theme_colors: Optional[Dict[str, str]] = None,
    color_map: Optional[Dict[str, str]] = None,
) -> Optional[str]:
    """Resolve a DrawingML color choice element to an approximate RGB hex."""
    if elem is None:
        return None
    tag = local_name(elem.tag)
    rgb: Optional[Tuple[int, int, int]] = None
    if tag == "srgbClr":
        c = normalize_color(elem.get("val"))
        if not c:
            return None
        rgb = hex_to_rgb(c)
    elif tag == "sysClr":
        c = normalize_color(elem.get("lastClr") or elem.get("val"))
        if not c:
            c = _PRESET_COLORS.get((elem.get("val") or "").lower())
        if not c:
            return None
        rgb = hex_to_rgb(c)
    elif tag == "prstClr":
        c = _PRESET_COLORS.get((elem.get("val") or "").lower())
        if not c:
            return None
        rgb = hex_to_rgb(c)
    elif tag == "scrgbClr":
        try:
            vals = []
            for k in ("r", "g", "b"):
                lin = int(elem.get(k, "0")) / 100000.0
                vals.append(1.0 - 1.0 / (1.0 + 12.92 * lin) if lin > 0 else 1.0)
            rgb = tuple(int(round(clamp(x, 0.0, 1.0) * 255)) for x in vals)  # type: ignore[assignment]
        except Exception:
            return None
    elif tag == "schemeClr":
        if not theme_colors:
            return None
        val = elem.get("val", "")
        key = (color_map or {}).get(val, val)
        c = theme_colors.get(key) or theme_colors.get(val)
        if not c:
            return None
        rgb = hex_to_rgb(c)
    elif tag in ("solidFill", "fillRef", "ln", "bg", "tcPr"):
        # Container: take the first child that is a color choice.
        for ch in list(elem):
            c = color_from_elem(ch, theme_colors, color_map)
            if c:
                return c
        return None
    else:
        return None
    if rgb is None:
        return None
    rgb = _apply_color_transforms(rgb, elem)
    return "%02X%02X%02X" % rgb


def solid_fill_color(
    parent: Optional[ET.Element],
    theme_colors: Optional[Dict[str, str]] = None,
    color_map: Optional[Dict[str, str]] = None,
) -> Optional[str]:
    if parent is None:
        return None
    fill = parent.find(qn("a", "solidFill"))
    if fill is None:
        # Sometimes called with a solidFill element itself.
        if local_name(parent.tag) == "solidFill":
            fill = parent
        else:
            return None
    return color_from_elem(fill, theme_colors, color_map)


def rels_part_for(part: str) -> str:
    d, b = posixpath.split(part)
    return posixpath.join(d, "_rels", b + ".rels")


def resolve_target(source_part: str, target: str) -> Optional[str]:
    if not target or target.startswith(("http://", "https://", "mailto:", "data:")):
        return None
    target = target.split("#", 1)[0]
    if target.startswith("/"):
        result = posixpath.normpath(target.lstrip("/"))
    else:
        result = posixpath.normpath(posixpath.join(posixpath.dirname(source_part), target))
    if result.startswith("../") or result == "..":
        return None
    return unquote(result)


def relative_target(source_part: str, target_part: str) -> str:
    return posixpath.relpath(target_part, posixpath.dirname(source_part) or ".")


class Package:
    """In-memory OPC/ZIP package with membership-preserving writes.

    Parts that are not explicitly changed are written back byte-for-byte.
    """

    def __init__(self, path: str | os.PathLike[str]):
        self.path = os.path.abspath(str(path))
        self.parts: "dict[str, bytes]" = {}
        self._names: Dict[str, str] = {}
        self.corrupt_member: Optional[str] = None
        with zipfile.ZipFile(self.path, "r") as z:
            names = z.namelist()
            for name in names:
                try:
                    data = z.read(name)
                except Exception:
                    data = b""
                key = name.lstrip("/")
                self.parts[key] = data
                self._names[key.lower()] = key
            self.corrupt_member = z.testzip()
        self._ordered_names = list(self.parts.keys())

    def names(self) -> List[str]:
        return list(self.parts.keys())

    def has(self, name: str) -> bool:
        return name.lstrip("/") in self.parts or name.lstrip("/").lower() in self._names

    def _key(self, name: str) -> str:
        n = name.lstrip("/")
        if n in self.parts:
            return n
        k = self._names.get(n.lower())
        if k is not None:
            return k
        # Targets are URI-encoded; archives normally store decoded names.
        n2 = unquote(n)
        if n2 in self.parts:
            return n2
        k = self._names.get(n2.lower())
        if k is not None:
            return k
        raise KeyError(name)

    def get(self, name: str) -> bytes:
        return self.parts[self._key(name)]

    def get_text(self, name: str) -> str:
        data = self.get(name)
        if data.startswith(b"\xef\xbb\xbf"):
            data = data[3:]
        return data.decode("utf-8", errors="replace")

    def set(self, name: str, data: bytes | str) -> None:
        n = name.lstrip("/")
        if isinstance(data, str):
            data = data.encode("utf-8")
        if n not in self.parts and n.lower() not in self._names:
            self._ordered_names.append(n)
        self.parts[n] = data
        self._names[n.lower()] = n

    def remove(self, name: str) -> bool:
        try:
            key = self._key(name)
        except KeyError:
            return False
        del self.parts[key]
        self._names.pop(key.lower(), None)
        self._ordered_names = [x for x in self._ordered_names if x != key]
        return True

    def remove_prefix(self, prefix: str) -> int:
        count = 0
        for key in list(self.parts.keys()):
            if key.startswith(prefix):
                self.remove(key)
                count += 1
        return count

    def save(self, out_path: str | os.PathLike[str]) -> None:
        out = os.path.abspath(str(out_path))
        os.makedirs(os.path.dirname(out), exist_ok=True)
        fd, tmp = tempfile.mkstemp(prefix=".pptkit-", suffix=".pptx", dir=os.path.dirname(out))
        os.close(fd)
        try:
            with zipfile.ZipFile(tmp, "w", compression=zipfile.ZIP_DEFLATED, compresslevel=6) as z:
                emitted = set()
                for name in self._ordered_names:
                    if name not in self.parts or name in emitted:
                        continue
                    info = zipfile.ZipInfo(name, date_time=(2026, 1, 1, 0, 0, 0))
                    info.compress_type = zipfile.ZIP_DEFLATED
                    info.external_attr = 0o600 << 16
                    z.writestr(info, self.parts[name])
                    emitted.add(name)
                # Defensive: include any part added directly to the dict.
                for name, data in self.parts.items():
                    if name not in emitted:
                        info = zipfile.ZipInfo(name, date_time=(2026, 1, 1, 0, 0, 0))
                        info.compress_type = zipfile.ZIP_DEFLATED
                        info.external_attr = 0o600 << 16
                        z.writestr(info, data)
            os.replace(tmp, out)
        finally:
            if os.path.exists(tmp):
                os.unlink(tmp)


def parse_rels(pkg: Package, source_part: str = "") -> List[Dict[str, Any]]:
    """Parse relationships for a source part ('' means package root)."""
    rp = "_rels/.rels" if source_part == "" else rels_part_for(source_part)
    if not pkg.has(rp):
        return []
    root = parse_xml(pkg.get(rp))
    out: List[Dict[str, Any]] = []
    for rel in list(root):
        if local_name(rel.tag) != "Relationship":
            continue
        external = (rel.get("TargetMode") or "").lower() == "external"
        target = rel.get("Target") or ""
        out.append({
            "id": rel.get("Id") or "",
            "type": rel.get("Type") or "",
            "target": target,
            "target_mode": "External" if external else "Internal",
            "part": None if external else resolve_target(source_part, target),
        })
    return out


def rels_by_id(pkg: Package, source_part: str = "") -> Dict[str, Dict[str, Any]]:
    return {r["id"]: r for r in parse_rels(pkg, source_part)}


def _rel_prefix(rel_type: str) -> str:
    return rel_type.rsplit("/", 1)[-1]


def add_relationship_xml(pkg: Package, source_part: str, rel_type: str, target_part: str) -> str:
    """Append a relationship to an existing/created .rels part and return its Id."""
    rp = "_rels/.rels" if source_part == "" else rels_part_for(source_part)
    rels = parse_rels(pkg, source_part)
    used = {r["id"] for r in rels}
    n = 1
    while "rId%d" % n in used:
        n += 1
    rid = "rId%d" % n
    rel_target = target_part if source_part == "" else relative_target(source_part, target_part)
    if not pkg.has(rp):
        pkg.set(rp, '<?xml version="1.0" encoding="UTF-8" standalone="yes"?>'
                    '<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships"></Relationships>')
    xml = pkg.get_text(rp)
    esc_target = rel_target.replace("&", "&amp;").replace('"', "&quot;")
    node = '<Relationship Id="%s" Type="%s" Target="%s"/>' % (rid, rel_type, esc_target)
    if "</Relationships>" not in xml:
        raise ValueError("Malformed relationships part: " + rp)
    xml = xml.replace("</Relationships>", node + "</Relationships>", 1)
    pkg.set(rp, xml)
    return rid


def remove_relationships_by_type(pkg: Package, source_part: str, rel_types: Iterable[str]) -> None:
    rp = "_rels/.rels" if source_part == "" else rels_part_for(source_part)
    if not pkg.has(rp):
        return
    wanted = set(rel_types)
    xml = pkg.get_text(rp)
    removed = False
    def repl(match: re.Match[str]) -> str:
        nonlocal removed
        node = match.group(0)
        tm = re.search(r'\bType="([^"]+)"', node)
        if tm and tm.group(1) in wanted:
            removed = True
            return ""
        return node
    # Relationship elements are normally self-closing and may use a prefix.
    xml2 = re.sub(r"<(?:\w+:)?Relationship\b[^>]*?/>", repl, xml)
    if removed:
        pkg.set(rp, xml2)


def _insert_before_close(xml: str, parent_close: str, fragment: str) -> str:
    pos = xml.rfind(parent_close)
    if pos < 0:
        raise ValueError("Missing closing tag " + parent_close)
    return xml[:pos] + fragment + xml[pos:]


def ensure_content_type_override(pkg: Package, part_name: str, content_type: str) -> None:
    part = "/" + part_name.lstrip("/")
    xml = pkg.get_text("[Content_Types].xml")
    pat = re.compile(r'<Override\b[^>]*\bPartName="%s"[^>]*/>' % re.escape(part), re.I)
    if pat.search(xml):
        return
    node = '<Override PartName="%s" ContentType="%s"/>' % (part, content_type)
    pkg.set("[Content_Types].xml", _insert_before_close(xml, "</Types>", node))


def remove_content_type_overrides_for_removed_parts(pkg: Package, removed_parts: Sequence[str]) -> None:
    if not removed_parts:
        return
    xml = pkg.get_text("[Content_Types].xml")
    names = {"/" + p.lstrip("/") for p in removed_parts}
    def repl(m: re.Match[str]) -> str:
        return "" if m.group(1) in names else m.group(0)
    xml = re.sub(r'<Override\b[^>]*\bPartName="([^"]+)"[^>]*/>', repl, xml)
    pkg.set("[Content_Types].xml", xml)


def ensure_default_content_type(pkg: Package, extension: str, content_type: str) -> None:
    ext = extension.lower().lstrip(".")
    xml = pkg.get_text("[Content_Types].xml")
    if re.search(r'<Default\b[^>]*\bExtension="%s"[^>]*/>' % re.escape(ext), xml, re.I):
        return
    node = '<Default Extension="%s" ContentType="%s"/>' % (ext, content_type)
    pkg.set("[Content_Types].xml", _insert_before_close(xml, "</Types>", node))


# ---------------------------------------------------------------------------
# Image probing (stdlib)
# ---------------------------------------------------------------------------

def image_info(data: bytes) -> Optional[Dict[str, Any]]:
    """Identify PNG/JPEG/GIF/BMP and return pixel dimensions and MIME type."""
    if data.startswith(b"\x89PNG\r\n\x1a\n") and len(data) >= 24:
        w, h = struct.unpack(">II", data[16:24])
        bit_depth, color_type = data[24], data[25]
        return {"format": "png", "ext": "png", "mime": "image/png", "width": w, "height": h,
                "bit_depth": bit_depth, "color_type": color_type}
    if data.startswith(b"\xff\xd8"):
        i = 2
        n = len(data)
        while i + 3 < n:
            if data[i] != 0xFF:
                i += 1
                continue
            while i < n and data[i] == 0xFF:
                i += 1
            if i >= n:
                break
            marker = data[i]
            i += 1
            if marker in (0xD8, 0xD9) or 0xD0 <= marker <= 0xD7:
                continue
            if i + 2 > n:
                break
            seglen = struct.unpack(">H", data[i:i + 2])[0]
            if marker in (0xC0, 0xC1, 0xC2, 0xC3, 0xC5, 0xC6, 0xC7, 0xC9, 0xCA, 0xCB, 0xCD, 0xCE, 0xCF):
                if i + 7 <= n:
                    bits, h, w = struct.unpack(">BHH", data[i + 2:i + 7])
                    return {"format": "jpeg", "ext": "jpeg", "mime": "image/jpeg", "width": w, "height": h,
                            "bits": bits}
            if seglen < 2:
                break
            i += seglen
        return None
    if data[:6] in (b"GIF87a", b"GIF89a") and len(data) >= 10:
        w, h = struct.unpack("<HH", data[6:10])
        return {"format": "gif", "ext": "gif", "mime": "image/gif", "width": w, "height": h}
    if data[:2] == b"BM" and len(data) >= 26:
        w, h = struct.unpack("<ii", data[18:26])
        return {"format": "bmp", "ext": "bmp", "mime": "image/bmp", "width": abs(w), "height": abs(h)}
    return None


def probe_file_image(path: str) -> Optional[Dict[str, Any]]:
    try:
        with open(path, "rb") as fh:
            data = fh.read()
        info = image_info(data)
        if info:
            info["bytes"] = len(data)
            info["sha256"] = sha256_bytes(data)
        return info
    except OSError:
        return None


def png_stats(path: str) -> Optional[Dict[str, Any]]:
    """Return basic PNG dimensions and a stdlib-only blank-image heuristic."""
    try:
        with open(path, "rb") as fh:
            data = fh.read()
    except OSError:
        return None
    if not data.startswith(b"\x89PNG\r\n\x1a\n"):
        return None
    w = h = None
    bit_depth = color_type = None
    idat = bytearray()
    pos = 8
    while pos + 8 <= len(data):
        length = struct.unpack(">I", data[pos:pos + 4])[0]
        typ = data[pos + 4:pos + 8]
        body = data[pos + 8:pos + 8 + length]
        if typ == b"IHDR" and len(body) >= 13:
            w, h = struct.unpack(">II", body[:8])
            bit_depth, color_type = body[8], body[9]
        elif typ == b"IDAT":
            idat.extend(body)
        elif typ == b"IEND":
            break
        pos += 12 + length
    out: Dict[str, Any] = {"width": w, "height": h, "bit_depth": bit_depth, "color_type": color_type,
                           "bytes": len(data), "sha256": sha256_bytes(data)}
    try:
        import zlib
        raw = zlib.decompress(bytes(idat))
        # Raw scanlines include filter bytes.  A constant image has almost all
        # samples equal; this is a cheap warning signal, not an image judge.
        sample = raw[: min(len(raw), 400000)]
        distinct = len(set(sample))
        out["decompressed_bytes"] = len(raw)
        out["sample_distinct_byte_values"] = distinct
        out["blank_heuristic"] = bool(distinct <= 3)
    except Exception:
        out["blank_heuristic"] = None
    return out


def list_installed_fonts() -> Tuple[Optional[set[str]], str]:
    """Return normalized font family names when discoverable, plus method."""
    names: set[str] = set()
    methods: List[str] = []
    if sys.platform.startswith("win"):
        try:
            import winreg
            for hive in (winreg.HKEY_LOCAL_MACHINE, winreg.HKEY_CURRENT_USER):
                try:
                    key = winreg.OpenKey(hive, r"SOFTWARE\Microsoft\Windows NT\CurrentVersion\Fonts")
                    i = 0
                    while True:
                        try:
                            value_name, value, _ = winreg.EnumValue(key, i)
                        except OSError:
                            break
                        i += 1
                        base = re.sub(r"\s*\(.*?\)\s*$", "", value_name)
                        if base:
                            names.add(base.strip().lower())
                    winreg.CloseKey(key)
                except OSError:
                    pass
            if names:
                methods.append("winreg")
        except Exception:
            pass
    try:
        proc = subprocess.run(["fc-list", "--format", "%{family}\n"], capture_output=True, text=True, timeout=12)
        if proc.returncode == 0:
            for line in proc.stdout.splitlines():
                for family in line.split(","):
                    if family.strip():
                        names.add(family.strip().lower())
            if proc.stdout.strip():
                methods.append("fc-list")
    except Exception:
        pass
    if names:
        expanded: set[str] = set()
        for n in names:
            expanded.add(n)
            for part in n.split(" & "):
                if part.strip():
                    expanded.add(part.strip())
        return expanded, "+".join(methods)
    return None, "unavailable"


_FONT_ALIASES = {
    "等线": "dengxian",
    "等线 light": "dengxian light",
    "等线light": "dengxian light",
    "宋体": "simsun",
    "新宋体": "nsimsun",
    "黑体": "simhei",
    "微软雅黑": "microsoft yahei",
    "微软雅黑 light": "microsoft yahei light",
    "楷体": "kaiti",
    "仿宋": "fangsong",
}


def font_match_keys(font_name: Optional[str]) -> List[str]:
    if not font_name:
        return []
    raw = font_name.strip().lower()
    keys = [raw]
    alias = _FONT_ALIASES.get(raw)
    if alias:
        keys.append(alias)
    return list(dict.fromkeys(keys))


def font_in_set(font_name: Optional[str], installed: Optional[set[str]]) -> Optional[bool]:
    if not font_name or installed is None:
        return None
    name = font_name.strip().lower()
    if not name or name.startswith("+"):
        return None
    for key in font_match_keys(font_name):
        if key in installed:
            return True
        # Some registry families include a conjunction or style suffix.
        if any(key == part.strip() for item in installed for part in item.split(" & ")):
            return True
    # Some theme fonts include a comma-separated fallback list.
    if any(part.strip() in installed for part in name.split(",")):
        return True
    return False


def short_text(value: Any, limit: int = 240) -> str:
    if value is None:
        return ""
    s = re.sub(r"\s+", " ", str(value)).strip()
    return s if len(s) <= limit else s[: limit - 1] + "…"


def iter_local(elem: Optional[ET.Element], local: str) -> Iterator[ET.Element]:
    if elem is None:
        return
    for node in elem.iter():
        if local_name(node.tag) == local:
            yield node
