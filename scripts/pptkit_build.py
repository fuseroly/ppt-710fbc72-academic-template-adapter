"""Pure-standard-library editable PPTX builder driven by a template and JSON spec.

The original template package is copied in memory.  Masters, layouts, themes,
and notes masters are never rewritten.  Existing slides are removed and new
slides are serialized on the template's real layouts and placeholders.
"""
from __future__ import annotations

import copy
import datetime as _dt
import os
import re
import uuid
from typing import Any, Dict, Iterable, List, Optional, Sequence, Tuple
from xml.etree import ElementTree as ET

from pptkit_core import (
    CT_LAYOUT,
    CT_MASTER,
    CT_NOTES,
    CT_NOTES_MASTER,
    CT_PML,
    CT_PRESENTATION,
    CT_RELS,
    CT_SLIDE,
    CT_XML,
    EMU_PER_INCH,
    NS,
    PPTKIT_SKILL_NAME,
    PPTKIT_VERSION,
    RT,
    RT_IMAGE,
    RT_LAYOUT,
    RT_MASTER,
    RT_NOTES,
    RT_NOTES_MASTER,
    RT_SLIDE,
    RT_THEME,
    Package,
    add_relationship_xml,
    color_from_elem,
    contrast_ratio,
    emu_to_in,
    ensure_content_type_override,
    ensure_default_content_type,
    image_info,
    in_to_emu,
    local_name,
    normalize_color,
    parse_rels,
    parse_xml,
    pt_to_emu,
    qn,
    relative_target,
    remove_content_type_overrides_for_removed_parts,
    remove_relationships_by_type,
    sha256_bytes,
    sha256_file,
    sub,
    utc_now,
    write_json,
    xml_bytes,
)
from pptkit_audit import audit_pptx


_ALIGN = {"left": "l", "l": "l", "center": "ctr", "centre": "ctr", "ctr": "ctr",
          "right": "r", "r": "r", "justify": "just", "just": "just", "distribute": "dist",
          "dist": "dist"}
_ANCHOR = {"top": "t", "t": "t", "middle": "ctr", "center": "ctr", "centre": "ctr",
           "ctr": "ctr", "bottom": "b", "b": "b"}
_XML_SPACE = "{http://www.w3.org/XML/1998/namespace}space"


def _as_bool(value: Any, default: Optional[bool] = None) -> Optional[bool]:
    if value is None:
        return default
    if isinstance(value, bool):
        return value
    if isinstance(value, (int, float)):
        return bool(value)
    s = str(value).strip().lower()
    if s in ("1", "true", "yes", "y", "on"):
        return True
    if s in ("0", "false", "no", "n", "off"):
        return False
    return default


def _num(value: Any) -> Optional[float]:
    if value is None or isinstance(value, bool):
        return None
    try:
        return float(value)
    except (TypeError, ValueError):
        return None


def _color(value: Any, theme_colors: Optional[Dict[str, str]] = None) -> Optional[str]:
    c = normalize_color(value)
    if c:
        return c
    if isinstance(value, str) and theme_colors:
        key = value.strip().lower()
        if key in theme_colors:
            return normalize_color(theme_colors[key])
        alias = {"background": "bg1", "text": "tx1", "dark": "dk1", "light": "lt1",
                 "bg1": "lt1", "bg2": "lt2", "tx1": "dk1", "tx2": "dk2"}
        k2 = alias.get(key)
        if k2 and k2 in theme_colors:
            return normalize_color(theme_colors[k2])
    return None


def _append_solid_fill(parent: ET.Element, color: str, alpha: Optional[float] = None) -> None:
    sf = sub(parent, "a:solidFill")
    attrs = {"val": color}
    clr = sub(sf, "a:srgbClr", attrs)
    if alpha is not None and 0 <= alpha < 1:
        sub(clr, "a:alpha", {"val": int(round(alpha * 100000))})


def _append_line(sp_pr: ET.Element, color: Optional[str], width_pt: Optional[float] = None,
                 dashed: bool = False, no_line: bool = False) -> None:
    if no_line or not color:
        ln = sub(sp_pr, "a:ln")
        sub(ln, "a:noFill")
        return
    attrs: Dict[str, Any] = {}
    if width_pt is not None:
        attrs["w"] = str(pt_to_emu(width_pt))
    ln = sub(sp_pr, "a:ln", attrs)
    _append_solid_fill(ln, color)
    if dashed:
        sub(ln, "a:prstDash", {"val": "dash"})


def _run_properties(r_pr: ET.Element, style: Dict[str, Any], theme_colors: Optional[Dict[str, str]],
                    lang: str) -> None:
    r_pr.set("lang", str(style.get("lang") or lang or "en-US"))
    r_pr.set("dirty", "0")
    size = _num(style.get("size", style.get("size_pt", style.get("font_size"))))
    if size is not None and size > 0:
        r_pr.set("sz", str(int(round(size * 100))))
    bold = _as_bool(style.get("bold", style.get("b")))
    if bold is not None:
        r_pr.set("b", "1" if bold else "0")
    italic = _as_bool(style.get("italic", style.get("i")))
    if italic is not None:
        r_pr.set("i", "1" if italic else "0")
    underline = style.get("underline", style.get("u"))
    if underline is not None:
        if isinstance(underline, bool) or str(underline).lower() in ("false", "0", "none", "no"):
            if _as_bool(underline) is False or str(underline).lower() in ("none", "no"):
                r_pr.set("u", "none")
        else:
            r_pr.set("u", str(underline) if str(underline).lower() in ("sng", "dbl") else "sng")
    color = _color(style.get("color"), theme_colors)
    if color:
        _append_solid_fill(r_pr, color, _num(style.get("alpha")))
    font = style.get("font", style.get("font_family", style.get("latin")))
    if font:
        sub(r_pr, "a:latin", {"typeface": str(font)})
    ea = style.get("ea_font", style.get("font_ea"))
    if ea:
        sub(r_pr, "a:ea", {"typeface": str(ea)})
    elif font and ("ea" in style or style.get("set_east_asian")):
        sub(r_pr, "a:ea", {"typeface": str(font)})
    cs = style.get("cs_font")
    if cs:
        sub(r_pr, "a:cs", {"typeface": str(cs)})


def _append_text_run(p: ET.Element, text: str, style: Dict[str, Any],
                     theme_colors: Optional[Dict[str, str]], lang: str) -> None:
    if text == "":
        return
    r = sub(p, "a:r")
    r_pr = sub(r, "a:rPr")
    _run_properties(r_pr, style, theme_colors, lang)
    t = sub(r, "a:t", text=text)
    if text != text.strip():
        t.set(_XML_SPACE, "preserve")


def _append_text_with_breaks(p: ET.Element, text: str, style: Dict[str, Any],
                             theme_colors: Optional[Dict[str, str]], lang: str) -> None:
    text = str(text).replace("\r\n", "\n").replace("\r", "\n")
    pieces = text.split("\n")
    for i, piece in enumerate(pieces):
        if i > 0:
            br = sub(p, "a:br")
            _run_properties(sub(br, "a:rPr"), style, theme_colors, lang)
        if piece:
            _append_text_run(p, piece, style, theme_colors, lang)


def _normalize_paragraphs(value: Any, defaults: Optional[Dict[str, Any]] = None) -> List[Dict[str, Any]]:
    defaults = dict(defaults or {})
    if value is None:
        return []
    if isinstance(value, str):
        items: List[Any] = [{"text": line} for line in value.replace("\r\n", "\n").replace("\r", "\n").split("\n")]
    elif isinstance(value, dict):
        items = [value]
    elif isinstance(value, list):
        items = []
        for item in value:
            if isinstance(item, str):
                lines = item.replace("\r\n", "\n").replace("\r", "\n").split("\n")
                items.extend({"text": line} for line in lines)
            else:
                items.append(item)
    else:
        items = [{"text": str(value)}]
    result: List[Dict[str, Any]] = []
    for item in items:
        if not isinstance(item, dict):
            item = {"text": str(item)}
        merged = dict(defaults)
        for k, v in item.items():
            if k == "runs" and isinstance(v, list):
                merged[k] = v
            elif v is not None:
                merged[k] = v
        result.append(merged)
    return result


def _append_paragraph(parent: ET.Element, para: Dict[str, Any], theme_colors: Optional[Dict[str, str]],
                      lang: str = "en-US", custom_shape: bool = False) -> None:
    """Append one a:p from a normalized paragraph dict."""
    p = sub(parent, "a:p")
    style = dict(para)
    # Accept shorthand keys used in examples.
    if "font_size" in style and "size" not in style:
        style["size"] = style["font_size"]
    if "font_color" in style and "color" not in style:
        style["color"] = style["font_color"]
    level = _num(style.get("level"))
    attrs: Dict[str, Any] = {}
    if level is not None and level >= 0:
        attrs["lvl"] = str(int(level))
    align_raw = style.get("align", style.get("alignment"))
    if align_raw:
        align = _ALIGN.get(str(align_raw).lower())
        if align:
            attrs["algn"] = align
    mar_l = _num(style.get("margin_left_in", style.get("marL_in")))
    indent = _num(style.get("indent_in"))
    bullet = style.get("bullet")
    bullet_none = False
    if bullet is not None:
        if isinstance(bullet, bool):
            bullet_none = not bullet
        elif str(bullet).strip().lower() in ("none", "false", "0", "off", "no"):
            bullet_none = True
    if bullet is None and custom_shape:
        bullet_none = True
    if bullet_none:
        attrs.setdefault("marL", str(in_to_emu(mar_l if mar_l is not None else 0)))
        attrs.setdefault("indent", str(in_to_emu(indent if indent is not None else 0)))
    elif mar_l is not None:
        attrs["marL"] = str(in_to_emu(mar_l))
        if indent is not None:
            attrs["indent"] = str(in_to_emu(indent))

    has_p_children = any(k in style for k in ("line_spacing_percent", "line_spacing", "space_before_pt",
                                               "space_after_pt", "bullet", "bullet_char")) or bullet_none
    p_pr: Optional[ET.Element] = None
    if attrs or has_p_children:
        p_pr = sub(p, "a:pPr", attrs)
        ls = _num(style.get("line_spacing_percent"))
        if ls is None and _num(style.get("line_spacing")) is not None:
            raw = _num(style.get("line_spacing")) or 0
            ls = raw * 100 if raw <= 3 else raw
        if ls is not None and ls > 0:
            ln = sub(p_pr, "a:lnSpc")
            sub(ln, "a:spcPct", {"val": str(int(round(ls * 1000)))})
        sb = _num(style.get("space_before_pt"))
        if sb is not None:
            n = sub(p_pr, "a:spcBef")
            sub(n, "a:spcPts", {"val": str(int(round(max(0, sb) * 100)))})
        sa = _num(style.get("space_after_pt"))
        if sa is not None:
            n = sub(p_pr, "a:spcAft")
            sub(n, "a:spcPts", {"val": str(int(round(max(0, sa) * 100)))})
        if bullet is not None or bullet_none:
            if bullet_none:
                sub(p_pr, "a:buNone")
            else:
                if isinstance(bullet, bool):
                    bchar = style.get("bullet_char") or "•"
                else:
                    bchar = str(bullet)
                if bchar and bchar.lower() not in ("true", "auto", "bullet", "dot"):
                    sub(p_pr, "a:buFont", {"typeface": "Arial"})
                    sub(p_pr, "a:buChar", {"char": bchar})
                elif bchar.lower() in ("true", "auto", "bullet", "dot"):
                    sub(p_pr, "a:buFont", {"typeface": "Arial"})
                    sub(p_pr, "a:buChar", {"char": "•"})

    runs = para.get("runs")
    if isinstance(runs, list) and runs:
        for run in runs:
            if not isinstance(run, dict):
                run = {"text": str(run)}
            rstyle = dict(style)
            rstyle.update({k: v for k, v in run.items() if k != "text" and v is not None})
            _append_text_with_breaks(p, str(run.get("text", "")), rstyle, theme_colors, lang)
    else:
        text = str(para.get("text", ""))
        _append_text_with_breaks(p, text, style, theme_colors, lang)
    if len(list(p)) == (1 if p_pr is not None else 0):  # no runs/breaks
        epr = sub(p, "a:endParaRPr", {"lang": str(style.get("lang") or lang)})
        size = _num(style.get("size", style.get("size_pt", style.get("font_size"))))
        if size is not None and size > 0:
            epr.set("sz", str(int(round(size * 100))))


def _append_paragraphs(tx_body: ET.Element, value: Any, defaults: Optional[Dict[str, Any]] = None,
                       theme_colors: Optional[Dict[str, str]] = None, lang: str = "en-US",
                       custom_shape: bool = False) -> None:
    paras = _normalize_paragraphs(value, defaults)
    if not paras:
        sub(tx_body, "a:p")
        return
    for para in paras:
        _append_paragraph(tx_body, para, theme_colors, lang, custom_shape=custom_shape)


def _new_slide_root() -> Tuple[ET.Element, ET.Element]:
    root = ET.Element(qn("p", "sld"))
    csld = sub(root, "p:cSld")
    sp_tree = sub(csld, "p:spTree")
    nv_grp = sub(sp_tree, "p:nvGrpSpPr")
    sub(nv_grp, "p:cNvPr", {"id": "1", "name": ""})
    sub(nv_grp, "p:cNvGrpSpPr")
    sub(nv_grp, "p:nvPr")
    grp_pr = sub(sp_tree, "p:grpSpPr")
    xfrm = sub(grp_pr, "a:xfrm")
    sub(xfrm, "a:off", {"x": "0", "y": "0"})
    sub(xfrm, "a:ext", {"cx": "0", "cy": "0"})
    sub(xfrm, "a:chOff", {"x": "0", "y": "0"})
    sub(xfrm, "a:chExt", {"cx": "0", "cy": "0"})
    clr = sub(root, "p:clrMapOvr")
    sub(clr, "a:masterClrMapping")
    return root, sp_tree


def _slide_xml(root: ET.Element) -> bytes:
    return ET.tostring(root, encoding="utf-8", xml_declaration=True)


def _rels_xml(rels: List[Tuple[str, str, str]]) -> bytes:
    from xml.sax.saxutils import quoteattr
    lines = ['<?xml version="1.0" encoding="UTF-8" standalone="yes"?>',
             '<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships">']
    for rid, rtype, target in rels:
        lines.append("<Relationship Id=%s Type=%s Target=%s/>" % (quoteattr(rid), quoteattr(rtype), quoteattr(target)))
    lines.append("</Relationships>")
    return "".join(lines).encode("utf-8")


def _ph_attrs(ph: Dict[str, Any]) -> Dict[str, str]:
    attrs: Dict[str, str] = {}
    raw = ph.get("raw") or {}
    # Preserve semantic matching attributes from the layout.  Geometry is
    # deliberately omitted for text placeholders so it inherits from layout.
    if raw.get("type"):
        attrs["type"] = raw["type"]
    elif ph.get("type") and ph.get("type") != "obj":
        attrs["type"] = ph["type"]
    if raw.get("idx") is not None:
        attrs["idx"] = raw["idx"]
    elif ph.get("idx") is not None:
        attrs["idx"] = str(ph["idx"])
    if raw.get("sz"):
        attrs["sz"] = raw["sz"]
    if raw.get("orient"):
        attrs["orient"] = raw["orient"]
    return attrs


def _append_nv_pr(parent: ET.Element, ph: Optional[Dict[str, Any]]) -> None:
    nv_pr = sub(parent, "p:nvPr")
    if ph is not None:
        sub(nv_pr, "p:ph", _ph_attrs(ph))


def _make_text_placeholder(ctx: Dict[str, Any], ph: Dict[str, Any], value: Any, primary_id: int,
                           theme_colors: Dict[str, str], lang: str) -> ET.Element:
    ptype = ph.get("type", "obj")
    name = ph.get("name") or (str(ptype).capitalize() + " Placeholder")
    sp = ET.Element(qn("p", "sp"))
    nv = sub(sp, "p:nvSpPr")
    sub(nv, "p:cNvPr", {"id": str(primary_id), "name": name})
    cnv_sp = sub(nv, "p:cNvSpPr")
    sub(cnv_sp, "a:spLocks", {"noGrp": "1"})
    _append_nv_pr(nv, ph)
    sub(sp, "p:spPr")
    tx = sub(sp, "p:txBody")
    sub(tx, "a:bodyPr")
    sub(tx, "a:lstStyle")
    defaults: Dict[str, Any] = {}
    if isinstance(value, dict):
        for k in ("size", "size_pt", "font_size", "color", "font_color", "bold", "italic", "font",
                  "ea_font", "align", "alignment", "lang", "bullet", "bullet_char", "line_spacing_percent",
                  "line_spacing", "space_before_pt", "space_after_pt"):
            if k in value:
                defaults[k] = value[k]
        paragraphs = value.get("paragraphs", value.get("text", []))
    else:
        paragraphs = value
    eff_lang = str(defaults.get("lang") or lang)
    _append_paragraphs(tx, paragraphs, defaults, theme_colors, eff_lang)
    return sp


def _make_special_placeholder(ctx: Dict[str, Any], ph: Dict[str, Any], idx: int, kind: str,
                              footer: str = "", style: Optional[Dict[str, Any]] = None,
                              theme_colors: Optional[Dict[str, str]] = None) -> ET.Element:
    ptype = ph.get("type")
    sp = ET.Element(qn("p", "sp"))
    nv = sub(sp, "p:nvSpPr")
    sub(nv, "p:cNvPr", {"id": str(ctx["next_id"]()), "name": ph.get("name") or kind.title()})
    sub(nv, "p:cNvSpPr").append(ET.Element(qn("a", "spLocks"), {"noGrp": "1"}))
    _append_nv_pr(nv, ph)
    sub(sp, "p:spPr")
    tx = sub(sp, "p:txBody")
    sub(tx, "a:bodyPr")
    sub(tx, "a:lstStyle")
    p = sub(tx, "a:p")
    special_style = {"size": 10.0 if kind == "footer" else 11.0, "color": "tx2"}
    if style:
        special_style.update(style)
    if kind == "slidenum":
        fld = sub(p, "a:fld", {"id": "{%s}" % str(uuid.uuid5(uuid.NAMESPACE_DNS, "pptkit-slide-%d" % idx)).upper(),
                                "type": "slidenum"})
        _run_properties(sub(fld, "a:rPr"), special_style, theme_colors or {}, "en-US")
        sub(fld, "a:t", text=str(idx))
        sub(p, "a:endParaRPr", {"lang": "en-US"})
    elif kind == "footer":
        if footer:
            r = sub(p, "a:r")
            _run_properties(sub(r, "a:rPr"), special_style, theme_colors or {}, "en-US")
            sub(r, "a:t", text=footer)
        else:
            sub(p, "a:endParaRPr", {"lang": "en-US"})
    return sp


def _find_ph(layout: Dict[str, Any], key: Any) -> Optional[Dict[str, Any]]:
    if key is None:
        return None
    if isinstance(key, int):
        key = str(key)
    k = str(key).strip()
    if k.startswith("idx:"):
        k2 = k[4:]
        return next((p for p in layout.get("placeholders", []) if str(p.get("idx")) == k2), None)
    if k.startswith("type:"):
        k2 = k[5:]
        return next((p for p in layout.get("placeholders", []) if p.get("type") == k2), None)
    for p in layout.get("placeholders", []):
        if str(p.get("key")) == k:
            return p
    for p in layout.get("placeholders", []):
        if p.get("type") == k:
            return p
    for p in layout.get("placeholders", []):
        if (p.get("name") or "").lower() == k.lower():
            return p
    return None


def _find_title_ph(layout: Dict[str, Any]) -> Optional[Dict[str, Any]]:
    for t in ("title", "ctrTitle"):
        p = next((p for p in layout.get("placeholders", []) if p.get("type") == t), None)
        if p:
            return p
    return None


def _find_subtitle_ph(layout: Dict[str, Any]) -> Optional[Dict[str, Any]]:
    p = next((p for p in layout.get("placeholders", []) if p.get("type") == "subTitle"), None)
    if p:
        return p
    return _find_body_ph(layout)


def _find_body_ph(layout: Dict[str, Any]) -> Optional[Dict[str, Any]]:
    candidates = [p for p in layout.get("placeholders", [])
                  if p.get("type") in ("body", "obj") and p.get("ph", {}).get("orient") != "vert"]
    return candidates[0] if candidates else None


def _resolve_layout(audit: Dict[str, Any], slide: Dict[str, Any], slide_index: int,
                    warnings: List[Dict[str, Any]], strict: bool = False) -> Dict[str, Any]:
    layouts = audit.get("layouts", [])
    if not layouts:
        raise ValueError("Template has no slide layouts")
    ref = slide.get("layout", slide.get("layout_name", slide.get("layout_index")))
    chosen = None
    if isinstance(ref, int) and 0 <= ref < len(layouts):
        chosen = layouts[ref]
    elif isinstance(ref, str):
        if ref in {l["name"] for l in layouts}:
            chosen = next(l for l in layouts if l["name"] == ref)
        elif ref.lower() in {l["name"].lower() for l in layouts}:
            chosen = next(l for l in layouts if l["name"].lower() == ref.lower())
        elif ref.strip().isdigit() and int(ref) < len(layouts):
            chosen = layouts[int(ref)]
        else:
            norm = lambda s: re.sub(r"[^a-z0-9\u4e00-\u9fff]+", "", s.lower())
            target = norm(ref)
            subs = [l for l in layouts if target and (target in norm(l["name"]) or norm(l["name"]) in target)]
            if len(subs) == 1:
                chosen = subs[0]
            else:
                role_req = norm(ref)
                role_alias = {
                    "cover": "cover", "title": "cover", "titleslide": "cover", "封面": "cover", "标题页": "cover",
                    "section": "section", "sectionheader": "section", "过渡页": "section",
                    "titleandcontent": "title_and_content", "content": "title_and_content",
                    "bullets": "title_and_content", "titlecontent": "title_and_content",
                    "twocolumn": "two_column", "twocontent": "two_column", "comparison": "two_column",
                    "两栏": "two_column", "双栏": "two_column",
                    "picture": "picture", "figure": "picture", "image": "picture",
                    "titleonly": "title_only", "blank": "blank", "table": "title_and_content",
                }.get(role_req)
                if role_alias:
                    chosen = next((l for l in layouts if l.get("suggested_role") == role_alias), None)
                    if chosen is None and role_alias == "title_and_content":
                        chosen = next((l for l in layouts if _find_body_ph(l) and _find_title_ph(l)
                                       and len([p for p in l["placeholders"] if p.get("type") in ("body", "obj")]) == 1), None)
    if chosen is None:
        wanted = (slide.get("role") or "").lower()
        alias = {"cover": "cover", "title": "cover", "intro": "cover", "agenda": "title_and_content",
                 "overview": "title_and_content", "section": "section", "divider": "section",
                 "methods": "title_and_content", "method": "title_and_content",
                 "results": "title_and_content", "result": "title_and_content",
                 "two_column": "two_column", "figure": "picture", "picture": "picture",
                 "closing": "title_only", "acknowledgments": "title_and_content"}.get(wanted)
        if alias:
            chosen = next((l for l in layouts if l.get("suggested_role") == alias), None)
        if chosen is None:
            chosen = next((l for l in layouts if _find_title_ph(l) and _find_body_ph(l)), None) or layouts[0]
        warning = {"severity": "warning", "code": "layout_fallback", "slide": slide_index,
                   "message": "Requested layout %r not found/strictly matched; fell back to %r." % (ref, chosen.get("name"))}
        warnings.append(warning)
        if strict:
            raise ValueError(warning["message"])
    return chosen


def _resolve_source(source: str, base_dir: str, extra_dirs: Sequence[str]) -> Optional[str]:
    if not source:
        return None
    if os.path.isabs(source):
        return source if os.path.isfile(source) else None
    for d in [base_dir] + list(extra_dirs) + [os.getcwd()]:
        p = os.path.abspath(os.path.join(d, source))
        if os.path.isfile(p):
            return p
    return None


class DeckBuilder:
    def __init__(self, template: str, spec: Dict[str, Any], out_path: str, spec_dir: str,
                 strict: bool = False, extra_asset_dirs: Optional[Sequence[str]] = None):
        self.template_path = os.path.abspath(template)
        self.template_audit = audit_pptx(self.template_path, include_fonts=True)
        if self.template_audit.get("issues"):
            hard = [i for i in self.template_audit["issues"] if i.get("severity") == "error"]
            if hard:
                raise ValueError("Template package has blocking issues: " + "; ".join(i["message"] for i in hard))
        self.pkg = Package(self.template_path)
        self.spec = spec
        self.out_path = os.path.abspath(out_path)
        if os.path.normcase(self.out_path) == os.path.normcase(self.template_path):
            raise ValueError("Refusing to overwrite the input template; choose a separate output path.")
        self.spec_dir = os.path.abspath(spec_dir)
        self.extra_asset_dirs = list(extra_asset_dirs or [])
        self.strict = strict
        self.warnings: List[Dict[str, Any]] = []
        self.slide_manifest: List[Dict[str, Any]] = []
        self.media_registry: Dict[str, str] = {}
        self.media_counter = 0
        self.template_hash = sha256_file(self.template_path)
        ss = self.template_audit["slide_size"]
        self.slide_w = ss["width_in"]
        self.slide_h = ss["height_in"]
        self.lang = spec.get("language") or spec.get("lang") or "en-US"
        self.theme = self.template_audit["masters"][0]["theme"] if self.template_audit.get("masters") else {"colors": {}}
        self.theme_colors = self.theme.get("colors", {})
        self.contrast_checks: List[Dict[str, Any]] = []
        self.pres_xml = ""
        self.pres_rids: List[str] = []
        self.sld_ids: List[str] = []
        self.notes_master_part = ""
        self._prepare_base()

    def warn(self, code: str, message: str, slide: Optional[int] = None, severity: str = "warning") -> None:
        item = {"severity": severity, "code": code, "message": message}
        if slide is not None:
            item["slide"] = slide
        self.warnings.append(item)

    def _prepare_base(self) -> None:
        pkg = self.pkg
        pres_part = "ppt/presentation.xml"
        # Remove existing slide and notes-slide parts. Layouts, masters, themes
        # and notes masters are intentionally kept untouched.
        removed: List[str] = []
        for name in list(pkg.names()):
            if name.startswith("ppt/slides/") or name.startswith("ppt/notesSlides/") or name.startswith("ppt/comments/"):
                removed.append(name)
        for name in removed:
            pkg.remove(name)
        remove_content_type_overrides_for_removed_parts(pkg, removed)
        remove_relationships_by_type(pkg, pres_part, [RT_SLIDE, RT_NOTES, RT + "comments"])
        xml = pkg.get_text(pres_part)
        xml = re.sub(r"<p:sldIdLst\b[^>]*>.*?</p:sldIdLst>", "<p:sldIdLst></p:sldIdLst>", xml, flags=re.S)
        xml = re.sub(r"<p:sldIdLst\b[^>]*/>", "<p:sldIdLst></p:sldIdLst>", xml)
        if "<p:sldIdLst" not in xml:
            # Insert at the schema-valid location after masters/notes masters.
            m = re.search(r"</p:(?:notesMasterIdLst|sldMasterIdLst)>", xml)
            pos = m.end() if m else xml.find(">") + 1
            xml = xml[:pos] + "<p:sldIdLst></p:sldIdLst>" + xml[pos:]
        xml = re.sub(r"<p:custShowLst\b[^>]*>.*?</p:custShowLst>", "", xml, flags=re.S)
        pkg.set(pres_part, xml)
        # Resolve or create notes master.
        self.pres_xml = xml
        self._ensure_notes_master()

    def _ensure_notes_master(self) -> None:
        pkg = self.pkg
        pres_part = "ppt/presentation.xml"
        rels = parse_rels(pkg, pres_part)
        existing = next((r["part"] for r in rels if r["type"] == RT_NOTES_MASTER and r["part"] and pkg.has(r["part"])), None)
        if existing:
            self.notes_master_part = existing
            return
        part = "ppt/notesMasters/notesMaster1.xml"
        n = 1
        while pkg.has(part):
            n += 1
            part = "ppt/notesMasters/notesMaster%d.xml" % n
        theme_part = next((r["part"] for r in rels if r["type"] == RT_THEME and r["part"]), None)
        if not theme_part:
            theme_part = "ppt/theme/theme1.xml"
        pkg.set(part, _minimal_notes_master_xml())
        # A notes master owns a dedicated theme part.  Sharing the slide theme
        # can make desktop PowerPoint reject an otherwise valid package.
        notes_theme_part = "ppt/theme/theme2.xml"
        n_theme = 2
        while pkg.has(notes_theme_part):
            n_theme += 1
            notes_theme_part = "ppt/theme/theme%d.xml" % n_theme
        pkg.set(notes_theme_part, pkg.get(theme_part))
        ensure_content_type_override(pkg, notes_theme_part, "application/vnd.openxmlformats-officedocument.theme+xml")
        add_relationship_xml(pkg, part, RT_THEME, notes_theme_part)
        rid = add_relationship_xml(pkg, pres_part, RT_NOTES_MASTER, part)
        ensure_content_type_override(pkg, part, CT_NOTES_MASTER)
        xml = pkg.get_text(pres_part)
        if "<p:notesMasterIdLst" not in xml:
            node = '<p:notesMasterIdLst><p:notesMasterId id="2147483650" r:id="%s"/></p:notesMasterIdLst>' % rid
            m = re.search(r"</p:sldMasterIdLst>", xml)
            pos = m.end() if m else xml.find(">") + 1
            xml = xml[:pos] + node + xml[pos:]
            pkg.set(pres_part, xml)
            self.pres_xml = xml
        self.notes_master_part = part

    def _alloc_media(self, data: bytes, info: Dict[str, Any]) -> str:
        digest = sha256_bytes(data)
        if digest in self.media_registry:
            return self.media_registry[digest]
        ext = info.get("ext") or "png"
        while True:
            self.media_counter += 1
            part = "ppt/media/pptkit_%04d.%s" % (self.media_counter, ext)
            if not self.pkg.has(part):
                break
        self.pkg.set(part, data)
        ensure_default_content_type(self.pkg, ext, info.get("mime") or "application/octet-stream")
        self.media_registry[digest] = part
        return part

    def build(self) -> Dict[str, Any]:
        spec = self.spec
        slides = spec.get("slides")
        if not isinstance(slides, list) or not slides:
            raise ValueError("Deck spec requires a non-empty 'slides' list")
        for pos, slide_spec in enumerate(slides, 1):
            if not isinstance(slide_spec, dict):
                raise ValueError("Slide %d spec must be an object" % pos)
            self._add_slide(slide_spec, pos)
        # Finish presentation.xml and relationships accumulated by _add_slide.
        pres_part = "ppt/presentation.xml"
        xml = self.pkg.get_text(pres_part)
        if self.sld_ids:
            xml = xml.replace("</p:sldIdLst>", "".join(self.sld_ids) + "</p:sldIdLst>", 1)
        self.pkg.set(pres_part, xml)
        self._update_doc_props(len(slides))
        self.pkg.save(self.out_path)
        final_audit = audit_pptx(self.out_path, include_fonts=True)
        preserved = {}
        for name in self.pkg.names():
            if name.startswith(("ppt/slideMasters/", "ppt/slideLayouts/", "ppt/theme/", "ppt/notesMasters/")):
                # Compare with base archive when present.
                try:
                    if self._base_has(name):
                        preserved[name] = (self.pkg.get(name) == self._base_get(name))
                except Exception:
                    preserved[name] = False
        manifest = {
            "schema": "pptkit.build-manifest.v1",
            "generated_at_utc": utc_now(),
            "skill": PPTKIT_SKILL_NAME, "version": PPTKIT_VERSION,
            "template": {"path": self.template_path, "sha256": self.template_hash,
                         "slide_size": self.template_audit["slide_size"],
                         "layouts": [{"index": l["index"], "name": l["name"], "part": l["part"], "suggested_role": l["suggested_role"]} for l in self.template_audit["layouts"]]},
            "output": {"path": self.out_path, "sha256": sha256_file(self.out_path), "size_bytes": os.path.getsize(self.out_path)},
            "spec_schema": spec.get("schema"),
            "warnings": self.warnings,
            "slides": self.slide_manifest,
            "preserved_template_parts": preserved,
            "preserved_all_master_layout_theme_parts": bool(preserved) and all(preserved.values()),
            "media": [{"part": part, "sha256": digest} for digest, part in self.media_registry.items()],
            "contrast_checks": self.contrast_checks,
            "final_audit_summary": final_audit.get("summary"),
            "final_audit_issues": final_audit.get("issues"),
        }
        return manifest

    # Cache the base archive parts once for byte-preservation comparisons.
    def _base_pkg(self) -> Package:
        if not hasattr(self, "_base_cache"):
            self._base_cache = Package(self.template_path)
        return self._base_cache

    def _base_has(self, name: str) -> bool:
        return self._base_pkg().has(name)

    def _base_get(self, name: str) -> bytes:
        return self._base_pkg().get(name)

    def _update_doc_props(self, slide_count: int) -> None:
        pkg = self.pkg
        if pkg.has("docProps/app.xml"):
            xml = pkg.get_text("docProps/app.xml")
            xml = re.sub(r"<Slides>\d+</Slides>", "<Slides>%d</Slides>" % slide_count, xml)
            xml = re.sub(r"<Notes>\d+</Notes>", "<Notes>%d</Notes>" % slide_count, xml)
            pkg.set("docProps/app.xml", xml)
        if pkg.has("docProps/core.xml"):
            xml = pkg.get_text("docProps/core.xml")
            # Keep the template's original core properties by default so the
            # generated package is byte-for-byte reproducible for identical
            # inputs.  An explicit reproducible timestamp may be supplied.
            stamp = self.spec.get("modified_at_utc")
            if stamp and "<dcterms:modified" in xml:
                xml = re.sub(r"(<dcterms:modified[^>]*>)[^<]*(</dcterms:modified>)", r"\g<1>%s\g<2>" % stamp, xml)
                pkg.set("docProps/core.xml", xml)

    def _add_slide(self, slide: Dict[str, Any], idx: int) -> None:
        pkg = self.pkg
        audit = self.template_audit
        layout = _resolve_layout(audit, slide, idx, self.warnings, self.strict)
        master = audit["masters"][layout["master_index"]]
        theme_colors = master.get("theme", {}).get("colors", {})
        lang = str(slide.get("language") or slide.get("lang") or self.lang or "en-US")
        slide_part = "ppt/slides/slide%d.xml" % idx
        notes_part = "ppt/notesSlides/notesSlide%d.xml" % idx
        root, sp_tree = _new_slide_root()
        ctx: Dict[str, Any] = {"next": 2}

        def next_id() -> int:
            v = ctx["next"]
            ctx["next"] += 1
            return v

        ctx["next_id"] = next_id
        rels: List[Tuple[str, str, str]] = [("rId1", RT_LAYOUT, relative_target(slide_part, layout["part"])),
                                             ("rId2", RT_NOTES, relative_target(slide_part, notes_part))]
        next_rid = [3]
        def alloc_rid(target: str, rtype: str) -> str:
            rid = "rId%d" % next_rid[0]
            next_rid[0] += 1
            rels.append((rid, rtype, relative_target(slide_part, target)))
            return rid

        actions: List[Dict[str, Any]] = []
        figures: List[Dict[str, Any]] = []

        # Map explicit fills and convenient shorthands to real layout placeholders.
        fill_map: Dict[str, Any] = {}
        for k, v in (slide.get("fill") or slide.get("placeholders") or {}).items():
            ph = _find_ph(layout, k)
            if ph is None:
                self.warn("placeholder_missing", "Layout %r has no placeholder %r; used a safe explicit fallback box." % (layout["name"], k), idx)
                # Defer to extra shapes using a safe content area.
                fallback_box = slide.get("fallback_box") or self._default_box("body")
                self._append_extra_fill(root, sp_tree, v, fallback_box, idx, next_id, alloc_rid, theme_colors, lang, actions, figures, layout, reason="missing_placeholder:" + str(k))
                continue
            fill_map[str(ph["key"])] = v
        for field, finder, fallback_kind in (("title", _find_title_ph, "title"), ("subtitle", _find_subtitle_ph, "subtitle"),
                                             ("body", _find_body_ph, "body")):
            if field not in slide:
                continue
            target = finder(layout)
            if target is not None:
                if str(target["key"]) not in fill_map:
                    fill_map[str(target["key"])] = slide[field] if isinstance(slide[field], (list, dict)) else {"paragraphs": slide[field]}
            else:
                self.warn("placeholder_missing", "Slide %d: layout %r has no %s placeholder; used a fallback text box." % (idx, layout["name"], field), idx)
                fallback = slide.get("fallback_boxes", {}).get(field) or self._default_box(fallback_kind)
                defaults = {"size": 30 if field == "title" else (20 if field == "subtitle" else 18),
                            "bold": field == "title", "color": "tx1"}
                spec_shape = {"type": "textbox", "name": "Fallback " + field.title(), "x": fallback["x"], "y": fallback["y"],
                              "w": fallback["w"], "h": fallback["h"], "paragraphs": slide[field],
                              "size": defaults["size"], "bold": defaults["bold"], "color": theme_colors.get("dk1", "111827") if field == "title" else theme_colors.get("tx1", theme_colors.get("dk1", "111827"))}
                if isinstance(slide[field], dict) and "paragraphs" in slide[field]:
                    for k in ("size", "color", "bold", "align"):
                        if k in slide[field]:
                            spec_shape[k] = slide[field][k]
                self._add_extra_shape(root, sp_tree, spec_shape, idx, next_id, alloc_rid, theme_colors, lang, actions, figures)

        # Fill layout placeholders that were requested.
        auto_numbers = _as_bool(slide.get("slide_number"), _as_bool(self.spec.get("slide_numbers"), True))
        if layout.get("suggested_role") == "cover" and "slide_number" not in slide:
            auto_numbers = _as_bool(self.spec.get("cover_slide_number"), False)
        slide_footer = slide.get("footer")
        footer_enabled = (_as_bool(slide_footer, None) is not False and
                          ((isinstance(slide_footer, str) and bool(slide_footer.strip())) or bool(self.spec.get("footer"))))
        for ph in layout.get("placeholders", []):
            ptype = ph.get("type")
            key = str(ph.get("key"))
            if ptype in ("sldNum", "ftr", "dt", "hdr"):
                continue
            if key not in fill_map or fill_map[key] is None:
                continue
            value = fill_map[key]
            ph_geom = ph.get("geom") or {}
            # Audit geometry is reported in inches as x_in/y_in/w_in/h_in;
            # the picture/table/shape helpers consume x/y/w/h in inches.
            if all(ph_geom.get(k + "_in") is not None for k in ("x", "y", "w", "h")):
                geom = {"x": ph_geom["x_in"], "y": ph_geom["y_in"],
                        "w": ph_geom["w_in"], "h": ph_geom["h_in"]}
            else:
                geom = {}
            if isinstance(value, dict) and any(k in value for k in ("pictures", "images")):
                pics_val = value.get("pictures", value.get("images"))
                pics = pics_val if isinstance(pics_val, list) else [pics_val]
                if not pics:
                    continue
                if len(pics) > 1:
                    self.warn("placeholder_multiple_pictures", "Placeholder %r accepts one picture; only the first was placed in the placeholder." % key, idx)
                pic_spec = pics[0]
                if not isinstance(pic_spec, dict):
                    pic_spec = {"source": pic_spec}
                if not geom:
                    self.warn("placeholder_geometry_missing", "No inherited geometry for %r; used default content box." % key, idx)
                    geom = self._default_box("body")
                ph_id = next_id()
                rec = self._make_picture(root, sp_tree, pic_spec, geom, ph_id, alloc_rid, idx, actions, figures, ph=ph, default_fit="contain")
                if rec is None:
                    # Replace failed picture by a clearly-labelled fallback box.
                    self._add_unavailable_shape(root, sp_tree, geom, str(pic_spec.get("alt") or pic_spec.get("label") or "requested figure"), ph_id, ph=ph, color="B91C1C", slide_index=idx)
            elif isinstance(value, dict) and "table" in value:
                if ptype == "tbl" and geom:
                    ph_id = next_id()
                    self._make_table(root, sp_tree, value, geom, ph_id, idx, actions, theme_colors, ph=ph)
                else:
                    self.warn("placeholder_type_mismatch", "Table requested for non-table placeholder %r; placed as an explicit native table in the inherited box." % key, idx)
                    ph_id = next_id()
                    self._make_table(root, sp_tree, value, geom or self._default_box("body"), ph_id, idx, actions, theme_colors, ph=None)
            else:
                shape = _make_text_placeholder(ctx, ph, value, next_id(), theme_colors, lang)
                sp_tree.append(shape)
                actions.append({"action": "fill_placeholder", "placeholder_key": key, "placeholder_type": ptype,
                                "shape_id": int(shape.find(qn("p", "nvSpPr")).find(qn("p", "cNvPr")).get("id")),
                                "geometry_inheritance": "layout_master", "shape_xml_has_xfrm": False})
        # Auto footer and slide-number fields keep the whole book consistent.
        for ph in layout.get("placeholders", []):
            ptype = ph.get("type")
            key = str(ph.get("key"))
            if key in fill_map and fill_map[key] is not None:
                continue
            if ptype == "sldNum" and auto_numbers:
                sp_tree.append(_make_special_placeholder(ctx, ph, idx, "slidenum",
                                                         style={"size": _num(self.spec.get("slide_number_size_pt")) or 11.0,
                                                                "color": self.spec.get("slide_number_color") or "tx2"},
                                                         theme_colors=theme_colors))
            elif ptype == "ftr" and footer_enabled:
                footer_text = slide_footer if isinstance(slide_footer, str) and slide_footer.strip() else str(self.spec.get("footer") or "")
                sp_tree.append(_make_special_placeholder(ctx, ph, idx, "footer", footer_text,
                                                         style={"size": _num(self.spec.get("footer_size_pt")) or 10.0,
                                                                "color": self.spec.get("footer_color") or "tx2"},
                                                         theme_colors=theme_colors))

        # Explicit shapes (pictures, native tables, text boxes, callouts).
        for shape_spec in slide.get("shapes") or []:
            if not isinstance(shape_spec, dict):
                continue
            self._add_extra_shape(root, sp_tree, shape_spec, idx, next_id, alloc_rid, theme_colors, lang, actions, figures)

        # Notes: every generated slide gets a real notesSlide part, even when
        # the authored text is empty (lint will flag that separately).
        notes_value = slide.get("notes", slide.get("speaker_notes", ""))
        if isinstance(notes_value, list):
            notes_text = "\n".join(str(x) for x in notes_value)
        else:
            notes_text = str(notes_value or "")
        self._write_notes(idx, notes_part, slide_part, notes_text)
        # Slide content types and relationships.
        pkg.set(slide_part, _slide_xml(root))
        pkg.set("ppt/slides/_rels/slide%d.xml.rels" % idx, _rels_xml(rels))
        ensure_content_type_override(pkg, slide_part, CT_SLIDE)
        ensure_content_type_override(pkg, notes_part, CT_NOTES)
        # Presentation relationships and sldIdLst.
        pres_part = "ppt/presentation.xml"
        rid = add_relationship_xml(pkg, pres_part, RT_SLIDE, slide_part)
        slide_id = 256 + idx - 1
        self.sld_ids.append('<p:sldId id="%d" r:id="%s"/>' % (slide_id, rid))
        # Manifest for this slide.
        self.slide_manifest.append({
            "number": idx, "part": slide_part, "layout": layout["name"], "layout_index": layout["index"],
            "layout_part": layout["part"], "master_part": layout["master_part"],
            "role": slide.get("role"), "timing_seconds": slide.get("time_seconds", slide.get("timing_seconds")),
            "title": slide.get("title"), "claim": slide.get("claim"), "notes": notes_text,
            "source_refs": slide.get("source_refs", slide.get("evidence", [])),
            "uncertainty": slide.get("uncertainty", []), "figures": figures, "actions": actions,
            "notes_part": notes_part, "notes_written": True,
        })

    def _default_box(self, kind: str) -> Dict[str, float]:
        w, h = self.slide_w, self.slide_h
        if kind == "title":
            return {"x": round(w * 0.055, 4), "y": round(h * 0.055, 4), "w": round(w * 0.89, 4), "h": round(h * 0.14, 4)}
        if kind == "subtitle":
            return {"x": round(w * 0.10, 4), "y": round(h * 0.48, 4), "w": round(w * 0.80, 4), "h": round(h * 0.22, 4)}
        return {"x": round(w * 0.065, 4), "y": round(h * 0.20, 4), "w": round(w * 0.87, 4), "h": round(h * 0.68, 4)}

    def _box_inches(self, spec: Dict[str, Any]) -> Optional[Dict[str, float]]:
        box = spec.get("box") if isinstance(spec.get("box"), dict) else spec
        vals = {}
        for k in ("x", "y", "w", "h"):
            v = _num(box.get(k))
            if v is None:
                return None
            vals[k] = v
        if vals["w"] <= 0 or vals["h"] <= 0:
            return None
        return vals

    def _append_extra_fill(self, root: ET.Element, sp_tree: ET.Element, value: Any, box: Dict[str, float], idx: int,
                           next_id, alloc_rid, theme_colors: Dict[str, str], lang: str,
                           actions: List[Dict[str, Any]], figures: List[Dict[str, Any]], layout: Dict[str, Any],
                           reason: str = "") -> None:
        if isinstance(value, dict) and any(k in value for k in ("pictures", "images")):
            pics = value.get("pictures", value.get("images"))
            pics = pics if isinstance(pics, list) else [pics]
            spec = {"type": "pictures", "images": pics, "x": box["x"], "y": box["y"], "w": box["w"], "h": box["h"],
                    "columns": max(1, len(pics)), "gap_in": 0.1}
            self._add_extra_shape(root, sp_tree, spec, idx, next_id, alloc_rid, theme_colors, lang, actions, figures)
        elif isinstance(value, dict) and "table" in value:
            spec = dict(value)
            spec.update({"type": "table", "x": box["x"], "y": box["y"], "w": box["w"], "h": box["h"]})
            self._add_extra_shape(root, sp_tree, spec, idx, next_id, alloc_rid, theme_colors, lang, actions, figures)
        else:
            spec = {"type": "textbox", "name": "Fallback Text", "x": box["x"], "y": box["y"], "w": box["w"], "h": box["h"],
                    "paragraphs": value, "reason": reason}
            if isinstance(value, dict):
                for k in ("size", "size_pt", "font_size", "color", "font_color", "bold", "italic", "font", "align", "paragraphs", "text"):
                    if k in value:
                        spec[k] = value[k]
            self._add_extra_shape(root, sp_tree, spec, idx, next_id, alloc_rid, theme_colors, lang, actions, figures)

    def _add_extra_shape(self, root: ET.Element, sp_tree: ET.Element, spec: Dict[str, Any], idx: int,
                         next_id, alloc_rid, theme_colors: Dict[str, str], lang: str,
                         actions: List[Dict[str, Any]], figures: List[Dict[str, Any]]) -> None:
        stype = str(spec.get("type") or spec.get("kind") or "textbox").lower()
        if stype in ("textbox", "text", "callout", "shape", "rect", "rectangle", "roundrect", "pill"):
            self._make_custom_shape(root, sp_tree, spec, idx, next_id(), theme_colors, lang, actions)
        elif stype in ("picture", "image", "photo"):
            box = self._box_inches(spec)
            if box is None:
                self.warn("shape_geometry_missing", "Picture shape requires x,y,w,h in inches; skipped.", idx, "error")
                return
            rec = self._make_picture(root, sp_tree, spec, box, next_id(), alloc_rid, idx, actions, figures)
            if rec is None:
                self._add_unavailable_shape(root, sp_tree, box, str(spec.get("alt") or spec.get("figure_label") or spec.get("source") or "image"), None, ph=None, slide_index=idx)
        elif stype in ("pictures", "picture_row", "picture_grid", "image_row", "image_grid"):
            self._make_picture_grid(root, sp_tree, spec, idx, next_id, alloc_rid, actions, figures)
        elif stype in ("table", "native_table"):
            box = self._box_inches(spec)
            if box is None:
                self.warn("shape_geometry_missing", "Table shape requires x,y,w,h in inches; skipped.", idx, "error")
                return
            self._make_table(root, sp_tree, spec, box, next_id(), idx, actions, theme_colors)
        elif stype in ("rule", "divider", "line"):
            # A thin filled rectangle; editable and predictable in all renderers.
            box = self._box_inches(spec) or {"x": self.slide_w * 0.065, "y": self.slide_h * 0.15, "w": self.slide_w * 0.18, "h": 0.04}
            spec2 = dict(spec)
            spec2.setdefault("fill", spec.get("color") or theme_colors.get("accent1", "2563EB"))
            spec2.setdefault("line", "none")
            spec2.setdefault("shape_type", "rect")
            spec2.setdefault("name", "Rule")
            spec2.update(box)
            spec2.pop("text", None)
            spec2["paragraphs"] = []
            # Direct call avoids recursive type="line" handling.
            self._make_custom_shape(root, sp_tree, spec2, idx, next_id(), theme_colors, lang, actions)
        else:
            self.warn("unknown_shape_type", "Unknown shape type %r on slide %d; treated as a text box." % (stype, idx), idx)
            self._make_custom_shape(root, sp_tree, spec, idx, next_id(), theme_colors, lang, actions)

    def _make_custom_shape(self, root: ET.Element, sp_tree: ET.Element, spec: Dict[str, Any], idx: int,
                           shape_id: int, theme_colors: Dict[str, str], lang: str,
                           actions: List[Dict[str, Any]]) -> None:
        box = self._box_inches(spec)
        if box is None:
            self.warn("shape_geometry_missing", "Custom shape requires x,y,w,h in inches; skipped.", idx, "error")
            return
        stype = str(spec.get("type") or spec.get("kind") or "textbox").lower()
        geom = str(spec.get("shape_type") or spec.get("geometry") or ("roundRect" if stype in ("callout", "roundrect", "pill") else "rect"))
        if geom.lower() in ("roundrect", "roundedrectangle", "pill"):
            geom = "roundRect"
        elif geom.lower() in ("rectangle", "textbox"):
            geom = "rect"
        name = str(spec.get("name") or ((str(spec.get("role") or stype).title().replace("_", " ")) + " %d" % shape_id))
        sp = ET.Element(qn("p", "sp"))
        nv = sub(sp, "p:nvSpPr")
        sub(nv, "p:cNvPr", {"id": str(shape_id), "name": name[:120],
                              "descr": str(spec.get("alt") or spec.get("description") or name)[:500]})
        sub(nv, "p:cNvSpPr", {"txBox": "1"} if stype in ("textbox", "text", "callout") else {})
        sub(nv, "p:nvPr")
        sp_pr = sub(sp, "p:spPr")
        xfrm = sub(sp_pr, "a:xfrm")
        sub(xfrm, "a:off", {"x": str(in_to_emu(box["x"])), "y": str(in_to_emu(box["y"]))})
        sub(xfrm, "a:ext", {"cx": str(in_to_emu(box["w"])), "cy": str(in_to_emu(box["h"]))})
        pg = sub(sp_pr, "a:prstGeom", {"prst": geom})
        sub(pg, "a:avLst")
        fill_val = spec.get("fill", spec.get("fill_color", spec.get("background")))
        fill_norm = _color(fill_val, theme_colors) if fill_val is not None else None
        if fill_norm:
            _append_solid_fill(sp_pr, fill_norm, _num(spec.get("fill_alpha")))
            self._record_contrast(idx, shape_id, name, "shape", fill_norm,
                                  spec.get("color", spec.get("font_color")), theme_colors)
        else:
            sub(sp_pr, "a:noFill")
        line_val = spec.get("line", spec.get("border_color", spec.get("line_color")))
        line_norm = _color(line_val, theme_colors)
        if line_norm:
            _append_line(sp_pr, line_norm, _num(spec.get("line_width_pt")) or 0.75, bool(spec.get("dashed")))
        else:
            _append_line(sp_pr, None, no_line=True)
        tx = sub(sp, "p:txBody")
        margin = _num(spec.get("margin_in"))
        if margin is None:
            margin = 0.03 if stype in ("textbox", "text") else 0.08
        body_pr = sub(tx, "a:bodyPr", {"wrap": "square", "lIns": str(in_to_emu(margin)), "rIns": str(in_to_emu(margin)),
                                        "tIns": str(in_to_emu(_num(spec.get("margin_y_in")) or margin)),
                                        "bIns": str(in_to_emu(_num(spec.get("margin_y_in")) or margin)),
                                        "anchor": _ANCHOR.get(str(spec.get("valign", spec.get("anchor", "top"))).lower(), "t")})
        if spec.get("autofit"):
            sub(body_pr, "a:" + ("normAutofit" if str(spec.get("autofit")).lower().startswith("norm") else "spAutoFit"))
        sub(tx, "a:lstStyle")
        defaults: Dict[str, Any] = {"size": _num(spec.get("size", spec.get("font_size"))) or 18.0}
        for k in ("size", "size_pt", "font_size", "color", "font_color", "bold", "italic", "font", "ea_font", "align",
                  "alignment", "line_spacing_percent", "space_before_pt", "space_after_pt"):
            if k in spec and spec[k] is not None:
                defaults[k] = spec[k]
        if "align" not in defaults and "alignment" not in defaults and stype in ("callout", "roundrect", "pill"):
            defaults["align"] = spec.get("valign", "center")
        _append_paragraphs(tx, spec.get("paragraphs", spec.get("text", [])), defaults, theme_colors, lang, custom_shape=True)
        sp_tree.append(sp)
        actions.append({"action": "add_explicit_shape", "shape_type": stype, "shape_id": shape_id, "name": name,
                        "box_in": box, "fill": fill_norm, "text": spec.get("text") if isinstance(spec.get("text"), str) else None})

    def _record_contrast(self, idx: int, shape_id: int, name: str, kind: str, bg: str,
                         text_color: Any, theme_colors: Dict[str, str], alpha: Optional[float] = None) -> None:
        fg = _color(text_color, theme_colors)
        if not fg or not bg:
            return
        ratio = contrast_ratio(fg, bg)
        self.contrast_checks.append({"slide": idx, "shape_id": shape_id, "name": name, "kind": kind,
                                     "foreground": fg, "background": bg, "contrast_ratio": round(ratio, 3),
                                     "wcag_aa_normal": ratio >= 4.5, "wcag_aa_large": ratio >= 3.0})

    def _make_picture(self, root: ET.Element, sp_tree: ET.Element, spec: Dict[str, Any], box: Dict[str, float],
                      shape_id: int, alloc_rid, idx: int, actions: List[Dict[str, Any]], figures: List[Dict[str, Any]],
                      ph: Optional[Dict[str, Any]] = None, default_fit: str = "contain") -> Optional[Dict[str, Any]]:
        if isinstance(spec, str):
            spec = {"source": spec}
        source = spec.get("source") or spec.get("path") or spec.get("file")
        if not source:
            self.warn("image_source_missing", "Picture on slide %d has no source path." % idx, idx, "error")
            return None
        resolved = _resolve_source(str(source), self.spec_dir, self.extra_asset_dirs)
        if not resolved:
            self.warn("image_not_found", "Picture source not found on slide %d: %s" % (idx, source), idx, "error")
            return None
        try:
            with open(resolved, "rb") as fh:
                data = fh.read()
        except OSError as exc:
            self.warn("image_unreadable", "Cannot read image %s: %s" % (source, exc), idx, "error")
            return None
        info = image_info(data)
        if not info or not info.get("width") or not info.get("height"):
            self.warn("image_format_unsupported", "Unsupported or invalid raster image on slide %d: %s (render PDF/vector figures to PNG first)." % (idx, source), idx, "error")
            return None
        iw, ih = float(info["width"]), float(info["height"])
        img_ar = iw / ih
        bw, bh = float(box["w"]), float(box["h"])
        box_ar = bw / bh
        fit = str(spec.get("fit") or default_fit).lower()
        if fit not in ("contain", "cover"):
            self.warn("image_fit_fallback", "Image fit %r is not allowed; using non-distorting 'contain'." % fit, idx)
            fit = "contain"
        crop = {"l": 0, "t": 0, "r": 0, "b": 0}
        if fit == "contain":
            if img_ar >= box_ar:
                dw, dh = bw, bw / img_ar
            else:
                dh, dw = bh, bh * img_ar
            hkey = str(spec.get("halign") or "center").lower()
            vkey = str(spec.get("valign") or "center").lower()
            dx = bw - dw
            dy = bh - dh
            px = box["x"] + (0 if hkey in ("left", "start") else dx if hkey in ("right", "end") else dx / 2)
            py = box["y"] + (0 if vkey in ("top", "start") else dy if vkey in ("bottom", "end") else dy / 2)
            actual = {"x": px, "y": py, "w": dw, "h": dh}
        else:
            actual = dict(box)
            hkey = str(spec.get("halign") or "center").lower()
            vkey = str(spec.get("valign") or "center").lower()
            if img_ar > box_ar:
                frac = box_ar / img_ar
                total = max(0.0, 1.0 - frac)
                lfrac = 0.0 if hkey in ("left", "start") else total if hkey in ("right", "end") else total / 2
                crop["l"] = int(round(lfrac * 100000))
                crop["r"] = int(round((total - lfrac) * 100000))
            elif img_ar < box_ar:
                frac = img_ar / box_ar
                total = max(0.0, 1.0 - frac)
                tfrac = 0.0 if vkey in ("top", "start") else total if vkey in ("bottom", "end") else total / 2
                crop["t"] = int(round(tfrac * 100000))
                crop["b"] = int(round((total - tfrac) * 100000))
        media_part = self._alloc_media(data, info)
        rid = alloc_rid(media_part, RT_IMAGE)
        label = str(spec.get("figure_label") or spec.get("label") or "")
        alt = str(spec.get("alt") or spec.get("description") or ((label + " — ") if label else "") + os.path.basename(resolved))
        pic = ET.Element(qn("p", "pic"))
        nv = sub(pic, "p:nvPicPr")
        sub(nv, "p:cNvPr", {"id": str(shape_id), "name": str(spec.get("name") or (("Figure " if label else "Picture ") + str(shape_id)))[:120],
                              "descr": alt[:1000]})
        c_nv_pic = sub(nv, "p:cNvPicPr")
        sub(c_nv_pic, "a:picLocks", {"noChangeAspect": "1"})
        _append_nv_pr(nv, ph)
        blip_fill = sub(pic, "p:blipFill")
        sub(blip_fill, "a:blip", {qn("r", "embed"): rid})
        if any(crop.values()):
            sub(blip_fill, "a:srcRect", {k: str(v) for k, v in crop.items() if v})
        stretch = sub(blip_fill, "a:stretch")
        sub(stretch, "a:fillRect")
        sp_pr = sub(pic, "p:spPr")
        xfrm = sub(sp_pr, "a:xfrm")
        sub(xfrm, "a:off", {"x": str(in_to_emu(actual["x"])), "y": str(in_to_emu(actual["y"]))})
        sub(xfrm, "a:ext", {"cx": str(in_to_emu(actual["w"])), "cy": str(in_to_emu(actual["h"]))})
        pg = sub(sp_pr, "a:prstGeom", {"prst": "rect"})
        sub(pg, "a:avLst")
        border = _color(spec.get("border_color"), self.theme_colors) if spec.get("border_color") else None
        if border:
            _append_line(sp_pr, border, _num(spec.get("border_width_pt")) or 0.75)
        sp_tree.append(pic)
        vis_w = 1.0 - (crop["l"] + crop["r"]) / 100000.0
        vis_h = 1.0 - (crop["t"] + crop["b"]) / 100000.0
        placed_ar = actual["w"] / actual["h"] if actual["h"] else 0
        visible_img_ar = img_ar * vis_w / vis_h if vis_h else 0
        aspect_err = abs(placed_ar / visible_img_ar - 1.0) if visible_img_ar else None
        figure = {"shape_id": shape_id, "label": label, "source_asset": str(source), "resolved_asset": os.path.basename(resolved),
                  "media_part": media_part, "pixel_size": [info["width"], info["height"]],
                  "box_in": {k: round(v, 4) for k, v in actual.items()}, "container_box_in": box,
                  "fit": fit, "crop": crop, "visible_aspect_ratio": round(visible_img_ar, 6),
                  "placed_aspect_ratio": round(placed_ar, 6), "relative_aspect_error": round(aspect_err, 6) if aspect_err is not None else None,
                  "figure_ref": spec.get("figure_ref") or spec.get("source_ref"), "alt": alt}
        figures.append(figure)
        actions.append({"action": "add_picture", "shape_id": shape_id, "source": str(source), "media_part": media_part,
                        "fit": fit, "placeholder_key": ph.get("key") if ph else None, "geometry_inherited": False,
                        "aspect_error": figure["relative_aspect_error"]})
        return figure

    def _add_unavailable_shape(self, root: ET.Element, sp_tree: ET.Element, box: Dict[str, float], label: str,
                               reuse_id: Optional[int] = None, ph: Optional[Dict[str, Any]] = None,
                               color: str = "B91C1C", slide_index: Optional[int] = None) -> None:
        # Honest visible placeholder; never silently stretches or fabricates a figure.
        shape_id = reuse_id if reuse_id is not None else 999000 + len(self.warnings)
        sp = ET.Element(qn("p", "sp"))
        nv = sub(sp, "p:nvSpPr")
        sub(nv, "p:cNvPr", {"id": str(shape_id), "name": "Image unavailable", "descr": "Missing image placeholder for " + label})
        sub(nv, "p:cNvSpPr")
        _append_nv_pr(nv, ph)
        sp_pr = sub(sp, "p:spPr")
        xfrm = sub(sp_pr, "a:xfrm")
        sub(xfrm, "a:off", {"x": str(in_to_emu(box["x"])), "y": str(in_to_emu(box["y"]))})
        sub(xfrm, "a:ext", {"cx": str(in_to_emu(box["w"])), "cy": str(in_to_emu(box["h"]))})
        pg = sub(sp_pr, "a:prstGeom", {"prst": "rect"})
        sub(pg, "a:avLst")
        _append_solid_fill(sp_pr, "FEF2F2")
        _append_line(sp_pr, color, 1.0, dashed=True)
        tx = sub(sp, "p:txBody")
        sub(tx, "a:bodyPr", {"wrap": "square", "lIns": "91440", "rIns": "91440", "tIns": "45720", "bIns": "45720", "anchor": "ctr"})
        sub(tx, "a:lstStyle")
        paras = [{"text": "Figure unavailable", "size": 16, "bold": True, "color": color, "align": "center", "bullet": "none"},
                 {"text": str(label), "size": 12, "color": color, "align": "center", "bullet": "none"}]
        _append_paragraphs(tx, paras, None, self.theme_colors, "en-US")
        sp_tree.append(sp)
        self.warn("image_placeholder_inserted", "Inserted an honest visible unavailable-image placeholder for %r." % label, slide=slide_index, severity="error")

    def _make_picture_grid(self, root: ET.Element, sp_tree: ET.Element, spec: Dict[str, Any], idx: int,
                           next_id, alloc_rid, actions: List[Dict[str, Any]], figures: List[Dict[str, Any]]) -> None:
        area = self._box_inches(spec)
        if area is None:
            self.warn("shape_geometry_missing", "Picture grid requires x,y,w,h in inches; skipped.", idx, "error")
            return
        images = spec.get("images", spec.get("pictures", []))
        if not isinstance(images, list) or not images:
            self.warn("image_grid_empty", "Picture grid has no images.", idx, "error")
            return
        cols = int(_num(spec.get("columns")) or len(images))
        cols = max(1, min(cols, len(images)))
        rows = (len(images) + cols - 1) // cols
        gap = _num(spec.get("gap_in")) or 0.1
        cw = (area["w"] - gap * (cols - 1)) / cols
        ch = (area["h"] - gap * (rows - 1)) / rows
        if cw <= 0 or ch <= 0:
            self.warn("image_grid_invalid", "Picture grid gap leaves no positive cell area.", idx, "error")
            return
        for i, item in enumerate(images):
            r, c = divmod(i, cols)
            cell = {"x": area["x"] + c * (cw + gap), "y": area["y"] + r * (ch + gap), "w": cw, "h": ch}
            ps = dict(item) if isinstance(item, dict) else {"source": item}
            ps.setdefault("fit", spec.get("fit", "contain"))
            for inherited_key in ("alt", "figure_ref", "figure_label", "label", "halign", "valign"):
                if inherited_key in spec and inherited_key not in ps and spec[inherited_key] is not None:
                    ps[inherited_key] = spec[inherited_key]
            rec = self._make_picture(root, sp_tree, ps, cell, next_id(), alloc_rid, idx, actions, figures)
            if rec is None:
                self._add_unavailable_shape(root, sp_tree, cell, str(ps.get("alt") or ps.get("label") or ps.get("source") or "image"), next_id(), slide_index=idx)

    def _make_table(self, root: ET.Element, sp_tree: ET.Element, spec: Dict[str, Any], box: Dict[str, float],
                    shape_id: int, idx: int, actions: List[Dict[str, Any]], theme_colors: Dict[str, str],
                    ph: Optional[Dict[str, Any]] = None) -> None:
        table_spec = spec.get("table", spec)
        headers = table_spec.get("headers") or table_spec.get("columns") or []
        rows_in = table_spec.get("rows", table_spec.get("data", []))
        if isinstance(headers, list) and headers and isinstance(headers[0], dict):
            headers = [headers]
        all_rows: List[List[Any]] = []
        if headers:
            all_rows.append(list(headers))
        for r in rows_in:
            all_rows.append(list(r) if isinstance(r, (list, tuple)) else [r])
        if not all_rows:
            self.warn("table_empty", "Table on slide %d has no rows." % idx, idx, "error")
            return
        ncols = max(len(r) for r in all_rows)
        for r in all_rows:
            while len(r) < ncols:
                r.append("")
        nrows = len(all_rows)
        header_rows = 1 if headers else 0
        header_fill = _color(table_spec.get("header_fill") or theme_colors.get("accent1") or "1F4E79", theme_colors) or "1F4E79"
        header_color = _color(table_spec.get("header_color") or "FFFFFF", theme_colors) or "FFFFFF"
        body_fill = _color(table_spec.get("body_fill") or "FFFFFF", theme_colors) or "FFFFFF"
        alt_fill = _color(table_spec.get("alt_fill") or table_spec.get("band_fill") or "F2F6FA", theme_colors) or "F2F6FA"
        body_color = _color(table_spec.get("body_color") or theme_colors.get("dk1") or "172033", theme_colors) or "172033"
        font_name = table_spec.get("font")
        font_size = _num(table_spec.get("font_size", table_spec.get("size"))) or 14.0
        header_font_size = _num(table_spec.get("header_font_size")) or font_size
        border_color = _color(table_spec.get("border_color") or "D0D7DE", theme_colors) or "D0D7DE"
        name = str(table_spec.get("name") or spec.get("name") or ("Table %d" % shape_id))
        gf = ET.Element(qn("p", "graphicFrame"))
        nv = sub(gf, "p:nvGraphicFramePr")
        sub(nv, "p:cNvPr", {"id": str(shape_id), "name": name[:120], "descr": str(table_spec.get("alt") or name)[:500]})
        sub(nv, "p:cNvGraphicFramePr")
        _append_nv_pr(nv, ph)
        xfrm = sub(gf, "p:xfrm")
        sub(xfrm, "a:off", {"x": str(in_to_emu(box["x"])), "y": str(in_to_emu(box["y"]))})
        sub(xfrm, "a:ext", {"cx": str(in_to_emu(box["w"])), "cy": str(in_to_emu(box["h"]))})
        graphic = sub(gf, "a:graphic")
        gd = sub(graphic, "a:graphicData", {"uri": "http://schemas.openxmlformats.org/drawingml/2006/table"})
        tbl = sub(gd, "a:tbl")
        sub(tbl, "a:tblPr", {"firstRow": "1" if header_rows else "0", "bandRow": "1"})
        grid = sub(tbl, "a:tblGrid")
        widths_in = table_spec.get("col_widths_in") or table_spec.get("column_widths")
        if isinstance(widths_in, list) and len(widths_in) == ncols and all(_num(x) and _num(x) > 0 for x in widths_in):
            vals = [_num(x) or 0 for x in widths_in]
        else:
            vals = [1.0] * ncols
        total_val = sum(vals)
        col_emus = [int(round(box["w"] * (v / total_val) * EMU_PER_INCH)) for v in vals]
        col_emus[-1] += in_to_emu(box["w"]) - sum(col_emus)
        for w in col_emus:
            sub(grid, "a:gridCol", {"w": str(w)})
        heights = table_spec.get("row_heights_in")
        if isinstance(heights, list) and len(heights) == nrows and all(_num(x) and _num(x) > 0 for x in heights):
            hvals = [_num(x) or 0 for x in heights]
        else:
            hvals = [1.0] * nrows
        ht = sum(hvals)
        row_emus = [int(round(box["h"] * (v / ht) * EMU_PER_INCH)) for v in hvals]
        row_emus[-1] += in_to_emu(box["h"]) - sum(row_emus)
        for ri, row in enumerate(all_rows):
            tr = sub(tbl, "a:tr", {"h": str(row_emus[ri])})
            is_head = ri < header_rows
            fill = header_fill if is_head else (alt_fill if (ri - header_rows) % 2 == 1 and table_spec.get("band_rows", True) else body_fill)
            for ci, cell in enumerate(row):
                cdict = cell if isinstance(cell, dict) else {"text": str(cell)}
                cfill = _color(cdict.get("fill"), theme_colors) or fill
                ccolor = _color(cdict.get("color") or (header_color if is_head else body_color), theme_colors) or (header_color if is_head else body_color)
                csize = _num(cdict.get("size")) or (header_font_size if is_head else font_size)
                cbold = _as_bool(cdict.get("bold"), True if is_head else False)
                c_align = cdict.get("align") or ("center" if is_head else "left")
                tc = sub(tr, "a:tc")
                tx = sub(tc, "a:txBody")
                sub(tx, "a:bodyPr")
                sub(tx, "a:lstStyle")
                pstyle = {"size": csize, "bold": cbold, "color": ccolor, "align": c_align, "bullet": "none"}
                if font_name:
                    pstyle["font"] = font_name
                _append_paragraphs(tx, [{"text": cdict.get("text", ""), **pstyle}], None, theme_colors, "en-US")
                tc_pr = sub(tc, "a:tcPr", {"marL": str(in_to_emu(0.08)), "marR": str(in_to_emu(0.08)),
                                            "marT": str(in_to_emu(0.035)), "marB": str(in_to_emu(0.035)),
                                            "anchor": "ctr"})
                # Explicit cell borders give predictable rendering even without tableStyles.
                for side in ("lnL", "lnR", "lnT", "lnB"):
                    ln = sub(tc_pr, "a:" + side, {"w": str(pt_to_emu(0.5)), "cap": "flat", "cmpd": "sng", "algn": "ctr"})
                    _append_solid_fill(ln, border_color)
                    sub(ln, "a:prstDash", {"val": "solid"})
                _append_solid_fill(tc_pr, cfill)
                self._record_contrast(idx, shape_id, name, "table", cfill, ccolor, theme_colors)
        sp_tree.append(gf)
        actions.append({"action": "add_native_table", "shape_id": shape_id, "rows": nrows, "columns": ncols,
                        "header_rows": header_rows, "box_in": box, "placeholder_key": ph.get("key") if ph else None})

    def _write_notes(self, idx: int, notes_part: str, slide_part: str, notes_text: str) -> None:
        pkg = self.pkg
        pkg.set(notes_part, _notes_slide_xml(notes_text, idx))
        nrels: List[Tuple[str, str, str]] = [
            ("rId1", RT_NOTES_MASTER, relative_target(notes_part, self.notes_master_part)),
            ("rId2", RT_SLIDE, relative_target(notes_part, slide_part)),
        ]
        pkg.set("ppt/notesSlides/_rels/notesSlide%d.xml.rels" % idx, _rels_xml(nrels))


def _notes_slide_xml(notes: str, number: int) -> bytes:
    root = ET.Element(qn("p", "notes"))
    csld = sub(root, "p:cSld")
    sp_tree = sub(csld, "p:spTree")
    nv_grp = sub(sp_tree, "p:nvGrpSpPr")
    sub(nv_grp, "p:cNvPr", {"id": "1", "name": ""})
    sub(nv_grp, "p:cNvGrpSpPr")
    sub(nv_grp, "p:nvPr")
    grp_pr = sub(sp_tree, "p:grpSpPr")
    xfrm = sub(grp_pr, "a:xfrm")
    sub(xfrm, "a:off", {"x": "0", "y": "0"})
    sub(xfrm, "a:ext", {"cx": "0", "cy": "0"})
    sub(xfrm, "a:chOff", {"x": "0", "y": "0"})
    sub(xfrm, "a:chExt", {"cx": "0", "cy": "0"})
    # Slide image placeholder.
    sp = sub(sp_tree, "p:sp")
    nv = sub(sp, "p:nvSpPr")
    sub(nv, "p:cNvPr", {"id": "2", "name": "Slide Image Placeholder 1"})
    sub(nv, "p:cNvSpPr").append(ET.Element(qn("a", "spLocks"), {"noGrp": "1"}))
    nv_pr = sub(nv, "p:nvPr")
    sub(nv_pr, "p:ph", {"type": "sldImg", "idx": "2"})
    sub(sp, "p:spPr")
    # Notes body placeholder.
    sp = sub(sp_tree, "p:sp")
    nv = sub(sp, "p:nvSpPr")
    sub(nv, "p:cNvPr", {"id": "3", "name": "Notes Placeholder 2"})
    sub(nv, "p:cNvSpPr").append(ET.Element(qn("a", "spLocks"), {"noGrp": "1"}))
    nv_pr = sub(nv, "p:nvPr")
    sub(nv_pr, "p:ph", {"type": "body", "idx": "3", "sz": "quarter"})
    sub(sp, "p:spPr")
    tx = sub(sp, "p:txBody")
    sub(tx, "a:bodyPr")
    sub(tx, "a:lstStyle")
    if notes:
        _append_paragraphs(tx, notes, {"size": 12}, None, "en-US")
    else:
        sub(tx, "a:p")
    # Slide number placeholder (required for a complete notes master pairing).
    sp = sub(sp_tree, "p:sp")
    nv = sub(sp, "p:nvSpPr")
    sub(nv, "p:cNvPr", {"id": "4", "name": "Slide Number Placeholder 3"})
    sub(nv, "p:cNvSpPr").append(ET.Element(qn("a", "spLocks"), {"noGrp": "1"}))
    nv_pr = sub(nv, "p:nvPr")
    sub(nv_pr, "p:ph", {"type": "sldNum", "idx": "5", "sz": "quarter"})
    sub(sp, "p:spPr")
    clr = sub(root, "p:clrMapOvr")
    sub(clr, "a:masterClrMapping")
    return xml_bytes(root)


def _minimal_notes_master_xml() -> bytes:
    # Used only when the supplied template has no notes master.  This complete,
    # Office-validated notes-master skeleton is a text resource shipped beside
    # this script.  A partial skeleton is rejected by desktop PowerPoint, so do
    # not hand-trim its placeholders or style levels.
    path = os.path.join(os.path.dirname(os.path.abspath(__file__)), "notes_master_fallback.xml.txt")
    with open(path, "rb") as fh:
        data = fh.read()
    if not data.startswith(b"<?xml"):
        raise ValueError("Bundled notes_master_fallback.xml.txt is unreadable")
    return data


def build_deck(template: str, spec_path: str, out_path: str, manifest_path: Optional[str] = None,
               strict: bool = False, extra_asset_dirs: Optional[Sequence[str]] = None) -> Dict[str, Any]:
    spec = read_json_safe(spec_path)
    spec_dir = os.path.dirname(os.path.abspath(spec_path))
    builder = DeckBuilder(template=template, spec=spec, out_path=out_path, spec_dir=spec_dir,
                          strict=strict, extra_asset_dirs=extra_asset_dirs)
    manifest = builder.build()
    if manifest_path:
        write_json(manifest_path, manifest)
    return manifest


def read_json_safe(path: str) -> Any:
    from pptkit_core import read_json
    return read_json(path)
