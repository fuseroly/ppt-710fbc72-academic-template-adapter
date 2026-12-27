"""Read-only OOXML audit for templates, source decks, and built presentations."""
from __future__ import annotations

import os
import re
from typing import Any, Dict, Iterable, List, Optional, Tuple
from xml.etree import ElementTree as ET

from pptkit_core import (
    EMU_PER_INCH,
    NS,
    RT_LAYOUT,
    RT_MASTER,
    RT_NOTES,
    RT_NOTES_MASTER,
    RT_SLIDE,
    RT_THEME,
    Package,
    color_from_elem,
    emu_to_in,
    font_in_set,
    image_info,
    in_to_emu,
    list_installed_fonts,
    local_name,
    parse_rels,
    parse_xml,
    qn,
    sha256_file,
    short_text,
    solid_fill_color,
)


def _attrs(elem: Optional[ET.Element]) -> Dict[str, str]:
    return {} if elem is None else {k: v for k, v in elem.attrib.items()}


def _int_attr(elem: Optional[ET.Element], name: str) -> Optional[int]:
    if elem is None:
        return None
    try:
        return int(float(elem.get(name)))
    except (TypeError, ValueError):
        return None


def _ph_from_nv(nv: Optional[ET.Element]) -> Optional[Dict[str, Any]]:
    if nv is None:
        return None
    nv_pr = nv.find(qn("p", "nvPr"))
    if nv_pr is None:
        return None
    ph = nv_pr.find(qn("p", "ph"))
    if ph is None:
        return None
    ptype = ph.get("type") or "obj"
    idx = ph.get("idx")
    return {
        "type": ptype,
        "idx": idx,
        "key": idx if idx is not None else ptype,
        "sz": ph.get("sz"),
        "orient": ph.get("orient"),
        "raw": {k: v for k, v in ph.attrib.items()},
    }


def _read_xfrm(xfrm: Optional[ET.Element]) -> Optional[Dict[str, int]]:
    if xfrm is None:
        return None
    off = xfrm.find(qn("a", "off"))
    ext = xfrm.find(qn("a", "ext"))
    if off is None or ext is None:
        return None
    try:
        x, y = int(off.get("x")), int(off.get("y"))
        cx, cy = int(ext.get("cx")), int(ext.get("cy"))
    except (TypeError, ValueError):
        return None
    return {"x": x, "y": y, "w": cx, "h": cy}


def _geom_dict(geom_emu: Optional[Dict[str, int]], source: str = "explicit") -> Optional[Dict[str, Any]]:
    if not geom_emu:
        return None
    x, y, w, h = geom_emu["x"], geom_emu["y"], geom_emu["w"], geom_emu["h"]
    return {
        "emu": {"x": x, "y": y, "w": w, "h": h},
        "x_in": emu_to_in(x), "y_in": emu_to_in(y),
        "w_in": emu_to_in(w), "h_in": emu_to_in(h),
        "aspect_ratio": round(w / h, 6) if h else None,
        "source": source,
    }


def _geom_from_spPr(sp_pr: Optional[ET.Element]) -> Optional[Dict[str, int]]:
    if sp_pr is None:
        return None
    return _read_xfrm(sp_pr.find(qn("a", "xfrm")))


def _body_pr_info(sp: ET.Element) -> Dict[str, Any]:
    tx_body = sp.find(qn("p", "txBody"))
    if tx_body is None:
        return {}
    body_pr = tx_body.find(qn("a", "bodyPr"))
    if body_pr is None:
        return {}
    out: Dict[str, Any] = {"attrs": {k: v for k, v in body_pr.attrib.items()}}
    for k in ("anchor", "wrap", "lIns", "rIns", "tIns", "bIns", "rot", "vert"):
        if body_pr.get(k) is not None:
            out[k] = body_pr.get(k)
    for tag in ("normAutofit", "spAutoFit", "noAutofit", "shapeAutofit"):
        node = body_pr.find(qn("a", tag))
        if node is not None:
            out["autofit"] = tag
            out["autofit_attrs"] = dict(node.attrib)
    return out


def _paragraph_props(p: ET.Element) -> Dict[str, Any]:
    p_pr = p.find(qn("a", "pPr"))
    out: Dict[str, Any] = {}
    if p_pr is None:
        return out
    lvl = _int_attr(p_pr, "lvl")
    if lvl is not None:
        out["level"] = lvl
    for k in ("algn", "marL", "indent", "rtl"):
        if p_pr.get(k) is not None:
            out[k] = p_pr.get(k)
    ln = p_pr.find(qn("a", "lnSpc"))
    if ln is not None:
        pct = ln.find(qn("a", "spcPct"))
        pts = ln.find(qn("a", "spcPts"))
        if pct is not None:
            v = _int_attr(pct, "val")
            if v is not None:
                out["line_spacing_pct"] = v / 1000.0
        elif pts is not None:
            v = _int_attr(pts, "val")
            if v is not None:
                out["line_spacing_pt"] = v / 100.0
    for field, key in (("spcBef", "space_before_pt"), ("spcAft", "space_after_pt")):
        spc = p_pr.find(qn("a", field))
        if spc is not None:
            pts = spc.find(qn("a", "spcPts"))
            if pts is not None and _int_attr(pts, "val") is not None:
                out[key] = _int_attr(pts, "val") / 100.0
    for tag in ("buNone", "buChar", "buAutoNum", "buBlip"):
        node = p_pr.find(qn("a", tag))
        if node is not None:
            out["bullet"] = tag
            if tag == "buChar":
                out["bullet_char"] = node.get("char")
            break
    return out


def _run_props(r_pr: Optional[ET.Element], theme_colors: Optional[Dict[str, str]],
               color_map: Optional[Dict[str, str]]) -> Dict[str, Any]:
    out: Dict[str, Any] = {}
    if r_pr is None:
        return out
    sz = _int_attr(r_pr, "sz")
    if sz is not None:
        out["size_pt"] = sz / 100.0
    for k in ("b", "i", "u", "strike", "baseline", "lang", "dirty", "cap", "spc"):
        if r_pr.get(k) is not None:
            out[k] = r_pr.get(k)
    fill = r_pr.find(qn("a", "solidFill"))
    if fill is not None:
        c = color_from_elem(fill, theme_colors, color_map)
        if c:
            out["color"] = c
    for tag, key in (("latin", "font"), ("ea", "ea_font"), ("cs", "cs_font")):
        node = r_pr.find(qn("a", tag))
        if node is not None and node.get("typeface"):
            out[key] = node.get("typeface")
    if r_pr.get("b") is None and r_pr.find(qn("a", "solidFill")) is None:
        # Keep empty dict-small for compact reports.
        pass
    return out


def _parse_paragraphs(
    tx_body: Optional[ET.Element],
    theme_colors: Optional[Dict[str, str]] = None,
    color_map: Optional[Dict[str, str]] = None,
) -> List[Dict[str, Any]]:
    if tx_body is None:
        return []
    out: List[Dict[str, Any]] = []
    for p in tx_body.findall(qn("a", "p")):
        props = _paragraph_props(p)
        runs: List[Dict[str, Any]] = []
        pieces: List[str] = []
        for ch in list(p):
            tag = local_name(ch.tag)
            if tag in ("r", "fld"):
                t = ch.find(qn("a", "t"))
                text = t.text if t is not None and t.text is not None else ""
                pieces.append(text)
                run = {"text": text}
                run.update(_run_props(ch.find(qn("a", "rPr")), theme_colors, color_map))
                if tag == "fld":
                    run["field_type"] = ch.get("type")
                    run["field_id"] = ch.get("id")
                runs.append(run)
            elif tag == "br":
                pieces.append("\n")
                runs.append({"text": "\n", "break": True})
        p_pr = p.find(qn("a", "pPr"))
        if p_pr is not None:
            def_rpr = p_pr.find(qn("a", "defRPr"))
            if def_rpr is not None:
                default_props = _run_props(def_rpr, theme_colors, color_map)
                for k, v in default_props.items():
                    props.setdefault(k, v)
        end_rpr = p.find(qn("a", "endParaRPr"))
        if end_rpr is not None:
            for k, v in _run_props(end_rpr, theme_colors, color_map).items():
                props.setdefault("end_" + k, v)
        para = {"text": "".join(pieces), "level": props.get("level", 0), "props": props, "runs": runs}
        out.append(para)
    return out


_LVL_RE = re.compile(r"^lvl([1-9])pPr$")


def _parse_style_levels(parent: Optional[ET.Element], theme_colors: Optional[Dict[str, str]],
                        color_map: Optional[Dict[str, str]]) -> Dict[int, Dict[str, Any]]:
    """Parse lvl1pPr..lvl9pPr (or txStyles level containers)."""
    out: Dict[int, Dict[str, Any]] = {}
    if parent is None:
        return out
    for ch in list(parent):
        tag = local_name(ch.tag)
        if tag == "defPPr":
            lvl = 0
        else:
            m = _LVL_RE.match(tag)
            if not m:
                continue
            lvl = int(m.group(1)) - 1
        props: Dict[str, Any] = {}
        def_rpr = ch.find(qn("a", "defRPr"))
        # For txStyles, defRPr can be nested under lvlNpPr; both are handled.
        props.update(_run_props(def_rpr, theme_colors, color_map))
        if ch.get("algn"):
            props["align"] = ch.get("algn")
        if ch.get("marL"):
            props["marL"] = ch.get("marL")
        if ch.get("indent"):
            props["indent"] = ch.get("indent")
        out[lvl] = props
    return out


def _parse_tx_styles(root: ET.Element, theme_colors: Dict[str, str], color_map: Dict[str, str]) -> Dict[str, Any]:
    tx_styles = root.find(qn("p", "txStyles"))
    if tx_styles is None:
        return {}
    out: Dict[str, Any] = {}
    for key in ("titleStyle", "bodyStyle", "otherStyle"):
        node = tx_styles.find(qn("p", key))
        if node is not None:
            out[key] = _parse_style_levels(node, theme_colors, color_map)
    return out


def _merge_levels(base: Dict[int, Dict[str, Any]], override: Dict[int, Dict[str, Any]]) -> Dict[int, Dict[str, Any]]:
    out: Dict[int, Dict[str, Any]] = {k: dict(v) for k, v in base.items()}
    for lvl, props in override.items():
        d = out.setdefault(lvl, {})
        for k, v in props.items():
            if v is not None:
                d[k] = v
    return out


def _theme_info(pkg: Package, part: Optional[str]) -> Dict[str, Any]:
    if not part:
        return {"colors": {}, "fonts": {}}
    try:
        root = parse_xml(pkg.get(part))
    except Exception:
        return {"colors": {}, "fonts": {}, "error": "unreadable"}
    colors: Dict[str, str] = {}
    fonts: Dict[str, str] = {}
    script_fonts: Dict[str, str] = {}
    name = root.get("name")
    clr = root.find(".//" + qn("a", "clrScheme"))
    if clr is not None:
        for ch in list(clr):
            key = local_name(ch.tag)
            for choice in list(ch):
                if local_name(choice.tag) in ("srgbClr", "sysClr", "prstClr", "scrgbClr"):
                    c = color_from_elem(choice)
                    if c:
                        colors[key] = c
                    break
    fs = root.find(".//" + qn("a", "fontScheme"))
    if fs is not None:
        for group in ("majorFont", "minorFont"):
            g = fs.find(qn("a", group))
            if g is None:
                continue
            for script in ("latin", "ea", "cs"):
                s = g.find(qn("a", script))
                if s is not None and s.get("typeface") is not None:
                    fonts[group + "_" + script] = s.get("typeface") or ""
            for script_node in g.findall(qn("a", "font")):
                script_name = script_node.get("script")
                face = script_node.get("typeface")
                if script_name in ("Hans", "Hant", "Jpan", "Hang") and face:
                    script_fonts[group + "_" + script_name] = face
    return {"part": part, "name": name, "colors": colors, "fonts": fonts, "script_fonts": script_fonts}


def _match_placeholder(target: Dict[str, Any], candidates: List[Dict[str, Any]]) -> Optional[Dict[str, Any]]:
    if not candidates:
        return None
    tidx = target.get("idx")
    ttype = target.get("type") or "obj"
    if tidx is not None:
        same_idx = [c for c in candidates if c.get("idx") == tidx]
        if same_idx:
            same_both = [c for c in same_idx if c.get("type") == ttype]
            return same_both[0] if same_both else same_idx[0]
        if ttype not in ("obj", "body"):
            same_type = [c for c in candidates if c.get("type") == ttype]
            if same_type:
                return same_type[0]
    same_type = [c for c in candidates if c.get("type") == ttype]
    if same_type:
        return same_type[0]
    aliases = {
        "title": ("ctrTitle",), "ctrTitle": ("title",),
        "body": ("obj", "subTitle"), "obj": ("body", "subTitle"),
        "subTitle": ("body", "obj"),
    }
    for alt in aliases.get(ttype, ()):
        for c in candidates:
            if c.get("type") == alt:
                return c
    return None


def _shape_base(node: ET.Element, shape_kind: str, theme: Dict[str, Any], color_map: Dict[str, str]) -> Dict[str, Any]:
    theme_colors = theme.get("colors", {})
    if shape_kind == "sp":
        nv = node.find(qn("p", "nvSpPr"))
    elif shape_kind == "pic":
        nv = node.find(qn("p", "nvPicPr"))
    elif shape_kind == "graphicFrame":
        nv = node.find(qn("p", "nvGraphicFramePr"))
    elif shape_kind == "grpSp":
        nv = node.find(qn("p", "nvGrpSpPr"))
    else:
        nv = None
    c_nv = nv.find(qn("p", "cNvPr")) if nv is not None else None
    out: Dict[str, Any] = {
        "id": _int_attr(c_nv, "id"),
        "name": (c_nv.get("name") if c_nv is not None else None) or shape_kind,
        "shape_kind": shape_kind,
        "ph": _ph_from_nv(nv),
        "description": c_nv.get("descr") if c_nv is not None else None,
        "hidden": (c_nv.get("hidden") in ("1", "true")) if c_nv is not None else False,
    }
    return out


def _parse_shapes(
    container: Optional[ET.Element],
    pkg: Package,
    theme: Dict[str, Any],
    color_map: Dict[str, str],
    source_part: str,
    group_path: str = "",
) -> List[Dict[str, Any]]:
    """Parse direct shapes, selecting one branch of AlternateContent."""
    if container is None:
        return []
    shapes: List[Dict[str, Any]] = []
    theme_colors = theme.get("colors", {})
    for node in list(container):
        tag = local_name(node.tag)
        prefix = (group_path + "/") if group_path else ""
        if tag == "AlternateContent":
            chosen = None
            for ch in list(node):
                if local_name(ch.tag) in ("Choice", "Fallback"):
                    chosen = ch
                    break
            if chosen is not None:
                for child_shape in _parse_shapes(chosen, pkg, theme, color_map, source_part, group_path):
                    shapes.append(child_shape)
            continue
        if tag == "sp":
            sh = _shape_base(node, "sp", theme, color_map)
            sp_pr = node.find(qn("p", "spPr"))
            geom = _geom_from_spPr(sp_pr)
            sh["_geom"] = geom
            sh["fill_color"] = solid_fill_color(sp_pr, theme_colors, color_map)
            tx_body = node.find(qn("p", "txBody"))
            sh["body_pr"] = _body_pr_info(node)
            parsed = _parse_paragraphs(tx_body, theme_colors, color_map)
            sh["paragraphs"] = parsed
            sh["text"] = "\n".join(p["text"] for p in parsed)
            if sh["text"] == "":
                # Empty text boxes still may be decorative; keep them.
                sh["is_empty_text"] = True
            lst = tx_body.find(qn("a", "lstStyle")) if tx_body is not None else None
            sh["lst_style"] = _parse_style_levels(lst, theme_colors, color_map) if lst is not None else {}
            shapes.append(sh)
        elif tag == "pic":
            sh = _shape_base(node, "pic", theme, color_map)
            sp_pr = node.find(qn("p", "spPr"))
            geom = _geom_from_spPr(sp_pr)
            sh["_geom"] = geom
            blip_fill = node.find(qn("p", "blipFill"))
            blip = blip_fill.find(qn("a", "blip")) if blip_fill is not None else None
            rid = blip.get(qn("r", "embed")) if blip is not None else None
            sh["embed_rid"] = rid
            src_rect = blip_fill.find(qn("a", "srcRect")) if blip_fill is not None else None
            crop = {"l": 0, "t": 0, "r": 0, "b": 0}
            if src_rect is not None:
                for k in crop:
                    try:
                        crop[k] = int(src_rect.get(k, "0"))
                    except ValueError:
                        pass
            sh["crop"] = crop
            rels = {r["id"]: r for r in parse_rels(pkg, source_part)}
            rel = rels.get(rid or "")
            image_part = rel.get("part") if rel else None
            sh["image_part"] = image_part
            if image_part and pkg.has(image_part):
                info = image_info(pkg.get(image_part))
                sh["image_info"] = info
                sh["image_bytes"] = len(pkg.get(image_part))
            shapes.append(sh)
        elif tag == "graphicFrame":
            sh = _shape_base(node, "graphicFrame", theme, color_map)
            xfrm = node.find(qn("p", "xfrm"))
            sh["_geom"] = _read_xfrm(xfrm)
            gd = node.find(".//" + qn("a", "graphicData"))
            if gd is not None:
                tbl = gd.find(qn("a", "tbl"))
                if tbl is not None:
                    sh["graphic_kind"] = "table"
                    grid_cols = []
                    tbl_grid = tbl.find(qn("a", "tblGrid"))
                    if tbl_grid is not None:
                        for col in tbl_grid.findall(qn("a", "gridCol")):
                            grid_cols.append(_int_attr(col, "w") or 0)
                    rows_out = []
                    for tr in tbl.findall(qn("a", "tr")):
                        row_h = _int_attr(tr, "h") or 0
                        cells = []
                        for tc in tr.findall(qn("a", "tc")):
                            paras = _parse_paragraphs(tc.find(qn("a", "txBody")), theme_colors, color_map)
                            tc_pr = tc.find(qn("a", "tcPr"))
                            cells.append({
                                "text": "\n".join(p["text"] for p in paras),
                                "paragraphs": paras,
                                "fill_color": solid_fill_color(tc_pr, theme_colors, color_map),
                                "row_span": _int_attr(tc, "rowSpan") or 1,
                                "grid_span": _int_attr(tc, "gridSpan") or 1,
                                "h_merge": tc.get("hMerge") in ("1", "true"),
                                "v_merge": tc.get("vMerge") in ("1", "true"),
                            })
                        rows_out.append({"height_emu": row_h, "cells": cells})
                    sh["table"] = {"columns_emu": grid_cols, "rows": rows_out}
                    all_paras = [p for r in rows_out for c in r["cells"] for p in c["paragraphs"]]
                    sh["paragraphs"] = all_paras
                    sh["text"] = "\n".join(c["text"] for r in rows_out for c in r["cells"])
                else:
                    sh["graphic_kind"] = "other"
                    chart = gd.find("{http://schemas.openxmlformats.org/drawingml/2006/chart}chart")
                    if chart is not None:
                        sh["chart_rid"] = chart.get(qn("r", "id"))
                        sh["graphic_kind"] = "chart"
                        crels = {r["id"]: r for r in parse_rels(pkg, source_part)}
                        crel = crels.get(sh["chart_rid"] or "")
                        sh["chart_part"] = crel.get("part") if crel else None
                        sh["chart"] = _chart_summary(pkg, sh.get("chart_part"))
                    sh["paragraphs"] = []
                    sh["text"] = ""
            shapes.append(sh)
        elif tag == "grpSp":
            gs = _shape_base(node, "grpSp", theme, color_map)
            grp_pr = node.find(qn("p", "grpSpPr"))
            gs["_geom"] = _read_xfrm(grp_pr.find(qn("a", "xfrm"))) if grp_pr is not None else None
            gs["children"] = _parse_shapes(node, pkg, theme, color_map, source_part, prefix + str(gs.get("id") or "group"))
            gs["text"] = "\n".join(c.get("text", "") for c in gs["children"] if c.get("text"))
            gs["paragraphs"] = []
            shapes.append(gs)
        # cxnSp, contentPart, etc. are intentionally ignored for slide-body analysis.
    return shapes


def _chart_summary(pkg: Package, part: Optional[str]) -> Optional[Dict[str, Any]]:
    """Read cached values/titles from an OOXML chart without changing it."""
    if not part or not pkg.has(part):
        return None
    try:
        root = parse_xml(pkg.get(part))
    except Exception:
        return {"part": part, "error": "unreadable"}
    cns = "{http://schemas.openxmlformats.org/drawingml/2006/chart}"
    def vals(path: str) -> List[str]:
        out: List[str] = []
        for node in root.iter(cns + path):
            if node.text is not None and node.text.strip():
                out.append(node.text.strip())
        return out
    def point_texts(parent: Optional[ET.Element]) -> List[str]:
        if parent is None:
            return []
        pts = list(parent.iter(cns + "pt"))
        if pts:
            out: List[str] = []
            for pt in pts:
                v = pt.find(cns + "v")
                if v is not None and v.text is not None:
                    out.append(v.text)
            return out
        return [(v.text or "") for v in parent.iter(cns + "v") if v.text is not None]
    title_node = root.find(".//" + cns + "title")
    title = "".join((t.text or "") for t in title_node.iter(qn("a", "t"))) if title_node is not None else ""
    types = []
    for node in root.iter():
        tag = local_name(node.tag)
        if tag.endswith("Chart") and tag not in ("chartSpace",) and tag not in types:
            types.append(tag)
    series = []
    for ser in root.iter(cns + "ser"):
        name = ""
        tx = ser.find(cns + "tx")
        if tx is not None:
            name = "".join((v.text or "") for v in tx.iter(cns + "v"))
        cats = []
        cat = ser.find(cns + "cat")
        if cat is not None:
            cats = point_texts(cat)
        values = []
        val = ser.find(cns + "val")
        if val is not None:
            values = point_texts(val)
        xvals = []
        xval = ser.find(cns + "xVal")
        if xval is not None:
            xvals = point_texts(xval)
        yvals = []
        yval = ser.find(cns + "yVal")
        if yval is not None:
            yvals = point_texts(yval)
        series.append({"name": name, "categories": cats, "values": values, "x_values": xvals, "y_values": yvals})
    return {"part": part, "title": title, "chart_types": types, "series": series}


def _infer_layout_role(layout: Dict[str, Any]) -> str:
    ltype = (layout.get("layout_type") or "").lower()
    phs = layout.get("placeholders", [])
    types = [p.get("type") for p in phs]
    if any((p.get("ph", {}).get("orient") == "vert") for p in phs):
        # Vertical-text layouts should not be chosen accidentally by role.
        return "vertical"
    has_title = any(t in ("title", "ctrTitle") for t in types)
    has_sub = "subTitle" in types
    bodies = [p for p in phs if p.get("type") in ("body", "obj")]
    has_pic = any(t == "pic" for t in types)
    if ltype == "title" or (has_title and has_sub and len(bodies) <= 1):
        return "cover"
    if ltype in ("sechead", "sectionheader"):
        return "section"
    if has_title and len(bodies) >= 2:
        return "two_column"
    if has_title and has_pic:
        return "picture"
    if has_title and len(bodies) == 1:
        b = bodies[0]
        bt = b.get("type")
        if bt == "obj":
            return "title_and_content"
        return "title_and_content"
    if has_title and not bodies:
        return "title_only"
    if not has_title and not bodies:
        return "blank"
    return "content_with_caption" if has_title else "other"


def _resolve_inherited_ph(ph: Dict[str, Any], layout_ph: Optional[Dict[str, Any]],
                          master_ph: Optional[Dict[str, Any]]) -> Dict[str, Any]:
    out: Dict[str, Any] = {"ph": ph}
    geom = None
    source = None
    style: Dict[int, Dict[str, Any]] = {}
    body_pr: Dict[str, Any] = {}
    if layout_ph:
        if layout_ph.get("_geom"):
            geom, source = layout_ph["_geom"], "layout"
        style = {int(k): dict(v) for k, v in layout_ph.get("style_levels", {}).items()}
        body_pr = dict(layout_ph.get("body_pr", {}))
    if geom is None and master_ph and master_ph.get("_geom"):
        geom, source = master_ph["_geom"], "master"
    if not body_pr and master_ph:
        body_pr = dict(master_ph.get("body_pr", {}))
    out["geom"] = _geom_dict(geom, source) if geom else None
    out["style_levels"] = style
    out["body_pr"] = body_pr
    return out


def _notes_text(pkg: Package, notes_part: Optional[str]) -> str:
    if not notes_part or not pkg.has(notes_part):
        return ""
    try:
        root = parse_xml(pkg.get(notes_part))
    except Exception:
        return ""
    # The notes body placeholder is type="body"; fall back to all text.
    body_texts: List[str] = []
    all_texts: List[str] = []
    for sp in root.findall(".//" + qn("p", "sp")):
        tx = sp.find(qn("p", "txBody"))
        if tx is None:
            continue
        paras = ["".join(t.text or "" for t in p.iter(qn("a", "t")))
                 for p in tx.findall(qn("a", "p"))]
        joined = "\n".join(x for x in paras if x)
        if not joined:
            continue
        all_texts.append(joined)
        ph = _ph_from_nv(sp.find(qn("p", "nvSpPr")))
        if ph and ph.get("type") == "body":
            body_texts.append(joined)
    return "\n".join(body_texts) if body_texts else "\n".join(all_texts)


def _effective_font_report(installed: Optional[set[str]], fonts: Dict[str, str]) -> List[Dict[str, Any]]:
    rows: List[Dict[str, Any]] = []
    for role, font in fonts.items():
        rows.append({"role": role, "font": font, "installed": font_in_set(font, installed)})
    return rows


def audit_pptx(path: str, include_fonts: bool = True) -> Dict[str, Any]:
    """Return a detailed JSON-serializable audit dictionary for a PPTX file."""
    abs_path = os.path.abspath(path)
    audit: Dict[str, Any] = {
        "schema": "pptkit.audit.v1",
        "file": os.path.basename(abs_path),
        "size_bytes": os.path.getsize(abs_path) if os.path.exists(abs_path) else None,
        "sha256": sha256_file(abs_path) if os.path.exists(abs_path) else None,
        "issues": [],
    }
    try:
        pkg = Package(abs_path)
    except Exception as exc:
        audit["issues"].append({"severity": "error", "code": "package_unreadable", "message": str(exc)})
        return audit
    audit["zip_ok"] = pkg.corrupt_member is None
    if pkg.corrupt_member is not None:
        audit["issues"].append({"severity": "error", "code": "zip_crc", "message": "Corrupt ZIP member: " + pkg.corrupt_member})
    audit["parts_count"] = len(pkg.names())
    if not pkg.has("ppt/presentation.xml"):
        audit["issues"].append({"severity": "error", "code": "not_presentation", "message": "ppt/presentation.xml missing"})
        return audit
    pres_part = "ppt/presentation.xml"
    pres_root = parse_xml(pkg.get(pres_part))
    pres_rels = parse_rels(pkg, pres_part)
    rel_by_id = {r["id"]: r for r in pres_rels}
    sld_sz = pres_root.find(qn("p", "sldSz"))
    cx = _int_attr(sld_sz, "cx") or 9144000
    cy = _int_attr(sld_sz, "cy") or 6858000
    audit["slide_size"] = {
        "cx_emu": cx, "cy_emu": cy, "width_in": emu_to_in(cx), "height_in": emu_to_in(cy),
        "aspect_ratio": round(cx / cy, 6) if cy else None,
        "preset_type": sld_sz.get("type") if sld_sz is not None else None,
    }
    audit["notes_size"] = _attrs(pres_root.find(qn("p", "notesSz")))
    installed: Optional[set[str]] = None
    font_method = "skipped"
    if include_fonts:
        installed, font_method = list_installed_fonts()
    audit["installed_fonts"] = {"method": font_method, "count": len(installed) if installed else None}

    # Masters in presentation order.
    masters: List[Dict[str, Any]] = []
    master_by_part: Dict[str, Dict[str, Any]] = {}
    sld_master_ids = pres_root.find(qn("p", "sldMasterIdLst"))
    if sld_master_ids is not None:
        for mid in sld_master_ids.findall(qn("p", "sldMasterId")):
            rid = mid.get(qn("r", "id"))
            rel = rel_by_id.get(rid or "")
            part = rel.get("part") if rel else None
            if not part or not pkg.has(part):
                audit["issues"].append({"severity": "error", "code": "master_missing",
                                        "message": "Master relationship does not resolve: " + str(rid)})
                continue
            try:
                root = parse_xml(pkg.get(part))
            except Exception as exc:
                audit["issues"].append({"severity": "error", "code": "master_xml", "message": str(exc)})
                continue
            m_rels = parse_rels(pkg, part)
            theme_part = next((r["part"] for r in m_rels if r["type"] == RT_THEME and r["part"]), None)
            theme = _theme_info(pkg, theme_part)
            clr_map_node = root.find(qn("p", "clrMap"))
            color_map = _attrs(clr_map_node) or {
                "bg1": "lt1", "tx1": "dk1", "bg2": "lt2", "tx2": "dk2"
            }
            tx_styles = _parse_tx_styles(root, theme.get("colors", {}), color_map)
            sp_tree = root.find(".//" + qn("p", "cSld") + "/" + qn("p", "spTree"))
            raw_master_shapes = _parse_shapes(sp_tree, pkg, theme, color_map, part)
            master_phs = []
            for sh in raw_master_shapes:
                if not sh.get("ph"):
                    continue
                ph = sh["ph"]
                master_phs.append({
                    "ph": ph, "key": ph["key"], "type": ph["type"], "idx": ph["idx"],
                    "name": sh["name"], "shape_kind": sh["shape_kind"],
                    "_geom": sh.get("_geom"), "body_pr": sh.get("body_pr", {}),
                    "text": short_text(sh.get("text", ""), 160),
                })
            master = {
                "index": len(masters), "part": part, "name": root.find(qn("p", "cSld")).get("name") if root.find(qn("p", "cSld")) is not None else "",
                "theme": theme, "color_map": color_map, "tx_styles": tx_styles,
                "placeholders": master_phs, "layouts": [],
                "non_placeholder_shape_count": sum(1 for s in raw_master_shapes if not s.get("ph")),
                "font_availability": _effective_font_report(
                    installed, {**{k: v for k, v in theme.get("fonts", {}).items() if v},
                                **theme.get("script_fonts", {})}
                ),
            }
            masters.append(master)
            master_by_part[part] = master

    # Layouts in master relationship order.
    layouts: List[Dict[str, Any]] = []
    layout_by_part: Dict[str, Dict[str, Any]] = {}
    for master in masters:
        part = master["part"]
        m_rels = parse_rels(pkg, part)
        for rel in m_rels:
            if rel["type"] != RT_LAYOUT or not rel["part"] or not pkg.has(rel["part"]):
                continue
            lpart = rel["part"]
            try:
                root = parse_xml(pkg.get(lpart))
            except Exception as exc:
                audit["issues"].append({"severity": "error", "code": "layout_xml", "message": str(exc)})
                continue
            theme = master["theme"]
            color_map = master["color_map"]
            csld = root.find(qn("p", "cSld"))
            sp_tree = csld.find(qn("p", "spTree")) if csld is not None else None
            raw_layout_shapes = _parse_shapes(sp_tree, pkg, theme, color_map, lpart)
            phs: List[Dict[str, Any]] = []
            for sh in raw_layout_shapes:
                if not sh.get("ph"):
                    continue
                ph = sh["ph"]
                ptype = ph["type"]
                master_ph = _match_placeholder(ph, master["placeholders"])
                # Choose master text style family by semantic type.
                if ptype in ("title", "ctrTitle"):
                    base_levels = master["tx_styles"].get("titleStyle", {})
                elif ptype in ("body", "obj", "subTitle"):
                    base_levels = master["tx_styles"].get("bodyStyle", {})
                else:
                    base_levels = master["tx_styles"].get("otherStyle", {})
                own_levels = {int(k): dict(v) for k, v in sh.get("lst_style", {}).items()}
                style_levels = _merge_levels(base_levels, own_levels)
                # Layout sample run properties provide another real formatting layer.
                for para in sh.get("paragraphs", []):
                    lvl = int(para.get("level", 0))
                    p_props = para.get("props", {})
                    for k in ("size_pt", "b", "i", "color", "font", "ea_font"):
                        if p_props.get(k) is not None:
                            style_levels.setdefault(lvl, {})[k] = p_props[k]
                own_geom = sh.get("_geom")
                geom_source = "layout" if own_geom else None
                mgeom = master_ph.get("_geom") if master_ph else None
                geom = own_geom or mgeom
                if geom and not own_geom:
                    geom_source = "master"
                body_pr = dict(sh.get("body_pr") or {})
                if not body_pr and master_ph:
                    body_pr = dict(master_ph.get("body_pr") or {})
                entry = {
                    "ph": ph, "key": ph["key"], "type": ptype, "idx": ph["idx"],
                    "name": sh["name"], "shape_kind": sh["shape_kind"], "lst_style": own_levels,
                    "style_levels": style_levels, "body_pr": body_pr,
                    "sample_text": short_text(sh.get("text", ""), 220),
                    "_geom": geom, "geom_source": geom_source,
                    "geom": _geom_dict(geom, geom_source or "none") if geom else None,
                }
                phs.append(entry)
            layout = {
                "index": len(layouts), "part": lpart, "name": (csld.get("name") if csld is not None else "") or "",
                "layout_type": root.get("type") or "", "preserve": root.get("preserve"),
                "show_master_shapes": root.get("showMasterSp"),
                "master_part": master["part"], "master_index": master["index"],
                "placeholders": phs,
                "non_placeholder_sample_shapes": [
                    {"name": s["name"], "kind": s["shape_kind"], "text": short_text(s.get("text", ""), 120)}
                    for s in raw_layout_shapes if not s.get("ph")
                ],
            }
            layout["suggested_role"] = _infer_layout_role(layout)
            layouts.append(layout)
            layout_by_part[lpart] = layout
            master["layouts"].append({"index": layout["index"], "part": lpart, "name": layout["name"]})

    audit["masters"] = masters
    audit["layouts"] = layouts

    # Slides in presentation order.
    slides: List[Dict[str, Any]] = []
    sld_ids = pres_root.find(qn("p", "sldIdLst"))
    if sld_ids is not None:
        for sld_id in sld_ids.findall(qn("p", "sldId")):
            rid = sld_id.get(qn("r", "id"))
            rel = rel_by_id.get(rid or "")
            part = rel.get("part") if rel else None
            number = len(slides) + 1
            if not part or not pkg.has(part):
                audit["issues"].append({"severity": "error", "code": "slide_missing",
                                        "message": "Slide relationship does not resolve: " + str(rid)})
                continue
            try:
                root = parse_xml(pkg.get(part))
            except Exception as exc:
                audit["issues"].append({"severity": "error", "code": "slide_xml", "message": str(exc)})
                continue
            srels = parse_rels(pkg, part)
            layout_rel = next((r for r in srels if r["type"] == RT_LAYOUT), None)
            notes_rel = next((r for r in srels if r["type"] == RT_NOTES and r["part"]), None)
            lpart = layout_rel.get("part") if layout_rel else None
            layout = layout_by_part.get(lpart or "")
            if layout is None:
                audit["issues"].append({"severity": "error", "code": "slide_layout_missing",
                                        "message": "Slide %d has no resolvable layout" % number})
                theme = {"colors": {}, "fonts": {}}
                color_map = {}
                master = None
            else:
                master = masters[layout["master_index"]]
                theme = master["theme"]
                color_map = master["color_map"]
            sp_tree = root.find(".//" + qn("p", "cSld") + "/" + qn("p", "spTree"))
            raw_shapes = _parse_shapes(sp_tree, pkg, theme, color_map, part)
            shapes_out: List[Dict[str, Any]] = []
            z = 0
            for sh in raw_shapes:
                z += 1
                sh_out = {k: v for k, v in sh.items() if not k.startswith("_")}
                sh_out["z_order"] = z
                if sh.get("ph") and layout is not None:
                    lph = _match_placeholder(sh["ph"], layout["placeholders"])
                    m_ph = None
                    if master is not None and lph:
                        m_ph = _match_placeholder(lph["ph"], master["placeholders"])
                    resolved = _resolve_inherited_ph(sh["ph"], lph, m_ph)
                    if sh.get("_geom"):
                        sh_out["geom"] = _geom_dict(sh["_geom"], "explicit")
                    else:
                        sh_out["geom"] = resolved["geom"]
                    sh_out["layout_placeholder_key"] = lph["key"] if lph else None
                    sh_out["style_levels"] = resolved["style_levels"]
                    sh_out["resolved_body_pr"] = {**resolved.get("body_pr", {}), **sh.get("body_pr", {})}
                else:
                    sh_out["geom"] = _geom_dict(sh.get("_geom"), "explicit") if sh.get("_geom") else None
                    sh_out["style_levels"] = {int(k): dict(v) for k, v in sh.get("lst_style", {}).items()}
                    sh_out["resolved_body_pr"] = sh.get("body_pr", {})
                # Semantic role for linter and reports.
                pt = (sh.get("ph") or {}).get("type") if sh.get("ph") else None
                if pt in ("title", "ctrTitle"):
                    sh_out["role"] = "title"
                elif pt == "subTitle":
                    sh_out["role"] = "subtitle"
                elif pt == "sldNum":
                    sh_out["role"] = "slide_number"
                elif pt == "ftr":
                    sh_out["role"] = "footer"
                elif pt in ("dt", "hdr"):
                    sh_out["role"] = pt
                elif pt in ("body", "obj"):
                    sh_out["role"] = "body"
                elif sh["shape_kind"] == "pic":
                    sh_out["role"] = "picture"
                elif sh["shape_kind"] == "graphicFrame" and sh.get("graphic_kind") == "table":
                    sh_out["role"] = "table"
                else:
                    if (not sh.get("ph") and sh["shape_kind"] == "sp" and sh.get("text")
                            and str(sh.get("name") or "").lower().startswith("fallback title")):
                        # Builder-authored fallback title for a layout that has no
                        # title placeholder remains a real editable text shape and
                        # must satisfy semantic title completeness checks.
                        sh_out["role"] = "title"
                    else:
                        sh_out["role"] = "textbox" if sh.get("text") else "shape"
                # Picture aspect/crop diagnostics.
                if sh["shape_kind"] == "pic":
                    geom_emu = (sh_out.get("geom") or {}).get("emu")
                    info = sh.get("image_info")
                    if geom_emu and info and info.get("width") and info.get("height"):
                        crop = sh.get("crop", {})
                        vis_w = max(1, 100000 - crop.get("l", 0) - crop.get("r", 0))
                        vis_h = max(1, 100000 - crop.get("t", 0) - crop.get("b", 0))
                        iw, ih = info["width"], info["height"]
                        box_ar = geom_emu["w"] / geom_emu["h"] if geom_emu["h"] else 0
                        visible_img_ar = (iw * vis_w) / (ih * vis_h) if ih and vis_h else 0
                        err = abs(box_ar / visible_img_ar - 1.0) if visible_img_ar else None
                        sh_out["aspect_check"] = {
                            "box_aspect": round(box_ar, 6), "visible_image_aspect": round(visible_img_ar, 6),
                            "relative_error": round(err, 6) if err is not None else None,
                            "assessment": "proportional" if err is not None and err <= 0.02 else "distorted",
                        }
                        frac = [emu * 100000 // max(1, iw if i in ("l", "r") else ih) for i, emu in
                                [("l", geom_emu["w"]), ("r", geom_emu["w"]), ("t", geom_emu["h"]), ("b", geom_emu["h"])]]
                        sh_out["display_pixels_approx"] = [
                            max(1, round(geom_emu["w"] / EMU_PER_INCH * 96)),
                            max(1, round(geom_emu["h"] / EMU_PER_INCH * 96)),
                        ]
                shapes_out.append(sh_out)
            notes_text = _notes_text(pkg, notes_rel.get("part") if notes_rel else None)
            title_text = "\n".join(s.get("text", "") for s in shapes_out if s.get("role") == "title" and s.get("text"))
            body_text = "\n".join(s.get("text", "") for s in shapes_out
                                  if s.get("role") not in ("title", "slide_number", "footer", "dt", "hdr") and s.get("text"))
            slides.append({
                "number": number, "part": part, "rId": rid, "slide_id": _int_attr(sld_id, "id"),
                "hidden": (root.get("show") in ("0", "false")) if root.get("show") is not None else False,
                "layout_part": lpart, "layout_name": layout["name"] if layout else None,
                "layout_index": layout["index"] if layout else None,
                "master_part": layout["master_part"] if layout else None,
                "shapes": shapes_out,
                "title": title_text,
                "body_text": body_text,
                "notes_part": notes_rel.get("part") if notes_rel else None,
                "notes": notes_text,
                "pictures": [s for s in shapes_out if s.get("shape_kind") == "pic"],
                "tables": [s for s in shapes_out if s.get("graphic_kind") == "table"],
                "charts": [s for s in shapes_out if s.get("graphic_kind") == "chart"],
            })
    audit["slides"] = slides

    media = []
    for name in pkg.names():
        if name.startswith("ppt/media/") and not name.endswith("/"):
            data = pkg.get(name)
            info = image_info(data) or {}
            media.append({"part": name, "bytes": len(data), **info})
    audit["media"] = media
    audit["summary"] = {
        "master_count": len(masters), "layout_count": len(layouts), "slide_count": len(slides),
        "notes_count": sum(1 for s in slides if s.get("notes_part")),
        "picture_count": sum(len(s["pictures"]) for s in slides),
        "table_count": sum(len(s["tables"]) for s in slides),
        "chart_count": sum(len(s.get("charts") or []) for s in slides),
        "layouts_used": sorted({s.get("layout_name") or "" for s in slides}),
        "title_missing_slides": [s["number"] for s in slides if not s["title"].strip()],
        "notes_empty_slides": [s["number"] for s in slides if not s["notes"].strip()],
        "distorted_picture_slides": [
            s["number"] for s in slides if any(p.get("aspect_check", {}).get("assessment") == "distorted" for p in s["pictures"])
        ],
    }
    return audit


def audit_to_markdown(a: Dict[str, Any], title: str = "PPTX audit") -> str:
    lines: List[str] = ["# %s: `%s`" % (title, a.get("file", "?")), ""]
    if a.get("sha256"):
        lines.append("- SHA-256: `%s` · %s bytes · %s package parts" % (a["sha256"], a.get("size_bytes"), a.get("parts_count")))
    ss = a.get("slide_size") or {}
    if ss:
        lines.append("- Slide size: %.4f × %.4f in (%s × %s EMU), aspect %.4f" %
                     (ss.get("width_in") or 0, ss.get("height_in") or 0, ss.get("cx_emu"), ss.get("cy_emu"), ss.get("aspect_ratio") or 0))
    lines.append("- Summary: " + ", ".join("%s=%s" % (k, v) for k, v in (a.get("summary") or {}).items() if not isinstance(v, list)))
    if a.get("issues"):
        lines += ["", "## Package issues"]
        for it in a["issues"]:
            lines.append("- **%s** `%s`: %s" % (it.get("severity"), it.get("code"), it.get("message")))
    lines += ["", "## Masters and themes"]
    for m in a.get("masters", []):
        th = m.get("theme", {})
        lines.append("### Master %d · `%s` · %s" % (m["index"], m.get("name") or "(unnamed)", m["part"]))
        lines.append("- Theme `%s`; colors: %s" % (th.get("part"), ", ".join("%s=%s" % (k, v) for k, v in th.get("colors", {}).items())))
        all_fonts = {**{k: v for k, v in th.get("fonts", {}).items() if v}, **th.get("script_fonts", {})}
        lines.append("- Theme fonts: %s" % ", ".join("%s=%s" % (k, v) for k, v in all_fonts.items()))
        if m.get("font_availability"):
            lines.append("- Local availability: " + ", ".join("%s=%s" % (r["role"], r["installed"]) for r in m["font_availability"]))
        if m.get("tx_styles"):
            for key, levels in m["tx_styles"].items():
                summary = []
                for lvl in sorted(levels)[:3]:
                    p = levels[lvl]
                    summary.append("L%d(sz=%s%s%s)" % (lvl + 1, p.get("size_pt", "inherit"),
                                                        ",b=" + str(p["b"]) if p.get("b") is not None else "",
                                                        ",color=" + str(p["color"]) if p.get("color") else ""))
                lines.append("- `%s`: %s" % (key, "; ".join(summary)))
    lines += ["", "## Layouts (select by exact **name** in deck spec)", "",
              "| idx | layout name | role suggestion | placeholders: key/type [x,y,w,h in] |", "|---:|---|---|---|"]
    for l in a.get("layouts", []):
        phs = []
        for p in l.get("placeholders", []):
            g = p.get("geom") or {}
            gs = "%.2f,%.2f,%.2f,%.2f" % (g.get("x_in", 0), g.get("y_in", 0), g.get("w_in", 0), g.get("h_in", 0)) if g else "inherit/none"
            sizes = p.get("style_levels", {}).get(0, {}).get("size_pt")
            phs.append("`%s`/%s [%s]%s" % (p["key"], p["type"], gs, " sz0=%s" % sizes if sizes else ""))
        lines.append("| %d | %s | %s | %s |" % (l["index"], l["name"].replace("|", "/"), l.get("suggested_role"), "<br>".join(phs).replace("|", "/")))
    lines += ["", "## Slides"]
    if not a.get("slides"):
        lines.append("(No slides)")
    for s in a.get("slides", []):
        lines.append("")
        lines.append("### Slide %d · layout “%s” · master `%s`%s" % (s["number"], s.get("layout_name"), s.get("master_part"), " · HIDDEN" if s.get("hidden") else ""))
        for sh in s.get("shapes", []):
            g = sh.get("geom") or {}
            gs = "%.2f,%.2f,%.2f,%.2f" % (g.get("x_in", 0), g.get("y_in", 0), g.get("w_in", 0), g.get("h_in", 0)) if g else "no-geom"
            role = sh.get("role") or sh.get("shape_kind")
            key = (" key=`%s`" % sh["ph"]["key"]) if sh.get("ph") else ""
            src = (" (%s)" % g.get("source")) if g.get("source") else ""
            if sh.get("shape_kind") == "pic":
                info = sh.get("image_info") or {}
                ac = sh.get("aspect_check") or {}
                lines.append("- id=%s **%s**%s%s [%s] image `%s` %s×%s; crop=%s; aspect=%s" % (
                    sh.get("id"), sh.get("name"), key, src, gs, sh.get("image_part"), info.get("width"), info.get("height"),
                    sh.get("crop"), ac.get("assessment")))
            elif sh.get("graphic_kind") == "table":
                tbl = sh.get("table", {})
                rows = [" | ".join(c.get("text", "").replace("\n", " / ") for c in r.get("cells", [])) for r in tbl.get("rows", [])]
                lines.append("- id=%s **table** [%s] rows=%d: %s" % (sh.get("id"), gs, len(rows), short_text(" || ".join(rows), 700)))
            elif sh.get("graphic_kind") == "chart":
                ch = sh.get("chart") or {}
                ser_txt = "; ".join("%s: %s" % (x.get("name") or "series", short_text(str(x.get("values") or x.get("y_values") or []), 160))
                                    for x in (ch.get("series") or [])[:4])
                lines.append("- id=%s **native chart** [%s] part=`%s` types=%s title=%r series=[%s]" % (
                    sh.get("id"), gs, sh.get("chart_part"), ch.get("chart_types"), ch.get("title"), ser_txt))
            elif sh.get("shape_kind") in ("sp", "textbox"):
                txt = short_text(sh.get("text", ""), 900) if sh.get("text") else "(decorative/empty)"
                lines.append("- id=%s %s%s%s [%s]: %s" % (sh.get("id"), role, key, src, gs, txt))
            elif sh.get("shape_kind") == "grpSp":
                lines.append("- id=%s **group** with %d children: %s" % (sh.get("id"), len(sh.get("children", [])), short_text(sh.get("text", ""), 500)))
        lines.append("- **Notes**: " + (short_text(s.get("notes", ""), 1200) if s.get("notes", "").strip() else "(EMPTY)"))
    return "\n".join(lines) + "\n"


def write_audit(path: str, out_base: str, title: str = "PPTX audit", include_fonts: bool = True) -> Tuple[str, str, Dict[str, Any]]:
    from pptkit_core import write_json
    a = audit_pptx(path, include_fonts=include_fonts)
    stem = os.path.splitext(os.path.basename(out_base))[0]
    out_dir = os.path.dirname(os.path.abspath(out_base))
    os.makedirs(out_dir, exist_ok=True)
    jp = os.path.join(out_dir, stem + ".audit.json")
    mp = os.path.join(out_dir, stem + ".audit.md")
    write_json(jp, a)
    with open(mp, "w", encoding="utf-8", newline="\n") as fh:
        fh.write(audit_to_markdown(a, title))
    return jp, mp, a
