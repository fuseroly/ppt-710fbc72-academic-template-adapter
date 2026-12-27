"""Verify that exported PDF/PNG artifacts correspond to the audited PPTX."""
from __future__ import annotations

import glob
import hashlib
import importlib
import os
import re
import shutil
import subprocess
import unicodedata
from typing import Any, Dict, List, Optional, Tuple

from pptkit_core import font_match_keys, png_stats, sha256_file, utc_now


def _norm(text: str) -> str:
    s = unicodedata.normalize("NFKC", text or "").casefold()
    return "".join(ch for ch in s if ch.isalnum())


def _pdf_with_pypdf(pdf: str) -> Optional[Dict[str, Any]]:
    try:
        pypdf = importlib.import_module("pypdf")
        reader = pypdf.PdfReader(pdf)
    except Exception:
        try:
            PyPDF2 = importlib.import_module("PyPDF2")
            reader = PyPDF2.PdfReader(pdf)
        except Exception:
            return None
    pages = []
    fonts_all: set[str] = set()
    for pg in reader.pages:
        try:
            text = pg.extract_text() or ""
        except Exception:
            text = ""
        w = h = None
        try:
            box = pg.mediabox
            w, h = float(box.width), float(box.height)
        except Exception:
            pass
        names = []
        try:
            res = pg.get("/Resources")
            if res is not None:
                res = res.get_object()
                fdict = res.get("/Font")
                if fdict is not None:
                    fdict = fdict.get_object()
                    for _, ref in fdict.items():
                        try:
                            fo = ref.get_object()
                            base = str(fo.get("/BaseFont") or "")
                            base = re.sub(r"^/[A-Z]{6}\+", "", base).lstrip("/")
                            if base:
                                names.append(base)
                                fonts_all.add(base)
                        except Exception:
                            pass
        except Exception:
            pass
        pages.append({"text": text, "chars": len(text.strip()), "width_pt": w, "height_pt": h,
                      "page_aspect_ratio": round(w / h, 6) if w and h else None, "fonts": sorted(set(names))})
    return {"extractor": "pypdf", "pages": pages, "pdf_fonts": sorted(fonts_all)}


def _pdf_with_poppler(pdf: str) -> Optional[Dict[str, Any]]:
    pdftotext = shutil.which("pdftotext")
    pdfinfo = shutil.which("pdfinfo")
    if not pdftotext:
        return None
    try:
        txt = subprocess.run([pdftotext, "-layout", pdf, "-"], capture_output=True, text=True, timeout=45)
        if txt.returncode != 0:
            return None
        raw_pages = txt.stdout.split("\f")
        if raw_pages and not raw_pages[-1].strip():
            raw_pages = raw_pages[:-1]
        count = None
        if pdfinfo:
            info = subprocess.run([pdfinfo, pdf], capture_output=True, text=True, timeout=20)
            m = re.search(r"^Pages:\s+(\d+)", info.stdout, re.M)
            if m:
                count = int(m.group(1))
            if count is not None and len(raw_pages) > count:
                raw_pages = raw_pages[:count]
        pages = [{"text": t, "chars": len(t.strip()), "width_pt": None, "height_pt": None,
                  "page_aspect_ratio": None, "fonts": []} for t in raw_pages]
        return {"extractor": "pdftotext", "pages": pages, "pdf_fonts": []}
    except Exception:
        return None


def _pdf_with_fitz(pdf: str) -> Optional[Dict[str, Any]]:
    try:
        try:
            fitz = importlib.import_module("fitz")
        except Exception:
            fitz = importlib.import_module("pymupdf")
    except Exception:
        return None
    try:
        doc = fitz.open(pdf)
        pages = []
        fonts_all: set[str] = set()
        for page in doc:
            text = page.get_text() or ""
            rect = page.rect
            fonts = []
            try:
                for f in page.get_fonts(full=True):
                    # tuple: xref, ext, type, basefont, name, encoding
                    base = str(f[3] or "")
                    base = re.sub(r"^[A-Z]{6}\+", "", base)
                    if base:
                        fonts.append(base)
                        fonts_all.add(base)
            except Exception:
                pass
            pages.append({"text": text, "chars": len(text.strip()), "width_pt": round(float(rect.width), 3),
                          "height_pt": round(float(rect.height), 3),
                          "page_aspect_ratio": round(float(rect.width) / float(rect.height), 6) if rect.height else None,
                          "fonts": sorted(set(fonts))})
        doc.close()
        return {"extractor": "PyMuPDF", "pages": pages, "pdf_fonts": sorted(fonts_all)}
    except Exception:
        return None


def inspect_pdf(pdf: str) -> Dict[str, Any]:
    if not os.path.isfile(pdf) or os.path.getsize(pdf) == 0:
        return {"available": False, "error": "PDF missing or empty"}
    with open(pdf, "rb") as fh:
        header = fh.read(8)
    out: Dict[str, Any] = {"available": True, "path": pdf, "sha256": sha256_file(pdf), "bytes": os.path.getsize(pdf),
                           "header": header.decode("ascii", "replace"), "valid_header": header.startswith(b"%PDF-")}
    parsed = _pdf_with_fitz(pdf) or _pdf_with_pypdf(pdf) or _pdf_with_poppler(pdf)
    if parsed is None:
        out.update({"pages": None, "extractor": None, "pdf_fonts": [], "pages_detail": []})
    else:
        out.update({"pages": len(parsed["pages"]), "extractor": parsed["extractor"], "pdf_fonts": parsed["pdf_fonts"],
                    "_pages_full": parsed["pages"]})
    return out


def verify_render(pptx: str, audit: Dict[str, Any], pdf: str, png_dir: str, language_hint: Optional[str] = None) -> Dict[str, Any]:
    slides = audit.get("slides") or []
    expected_pages = len(slides)
    warnings: List[str] = []
    pinfo = inspect_pdf(pdf)
    pdf_out: Dict[str, Any] = {}
    if not pinfo.get("available") or not pinfo.get("valid_header"):
        pdf_out = {"available": False, "error": pinfo.get("error", "Invalid or missing PDF")}
    else:
        pages = pinfo.get("pages")
        pages_match = (pages == expected_pages) if pages is not None else None
        details_out = []
        title_hits = 0
        checked = 0
        raw_pages = pinfo.get("_pages_full") or []
        for i, slide in enumerate(slides):
            page = raw_pages[i] if i < len(raw_pages) else None
            title = str(slide.get("title") or "")
            title_n = _norm(title)
            page_text = page["text"] if page else ""
            page_n = _norm(page_text)
            present = bool(title_n and title_n in page_n) if page else None
            coverage = None
            if page is not None and title_n:
                # Fraction of contiguous 4-char windows in title found in page.
                windows = [title_n[j:j + 4] for j in range(max(0, len(title_n) - 3))]
                if not windows:
                    coverage = 1.0 if title_n in page_n else 0.0
                else:
                    coverage = sum(1 for w in windows if w in page_n) / len(windows)
                checked += 1
                if presence_ok(coverage, present):
                    title_hits += 1
            details_out.append({
                "page": i + 1, "chars": page["chars"] if page else 0,
                "extracted_text_sha256": hashlib.sha256(page_text.encode("utf-8")).hexdigest() if page else None,
                "slide_title": title, "title_present_normalized": present,
                "title_window_coverage": round(coverage, 4) if coverage is not None else None,
                "page_aspect_ratio": page.get("page_aspect_ratio") if page else None,
            })
        ss = audit.get("slide_size") or {}
        expected_ar = ss.get("aspect_ratio")
        page_ars = [p.get("page_aspect_ratio") for p in raw_pages if p.get("page_aspect_ratio")]
        pdf_ar = page_ars[0] if page_ars else None
        aspect_ok = None
        if pdf_ar and expected_ar:
            aspect_ok = abs(pdf_ar / expected_ar - 1.0) <= 0.02
        lang = str(language_hint or "en").lower()
        relevant_scripts = set()
        if lang.startswith(("zh-hant", "zh-tw", "zh-hk", "zh-mo")):
            relevant_scripts.add("Hant")
        elif lang.startswith("zh"):
            relevant_scripts.add("Hans")
        elif lang.startswith("ja"):
            relevant_scripts.add("Jpan")
        elif lang.startswith("ko"):
            relevant_scripts.add("Hang")
        theme_fonts = []
        for m in audit.get("masters") or []:
            theme = m.get("theme") or {}
            for k, val in (theme.get("fonts") or {}).items():
                if val and val not in theme_fonts:
                    theme_fonts.append(val)
            for k, val in (theme.get("script_fonts") or {}).items():
                if any(k.endswith("_" + sc) for sc in relevant_scripts) and val and val not in theme_fonts:
                    theme_fonts.append(val)
        pdf_fonts = pinfo.get("pdf_fonts") or []
        seen, absent = [], []
        for tf in theme_fonts:
            # Generic theme placeholders and non-Latin family aliases are not directly comparable.
            if tf.startswith("+") or not tf:
                continue
            tf_clean = tf.strip()
            keys = [re.sub(r"[^a-z0-9]+", "", k.casefold()) for k in font_match_keys(tf_clean)]
            pdf_keys = [re.sub(r"[^a-z0-9]+", "", f.casefold()) for f in pdf_fonts]
            found = any((k and pk and (k in pk or pk in k)) for k in keys for pk in pdf_keys)
            (seen if found else absent).append(tf_clean)
        pdf_out = {
            "available": True, "sha256": pinfo["sha256"], "bytes": pinfo["bytes"], "valid_header": True,
            "pages": pages, "expected_pages": expected_pages, "pages_match": pages_match,
            "extractor": pinfo.get("extractor"), "page_aspect_ratio": pdf_ar,
            "slide_aspect_ratio": expected_ar, "aspect_ratio_match": aspect_ok,
            "pdf_fonts": pdf_fonts, "theme_fonts_requested": theme_fonts,
            "theme_fonts_seen_in_pdf": seen, "theme_fonts_not_seen_in_pdf": absent,
            "title_presence_checked": checked, "title_presence_normalized_hits": title_hits,
            "pages_detail": details_out,
        }
        if pages is None:
            warnings.append("PDF page count/text extraction unavailable in this Python environment; rely on PNG count and visual review.")
        elif not pages_match:
            warnings.append("PDF page count %s does not match slide count %d." % (pages, expected_pages))
        if checked and title_hits < checked:
            warnings.append("Normalized title presence matched %d/%d pages; inspect extraction/render for wrapped, outlined or substituted text." % (title_hits, checked))
        if aspect_ok is False:
            warnings.append("PDF page aspect differs from PPTX slide aspect by more than 2%.")
        if absent:
            warnings.append("Theme font(s) not observed by name in PDF (renderer substitution or unused text style): " + ", ".join(absent))
    png_out: Dict[str, Any] = {"available": False}
    if png_dir and os.path.isdir(png_dir):
        files = sorted(glob.glob(os.path.join(png_dir, "slide-*.png")))
        if not files:
            files = sorted(glob.glob(os.path.join(png_dir, "*.png")))
        pages_png = []
        for i, p in enumerate(files, 1):
            st = png_stats(p) or {}
            pages_png.append({"file": os.path.basename(p), "bytes": st.get("bytes", os.path.getsize(p)),
                              "sha256": st.get("sha256", sha256_file(p)), "width": st.get("width"), "height": st.get("height"),
                              "blank_heuristic": st.get("blank_heuristic")})
        png_out = {"available": bool(files), "count": len(files), "expected": expected_pages,
                   "count_match": len(files) == expected_pages, "files": pages_png}
        if files:
            low = [f["file"] for f in pages_png if f.get("width") and f["width"] < 640]
            blank = [f["file"] for f in pages_png if f.get("blank_heuristic")]
            if low:
                warnings.append("Low-resolution PNG previews (<640px wide): " + ", ".join(low))
            if blank:
                warnings.append("PNG blank-page heuristic flagged: " + ", ".join(blank))
        else:
            warnings.append("No PNG previews found in " + png_dir)
    else:
        warnings.append("PNG preview directory missing: " + str(png_dir))
    # Full structural verification requires an actual page count and aspect
    # check.  Header bytes or unreadable page count alone are not sufficient.
    pdf_struct_ok = bool(pdf_out.get("available") and pdf_out.get("pages") is not None and
                         pdf_out.get("pages_match") is True and pdf_out.get("aspect_ratio_match") is True)
    png_ok = bool(png_out.get("available") and png_out.get("count_match") and not any("blank-page" in w for w in warnings))
    if pdf_struct_ok and png_ok:
        status = "verified_pptx_pdf_png"
    elif pdf_struct_ok:
        status = "verified_pptx_pdf_only"
    elif png_ok:
        status = "verified_pptx_png_only"
    else:
        status = "render_verification_failed"
    return {
        "schema": "pptkit.render-verification.v1", "generated_at_utc": utc_now(),
        "status": status, "pptx_sha256": audit.get("sha256"),
        "pdf": {k: v for k, v in pdf_out.items() if not k.startswith("_")}, "png": png_out,
        "warnings": warnings,
        "checks": {
            "pdf_present_and_valid": bool(pdf_out.get("available")),
            "pdf_pages_match": pdf_out.get("pages_match"),
            "pdf_aspect_matches_template": pdf_out.get("aspect_ratio_match"),
            "pdf_title_text_presence_ratio": (round(pdf_out.get("title_presence_normalized_hits", 0) / pdf_out.get("title_presence_checked", 1), 4)
                                              if pdf_out.get("title_presence_checked") else None),
            "png_present": bool(png_out.get("available")),
            "png_count_matches": png_out.get("count_match"),
        },
        "limitations": [
            "PDF text extraction and title matching are automated consistency checks, not proof of visual fidelity. Inspect the rendered PNGs for clipping, overlap, and readability.",
            "PDF font names indicate embedding; they do not by themselves certify glyph-level font identity or every script fallback."
        ],
    }


def presence_ok(coverage: float, present: Optional[bool]) -> bool:
    if present:
        return True
    return coverage is not None and coverage >= 0.72


def verification_to_text(v: Dict[str, Any]) -> str:
    lines = ["PPTKIT VERIFY %s" % str(v.get("status", "")).upper()]
    pdf = v.get("pdf") or {}
    if pdf.get("available"):
        lines.append("PDF pages=%s/%s match=%s aspect_match=%s title_hits=%s/%s" %
                     (pdf.get("pages"), pdf.get("expected_pages"), pdf.get("pages_match"), pdf.get("aspect_ratio_match"),
                      pdf.get("title_presence_normalized_hits"), pdf.get("title_presence_checked")))
        lines.append("PDF fonts=%s" % ", ".join(pdf.get("pdf_fonts") or []))
    else:
        lines.append("PDF unavailable")
    png = v.get("png") or {}
    lines.append("PNG count=%s/%s available=%s" % (png.get("count"), png.get("expected"), png.get("available")))
    for w in v.get("warnings") or []:
        lines.append("WARN: " + w)
    return "\n".join(lines) + "\n"
