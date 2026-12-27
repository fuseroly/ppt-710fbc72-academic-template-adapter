"""Render PPTX to PDF and PDF to numbered PNG previews with honest provenance."""
from __future__ import annotations

import glob
import importlib
import os
import platform
import re
import shutil
import subprocess
import sys
import tempfile
import time
from typing import Any, Dict, List, Optional, Tuple

from pptkit_core import PPTKIT_VERSION, ensure_dir, sha256_file, utc_now, write_json


def _find_soffice() -> Optional[str]:
    override = os.environ.get("PPTKIT_SOFFICE")
    if override and os.path.isfile(override):
        return override
    names = ["soffice", "libreoffice"]
    if sys.platform.startswith("win"):
        names = ["soffice.exe", "libreoffice.exe"]
    for name in names:
        hit = shutil.which(name)
        if hit:
            return hit
    candidates = [
        r"C:\Program Files\LibreOffice\program\soffice.exe",
        r"C:\Program Files (x86)\LibreOffice\program\soffice.exe",
        "/Applications/LibreOffice.app/Contents/MacOS/soffice",
        "/usr/bin/libreoffice", "/usr/bin/soffice", "/usr/lib/libreoffice/program/soffice",
        "/usr/local/bin/soffice", "/snap/bin/libreoffice", "/opt/libreoffice/program/soffice",
    ]
    candidates += sorted(glob.glob("/opt/libreoffice*/program/soffice"))
    for p in candidates:
        if os.path.isfile(p):
            return p
    return None


def _run_cmd(cmd: List[str], timeout: int, env: Optional[Dict[str, str]] = None) -> Dict[str, Any]:
    start = time.time()
    try:
        proc = subprocess.run(cmd, capture_output=True, text=True, timeout=timeout, env=env)
        return {"command": cmd, "returncode": proc.returncode, "stdout": proc.stdout[-12000:],
                "stderr": proc.stderr[-12000:], "duration_seconds": round(time.time() - start, 3), "timed_out": False}
    except subprocess.TimeoutExpired as exc:
        def _txt(x: Any) -> str:
            if x is None:
                return ""
            if isinstance(x, bytes):
                return x.decode("utf-8", "replace")[-12000:]
            return str(x)[-12000:]
        return {"command": cmd, "returncode": None, "stdout": _txt(exc.stdout), "stderr": _txt(exc.stderr),
                "duration_seconds": round(time.time() - start, 3), "timed_out": True,
                "error": "timeout after %ss" % timeout}
    except Exception as exc:
        return {"command": cmd, "returncode": None, "stdout": "", "stderr": str(exc),
                "duration_seconds": round(time.time() - start, 3), "timed_out": False, "error": str(exc)}


def _render_libreoffice(pptx: str, pdf_path: str, work_dir: str, timeout: int) -> Dict[str, Any]:
    exe = _find_soffice()
    if not exe:
        return {"ok": False, "backend": "libreoffice", "error": "soffice/libreoffice not found on PATH or standard locations"}
    out_dir = tempfile.mkdtemp(prefix="pptkit-lo-out-", dir=work_dir)
    profile_dir = tempfile.mkdtemp(prefix="pptkit-lo-profile-", dir=work_dir)
    # LibreOffice wants a file URL for its isolated user profile.
    try:
        profile_uri = "file:///" + profile_dir.replace("\\", "/").lstrip("/")
        cmd = [exe, "-env:UserInstallation=" + profile_uri, "--headless", "--nologo", "--nodefault",
               "--nofirststartwizard", "--norestore", "--convert-to", "pdf:impress_pdf_Export", "--outdir", out_dir, pptx]
        run = _run_cmd(cmd, timeout)
        produced = os.path.join(out_dir, os.path.splitext(os.path.basename(pptx))[0] + ".pdf")
        ok = run.get("returncode") == 0 and os.path.isfile(produced) and os.path.getsize(produced) > 0
        if ok:
            ensure_dir(os.path.dirname(pdf_path))
            if os.path.exists(pdf_path):
                os.unlink(pdf_path)
            shutil.move(produced, pdf_path)
        ver = _run_cmd([exe, "--version"], 15)
        return {"ok": ok, "backend": "libreoffice", "executable": exe, "version": (ver.get("stdout") or ver.get("stderr") or "").strip(),
                "run": run, "error": None if ok else "LibreOffice did not produce a non-empty PDF"}
    finally:
        shutil.rmtree(out_dir, ignore_errors=True)
        shutil.rmtree(profile_dir, ignore_errors=True)


def _render_powerpoint_com(pptx: str, pdf_path: str, work_dir: str, timeout: int) -> Dict[str, Any]:
    ps = shutil.which("powershell.exe") or shutil.which("powershell")
    template = os.path.join(os.path.dirname(os.path.abspath(__file__)), "render_com_pdf.ps1.txt")
    if not ps or not os.path.isfile(template):
        return {"ok": False, "backend": "powerpoint-com", "error": "PowerShell or render_com_pdf.ps1.txt unavailable"}
    # Keep the shipped Skill resource in a conservative .txt form; materialize
    # the helper with a .ps1 suffix only in temporary runtime work.
    with open(template, "r", encoding="utf-8") as fh:
        helper_text = fh.read()
    script = os.path.join(work_dir, "pptkit_render_%d.ps1" % os.getpid())
    with open(script, "w", encoding="utf-8-sig", newline="\r\n") as fh:
        fh.write(helper_text)
    cmd = [ps, "-NoProfile", "-NonInteractive", "-ExecutionPolicy", "Bypass", "-File", script,
           "-InputPath", pptx, "-PdfPath", pdf_path]
    try:
        run = _run_cmd(cmd, timeout)
    finally:
        try:
            os.unlink(script)
        except OSError:
            pass
    ok = run.get("returncode") == 0 and os.path.isfile(pdf_path) and os.path.getsize(pdf_path) > 0
    version = None
    m = re.search(r"RENDERER_VERSION=([^\r\n]+)", run.get("stdout") or "")
    if m:
        version = m.group(1).strip()
    return {"ok": ok, "backend": "powerpoint-com", "executable": ps, "version": "PowerPoint " + version if version else None,
            "run": run, "error": None if ok else "PowerPoint COM export did not produce a non-empty PDF"}


def _normalize_png_names(out_dir: str, prefix: str, pages: int) -> List[str]:
    raw = sorted(glob.glob(os.path.join(out_dir, prefix + "*.png")))
    result = []
    width = max(2, len(str(pages)))
    for i, p in enumerate(raw, 1):
        dst = os.path.join(out_dir, "slide-%0*d.png" % (width, i))
        if os.path.abspath(p) != os.path.abspath(dst):
            os.replace(p, dst)
        result.append(dst)
    return result


def _rasterize_pdf(pdf_path: str, png_dir: str, work_dir: str, dpi: int, timeout: int,
                   prefix: str = "slide") -> Dict[str, Any]:
    ensure_dir(png_dir)
    for old in glob.glob(os.path.join(png_dir, prefix + "-*.png")):
        try:
            os.unlink(old)
        except OSError:
            pass
    # 1) PyMuPDF
    try:
        try:
            fitz = importlib.import_module("fitz")
        except Exception:
            fitz = importlib.import_module("pymupdf")
        doc = fitz.open(pdf_path)
        n = len(doc)
        for i, page in enumerate(doc, 1):
            pix = page.get_pixmap(dpi=dpi, alpha=False)
            out = os.path.join(png_dir, prefix + "-%02d.png" % i)
            pix.save(out)
        doc.close()
        if n:
            return {"ok": True, "backend": "PyMuPDF", "pages": n, "png_count": n, "dpi": dpi,
                    "files": sorted(glob.glob(os.path.join(png_dir, prefix + "-*.png")))}
    except Exception as exc_fitz:
        pass
    # 2) pypdfium2
    try:
        pdfium = importlib.import_module("pypdfium2")
        pdf = pdfium.PdfDocument(pdf_path)
        n = len(pdf)
        for i in range(n):
            page = pdf[i]
            bitmap = page.render(scale=dpi / 72.0)
            image = bitmap.to_pil()
            image.save(os.path.join(png_dir, prefix + "-%02d.png" % (i + 1)), "PNG")
        if n:
            return {"ok": True, "backend": "pypdfium2", "pages": n, "png_count": n, "dpi": dpi,
                    "files": sorted(glob.glob(os.path.join(png_dir, prefix + "-*.png")))}
    except Exception:
        pass
    # 3) Poppler pdftoppm
    exe = shutil.which("pdftoppm")
    if exe:
        tmp = tempfile.mkdtemp(prefix="pptkit-pdfium-", dir=work_dir)
        try:
            run = _run_cmd([exe, "-png", "-r", str(dpi), pdf_path, os.path.join(tmp, "page")], timeout)
            raw = sorted(glob.glob(os.path.join(tmp, "page*.png")))
            if run.get("returncode") == 0 and raw:
                for i, src in enumerate(raw, 1):
                    shutil.move(src, os.path.join(png_dir, prefix + "-%02d.png" % i))
                return {"ok": True, "backend": "pdftoppm", "pages": len(raw), "png_count": len(raw), "dpi": dpi,
                        "run": run, "files": sorted(glob.glob(os.path.join(png_dir, prefix + "-*.png")))}
        finally:
            shutil.rmtree(tmp, ignore_errors=True)
    # 4) MuPDF mutool
    exe = shutil.which("mutool")
    if exe:
        tmp = tempfile.mkdtemp(prefix="pptkit-mutool-", dir=work_dir)
        try:
            run = _run_cmd([exe, "draw", "-r", str(dpi), "-o", os.path.join(tmp, "page-%d.png"), pdf_path], timeout)
            raw = sorted(glob.glob(os.path.join(tmp, "page-*.png")))
            if run.get("returncode") == 0 and raw:
                for i, src in enumerate(raw, 1):
                    shutil.move(src, os.path.join(png_dir, prefix + "-%02d.png" % i))
                return {"ok": True, "backend": "mutool", "pages": len(raw), "png_count": len(raw), "dpi": dpi,
                        "run": run, "files": sorted(glob.glob(os.path.join(png_dir, prefix + "-*.png")))}
        finally:
            shutil.rmtree(tmp, ignore_errors=True)
    # 5) Ghostscript
    exe = shutil.which("gs") or shutil.which("gswin64c")
    if exe:
        tmp = tempfile.mkdtemp(prefix="pptkit-gs-", dir=work_dir)
        try:
            run = _run_cmd([exe, "-dSAFER", "-dBATCH", "-dNOPAUSE", "-sDEVICE=png16m", "-r%d" % dpi,
                            "-sOutputFile=" + os.path.join(tmp, "page-%03d.png"), pdf_path], timeout)
            raw = sorted(glob.glob(os.path.join(tmp, "page-*.png")))
            if run.get("returncode") == 0 and raw:
                for i, src in enumerate(raw, 1):
                    shutil.move(src, os.path.join(png_dir, prefix + "-%02d.png" % i))
                return {"ok": True, "backend": "ghostscript", "pages": len(raw), "png_count": len(raw), "dpi": dpi,
                        "run": run, "files": sorted(glob.glob(os.path.join(png_dir, prefix + "-*.png")))}
        finally:
            shutil.rmtree(tmp, ignore_errors=True)
    return {"ok": False, "backend": None, "error": "No PDF rasterizer available (tried PyMuPDF, pypdfium2, pdftoppm, mutool, ghostscript). Use the harness pdf-render-tool to create slide-01.png, slide-02.png, … from the exported PDF."}


def render_pptx(pptx: str, pdf_path: str, png_dir: str, manifest_path: Optional[str] = None,
                work_dir: Optional[str] = None, prefer: str = "auto", dpi: int = 120,
                timeout: int = 180) -> Dict[str, Any]:
    pptx = os.path.abspath(pptx)
    pdf_path = os.path.abspath(pdf_path)
    png_dir = os.path.abspath(png_dir)
    work_dir = ensure_dir(work_dir or os.path.join(os.path.dirname(pdf_path), ".pptkit_render_work"))
    ensure_dir(os.path.dirname(pdf_path))
    start = time.time()
    manifest: Dict[str, Any] = {
        "schema": "pptkit.render-manifest.v1", "generated_at_utc": utc_now(), "skill_version": PPTKIT_VERSION,
        "provenance_kind": "pptkit_executed",
        "input": {"path": pptx, "sha256": sha256_file(pptx) if os.path.exists(pptx) else None,
                  "bytes": os.path.getsize(pptx) if os.path.exists(pptx) else None},
        "pdf_requested": pdf_path, "png_dir": png_dir, "dpi": dpi,
        "platform": platform.platform(), "python": sys.version.split()[0],
        "status": "failed", "pdf": {}, "png": {}, "attempts": [], "warnings": [],
    }
    if not os.path.isfile(pptx):
        manifest["error"] = "Input PPTX does not exist"
        if manifest_path:
            write_json(manifest_path, manifest)
        return manifest
    order = []
    if prefer in ("auto", "libreoffice", "soffice"):
        order.append("libreoffice")
    if prefer in ("auto", "powerpoint", "com") or (prefer == "auto" and sys.platform.startswith("win")):
        order.append("powerpoint")
    if prefer in ("auto", "libreoffice", "soffice") and "libreoffice" not in order:
        order.insert(0, "libreoffice")
    # On Windows try installed PowerPoint first when LibreOffice is absent; on other systems LibreOffice first.
    if prefer == "auto":
        order = ["libreoffice", "powerpoint"]
    render_result = None
    for backend in order:
        if backend == "libreoffice":
            r = _render_libreoffice(pptx, pdf_path, work_dir, timeout)
        elif backend == "powerpoint":
            r = _render_powerpoint_com(pptx, pdf_path, work_dir, timeout)
        else:
            continue
        manifest["attempts"].append({k: v for k, v in r.items() if k not in ("run",)} | {"run": r.get("run")})
        if r.get("ok"):
            render_result = r
            break
        if prefer != "auto":
            break
    if render_result is None:
        manifest["error"] = "No available Office renderer succeeded. Tried: " + ", ".join(order)
        manifest["duration_seconds"] = round(time.time() - start, 3)
        if manifest_path:
            write_json(manifest_path, manifest)
        return manifest
    manifest["pdf_renderer"] = {k: v for k, v in render_result.items() if k != "run"}
    manifest["pdf_renderer"]["run"] = render_result.get("run")
    if os.path.isfile(pdf_path) and os.path.getsize(pdf_path) > 0:
        manifest["pdf"] = {"path": pdf_path, "sha256": sha256_file(pdf_path), "bytes": os.path.getsize(pdf_path),
                           "header": open(pdf_path, "rb").read(8).decode("ascii", "replace")}
    raster = _rasterize_pdf(pdf_path, png_dir, work_dir, dpi, max(30, timeout // 2))
    manifest["png"] = {k: v for k, v in raster.items() if k != "files"}
    if raster.get("ok"):
        manifest["png"]["files"] = [{"name": os.path.basename(p), "bytes": os.path.getsize(p), "sha256": sha256_file(p)}
                                    for p in raster.get("files", [])]
        manifest["status"] = "rendered_pdf_and_png"
    else:
        manifest["warnings"].append(raster.get("error") or "PNG rasterization unavailable")
        manifest["status"] = "rendered_pdf_only"
    manifest["duration_seconds"] = round(time.time() - start, 3)
    if manifest_path:
        write_json(manifest_path, manifest)
    return manifest


def render_to_text(m: Dict[str, Any]) -> str:
    lines = ["PPTKIT RENDER %s" % str(m.get("status", "failed")).upper()]
    if m.get("pdf_renderer"):
        lines.append("PDF backend: %s %s" % (m["pdf_renderer"].get("backend"), m["pdf_renderer"].get("version") or ""))
    if m.get("pdf"):
        lines.append("PDF: %s (%s bytes) sha256=%s" % (m["pdf"].get("path"), m["pdf"].get("bytes"), m["pdf"].get("sha256")))
    if m.get("png"):
        lines.append("PNG: backend=%s count=%s dpi=%s" % (m["png"].get("backend"), m["png"].get("png_count"), m["png"].get("dpi")))
    for w in m.get("warnings") or []:
        lines.append("WARN: " + str(w))
    if m.get("error"):
        lines.append("ERROR: " + str(m["error"]))
    return "\n".join(lines) + "\n"


def rasterize_pdf_pages(pdf: str, out_dir: str, work_dir: Optional[str] = None, dpi: int = 150,
                        prefix: str = "page", timeout: int = 180, manifest_path: Optional[str] = None) -> Dict[str, Any]:
    """Expose paper-PDF page rasterization for visual inspection/figure cropping."""
    pdf = os.path.abspath(pdf)
    out_dir = ensure_dir(out_dir)
    work_dir = ensure_dir(work_dir or os.path.join(out_dir, ".pptkit_pdf_work"))
    manifest: Dict[str, Any] = {
        "schema": "pptkit.pdf-pages.v1", "generated_at_utc": utc_now(), "skill_version": PPTKIT_VERSION,
        "input_pdf": pdf, "input_sha256": sha256_file(pdf) if os.path.isfile(pdf) else None,
        "out_dir": out_dir, "dpi": dpi, "prefix": prefix, "status": "failed", "pages": 0, "files": [],
    }
    if not os.path.isfile(pdf):
        manifest["error"] = "Input PDF does not exist"
    else:
        r = _rasterize_pdf(pdf, out_dir, work_dir, dpi, timeout, prefix=prefix)
        manifest["backend"] = r.get("backend")
        manifest["pages"] = r.get("pages", 0)
        manifest["files"] = [{"name": os.path.basename(p), "bytes": os.path.getsize(p), "sha256": sha256_file(p)}
                             for p in r.get("files", [])]
        if r.get("ok"):
            manifest["status"] = "rasterized"
        else:
            manifest["error"] = r.get("error")
    if manifest_path:
        write_json(manifest_path, manifest)
    return manifest


def register_external_render(pptx: str, pdf: str, png_dir: str, manifest_path: str,
                             backend: str = "external-declared", tool_version: Optional[str] = None,
                             notes: Optional[str] = None) -> Dict[str, Any]:
    """Hash-bind PDF/PNGs produced by harness tools instead of pptkit's renderer.

    This records the executing agent's declaration of the external renderer; it
    does not claim pptkit executed or independently reproduced that step.
    """
    pptx = os.path.abspath(pptx); pdf = os.path.abspath(pdf); png_dir = os.path.abspath(png_dir)
    if not os.path.isfile(pptx):
        raise ValueError("PPTX missing: " + pptx)
    if not os.path.isfile(pdf):
        raise ValueError("PDF missing: " + pdf)
    pngs = sorted(glob.glob(os.path.join(png_dir, "slide-*.png")))
    if not pngs:
        pngs = sorted(glob.glob(os.path.join(png_dir, "*.png")))
    if not pngs:
        raise ValueError("No PNG previews found in " + png_dir)
    manifest: Dict[str, Any] = {
        "schema": "pptkit.render-manifest.v1", "generated_at_utc": utc_now(), "skill_version": PPTKIT_VERSION,
        "provenance_kind": "external_declared",
        "input": {"path": pptx, "sha256": sha256_file(pptx), "bytes": os.path.getsize(pptx)},
        "pdf_requested": pdf, "png_dir": png_dir,
        "status": "rendered_pdf_and_png",
        "pdf_renderer": {"backend": backend, "version": tool_version, "declared_by": "executing_agent", "notes": notes},
        "pdf": {"path": pdf, "sha256": sha256_file(pdf), "bytes": os.path.getsize(pdf),
                "header": open(pdf, "rb").read(8).decode("ascii", "replace")},
        "png": {"backend": backend, "dpi": None, "pages": len(pngs), "png_count": len(pngs),
                "files": [{"name": os.path.basename(p), "bytes": os.path.getsize(p), "sha256": sha256_file(p)} for p in pngs]},
        "warnings": ["External harness render registration: file-to-file hashes are bound, but renderer execution was declared by the executing agent rather than observed by pptkit."],
    }
    manifest_path = os.path.abspath(manifest_path)
    write_json(manifest_path, manifest)
    return manifest
