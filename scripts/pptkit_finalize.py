"""Build the structured result, evidence map, QA report, and change log."""
from __future__ import annotations

import copy
import csv
import glob
import json
import os
import platform
import re
import shutil
import sys
import unicodedata
from collections import Counter
from typing import Any, Dict, Iterable, List, Optional, Tuple

from pptkit_audit import audit_pptx
from pptkit_core import PPTKIT_SKILL_NAME, PPTKIT_VERSION, ensure_dir, read_json, sha256_file, utc_now, write_json
from pptkit_lint import lint_deck
from pptkit_render import render_to_text
from pptkit_verify import verify_render


_MIME = {".pptx": "application/vnd.openxmlformats-officedocument.presentationml.presentation",
         ".pdf": "application/pdf", ".png": "image/png", ".json": "application/json",
         ".md": "text/markdown", ".csv": "text/csv", ".txt": "text/plain"}


def _rel_posix(path: str, base: str) -> str:
    return os.path.relpath(path, base).replace("\\", "/")


def _safe_under(path: str, base: str) -> bool:
    try:
        return os.path.commonpath([os.path.abspath(path), os.path.abspath(base)]) == os.path.abspath(base)
    except ValueError:
        return False


def _artifact(path: str, out_dir: str, role: str) -> Dict[str, Any]:
    ext = os.path.splitext(path)[1].lower()
    return {"path": _rel_posix(path, out_dir), "role": role, "mime": _MIME.get(ext, "application/octet-stream"),
            "bytes": os.path.getsize(path), "sha256": sha256_file(path)}


def _extract_contract_requirements(oc: Any) -> Dict[str, List[str]]:
    req = {"files": [], "fields": []}
    _file_exts = (".pptx", ".ppt", ".pdf", ".png", ".jpg", ".jpeg", ".svg", ".csv", ".tsv",
                  ".json", ".md", ".txt", ".docx", ".xlsx", ".zip")

    def classify(value: str) -> str:
        clean = value.strip().strip("/")
        return "files" if clean.lower().endswith(_file_exts) else "fields"

    def add(key: str, val: Any) -> None:
        kl = key.lower()
        target = "files" if (any(x in kl for x in ("file", "artifact", "path", "deliverable")) or
                             kl in ("outputs", "expected_outputs", "required_outputs")) else "fields"
        if isinstance(val, str):
            req[classify(val) if key.lower() == "required" else target].append(val)
        elif isinstance(val, list):
            for v in val:
                if isinstance(v, str):
                    req[classify(v) if key.lower() == "required" else target].append(v)
                elif isinstance(v, dict):
                    for kk in ("name", "path", "field"):
                        if isinstance(v.get(kk), str):
                            req[target].append(v[kk])
        elif isinstance(val, dict):
            for name, content in val.items():
                if not isinstance(name, str):
                    continue
                if target == "files" or key.lower() == "required":
                    # Mappings may be alias -> filename, or filename -> description.
                    if isinstance(content, str) and classify(content) == "files":
                        req["files"].append(content.strip().strip("/"))
                    elif classify(name) == "files":
                        req[classify(name)].append(name.strip().strip("/"))
                    elif target == "files":
                        req["files"].append(name)
                else:
                    req["fields"].append(name)

    if isinstance(oc, list):
        for v in oc:
            if isinstance(v, str):
                req[classify(v)].append(v.strip().strip("/"))
        return {"files": list(dict.fromkeys(req["files"])), "fields": list(dict.fromkeys(req["fields"]))}
    if isinstance(oc, dict):
        for k in oc.keys():
            if isinstance(k, str) and k.lower().endswith(_file_exts):
                req["files"].append(k)

    def walk(x: Any) -> None:
        if isinstance(x, dict):
            for k, v in x.items():
                lk = k.lower()
                if lk in ("required", "required_fields", "required_result_keys", "required_top_level_fields"):
                    add(lk, v)
                    if lk == "required" and isinstance(v, list):
                        # A JSON-Schema-style required list may mix files and field names.
                        for item in v:
                            if isinstance(item, str) and classify(item) == "files":
                                req["files"].append(item.strip().strip("/"))
                        req["fields"] = [f for f in req["fields"] if classify(f) != "files"]
                elif any(tok in lk for tok in ("required_file", "required_output", "required_result_field", "required_field",
                                             "required_result", "result_fields", "result_keys", "expected_files",
                                             "expected_outputs", "deliverables", "artifacts", "files")):
                    add(lk, v)
                elif lk in ("output_fields", "result_extras", "extra_fields", "extra_result_fields"):
                    add(lk, v)
                else:
                    walk(v)
        elif isinstance(x, list):
            for v in x:
                walk(v)
    walk(oc)
    req["files"] = list(dict.fromkeys(req["files"]))
    req["fields"] = list(dict.fromkeys(req["fields"]))
    return req


def _has_result_path(result: Dict[str, Any], path: str) -> bool:
    if path in result:
        return True
    cur: Any = result
    for part in path.split("."):
        if not isinstance(cur, dict) or part not in cur:
            return False
        cur = cur[part]
    return True


def _normalized_output_rel(path: str) -> str:
    s = str(path).strip().replace("\\", "/")
    while s.startswith("./"):
        s = s[2:]
    for pref in ("/app/output/", "app/output/", "output/", "results/"):
        if s.startswith(pref):
            return s[len(pref):]
    return s


def _load_optional(path: Optional[str]) -> Optional[Dict[str, Any]]:
    if path and os.path.isfile(path):
        try:
            return read_json(path)
        except Exception:
            return None
    return None


def check_render_provenance(render_manifest: Dict[str, Any], verify: Dict[str, Any], audit: Dict[str, Any]) -> Dict[str, Any]:
    """Bind render provenance to the exact final PPTX/PDF/PNG bytes."""
    rm = render_manifest or {}
    pdf_verify = verify.get("pdf") or {}
    png_verify = verify.get("png") or {}
    checks: Dict[str, bool] = {}
    checks["manifest_present"] = bool(rm.get("schema") == "pptkit.render-manifest.v1")
    checks["manifest_status_complete"] = rm.get("status") == "rendered_pdf_and_png"
    checks["manifest_input_matches_pptx"] = bool(rm.get("input", {}).get("sha256") and
                                                  rm.get("input", {}).get("sha256") == audit.get("sha256"))
    rm_pdf = rm.get("pdf") or {}
    checks["pdf_sha256_matches_manifest"] = bool(rm_pdf.get("sha256") and pdf_verify.get("sha256") and
                                                 rm_pdf.get("sha256") == pdf_verify.get("sha256"))
    checks["pdf_bytes_match_manifest"] = bool(rm_pdf.get("bytes") is not None and pdf_verify.get("bytes") is not None and
                                              int(rm_pdf.get("bytes")) == int(pdf_verify.get("bytes")))
    rm_png_files = (rm.get("png") or {}).get("files") or []
    rm_map = {str(x.get("name")): x.get("sha256") for x in rm_png_files if isinstance(x, dict)}
    vf_map = {str(x.get("file")): x.get("sha256") for x in (png_verify.get("files") or []) if isinstance(x, dict)}
    checks["png_count_matches_manifest"] = bool(rm_png_files and len(rm_png_files) == len(vf_map) == png_verify.get("count"))
    checks["png_sha256_matches_manifest"] = bool(rm_map and vf_map and all(v and rm_map.get(k) == v for k, v in vf_map.items()) and set(rm_map) == set(vf_map))
    ok = all(checks.values())
    return {"ok": ok, "provenance_kind": rm.get("provenance_kind") or ("legacy_undeclared" if rm else None),
            "checks": checks, "failed_checks": [k for k, v in checks.items() if not v],
            "note": "PDF/PNG hashes are recomputed from the final output files and compared with the render manifest bound to the final PPTX SHA-256."}


def _evidence_norm(s: Any) -> str:
    """Normalize to sign/operator-preserving tokens for containment checks.

    Whitespace/punctuation layout, ligatures and letter hyphenation are ignored,
    but numeric signs, decimal points, percent and comparison operators remain
    semantically significant (``-0.27`` != ``0.27``; ``p < 0.05`` != ``p > 0.05``).
    """
    text = unicodedata.normalize("NFKC", str(s or "")).casefold()
    text = text.replace("\u2212", "-").replace("\u2013", "-").replace("\u2014", "-")
    text = text.replace("≥", ">=").replace("≤", "<=").replace("≠", "!=").replace("≈", "~=").replace("±", "+-")
    # Join letter hyphenation consistently for both source quotes and extracted
    # text (including the common PDF line-break form "treat-\nment").
    text = re.sub(r"(?<=[^\W\d_])[-‐‑]\s*(?=[^\W\d_])", "", text)
    token_re = re.compile(r">=|<=|!=|==|~=|[+-]?(?:\d+(?:\.\d+)?(?:e[+-]?\d+)?%?)|[^\W_]+|[><=]")
    return " ".join(token_re.findall(text))


def _value_needles(value: Any) -> List[str]:
    """Return normalized scalar leaves (never JSON keys) for value verification."""
    leaves: List[Any] = []
    def walk(v: Any) -> None:
        if isinstance(v, dict):
            for child in v.values():
                walk(child)
        elif isinstance(v, (list, tuple)):
            for child in v:
                walk(child)
        elif v is not None:
            leaves.append(v)
    if isinstance(value, (dict, list, tuple)):
        walk(value)
    else:
        leaves = [value]
    out: List[str] = []
    for leaf in leaves:
        n = _evidence_norm(leaf)
        if n and n not in out:
            out.append(n)
    return out


def _cited_pages(locator: str) -> List[int]:
    out: List[int] = []
    patterns = [
        r"(?:pp?\.?|pages?)\s*(\d+)(?:\s*[-–—~至]\s*(\d+))?",
        r"第\s*(\d+)(?:\s*[-–—~至]\s*(\d+))?\s*页",
        r"PDF\s*(?:page|p\.?)\s*(\d+)",
    ]
    for pat in patterns:
        for m in re.finditer(pat, locator or "", re.I):
            a = int(m.group(1)); b = int(m.group(2)) if m.lastindex and m.lastindex >= 2 and m.group(2) else a
            if 0 < a <= b and b - a <= 50:
                out.extend(range(a, b + 1))
    return sorted(set(out))


class EvidenceVerifier:
    """Check author-declared refs against the actual extracted input ledger."""
    def __init__(self, evidence_index: Optional[Dict[str, Any]], input_dir: Optional[str]):
        self.index = evidence_index or {}
        self.input_dir = os.path.abspath(input_dir) if input_dir else None
        self.records = list(self.index.get("sources") or [])
        self.available = bool(self.records)
        self._page_cache: Dict[str, Dict[str, Any]] = {}

    def resolve(self, source: str) -> Tuple[Optional[Dict[str, Any]], str]:
        s = str(source or "").strip().replace("\\", "/")
        if not s:
            return None, "missing_source_name"
        s = s.lstrip("./")
        records = self.records
        exact = [r for r in records if str(r.get("path") or "").replace("\\", "/").casefold() == s.casefold()]
        if exact:
            return exact[0], "exact_input_path"
        # Also accept an absolute path under the input directory.
        if os.path.isabs(source) and self.input_dir:
            try:
                rel = os.path.relpath(source, self.input_dir).replace("\\", "/")
                hits = [r for r in records if str(r.get("path") or "").replace("\\", "/").casefold() == rel.casefold()]
                if hits:
                    return hits[0], "absolute_input_path"
            except ValueError:
                pass
        suffix = [r for r in records if str(r.get("path") or "").replace("\\", "/").casefold().endswith("/" + s.casefold())]
        if len(suffix) == 1:
            return suffix[0], "relative_suffix_match"
        basename = s.rsplit("/", 1)[-1].casefold()
        base_hits = [r for r in records if os.path.basename(str(r.get("path") or "")).casefold() == basename]
        if len(base_hits) == 1:
            return base_hits[0], "unique_basename_match"
        if len(base_hits) > 1:
            return None, "ambiguous_basename"
        return None, "not_found_in_input_inventory"

    def _text(self, rec: Dict[str, Any]) -> Tuple[Optional[str], Optional[List[str]], str]:
        key = str(rec.get("id") or rec.get("path"))
        if key in self._page_cache:
            return self._page_cache[key]["all"], self._page_cache[key]["pages"], self._page_cache[key]["method"]
        doc_dir = rec.get("doc_dir") or ""
        pages: List[str] = []
        method = rec.get("method") or ""
        for rel in rec.get("page_outputs") or []:
            p = rel if os.path.isabs(rel) else os.path.join(doc_dir, rel)
            try:
                with open(p, "r", encoding="utf-8", errors="replace") as fh:
                    pages.append(fh.read())
            except OSError:
                pages.append("")
        combined = ""
        cp = rec.get("combined")
        if cp:
            p = cp if os.path.isabs(cp) else os.path.join(doc_dir, cp)
            try:
                with open(p, "r", encoding="utf-8", errors="replace") as fh:
                    combined = fh.read()
            except OSError:
                combined = ""
        if not combined and pages:
            combined = "\n\n".join(pages)
        status = str(rec.get("status") or "")
        if not combined.strip() or status not in ("ok",) and not pages:
            all_text = None
            if status in ("empty_text_layer", "extractor_unavailable", "needs_conversion", "error", "skipped"):
                combined = None  # type: ignore[assignment]
            elif combined.strip():
                all_text = combined
            pages_out = [p for p in pages if p.strip()] or None
        else:
            all_text = combined
            pages_out = pages or None
        self._page_cache[key] = {"all": all_text, "pages": pages_out, "method": method}
        return all_text, pages_out, method

    def check_claim_ref(self, ref: Dict[str, Any]) -> Dict[str, Any]:
        source = str(ref.get("source") or "").strip()
        locator = str(ref.get("locator") or "").strip()
        quote = ref.get("quote")
        value = ref.get("value")
        if not source or not locator:
            return {"status": "incomplete", "verification_note": "source and locator are both required",
                    "matched_quote": False, "checked_source_sha256": None, "resolution": "missing_fields"}
        if not self.available:
            return {"status": "evidence_index_missing", "verification_note": "work/evidence_index.json unavailable; run pptkit extract first",
                    "matched_quote": False, "checked_source_sha256": None, "resolution": "no_index"}
        rec, how = self.resolve(source)
        if rec is None:
            return {"status": "source_missing", "verification_note": "source not found in input inventory (%s)" % how,
                    "matched_quote": False, "checked_source_sha256": None, "resolution": how}
        sha = rec.get("sha256")
        all_text, pages, method = self._text(rec)
        if all_text is None:
            return {"status": "source_unparsed", "verification_note": "source exists but no usable extracted text (%s); manual/harness verification required" % (rec.get("status") or "unknown"),
                    "matched_quote": False, "checked_source_sha256": sha, "resolution": how, "extraction_method": method}
        doc_norm = _evidence_norm(all_text)
        needles: List[str] = []
        kind = None
        if quote is not None and _evidence_norm(quote):
            needles, kind = [_evidence_norm(quote)], "quote"
        elif value is not None and _value_needles(value):
            needles, kind = _value_needles(value), "value leaf/leaves"
        if not needles:
            return {"status": "located_no_quote", "verification_note": "source exists and text is extractable; no quote/value supplied for automated containment check",
                    "matched_quote": None, "checked_source_sha256": sha, "resolution": how, "extraction_method": method}
        missing_needles = [n for n in needles if (" " + n + " ") not in (" " + doc_norm + " ")]
        if missing_needles:
            if kind == "quote" and len(needles) == 1:
                doc_tokens = set(doc_norm.split())
                missing_tokens = [t for t in needles[0].split() if t not in doc_tokens]
                if not missing_tokens:
                    return {"status": "quote_reordered_or_noncontiguous",
                            "verification_note": "All normalized quote tokens occur in the extracted document but not as one contiguous sequence (possible multi-column/table extraction reordering); manual visual verification required, not treated as fact-verified.",
                            "matched_quote": None, "checked_source_sha256": sha, "resolution": how, "extraction_method": method}
            return {"status": "quote_mismatch", "verification_note": "%s not found as token sequence in normalized extracted text for %s (%d/%d leaves/terms missing); check exact wording/sign/operator/OCR or mark uncertainty" % (kind, rec.get("path"), len(missing_needles), len(needles)),
                    "matched_quote": False, "checked_source_sha256": sha, "resolution": how, "extraction_method": method}
        cited = _cited_pages(locator)
        if pages and cited:
            valid = [p for p in cited if 1 <= p <= len(pages)]
            if valid:
                page_norm = _evidence_norm("\n".join(pages[p - 1] for p in valid))
                page_padded = " " + page_norm + " "
                if all((" " + n + " ") in page_padded for n in needles):
                    return {"status": "verified_quote_on_cited_page", "verification_note": "%s verified on cited extracted page(s) %s" % (kind, valid),
                            "matched_quote": True, "checked_source_sha256": sha, "resolution": how, "extraction_method": method, "cited_pages": cited}
                return {"status": "quote_on_different_page", "verification_note": "%s found in document but not on cited page(s) %s (printed vs PDF page numbering or wrong locator); verify visually" % (kind, valid),
                        "matched_quote": True, "checked_source_sha256": sha, "resolution": how, "extraction_method": method, "cited_pages": cited}
        return {"status": "verified_quote_in_document", "verification_note": "%s verified in extracted source document; no machine-checkable page locator was applied" % kind,
                "matched_quote": True, "checked_source_sha256": sha, "resolution": how, "extraction_method": method, "cited_pages": cited}

    def check_visual_ref(self, source: str, locator: str) -> Dict[str, Any]:
        if not source or not locator:
            return {"status": "incomplete", "verification_note": "figure_ref requires source and locator", "matched_quote": None, "checked_source_sha256": None, "resolution": "missing_fields"}
        if not self.available:
            return {"status": "evidence_index_missing", "verification_note": "work/evidence_index.json unavailable", "matched_quote": None, "checked_source_sha256": None, "resolution": "no_index"}
        rec, how = self.resolve(source)
        if rec is None:
            return {"status": "visual_source_missing", "verification_note": "visual source not found in input inventory (%s)" % how, "matched_quote": None, "checked_source_sha256": None, "resolution": how}
        return {"status": "visual_source_located", "verification_note": "visual source exists in inputs (%s); figure region/claim requires visual review, not text proof" % rec.get("path"),
                "matched_quote": None, "checked_source_sha256": rec.get("sha256"), "resolution": how}


def _case_get(data: Any, names: Tuple[str, ...]) -> Any:
    """Find a scalar constraint in case.json, descending only constraint-like containers."""
    if not isinstance(data, dict):
        return None
    lookup = {str(k).lower(): k for k in data.keys()}
    for name in names:
        if name.lower() in lookup:
            v = data[lookup[name.lower()]]
            if not isinstance(v, (dict, list)):
                return v
            if isinstance(v, dict):
                for kk in ("value", "path", "name", "filename"):
                    if kk in v and isinstance(v[kk], (str, int, float)):
                        return v[kk]
    for pref in ("constraints", "constraint", "requirements", "output_contract", "outputcontract", "metadata", "meta", "task"):
        if pref in lookup:
            v = _case_get(data[lookup[pref]], names)
            if v is not None:
                return v
    return None


_LANG_NAMES = {
    "english": "en-US", "英文": "en-US", "英语": "en-US",
    "chinese": "zh-CN", "mandarin": "zh-CN", "simplified chinese": "zh-CN",
    "中文": "zh-CN", "简体中文": "zh-CN", "汉语": "zh-CN", "普通话": "zh-CN",
    "traditional chinese": "zh-TW", "繁體中文": "zh-TW", "繁体中文": "zh-TW",
    "japanese": "ja-JP", "日本語": "ja-JP", "日语": "ja-JP",
    "korean": "ko-KR", "한국어": "ko-KR", "韩语": "ko-KR",
}


def _normalize_language_tag(value: Any) -> Optional[str]:
    if not isinstance(value, str) or not value.strip():
        return None
    raw = value.strip()
    mapped = _LANG_NAMES.get(raw.casefold(), _LANG_NAMES.get(raw))
    if mapped:
        return mapped
    if re.fullmatch(r"[A-Za-z]{2,3}(?:-[A-Za-z0-9]{2,8})*", raw):
        parts = raw.split("-")
        return "-".join([parts[0].lower()] + [p.upper() if len(p) == 2 else p.title() for p in parts[1:]])
    return None


def _effective_spec_and_constraints(case_data: Dict[str, Any], spec: Dict[str, Any]) -> Tuple[Dict[str, Any], Dict[str, Any]]:
    """Overlay authoritative case.json deck constraints onto the authoring spec for QA."""
    eff = copy.deepcopy(spec)
    checks: Dict[str, Any] = {"conflicts": []}
    sc_raw = _case_get(case_data, ("slide_count", "expected_slide_count", "num_slides", "slides_count"))
    sc = None
    try:
        if sc_raw is not None:
            sc = int(sc_raw)
            if sc > 0:
                if spec.get("expected_slide_count") is not None and str(spec.get("expected_slide_count")) != str(sc):
                    checks["conflicts"].append("case slide_count=%s overrides spec expected_slide_count=%s" % (sc, spec.get("expected_slide_count")))
                eff["expected_slide_count"] = sc
                checks["slide_count"] = sc
    except (TypeError, ValueError):
        pass
    dm_raw = _case_get(case_data, ("duration_minutes", "talk_duration_minutes", "presentation_minutes", "minutes"))
    ds_raw = _case_get(case_data, ("expected_duration_seconds", "duration_seconds", "talk_duration_seconds"))
    target_s = None
    try:
        if dm_raw is not None:
            target_s = float(dm_raw) * 60.0
        elif ds_raw is not None:
            target_s = float(ds_raw)
    except (TypeError, ValueError):
        target_s = None
    if target_s is not None and target_s > 0:
        spec_target = None
        try:
            if spec.get("expected_duration_seconds") is not None:
                spec_target = float(spec["expected_duration_seconds"])
            elif spec.get("duration_seconds") is not None:
                spec_target = float(spec["duration_seconds"])
            elif spec.get("duration_minutes") is not None:
                spec_target = float(spec["duration_minutes"]) * 60.0
        except (TypeError, ValueError):
            spec_target = None
        if spec_target is not None and abs(spec_target - target_s) > max(1.0, target_s * 0.02):
            checks["conflicts"].append("case duration=%.1fs overrides spec target=%.1fs" % (target_s, spec_target))
        eff["expected_duration_seconds"] = target_s
        checks["duration_seconds"] = target_s
    lang_raw = _case_get(case_data, ("language", "talk_language", "locale", "output_language"))
    lang_norm = _normalize_language_tag(lang_raw)
    if lang_norm:
        eff["language"] = lang_norm
        checks["language"] = lang_norm
        if isinstance(lang_raw, str) and lang_raw.strip() != lang_norm:
            checks["case_language_text"] = lang_raw.strip()
        spec_lang = _normalize_language_tag(spec.get("language") or spec.get("lang"))
        if spec_lang and spec_lang.split("-")[0].casefold() != lang_norm.split("-")[0].casefold():
            checks["conflicts"].append("case language=%s overrides spec language=%s" % (lang_norm, spec.get("language")))
    return eff, checks


def finalize_result(case_path: Optional[str], spec_path: str, out_dir: str,
                    pptx_path: Optional[str] = None, pdf_path: Optional[str] = None,
                    png_dir: Optional[str] = None, work_dir: Optional[str] = None,
                    manifest_path: Optional[str] = None, render_manifest_path: Optional[str] = None,
                    status_override: Optional[str] = None) -> Dict[str, Any]:
    out_dir = ensure_dir(out_dir)
    spec = read_json(spec_path)
    work_dir = os.path.abspath(work_dir or os.path.dirname(os.path.abspath(spec_path)))
    ensure_dir(work_dir)
    pptx_path = os.path.abspath(pptx_path or os.path.join(out_dir, "presentation.pptx"))
    pdf_path = os.path.abspath(pdf_path or os.path.join(out_dir, "presentation.pdf"))
    png_dir = os.path.abspath(png_dir or os.path.join(out_dir, "previews"))
    if not manifest_path:
        preferred = os.path.join(work_dir, "build_manifest.json")
        sibling = os.path.splitext(pptx_path)[0] + ".build-manifest.json"
        manifest_path = preferred if os.path.isfile(preferred) else (sibling if os.path.isfile(sibling) else preferred)
    if not render_manifest_path:
        preferred = os.path.join(work_dir, "render_manifest.json")
        sibling = os.path.splitext(pdf_path)[0] + ".render-manifest.json"
        render_manifest_path = preferred if os.path.isfile(preferred) else (sibling if os.path.isfile(sibling) else preferred)
    manifest = _load_optional(manifest_path) or {}
    render_manifest = _load_optional(render_manifest_path) or {}
    case_data = _load_optional(case_path) or {}
    input_dir = os.path.dirname(os.path.abspath(case_path)) if case_path else None
    evidence_index_data = _load_optional(os.path.join(work_dir, "evidence_index.json"))
    ev_verifier = EvidenceVerifier(evidence_index_data, input_dir)
    effective_spec, case_constraints = _effective_spec_and_constraints(case_data, spec)
    case_id = None
    for k in ("case_id", "caseId", "id", "input_id"):
        if isinstance(case_data.get(k), (str, int)) and str(case_data.get(k)).strip():
            case_id = case_data[k]
            break
    if case_id is None:
        case_id = spec.get("case_id") or spec.get("caseId") or (os.path.splitext(os.path.basename(case_path))[0] if case_path else "unknown")
    case_id = str(case_id)

    audit = audit_pptx(pptx_path, include_fonts=True) if os.path.isfile(pptx_path) else {"issues": [{"severity": "error", "code": "pptx_missing", "message": "PPTX missing"}], "slides": []}
    manifest_matches = bool(manifest.get("output", {}).get("sha256") == audit.get("sha256")) if manifest else False
    if manifest and not manifest_matches:
        manifest = dict(manifest)
        manifest["_stale_warning"] = "Build manifest hash differs from the final PPTX; template-preservation claims and figure records were not trusted."
        manifest_for_lint = {k: v for k, v in manifest.items() if k not in ("preserved_template_parts", "preserved_all_master_layout_theme_parts", "warnings", "contrast_checks", "slides")}
    else:
        manifest_for_lint = manifest
    lint = lint_deck(pptx_path, effective_spec, manifest_for_lint, audit=audit) if os.path.isfile(pptx_path) else {
        "schema": "pptkit.lint.v1", "status": "fail", "summary": {"status": "fail", "error_count": 1, "warning_count": 0,
        "checks": {}}, "metrics": {}, "errors": [{"code": "pptx_missing", "message": "PPTX missing"}], "warnings": [], "limitations": []}
    write_json(os.path.join(work_dir, "lint_report.json"), lint)
    verify = verify_render(pptx_path, audit, pdf_path, png_dir,
                           language_hint=str(effective_spec.get("language") or effective_spec.get("lang") or "en")) if os.path.isfile(pptx_path) else {
        "schema": "pptkit.render-verification.v1", "status": "render_verification_failed",
        "pdf": {"available": False}, "png": {"available": False}, "warnings": ["PPTX missing"], "checks": {}, "limitations": []}
    write_json(os.path.join(work_dir, "render_verification.json"), verify)
    provenance = check_render_provenance(render_manifest, verify, audit)
    template_constraint: Dict[str, Any] = {"declared": None, "resolved_input": None, "matches_build_manifest": None}
    t_decl = _case_get(case_data, ("template", "template_path", "template_pptx", "template_file", "input_template"))
    if isinstance(t_decl, str) and t_decl.strip():
        template_constraint["declared"] = t_decl.strip()
        candidates = []
        if input_dir:
            candidates.append(os.path.join(input_dir, t_decl.strip()))
            candidates.append(os.path.join(input_dir, os.path.basename(t_decl.strip().replace("\\", "/"))))
        if os.path.isabs(t_decl.strip()):
            candidates.append(t_decl.strip())
        resolved_t = next((os.path.abspath(c) for c in candidates if os.path.isfile(c)), None)
        if resolved_t:
            template_constraint["resolved_input"] = os.path.basename(resolved_t)
            t_sha = sha256_file(resolved_t)
            template_constraint["input_sha256"] = t_sha
            if manifest.get("template", {}).get("sha256"):
                template_constraint["matches_build_manifest"] = t_sha == manifest["template"]["sha256"]

    # Evidence map rows, one per source_ref plus figure refs.
    slides_spec = spec.get("slides") or []
    manifest_slides = manifest.get("slides") or [] if manifest_matches else []
    evidence_rows: List[Dict[str, Any]] = []
    result_slides: List[Dict[str, Any]] = []
    uncertainties: List[str] = []
    for i, aslide in enumerate(audit.get("slides") or []):
        sn = aslide.get("number", i + 1)
        ss = slides_spec[i] if i < len(slides_spec) and isinstance(slides_spec[i], dict) else {}
        ms = manifest_slides[i] if i < len(manifest_slides) and isinstance(manifest_slides[i], dict) else {}
        title = str(aslide.get("title") or ss.get("title") or "").strip()
        claim = str(ss.get("claim") or title).strip()
        refs = ss.get("source_refs", ss.get("evidence")) or []
        refs_norm: List[Dict[str, Any]] = []
        if isinstance(refs, list):
            for ref in refs:
                if not isinstance(ref, dict):
                    continue
                ev_check = ev_verifier.check_claim_ref(ref)
                rn = {"source": str(ref.get("source") or ""), "locator": str(ref.get("locator") or ""),
                      "quote": ref.get("quote"), "value": ref.get("value"),
                      "basis": ref.get("basis") or ref.get("type") or "direct",
                      "status": ev_check["status"], "verification_note": ev_check.get("verification_note"),
                      "checked_source_sha256": ev_check.get("checked_source_sha256"),
                      "resolution": ev_check.get("resolution")}
                refs_norm.append(rn)
                evidence_rows.append({
                    "slide_number": sn, "slide_title": title, "claim": claim, "evidence_kind": "text_or_data_claim",
                    "source": rn["source"], "locator": rn["locator"], "evidence_note": rn.get("quote") or rn.get("value") or "",
                    "basis": rn["basis"], "status": rn["status"], "verification_note": rn["verification_note"],
                    "checked_source_sha256": rn["checked_source_sha256"],
                    "uncertainty": " | ".join(str(x) for x in (ss.get("uncertainty") or [])),
                })
        figures_record: List[Dict[str, Any]] = []
        for fig in ms.get("figures") or []:
            fref = fig.get("figure_ref") or {}
            rec = {"label": fig.get("label") or "", "source_asset": fig.get("source_asset"),
                   "media_part": fig.get("media_part"), "shape_id": fig.get("shape_id"),
                   "pixel_size": fig.get("pixel_size"), "placed_box_in": fig.get("box_in"),
                   "fit": fig.get("fit"), "crop": fig.get("crop"),
                   "relative_aspect_error": fig.get("relative_aspect_error"),
                   "figure_ref": fref or None, "alt_text": fig.get("alt")}
            figures_record.append(rec)
            if isinstance(fref, dict) and fref:
                fig_source = str(fref.get("source") or fig.get("source_asset") or "")
                fig_locator = str(fref.get("locator") or "")
                fig_check = ev_verifier.check_visual_ref(fig_source, fig_locator)
                evidence_rows.append({
                    "slide_number": sn, "slide_title": title, "claim": claim, "evidence_kind": "figure_or_table_visual",
                    "source": fig_source,
                    "locator": fig_locator,
                    "evidence_note": str(fref.get("caption") or fig.get("alt") or ""),
                    "basis": "visual_asset", "status": fig_check["status"], "verification_note": fig_check["verification_note"],
                    "checked_source_sha256": fig_check.get("checked_source_sha256"),
                    "uncertainty": " | ".join(str(x) for x in (ss.get("uncertainty") or [])),
                })
        if not refs_norm:
            evidence_rows.append({"slide_number": sn, "slide_title": title, "claim": claim, "evidence_kind": "text_or_data_claim",
                                  "source": "", "locator": "", "evidence_note": "", "basis": "", "status": "unsupported",
                                  "uncertainty": " | ".join(str(x) for x in (ss.get("uncertainty") or []))})
        su = ss.get("uncertainty") or []
        if isinstance(su, str):
            su = [su]
        for u in su:
            uncertainties.append("Slide %s: %s" % (sn, u))
        edits = ss.get("edit_actions") or ss.get("changes")
        if not edits and manifest_matches and ms.get("actions"):
            edits = ["%s%s" % (a.get("action"), (" key=" + str(a.get("placeholder_key"))) if a.get("placeholder_key") else "")
                     for a in ms.get("actions") or []]
        result_slides.append({
            "number": sn,
            "title": title,
            "claim": claim,
            "narrative_role": ss.get("role"),
            "time_seconds": ss.get("time_seconds", ss.get("timing_seconds")),
            "speaker_notes": aslide.get("notes") or "",
            "layout": {"name": aslide.get("layout_name"), "index": aslide.get("layout_index"),
                       "part": aslide.get("layout_part"), "master_part": aslide.get("master_part")},
            "source_refs": refs_norm,
            "figures": figures_record,
            "uncertainty": su,
            "edit_actions": edits or [],
            "actual_text": {"title": aslide.get("title"), "body": aslide.get("body_text")},
            "template_inheritance": {
                "layout_bound": bool(aslide.get("layout_part")),
                "master_bound": bool(aslide.get("master_part")),
                "inherited_placeholder_shape_ids": [s.get("id") for s in aslide.get("shapes") or []
                                                    if s.get("ph") and (s.get("geom") or {}).get("source") in ("layout", "master")],
                "explicit_shape_ids": [s.get("id") for s in aslide.get("shapes") or [] if not s.get("ph")],
            },
        })
    # Evidence maps.
    ev_json_path = os.path.join(out_dir, "evidence_map.json")
    ev_csv_path = os.path.join(out_dir, "evidence_map.csv")
    status_counts = dict(Counter(str(r.get("status")) for r in evidence_rows))
    mapped_statuses = {"verified_quote_on_cited_page", "verified_quote_in_document", "quote_on_different_page",
                       "quote_reordered_or_noncontiguous", "located_no_quote", "source_unparsed", "visual_source_located"}
    hard_evidence_statuses = {"unsupported", "incomplete", "source_missing", "quote_mismatch",
                              "visual_source_missing", "evidence_index_missing"}
    evidence_problems = [r for r in evidence_rows if r.get("status") in hard_evidence_statuses]
    evidence_summary = {
        "index_available": ev_verifier.available,
        "slides": len(audit.get("slides") or []), "rows": len(evidence_rows),
        "status_counts": status_counts,
        "mapped_rows": sum(1 for r in evidence_rows if r.get("status") in mapped_statuses),
        "verified_rows": sum(1 for r in evidence_rows if str(r.get("status", "")).startswith("verified_") or r.get("status") == "visual_source_located"),
        "declared_only_rows": sum(1 for r in evidence_rows if r.get("status") in ("located_no_quote", "source_unparsed", "quote_on_different_page", "quote_reordered_or_noncontiguous")),
        "unsupported_rows": status_counts.get("unsupported", 0),
        "hard_problem_rows": len(evidence_problems),
        "hard_problem_statuses": sorted(hard_evidence_statuses),
    }
    ev_doc = {"schema": "slide-evidence-adapter/evidence-map-v1", "case_id": case_id,
              "generated_at_utc": utc_now(),
              "summary": evidence_summary,
              "verification_method": "Resolve source against input inventory; normalize NFKC/case/whitespace to alphanumerics and test supplied quote/value containment in extracted document text, and on cited extracted pages when page numbers are parseable. locate/no-quote or unparsed sources are explicitly not treated as fact-verified. Visual assets are source-located, not text-proven.",
              "rows": evidence_rows}
    write_json(ev_json_path, ev_doc)
    with open(ev_csv_path, "w", encoding="utf-8-sig", newline="") as fh:
        fields = ["slide_number", "slide_title", "claim", "evidence_kind", "source", "locator", "evidence_note", "basis", "status", "verification_note", "checked_source_sha256", "uncertainty"]
        w = csv.DictWriter(fh, fieldnames=fields)
        w.writeheader()
        for r in evidence_rows:
            w.writerow({k: r.get(k, "") for k in fields})

    # QA report is a self-contained human/machine record of invariant checks.
    qa_path = os.path.join(out_dir, "qa_report.json")
    qa = {
        "schema": "slide-evidence-adapter/qa-report-v1", "case_id": case_id, "generated_at_utc": utc_now(),
        "pptx_sha256": audit.get("sha256"), "lint": lint, "render_verification": verify,
        "render_provenance": {k: render_manifest.get(k) for k in ("schema", "generated_at_utc", "status", "pdf_renderer", "png", "duration_seconds", "warnings", "error") if k in render_manifest},
        "render_provenance_binding": provenance,
        "evidence_verification": evidence_summary,
        "case_constraints": case_constraints,
        "template_constraint": template_constraint,
        "manifest_hash_matches": manifest_matches,
        "manifest_stale_warning": manifest.get("_stale_warning") if manifest_matches is False else None,
    }
    write_json(qa_path, qa)
    # Template preservation evidence.
    template_info: Dict[str, Any] = {}
    if manifest_matches and manifest.get("template"):
        ti = manifest["template"]
        template_info = {"source": os.path.basename(ti.get("path") or ""), "source_sha256": ti.get("sha256"),
                         "slide_size": ti.get("slide_size"), "available_layouts": ti.get("layouts")}
    if audit.get("masters"):
        template_info["master_count"] = len(audit.get("masters") or [])
        template_info["theme_fonts"] = (audit["masters"][0].get("theme") or {}).get("fonts") or {}
        template_info["theme_colors"] = (audit["masters"][0].get("theme") or {}).get("colors") or {}
    if manifest_matches:
        template_info["preserved_original_parts"] = sum(1 for v in (manifest.get("preserved_template_parts") or {}).values() if v)
        template_info["preserved_original_parts_total"] = len(manifest.get("preserved_template_parts") or {})
        template_info["all_master_layout_theme_parts_byte_preserved"] = bool(manifest.get("preserved_all_master_layout_theme_parts"))
    # Change log.
    cl_path = os.path.join(out_dir, "change_log.md")
    cl = ["# Change log and reproducibility record", "",
          "- Case: `%s`" % case_id,
          "- Generated (UTC): %s" % utc_now(),
          "- Final editable deck: `%s` (`%s` bytes, SHA-256 `%s`)" % (os.path.basename(pptx_path), audit.get("size_bytes"), audit.get("sha256")),
          "- Template source: `%s`%s" % (template_info.get("source"), (" (SHA-256 `%s`)" % template_info.get("source_sha256")) if template_info.get("source_sha256") else ""),
          "- Template preservation: %s original master/layout/theme/notes-master parts compared byte-for-byte; all preserved = %s." %
          (template_info.get("preserved_original_parts_total", "n/a"), template_info.get("all_master_layout_theme_parts_byte_preserved")),
          "- Method: copy target template package; remove prior slides only; serialize new slides on named template layouts; omit `<a:xfrm>` on text placeholders so geometry inherits; keep theme/fonts/colors intact.", "",
          "## Page-level operations", "", "| Slide | Layout | Narrative role | Operation / evidence |", "|---:|---|---|---|"]
    for rs, ss in zip(result_slides, slides_spec):
        ops = rs.get("edit_actions") or ["Reauthored from source material on the target layout; speaker notes and evidence mapping written."]
        cl.append("| %d | %s | %s | %s |" % (rs["number"], rs["layout"].get("name") or "", rs.get("narrative_role") or "", "; ".join(str(x) for x in ops).replace("|", "/")))
    cl += ["", "## Render and verify", "",
           "- Renderer: %s" % ((render_manifest.get("pdf_renderer") or {}).get("version") or (render_manifest.get("pdf_renderer") or {}).get("backend") or "not available"),
           "- PNG rasterizer: %s" % ((verify.get("png") or {}).get("backend") or (render_manifest.get("png") or {}).get("backend") or "not available"),
           "- Verification status: `%s`" % verify.get("status"),
           "- PDF pages: %s/%s; PNG previews: %s/%s; normalized title hits: %s/%s." %
           ((verify.get("pdf") or {}).get("pages"), (verify.get("pdf") or {}).get("expected_pages"),
            (verify.get("png") or {}).get("count"), (verify.get("png") or {}).get("expected"),
            (verify.get("pdf") or {}).get("title_presence_normalized_hits"), (verify.get("pdf") or {}).get("title_presence_checked")),
           "", "## Remaining warnings / limits", ""]
    lims = list(dict.fromkeys((lint.get("warnings") or []) and [w.get("message") for w in lint.get("warnings") or []] or []))
    lims += list(verify.get("warnings") or [])
    if lims:
        cl += ["- " + str(x) for x in lims]
    else:
        cl.append("- No automated warnings. Visual review is still required; heuristic checks do not prove scientific correctness.")
    cl += ["", "## Reproduce", ""]
    for line in spec.get("reproduce_commands") or []:
        cl += ["```bash", str(line), "```", ""]
    if not spec.get("reproduce_commands"):
        cl += ["```bash",
               "python3 /skills/weekly-skill/scripts/pptkit.py build --template TEMPLATE.pptx --spec work/deck_spec.json --out output/presentation.pptx --manifest work/build_manifest.json",
               "python3 /skills/weekly-skill/scripts/pptkit.py lint --pptx output/presentation.pptx --spec work/deck_spec.json --manifest work/build_manifest.json --out work/lint_report.json",
               "python3 /skills/weekly-skill/scripts/pptkit.py render --pptx output/presentation.pptx --pdf output/presentation.pdf --png-dir output/previews --manifest work/render_manifest.json",
               "python3 /skills/weekly-skill/scripts/pptkit.py finalize --case /input/case.json --spec work/deck_spec.json --out output --work work",
               "```"]
    with open(cl_path, "w", encoding="utf-8", newline="\n") as fh:
        fh.write("\n".join(cl) + "\n")

    # Determine honest completion state.
    lint_ok = lint.get("summary", {}).get("error_count", 99) == 0
    render_status = verify.get("status")
    evidence_ok = ev_verifier.available and evidence_summary["hard_problem_rows"] == 0
    template_ok = template_constraint.get("matches_build_manifest") is not False
    if (os.path.isfile(pptx_path) and lint_ok and render_status == "verified_pptx_pdf_png" and provenance["ok"]
            and evidence_ok and manifest_matches and template_ok):
        overall = "completed"
    elif os.path.isfile(pptx_path):
        overall = "partial"
    else:
        overall = "failed"
    if status_override:
        overall = status_override
    limitations = []
    for w in lint.get("warnings") or []:
        limitations.append("%s: %s" % (w.get("code"), w.get("message")))
    limitations += list(verify.get("warnings") or [])
    limitations += list(lint.get("limitations") or []) + list(verify.get("limitations") or [])
    if not provenance["ok"]:
        limitations.append("Render provenance is not bound to final artifacts; failed checks: " + ", ".join(provenance["failed_checks"]) +
                           ". Re-run pptkit render (or register-render for harness-produced files) on the final PPTX.")
    elif provenance.get("provenance_kind") == "external_declared":
        limitations.append("Render artifacts were hash-bound via external render registration; renderer execution was declared by the executing agent, not observed by pptkit.")
    if not ev_verifier.available:
        limitations.append("Evidence verification index (work/evidence_index.json) is missing; run pptkit extract on /input before finalize so source refs can be checked.")
    for r in evidence_problems[:20]:
        limitations.append("Evidence %s on slide %s (%s :: %s): %s" % (
            r.get("status"), r.get("slide_number"), r.get("source"), r.get("locator"), r.get("verification_note")))
    if evidence_summary.get("declared_only_rows"):
        limitations.append("%d evidence row(s) are source-located/declared without exact quote containment verification; see verification_note in evidence_map.json." % evidence_summary["declared_only_rows"])
    if manifest.get("_stale_warning"):
        limitations.append(manifest["_stale_warning"])
    if not manifest_matches and not manifest.get("_stale_warning"):
        limitations.append("No matching build manifest; byte-preservation and figure placement records may be incomplete.")
    if template_constraint.get("matches_build_manifest") is False:
        limitations.append("The built deck's template SHA-256 does not match the template declared by case.json; rebuild on the authoritative target template.")
    limitations = list(dict.fromkeys(limitations))
    global_uncertainty = spec.get("uncertainty") or []
    if isinstance(global_uncertainty, str):
        global_uncertainty = [global_uncertainty]
    uncertainties = list(dict.fromkeys([str(x) for x in global_uncertainty] + uncertainties))

    # Inputs.
    inputs_out: List[Dict[str, Any]] = []
    discovery = _load_optional(os.path.join(work_dir, "discovery.json"))
    if discovery and discovery.get("files"):
        for f in discovery["files"]:
            inputs_out.append({k: f.get(k) for k in ("id", "path", "kind", "role_guess", "bytes", "sha256")})
    elif input_dir and os.path.isdir(input_dir):
        for root, dirs, files in os.walk(input_dir):
            dirs[:] = sorted(d for d in dirs if not d.startswith("."))
            for f in sorted(files):
                p = os.path.join(root, f)
                inputs_out.append({"path": _rel_posix(p, input_dir), "bytes": os.path.getsize(p), "sha256": sha256_file(p)})
    evidence_index = evidence_index_data
    extraction_status = []
    if evidence_index:
        for s in evidence_index.get("sources") or []:
            extraction_status.append({"path": s.get("path"), "kind": s.get("kind"), "status": s.get("status"),
                                      "method": s.get("method"), "pages": s.get("pages"), "chars": s.get("chars"),
                                      "warnings": s.get("warnings") or []})

    # Artifacts list before writing result.json.
    artifacts: List[Dict[str, Any]] = []
    if os.path.isfile(pptx_path) and _safe_under(pptx_path, out_dir):
        artifacts.append(_artifact(pptx_path, out_dir, "editable_presentation"))
    if os.path.isfile(pdf_path) and _safe_under(pdf_path, out_dir):
        artifacts.append(_artifact(pdf_path, out_dir, "rendered_pdf"))
    if os.path.isdir(png_dir) and _safe_under(png_dir, out_dir):
        for p in sorted(glob.glob(os.path.join(png_dir, "slide-*.png"))):
            artifacts.append(_artifact(p, out_dir, "rendered_slide_png"))
    for p, role in ((ev_json_path, "evidence_map_json"), (ev_csv_path, "evidence_map_csv"), (qa_path, "qa_report"), (cl_path, "change_log")):
        if os.path.isfile(p):
            artifacts.append(_artifact(p, out_dir, role))

    case_meta = {}
    for k in ("title", "title_zh", "audience", "duration_minutes", "duration_seconds", "slide_count", "language", "task_type"):
        if k in case_data:
            case_meta[k] = case_data[k]
    result: Dict[str, Any] = {
        "schema": "slide-evidence-adapter/result-v1",
        "skill": {"name": PPTKIT_SKILL_NAME, "version": PPTKIT_VERSION},
        "case_id": case_id,
        "status": overall,
        "summary": {
            "title": spec.get("title") or case_meta.get("title") or "",
            "slide_count": len(audit.get("slides") or []),
            "language": spec.get("language") or case_meta.get("language"),
            "duration_minutes": spec.get("duration_minutes", case_meta.get("duration_minutes")),
            "timing_seconds_sum": lint.get("metrics", {}).get("timing_seconds_sum"),
            "template_layouts_used": sorted({s.get("layout_name") or "" for s in audit.get("slides") or []}),
            "pictures": lint.get("metrics", {}).get("pictures"),
            "native_tables": lint.get("metrics", {}).get("native_tables"),
            "evidence_rows": len(evidence_rows),
            "evidence_verified_rows": evidence_summary["verified_rows"],
            "evidence_hard_problem_rows": evidence_summary["hard_problem_rows"],
            "evidence_index_available": evidence_summary["index_available"],
            "notes_complete": lint.get("summary", {}).get("checks", {}).get("notes_complete"),
            "render_status": render_status,
        },
        "case_metadata": case_meta,
        "case_constraints_applied": case_constraints,
        "template_constraint_check": template_constraint,
        "inputs": inputs_out,
        "extraction": extraction_status,
        "template": template_info,
        "presentation": {
            "pptx": _rel_posix(pptx_path, out_dir) if _safe_under(pptx_path, out_dir) else pptx_path,
            "pdf": _rel_posix(pdf_path, out_dir) if os.path.isfile(pdf_path) and _safe_under(pdf_path, out_dir) else None,
            "previews_dir": _rel_posix(png_dir, out_dir) if os.path.isdir(png_dir) and _safe_under(png_dir, out_dir) else None,
            "slide_count": len(audit.get("slides") or []),
            "slide_size": audit.get("slide_size"),
            "sha256": audit.get("sha256"),
            "size_bytes": audit.get("size_bytes"),
            "editable": True,
            "master_count": (audit.get("summary") or {}).get("master_count"),
            "layout_count": (audit.get("summary") or {}).get("layout_count"),
            "notes_count": (audit.get("summary") or {}).get("notes_count"),
            "picture_count": (audit.get("summary") or {}).get("picture_count"),
            "table_count": (audit.get("summary") or {}).get("table_count"),
        },
        "slides": result_slides,
        "evidence_map": {"json": _rel_posix(ev_json_path, out_dir), "csv": _rel_posix(ev_csv_path, out_dir),
                          "summary": ev_doc["summary"]},
        "render": verify,
        "render_provenance": {k: render_manifest.get(k) for k in ("schema", "generated_at_utc", "status", "pdf_renderer", "png", "duration_seconds", "warnings", "error") if k in render_manifest},
        "render_provenance_bound": provenance["ok"],
        "render_provenance_checks": provenance,
        "qa": {"lint_status": lint.get("status"), "error_count": lint.get("summary", {}).get("error_count"),
               "warning_count": lint.get("summary", {}).get("warning_count"), "checks": lint.get("summary", {}).get("checks"),
               "metrics": lint.get("metrics"), "errors": lint.get("errors"), "report": _rel_posix(qa_path, out_dir)},
        "evidence_verification": evidence_summary,
        "uncertainty": uncertainties,
        "uncertainties": uncertainties,
        "limitations": limitations,
        "changes": {"log": _rel_posix(cl_path, out_dir), "template_preserved": bool(manifest.get("preserved_all_master_layout_theme_parts")) if manifest_matches else None,
                    "slides_rebuilt_on_layouts": True, "notes_generated": True, "render_provenance_bound": provenance["ok"]},
        "change_log": _rel_posix(cl_path, out_dir),
        "verification": verify,
        "artifacts": artifacts,
        "runtime": {"skill": PPTKIT_SKILL_NAME, "version": PPTKIT_VERSION, "generated_at_utc": utc_now(),
                    "python": platform.python_version(), "platform": platform.platform(),
                    "generator": "pptkit pure-stdlib OOXML engine", "native_trace_note": "This file is an artifact record, not a substitute for the platform-captured native execution trace."},
    }
    # Preserve all original output_contract fields and merge author-supplied extras.
    oc = case_data.get("output_contract", case_data.get("outputContract"))
    if oc is None and isinstance(case_data.get("task"), dict):
        oc = case_data["task"].get("output_contract")
    extras = spec.get("result_extras") or spec.get("output_fields") or {}
    if isinstance(extras, dict):
        for k, v in extras.items():
            result[k] = v
    if oc is not None:
        result["output_contract"] = copy.deepcopy(oc)
        if isinstance(oc, dict):
            for k, v in oc.items():
                if k not in result:
                    result[k] = copy.deepcopy(v)
    requirements = _extract_contract_requirements(oc)
    missing_fields = [f for f in requirements["fields"] if not _has_result_path(result, f)]
    # Check declared file requirements against both result keys and the output directory.
    missing_files = []
    for f in requirements["files"]:
        rel = _normalized_output_rel(f)
        if _has_result_path(result, f) or rel == "result.json" or os.path.exists(os.path.join(out_dir, rel)):
            continue
        missing_files.append(f)
    result["contract_check"] = {
        "output_contract_present": oc is not None,
        "declared_required_fields": requirements["fields"],
        "declared_required_files": requirements["files"],
        "missing_declared_fields": missing_fields,
        "missing_declared_files": missing_files,
        "note": "Heuristically discovered contract keys; the executing agent must read case.json/task.md and place any extra required outputs/fields exactly as specified.",
    }
    # Missing declared files/fields are honest incompleteness, not fabricated values.
    if missing_fields or missing_files:
        if result["status"] == "completed":
            result["status"] = "partial"
        msg = "Declared output contract items still missing: fields=%s files=%s" % (missing_fields, missing_files)
        result["limitations"].append(msg)
    result["case_id"] = case_id
    if result["status"] == "completed":
        result["status_reason"] = "Editable template-native PPTX passed all lint checks, rendered/verified as matching PDF plus per-slide PNG previews with hash-bound render provenance, evidence refs passed source/quote checks, and no declared contract items are missing."
    elif result["status"] == "partial":
        reasons = []
        lint_errors_now = (result.get("qa") or {}).get("error_count") or 0
        if lint_errors_now:
            reasons.append("%d lint error(s) remain" % lint_errors_now)
        if render_status != "verified_pptx_pdf_png":
            reasons.append("render verification is %s" % render_status)
        if not provenance["ok"]:
            reasons.append("render provenance binding failed: " + ", ".join(provenance["failed_checks"]))
        if not ev_verifier.available:
            reasons.append("evidence index missing")
        if evidence_summary["hard_problem_rows"]:
            reasons.append("%d evidence row(s) had source/quote verification problems" % evidence_summary["hard_problem_rows"])
        if not manifest_matches:
            reasons.append("build manifest missing or does not match final PPTX hash")
        if not template_ok:
            reasons.append("built template does not match case-declared template")
        if missing_fields or missing_files:
            reasons.append("declared contract items missing")
        if result.get("status_reason") is None:
            result["status_reason"] = "Partial delivery: " + ("; ".join(reasons) if reasons else "one or more verification gates are incomplete") + "."
    else:
        result["status_reason"] = "A usable editable PPTX was not produced."
    # Final write last.
    write_json(os.path.join(out_dir, "result.json"), result)
    return result


def finalize_to_text(r: Dict[str, Any]) -> str:
    lines = ["PPTKIT FINALIZE status=%s case_id=%s" % (r.get("status"), r.get("case_id"))]
    lines.append("slides=%s render=%s evidence_rows=%s" % (r.get("summary", {}).get("slide_count"), r.get("summary", {}).get("render_status"), r.get("summary", {}).get("evidence_rows")))
    lines.append("pptx=%s" % (r.get("presentation") or {}).get("pptx"))
    if r.get("limitations"):
        lines.append("limitations: %d recorded (see result.json)" % len(r["limitations"]))
    return "\n".join(lines) + "\n"
