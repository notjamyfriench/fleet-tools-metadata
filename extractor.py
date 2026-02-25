#!/usr/bin/env python3
"""
fleet-tools-metadata: Multi-format document metadata extractor

Supports: PDF, DOCX, PPTX, JPG, PNG, GIF, BMP, TIFF, WEBP
Outputs:  metadata.csv  +  summary.json

Usage:
    python extractor.py <input_dir> [--csv out.csv] [--json out.json] [--workers N]
"""

import csv
import json
import sys
import time
import traceback
from datetime import datetime
from pathlib import Path
from concurrent.futures import ThreadPoolExecutor, as_completed
from typing import Any, Dict, Optional

# ── Optional dependencies ──────────────────────────────────────────────────────
try:
    import pypdf
    HAS_PYPDF = True
except ImportError:
    HAS_PYPDF = False

try:
    from docx import Document as DocxDocument
    HAS_DOCX = True
except ImportError:
    HAS_DOCX = False

try:
    from pptx import Presentation
    from pptx.enum.shapes import MSO_SHAPE_TYPE
    HAS_PPTX = True
except ImportError:
    HAS_PPTX = False

try:
    from PIL import Image, ExifTags
    HAS_PIL = True
except ImportError:
    HAS_PIL = False

try:
    from langdetect import detect, LangDetectException
    HAS_LANGDETECT = True
except ImportError:
    HAS_LANGDETECT = False


# ── Schema ─────────────────────────────────────────────────────────────────────
CSV_FIELDS = [
    "filename", "filepath", "format", "file_size_bytes",
    "page_count", "width_px", "height_px",
    "encoding", "creation_date", "modified_date",
    "color_space", "has_images", "title", "author",
    "language", "status", "error",
]

IMAGE_EXTENSIONS = {".jpg", ".jpeg", ".png", ".gif", ".bmp", ".tiff", ".tif", ".webp"}
SUPPORTED_EXTENSIONS = {".pdf", ".docx", ".pptx"} | IMAGE_EXTENSIONS


# ── Helpers ────────────────────────────────────────────────────────────────────
def _safe(v: Any, maxlen: int = 255) -> Optional[str]:
    if v is None:
        return None
    s = str(v).strip()
    return s[:maxlen] or None


def _fs_stats(path: Path) -> Dict[str, Any]:
    st = path.stat()
    return {
        "file_size_bytes": st.st_size,
        "creation_date": datetime.fromtimestamp(st.st_ctime).isoformat(),
        "modified_date": datetime.fromtimestamp(st.st_mtime).isoformat(),
    }


def _lang(text: str) -> Optional[str]:
    if not HAS_LANGDETECT or not text.strip():
        return None
    try:
        return detect(text)
    except Exception:
        return None


# ── Format extractors ──────────────────────────────────────────────────────────
def _pdf(path: Path) -> Dict[str, Any]:
    m: Dict[str, Any] = {"format": "PDF", "encoding": "binary"}
    if not HAS_PYPDF:
        return {**m, "status": "error", "error": "pypdf not installed"}
    try:
        with open(path, "rb") as f:
            rdr = pypdf.PdfReader(f, strict=False)
            m["page_count"] = len(rdr.pages)
            info = rdr.metadata or {}
            m["title"] = _safe(info.get("/Title"))
            m["author"] = _safe(info.get("/Author"))
            for src, dst in (("/CreationDate", "creation_date"), ("/ModDate", "modified_date")):
                v = info.get(src)
                if v:
                    m[dst] = _safe(v, 50)
            if rdr.pages:
                mb = rdr.pages[0].get("/MediaBox")
                if mb and len(mb) >= 4:
                    m["width_px"] = float(mb[2])
                    m["height_px"] = float(mb[3])
            has_img = False
            for page in rdr.pages[:10]:
                for key in page.get("/Resources", {}).get("/XObject", {}):
                    xo = page["/Resources"]["/XObject"][key]
                    if getattr(xo, "get", lambda *_: None)("/Subtype") == "/Image":
                        has_img = True
                        break
                if has_img:
                    break
            m["has_images"] = has_img
            m["color_space"] = None
            m["status"] = "ok"
    except Exception as e:
        m["status"] = "error"
        m["error"] = str(e)[:250]
    return m


def _docx(path: Path) -> Dict[str, Any]:
    m: Dict[str, Any] = {"format": "DOCX", "encoding": "UTF-8",
                          "width_px": None, "height_px": None, "color_space": None}
    if not HAS_DOCX:
        return {**m, "status": "error", "error": "python-docx not installed"}
    try:
        doc = DocxDocument(str(path))
        cp = doc.core_properties
        m["title"] = _safe(cp.title)
        m["author"] = _safe(cp.author)
        if cp.created:
            m["creation_date"] = cp.created.isoformat()
        if cp.modified:
            m["modified_date"] = cp.modified.isoformat()
        pg = 1
        for para in doc.paragraphs:
            for run in para.runs:
                xml = getattr(getattr(run, "_r", None), "xml", "") or ""
                pg += xml.count('w:type="page"')
        m["page_count"] = max(pg, 1)
        m["has_images"] = bool(doc.inline_shapes)
        text = " ".join(p.text for p in doc.paragraphs[:30])[:800]
        m["language"] = _lang(text)
        m["status"] = "ok"
    except Exception as e:
        m["status"] = "error"
        m["error"] = str(e)[:250]
    return m


def _pptx(path: Path) -> Dict[str, Any]:
    m: Dict[str, Any] = {"format": "PPTX", "encoding": "UTF-8", "color_space": None}
    if not HAS_PPTX:
        return {**m, "status": "error", "error": "python-pptx not installed"}
    try:
        prs = Presentation(str(path))
        cp = prs.core_properties
        m["title"] = _safe(cp.title)
        m["author"] = _safe(cp.author)
        if cp.created:
            m["creation_date"] = cp.created.isoformat()
        if cp.modified:
            m["modified_date"] = cp.modified.isoformat()
        m["page_count"] = len(prs.slides)
        m["width_px"] = prs.slide_width.pt
        m["height_px"] = prs.slide_height.pt
        has_img = any(
            shape.shape_type == MSO_SHAPE_TYPE.PICTURE
            for slide in prs.slides for shape in slide.shapes
        )
        m["has_images"] = has_img
        parts = [shape.text for slide in prs.slides[:3]
                 for shape in slide.shapes if hasattr(shape, "text")]
        m["language"] = _lang(" ".join(parts)[:800])
        m["status"] = "ok"
    except Exception as e:
        m["status"] = "error"
        m["error"] = str(e)[:250]
    return m


def _image(path: Path) -> Dict[str, Any]:
    ext = path.suffix.upper().lstrip(".")
    m: Dict[str, Any] = {"format": ext, "has_images": True, "page_count": 1,
                          "title": None, "author": None, "language": None}
    if not HAS_PIL:
        return {**m, "status": "error", "error": "Pillow not installed"}
    try:
        with Image.open(path) as img:
            m["width_px"] = img.width
            m["height_px"] = img.height
            m["color_space"] = img.mode
            m["encoding"] = img.format or ext
            try:
                exif_raw = img._getexif()  # type: ignore[attr-defined]
                if exif_raw:
                    exif = {ExifTags.TAGS.get(k, k): v for k, v in exif_raw.items()}
                    dt = exif.get("DateTime") or exif.get("DateTimeOriginal")
                    if dt:
                        m["creation_date"] = str(dt)
                    if "Artist" in exif:
                        m["author"] = _safe(exif["Artist"])
                    if "ImageDescription" in exif:
                        m["title"] = _safe(exif["ImageDescription"])
            except Exception:
                pass
        m["status"] = "ok"
    except Exception as e:
        m["status"] = "error"
        m["error"] = str(e)[:250]
    return m


def _dispatch(path: Path) -> Dict[str, Any]:
    ext = path.suffix.lower()
    if ext == ".pdf":
        return _pdf(path)
    if ext == ".docx":
        return _docx(path)
    if ext == ".pptx":
        return _pptx(path)
    if ext in IMAGE_EXTENSIONS:
        return _image(path)
    return {"format": ext.lstrip(".").upper() or "UNKNOWN",
            "status": "unsupported", "error": f"Unsupported: {ext}"}


def extract_file(path: Path) -> Dict[str, Any]:
    rec: Dict[str, Any] = {f: None for f in CSV_FIELDS}
    rec["filename"] = path.name
    rec["filepath"] = str(path.resolve())
    rec["status"] = "ok"
    try:
        rec.update(_fs_stats(path))
    except Exception as e:
        rec["status"] = "error"
        rec["error"] = f"FS error: {e}"
        return rec
    try:
        rec.update(_dispatch(path))
    except Exception as e:
        rec["status"] = "error"
        rec["error"] = f"Extraction error: {str(e)[:200]}"
    return rec


# ── Batch ──────────────────────────────────────────────────────────────────────
def process_directory(
    input_dir: str,
    output_csv: str = "metadata.csv",
    output_json: str = "summary.json",
    max_workers: int = 8,
) -> Dict[str, Any]:
    base = Path(input_dir)
    if not base.exists():
        raise FileNotFoundError(f"Not found: {input_dir}")

    files = [f for f in base.rglob("*")
             if f.is_file() and f.suffix.lower() in SUPPORTED_EXTENSIONS]
    if not files:
        print(f"No supported files in: {input_dir}")
        return {"total_files": 0}

    print(f"Processing {len(files)} file(s) with {max_workers} workers…")
    t0 = time.perf_counter()
    results = []

    with ThreadPoolExecutor(max_workers=max_workers) as pool:
        fmap = {pool.submit(extract_file, f): f for f in files}
        for fut in as_completed(fmap):
            fp = fmap[fut]
            try:
                rec = fut.result()
            except Exception as exc:
                rec = {f: None for f in CSV_FIELDS}
                rec.update({"filename": fp.name, "filepath": str(fp),
                             "status": "error", "error": str(exc)[:250]})
            results.append(rec)
            icon = "OK" if rec.get("status") == "ok" else "ERR"
            print(f"  [{icon}] {fp.name} [{rec.get('status')}]")

    elapsed = time.perf_counter() - t0

    with open(output_csv, "w", newline="", encoding="utf-8") as fh:
        w = csv.DictWriter(fh, fieldnames=CSV_FIELDS, extrasaction="ignore")
        w.writeheader()
        w.writerows(results)

    fmt_dist: Dict[str, int] = {}
    ok = err = sz = img = 0
    errors = []
    for r in results:
        fmt = r.get("format") or "UNKNOWN"
        fmt_dist[fmt] = fmt_dist.get(fmt, 0) + 1
        if r.get("status") == "ok":
            ok += 1
        else:
            err += 1
            errors.append({"file": r.get("filepath"), "error": r.get("error")})
        sz  += r.get("file_size_bytes") or 0
        img += bool(r.get("has_images"))

    summary = {
        "generated_at": datetime.now().isoformat(),
        "input_directory": str(base.resolve()),
        "processing_time_seconds": round(elapsed, 3),
        "total_files": len(files),
        "successful": ok,
        "errors": err,
        "format_distribution": fmt_dist,
        "total_size_bytes": sz,
        "total_size_mb": round(sz / 1_048_576, 3),
        "files_with_images": img,
        "language_detection_enabled": HAS_LANGDETECT,
        "error_details": errors,
    }
    with open(output_json, "w", encoding="utf-8") as fh:
        json.dump(summary, fh, indent=2, ensure_ascii=False)

    print(f"\nDone in {elapsed:.3f}s | CSV: {output_csv} | JSON: {output_json}")
    return summary


# ── CLI ─────────────────────────────────────────────────────────────────────────
def main() -> int:
    import argparse
    p = argparse.ArgumentParser(description=__doc__,
                                formatter_class=argparse.RawDescriptionHelpFormatter)
    p.add_argument("input_dir")
    p.add_argument("--csv",     default="metadata.csv")
    p.add_argument("--json",    default="summary.json")
    p.add_argument("--workers", type=int, default=8)
    args = p.parse_args()
    try:
        s = process_directory(args.input_dir, args.csv, args.json, args.workers)
        print(f"Result: {s['successful']}/{s['total_files']} OK, "
              f"{s['errors']} error(s), {s['processing_time_seconds']}s")
        return 0 if s["errors"] == 0 else 1
    except Exception as exc:
        print(f"Fatal: {exc}", file=sys.stderr)
        traceback.print_exc()
        return 2


if __name__ == "__main__":
    sys.exit(main())
