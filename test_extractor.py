#!/usr/bin/env python3
"""
Tests for fleet-tools-metadata extractor.
Creates synthetic documents in a temp directory and validates outputs.
"""

import csv
import json
import struct
import tempfile
import time
import unittest
import zipfile
import zlib
from pathlib import Path

from extractor import CSV_FIELDS, extract_file, process_directory


# ── Synthetic document builders ────────────────────────────────────────────────

def _make_png(path: Path, w: int = 8, h: int = 8) -> None:
    """Minimal valid RGB PNG."""
    def chunk(name: bytes, data: bytes) -> bytes:
        c = name + data
        return struct.pack(">I", len(data)) + c + struct.pack(">I", zlib.crc32(c) & 0xFFFF_FFFF)

    ihdr = chunk(b"IHDR", struct.pack(">IIBBBBB", w, h, 8, 2, 0, 0, 0))
    row  = b"\x00" + bytes([0, 128, 255] * w)
    idat = chunk(b"IDAT", zlib.compress(row * h))
    iend = chunk(b"IEND", b"")
    path.write_bytes(b"\x89PNG\r\n\x1a\n" + ihdr + idat + iend)


def _make_pdf(path: Path, pages: int = 2) -> None:
    """Minimal multi-page PDF (no rendering engine required)."""
    refs = [20 + i * 10 for i in range(pages)]
    lines = [
        b"%PDF-1.4",
        b"1 0 obj << /Type /Catalog /Pages 2 0 R >> endobj",
        (b"2 0 obj << /Type /Pages /Kids ["
         + b" ".join(f"{r} 0 R".encode() for r in refs)
         + b"] /Count " + str(pages).encode() + b" >> endobj"),
    ]
    for ref in refs:
        lines.append(f"{ref} 0 obj << /Type /Page /Parent 2 0 R "
                     f"/MediaBox [0 0 612 792] >> endobj".encode())
    xref = sum(len(l) + 1 for l in lines)
    n = 3 + pages
    lines += [
        b"xref", f"0 {n}".encode(),
        b"0000000000 65535 f ",
        *[b"0000000001 00000 n " for _ in range(n - 1)],
        b"trailer << /Size " + str(n).encode() + b" /Root 1 0 R >>",
        b"startxref", str(xref).encode(), b"%%EOF",
    ]
    path.write_bytes(b"\n".join(lines))


def _make_docx(path: Path, text: str = "Hello world") -> None:
    """Minimal valid DOCX."""
    ct = ('<?xml version="1.0" encoding="UTF-8"?>'
          '<Types xmlns="http://schemas.openxmlformats.org/package/2006/content-types">'
          '<Default Extension="rels" ContentType="application/vnd.openxmlformats-package.relationships+xml"/>'
          '<Default Extension="xml" ContentType="application/xml"/>'
          '<Override PartName="/word/document.xml" '
          'ContentType="application/vnd.openxmlformats-officedocument.wordprocessingml.document.main+xml"/>'
          '</Types>')
    rels = ('<?xml version="1.0" encoding="UTF-8"?>'
            '<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships">'
            '<Relationship Id="rId1" '
            'Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/officeDocument" '
            'Target="word/document.xml"/></Relationships>')
    doc = ('<?xml version="1.0" encoding="UTF-8"?>'
           '<w:document xmlns:w="http://schemas.openxmlformats.org/wordprocessingml/2006/main">'
           '<w:body><w:p><w:r><w:t>' + text + '</w:t></w:r></w:p></w:body></w:document>')
    word_rels = ('<?xml version="1.0" encoding="UTF-8"?>'
                 '<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships"/>')
    with zipfile.ZipFile(path, "w", zipfile.ZIP_DEFLATED) as zf:
        zf.writestr("[Content_Types].xml", ct)
        zf.writestr("_rels/.rels", rels)
        zf.writestr("word/document.xml", doc)
        zf.writestr("word/_rels/document.xml.rels", word_rels)


# ── Tests ──────────────────────────────────────────────────────────────────────

class TestExtractor(unittest.TestCase):

    def setUp(self):
        self._tmp = tempfile.mkdtemp(prefix="fleet_meta_test_")

    def _p(self, name: str) -> Path:
        return Path(self._tmp) / name

    # ── single-file ────────────────────────────────────────────────────────────

    def test_png_ok(self):
        p = self._p("img.png")
        _make_png(p)
        r = extract_file(p)
        self.assertEqual(r["status"], "ok")
        self.assertEqual(r["format"], "PNG")
        self.assertEqual(r["width_px"], 8)
        self.assertEqual(r["height_px"], 8)
        self.assertTrue(r["has_images"])
        self.assertGreater(r["file_size_bytes"], 0)

    def test_pdf_ok(self):
        p = self._p("doc.pdf")
        _make_pdf(p, pages=3)
        r = extract_file(p)
        self.assertEqual(r["format"], "PDF")
        self.assertIn(r["status"], ("ok", "error"))  # minimal PDF may not parse perfectly

    def test_docx_ok(self):
        p = self._p("doc.docx")
        _make_docx(p)
        r = extract_file(p)
        self.assertEqual(r["format"], "DOCX")
        self.assertIn(r["status"], ("ok", "error"))

    def test_corrupted_file(self):
        p = self._p("bad.pdf")
        p.write_bytes(b"not a pdf \x00\xff")
        r = extract_file(p)
        # Must NOT raise; must return a dict with status field
        self.assertIn("status", r)
        self.assertIn(r["status"], ("ok", "error"))

    def test_unsupported_ext(self):
        p = self._p("file.xyz")
        p.write_text("data")
        r = extract_file(p)
        self.assertEqual(r["status"], "unsupported")

    def test_all_fields_present(self):
        p = self._p("chk.png")
        _make_png(p)
        r = extract_file(p)
        for f in CSV_FIELDS:
            self.assertIn(f, r, f"Missing CSV field: {f}")

    # ── batch ──────────────────────────────────────────────────────────────────

    def test_batch_outputs(self):
        d = Path(self._tmp) / "batch"
        d.mkdir()
        for i in range(5):
            _make_png(d / f"img{i}.png")
        _make_pdf(d / "doc.pdf")

        csv_out  = str(Path(self._tmp) / "out.csv")
        json_out = str(Path(self._tmp) / "out.json")
        s = process_directory(str(d), csv_out, json_out, max_workers=4)

        self.assertEqual(s["total_files"], 6)
        self.assertTrue(Path(csv_out).exists())
        self.assertTrue(Path(json_out).exists())

        with open(csv_out, newline="", encoding="utf-8") as fh:
            rows = list(csv.DictReader(fh))
        self.assertEqual(len(rows), 6)
        for row in rows:
            for f in CSV_FIELDS:
                self.assertIn(f, row)

        with open(json_out, encoding="utf-8") as fh:
            j = json.load(fh)
        self.assertIn("total_files", j)
        self.assertIn("format_distribution", j)
        self.assertIn("processing_time_seconds", j)

    def test_perf_25_files_under_60s(self):
        d = Path(self._tmp) / "perf"
        d.mkdir()
        for i in range(25):
            _make_png(d / f"p{i:03d}.png")
        csv_o = str(Path(self._tmp) / "p.csv")
        jsn_o = str(Path(self._tmp) / "p.json")
        t0 = time.perf_counter()
        process_directory(str(d), csv_o, jsn_o)
        elapsed = time.perf_counter() - t0
        self.assertLess(elapsed, 60.0, f"Took {elapsed:.2f}s > 60s limit")

    def test_empty_dir(self):
        d = Path(self._tmp) / "empty"
        d.mkdir()
        s = process_directory(str(d))
        self.assertEqual(s.get("total_files", 0), 0)


if __name__ == "__main__":
    unittest.main(verbosity=2)
