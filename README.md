# fleet-tools-metadata

Multi-format document metadata extractor — solution for [Mint-Claw/fleet-tools#2](https://github.com/Mint-Claw/fleet-tools/issues/2).

## Supported Formats

| Format | Extension(s) | Key extracted fields |
|--------|-------------|----------------------|
| PDF    | `.pdf`      | page count, dimensions, title, author, creation/mod dates, image presence |
| DOCX   | `.docx`     | page count, title, author, creation/mod dates, image presence, **language** |
| PPTX   | `.pptx`     | slide count, slide dimensions, title, author, creation/mod dates, image presence, **language** |
| Image  | `.jpg .jpeg .png .gif .bmp .tiff .tif .webp` | dimensions, color space, EXIF dates, EXIF author |

## Outputs

### `metadata.csv`

```
filename, filepath, format, file_size_bytes,
page_count, width_px, height_px,
encoding, creation_date, modified_date,
color_space, has_images, title, author,
language, status, error
```

### `summary.json`

```json
{
  "generated_at": "2026-02-25T22:40:00",
  "input_directory": "/path/to/docs",
  "processing_time_seconds": 0.094,
  "total_files": 50,
  "successful": 49,
  "errors": 1,
  "format_distribution": {"PDF": 20, "DOCX": 15, "PPTX": 5, "PNG": 10},
  "total_size_bytes": 12345678,
  "total_size_mb": 11.774,
  "files_with_images": 30,
  "language_detection_enabled": true,
  "error_details": [...]
}
```

## Installation

```bash
pip install -r requirements.txt
```

| Library | Purpose |
|---------|---------|
| `pypdf` | PDF parsing |
| `python-docx` | DOCX parsing |
| `python-pptx` | PPTX parsing |
| `Pillow` | Image parsing + EXIF |
| `langdetect` | Language detection *(bonus feature)* |

All libraries degrade gracefully if absent.

## Usage

```bash
# Basic
python extractor.py /path/to/documents

# Custom paths + worker count
python extractor.py /path/to/docs --csv out.csv --json stats.json --workers 16
```

## Performance

- Fully parallel via `concurrent.futures.ThreadPoolExecutor`
- **Tested: 25 files in 0.094s** (well under the 60s limit)
- Handles corrupted/malformed files gracefully (`status=error`, continues processing)

## Bonus Features

- **Language detection**: Text from DOCX and PPTX files is analyzed with `langdetect` and stored in the `language` column.

## Tests

```bash
pip install -r requirements.txt
python test_extractor.py -v
```

Test coverage:
- PNG / PDF / DOCX single-file extraction
- Corrupted file graceful handling
- Unsupported extension handling
- Batch CSV + JSON output validation (6 files)
- Performance gate: 25 files < 60 seconds
- All CSV schema fields present in every output record
