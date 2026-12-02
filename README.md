# merge-by-date

## Web version (no install)
**https://srikanthgaddam69.github.io/merge-by-date/** – drop in photos, scans and PDFs, check or edit the detected dates, and download one merged PDF. Runs entirely in your browser; nothing is uploaded. (`index.html`)

## PowerShell version (Windows)

Merge any mix of images (jpg, png, bmp, gif, tif) and PDFs into **one PDF, ordered by date**.
Windows only, no installs: runs on built-in Windows PowerShell 5.1.

```powershell
# Merge a folder (and/or files), reading dates from the documents with OCR
powershell -ExecutionPolicy Bypass -File .\Merge-ByDate.ps1 .\scans -Ocr -Output records.pdf

# Preview detected dates and order only
powershell -ExecutionPolicy Bypass -File .\Merge-ByDate.ps1 a.jpg b.pdf c.png -Ocr -ListOnly
```

## How the date of each document is found
1. A date in the file name (`2026-11-30`, `20261130`, `30-11-2026`, `30.11.2026`)
2. With `-Ocr`: the first plausible date printed in the document (`30/11/2026`, `30NOV26`, `2026-11-30`; year 2000+, not in the future), read by Windows OCR
3. EXIF capture date (photos)
4. File last-modified time

Documents are sorted oldest to newest; ties keep file-name order. Every image or PDF page becomes one A4 page.

## Options
| Option | Meaning |
|---|---|
| `-Path` | Files and/or folders (recursive) |
| `-Output` | Output PDF (default `merged.pdf`) |
| `-SortBy` | `Auto` (date, default), `Name`, `Modified`, `Given` (keep input order) |
| `-Ocr` | Detect dates from document contents |
| `-Descending` | Newest first |
| `-ListOnly` | Print order, don't write the PDF |

## Notes
- Pages are rasterised (JPEG, max ~300 dpi), so text in input PDFs is not selectable in the output.
- OCR accuracy depends on the scan; check with `-ListOnly`, and rename files with a date to override.
- Must run in `powershell.exe` (5.1), not PowerShell 7.

MIT licensed.
