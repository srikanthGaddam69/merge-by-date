# merge-by-date

## Web version (no install)
**https://srikanthgaddam69.github.io/merge-by-date/** – drop in photos, scans, PDFs, Word (.docx) and text files, check or edit the detected dates, and download one merged PDF. Runs entirely in your browser; nothing is uploaded. (`index.html`)

## PowerShell version (Windows)

Merge any mix of images (jpg, png, bmp, gif, tif), PDFs, Word documents (docx/doc/rtf/odt) and .txt files into **one PDF, ordered by date**.
Windows only: runs on built-in Windows PowerShell 5.1. Word/text files need Microsoft Word installed (used to convert them to PDF).

```powershell
# Merge a folder (and/or files), reading dates from the documents with OCR
powershell -ExecutionPolicy Bypass -File .\Merge-ByDate.ps1 .\scans -Ocr -Output records.pdf

# Preview detected dates and order only
powershell -ExecutionPolicy Bypass -File .\Merge-ByDate.ps1 a.jpg b.pdf c.png -Ocr -ListOnly
```

## How the date of each document is found
1. A date in the file name (`2026-11-30`, `20261130`, `30-11-2026`, `30.11.2026`)
2. The text of Word/text files (and, in the web version, text PDFs)
3. With `-Ocr` (web: OCR option): the first plausible date printed in the document (`30/11/2026`, `30NOV26`, `2026-11-30`; year 2000+, not in the future), read by Windows OCR
4. EXIF capture date (photos)
5. File last-modified time

Documents are sorted oldest to newest; ties keep file-name order. Every image, PDF or Word page becomes one A4 page.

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
- The web version supports `.docx` (not legacy `.doc`) and adds a sort selector (date / file name / order added); layout of complex Word files is approximated.`n- Must run in `powershell.exe` (5.1), not PowerShell 7.

MIT licensed.
