# doc2ai

[![tests](https://github.com/sayyedscholar/doc2ai/actions/workflows/test.yml/badge.svg)](https://github.com/sayyedscholar/doc2ai/actions/workflows/test.yml)
[![license](https://img.shields.io/badge/license-MIT-blue.svg)](LICENSE)
[![Deploy with Vercel](https://vercel.com/button)](https://vercel.com/new/clone?repository-url=https://github.com/sayyedscholar/doc2ai)

**Turn any document into an AI-ready file — in one click, in your browser.**

**Live demo: [doc2ai.vercel.app](https://doc2ai.vercel.app)** — nothing is uploaded; the conversion runs in your tab.

AI agents can read text, not `.docx` archives, PDF streams or spreadsheet XML. doc2ai converts whatever you drop on it into clean, structured **Markdown** with a machine-readable **manifest**, so an agent can open the output directly and skip the "I can't parse this attachment" round trip.

Everything runs locally in the browser tab. No uploads, no accounts, no server, no dependencies.

```
document.docx / .pdf / .xlsx / .pptx / .odt / .epub / .html / .csv / …
        ↓  doc2ai
report.ai.md      ← Markdown with YAML front-matter (structure, word count, tokens)
manifest.ai.json  ← index of every document: format, size, structure, warnings
bundle.ai.md      ← all documents concatenated into one file for a single prompt
```

---

## Quick start

| How | What to do |
| --- | --- |
| **Windows** | Double-click `start.bat` — it starts a local server (PHP or Python) and opens the app. |
| **Any OS** | Open `index.html` in Chrome, Edge, Firefox or Safari. The app works from the file system too. |
| **Hosted** | Deploy the folder to any static host (Vercel, Netlify, GitHub Pages) — it is plain HTML/CSS/JS. |

Then: drop files or folders → press **Convert** → copy or download the `.ai.md` files.

## Supported input

| Category | Formats |
| --- | --- |
| Documents | `.docx` `.docm` `.dotx` (Word), `.odt` (OpenDocument), `.rtf`, `.txt`, `.md` |
| PDF | `.pdf` - selectable text, headings, lists, ruled tables, multi-column reading order, automatic OCR fallback for scanned pages (including CCITT fax scans), OCR of images on text pages |
| Spreadsheets | `.xlsx` `.xlsm` (Excel), `.ods`, `.csv`, `.tsv` |
| Presentations | `.pptx` `.ppsx` (PowerPoint, incl. speaker notes), `.odp` |
| Web | `.html` `.htm` `.xhtml`, `.epub` |
| Data | `.json` `.geojson` `.ipynb`, `.xml` `.yaml` `.toml` `.ini` `.env` |
| E-mail | `.eml` |
| Code | 100+ extensions — `.js` `.ts` `.py` `.php` `.java` `.cs` `.go` `.rs` `.sql` `.sh` `.ps1` … |
| Archives | `.zip` containing any of the above |
| Legacy (best effort) | `.doc` `.xls` `.ppt` |
| Images | `.png` `.jpg` `.jpeg` `.gif` `.webp` `.bmp` `.tif` `.tiff` `.avif` `.heic` - OCR in 26 languages (selectable in the queue bar), with table reconstruction |
| Vector images | `.svg` — markup and embedded text |

`.docx`, `.xlsx` and `.pptx` are detected by content, not just by extension, so mislabelled files still convert.

## What the output looks like

```markdown
---
ai_ready: true
generator: "doc2ai"
schema: "doc2ai/document@1"
source: "reports/q3.docx"
format: "docx"
converted: "2026-11-20T16:29:57+05:30"
title: "Quarterly Operations Report"
words: 812
tokens_est: 1100
source_bytes: 48213
structure:
  paragraphs: 96
  headings: 14
  tables: 3
  listItems: 22
---

# Quarterly Operations Report

## Overview

Revenue grew **18%** year over year, driven by *new markets*.

| Region | Revenue | Growth |
| --- | --- | --- |
| North | 1.2M | 22% |
```

Headings, bold/italic, lists (bullet and numbered), tables, footnotes, speaker notes and page markers are preserved as Markdown. The front-matter tells an agent what the document is, how big it is and how it is structured before it reads a single line.

The **manifest** (`manifest.ai.json`) is the index for agents that need to pick the right file:

```json
{
  "schema": "doc2ai/manifest@1",
  "summary": { "documents": 8, "failed": 0, "words": 168, "tokens_est": 313 },
  "documents": [
    { "source": "q3.docx", "output": "q3.ai.md", "format": "docx", "tokens_est": 79,
      "structure": { "paragraphs": 96, "headings": 14, "tables": 3 } }
  ]
}
```

The **bundle** (`bundle.ai.md`) is every converted document in one file, with a table of contents — paste it into any chat or point a single-file agent at it.

## Features

- **Batch and folders** — drop a whole directory tree; the relative paths are kept in the output names.
- **Nothing leaves the machine** — all parsing happens in the tab. Works offline after the page loads.
- **No dependencies** - no npm packages, no build step, no server-side code. ~7,000 lines of vanilla JS. The optional OCR engine is lazy-loaded from a pinned CDN build only when an image, scanned PDF page or embedded image is converted.
- **Real parsers, not text scraping** — ZIP/OOXML/ODF container reading, PDF object and object-stream parsing with `ToUnicode` CMaps, XML tree parsing.
- **Spreadsheet fidelity** - merged cells are expanded, stacked header rows are folded into readable column names, and percent/currency/thousands/zero-padded number formats are kept. Floating-point noise is rounded, and cells whose formulas were never calculated are flagged instead of silently looking empty. Sheets are processed in full by default; optional row/column caps are available if you want a smaller output.
- **Image OCR in 26 languages** - photos and screenshots are read with Tesseract.js and aligned text is rebuilt into Markdown tables. Pick the OCR language in the queue bar: English, Arabic, Urdu, Hindi, Bengali, Persian, Chinese (Simplified/Traditional), Japanese, Korean, Russian, Ukrainian, Greek, Hebrew, Turkish, Spanish, French, German, Portuguese, Italian, Dutch, Polish, Indonesian, Vietnamese, Thai or Swahili. The engine and language data are downloaded the first time you convert an image and then cached; recognition runs inside the tab, so the image never leaves the machine.
- **Scanned PDF OCR fallback** - pages with no text layer have their embedded images extracted and OCR'd automatically - all scanned pages by default - with the same table reconstruction. Embedded JPEG, Flate/raw bitmaps, indexed palettes and CCITT Group 3/4 fax scans are supported. Pages that already have a text layer are read directly.
- **Embedded image OCR** - images inside Word and PowerPoint files, and images on text-based PDF pages, are OCR'd when *OCR embedded images* is enabled (on by default in the browser). Results are added under an "Embedded images (OCR)" section so charts, screenshots and scanned inserts contribute their text.
- **Multi-column PDF reading order** - the parser detects vertical column gutters and reads each column top-to-bottom, keeping full-width titles and footers as anchors instead of interleaving the columns line by line.
- **Compact output mode** - tick *Compact output* to trim formatting overhead before spending tokens: minimal YAML front-matter, tighter table pipes, and no PDF page dividers. Document text, headings, lists (including nesting) and code fences are untouched; the saved token estimate is shown in the results.
- **Honest output** - every document carries warnings when something was approximated (OCR, embedded images, legacy formats, truncated sheets).
- **Download options** — single file, bundle, manifest, or everything as one ZIP. Downloads go to your browser's normal Downloads folder, and same-named source files get distinct output names so one never overwrites another.

## Project layout

```
doc2ai/
├── index.html              # the app
├── start.bat               # local launcher (PHP or Python)
├── assets/
│   ├── app.js              # UI controller: queue, conversion, results
│   ├── css/app.css         # theme (dark + light)
│   └── lib/
│       ├── zip.js          # ZIP reader (inflate) + writer (store)
│       ├── xml.js          # small namespace-aware XML parser
│       ├── docx.js         # WordprocessingML → Markdown
│       ├── xlsx.js         # SpreadsheetML → Markdown tables (merges, formats, dates, formulas)
│       ├── pptx.js         # PresentationML → Markdown (incl. notes)
│       ├── odf.js          # ODT / ODS / ODP
│       ├── pdf.js          # PDF text extraction (objects, ObjStm, CMaps, content streams)
│       ├── html.js         # HTML → Markdown
│       ├── text.js         # text, Markdown, CSV/TSV, JSON, code, notebooks, e-mail
│       ├── rtf.js          # RTF
│       ├── ocr.js          # image/scanned-PDF OCR (26 languages), embedded-image OCR, table reconstruction
│       └── convert.js      # dispatcher, front-matter, manifest, bundle, ZIP output
├── samples/                # sample documents to try
└── tests/selftest.cjs      # builds documents in memory and converts them
```

## Tests

```bash
node tests/selftest.cjs                  # 30 checks across every supported format
node tests/selftest.cjs --dump           # also print every converted document
node tests/selftest.cjs --write-samples  # regenerate samples/
```

The suite builds real OOXML/ODF/PDF files in memory (including a deflate-compressed PDF and one with object streams + a `ToUnicode` CMap), converts them, asserts on the Markdown, then round-trips the output ZIP.

## Deploy

**Vercel:** import the repository and deploy with the default settings — it is a static site, no build command, no framework preset.

**GitHub Pages:** push the repository, then *Settings → Pages → Deploy from branch → main / root*.

**Netlify / Cloudflare Pages:** drag the folder in, or connect the repo with an empty build command and `.` as the publish directory.

## Limitations

- **OCR accuracy depends on the image and language.** OCR downloads the engine and the selected language data on first use and works best on sharp, high-contrast text; handwriting is still unsupported, and using the wrong OCR language for a script gives poor results. Choose the language in the queue bar (Latin, Arabic/Urdu/Persian, Indic, CJK, Cyrillic, Greek, Hebrew, Thai and more). Scanned PDFs are OCR'd from their embedded page images (JPEG, Flate/raw bitmaps, indexed palettes and CCITT Group 3/4 fax scans); JBIG2- or JPEG2000-only scans are still skipped. All scanned pages are processed by default; a `maxOcrPages` option can cap this when calling the library directly.
- **Images inside documents** are OCR'd in Word, PowerPoint and on text-based PDF pages when *OCR embedded images* is enabled (on by default); other embedded images remain marked `[image]`. OCR results are approximate and should be verified for numbers and names.
- **PDF layout** is reconstructed from text positions. Two-column (and nested multi-column) layouts with a clear gutter are read column by column; irregular magazine layouts, rotated text, text in graphics or unusual table/multi-column mixes may still read out of order.
- **Legacy `.doc/.xls/.ppt`** use a best-effort text recovery - re-save as the modern format for a faithful conversion.
- **Encrypted files** cannot be read without the password.
- **Very large sheets** are no longer truncated by default, but they can produce Markdown too large for an LLM context. Use the *Sheet rows* and *Columns* fields in the queue bar (or the `maxRows` / `maxCols` options) to cap them; a truncation note is added when a cap applies.

## Privacy

Files are read with the browser's File API and parsed in memory. Documents are never uploaded anywhere. Text-only conversions make no network requests after loading; the first conversion that needs OCR downloads the Tesseract engine and the selected language data, then caches them for later use. The OCR language selection and embedded-image OCR toggle are stored locally in your browser only.

## License

MIT
