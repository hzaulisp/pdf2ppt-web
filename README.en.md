# PDF to Editable PPT (Web Edition)

A fully local PDF → PPTX converter with a browser interface.

Drop a PDF into the page and download a **truly editable PowerPoint file**: text, tables, shapes and charts become native PowerPoint objects, not a pile of page images. Everything runs on your machine — **no network, no upload, no API key**.

[中文说明](README.md)

---

## Quick start

Requires Python 3.9+.

```bash
pip install -r requirements.txt
python web_app.py
```

The browser opens <http://127.0.0.1:8765> automatically. Drag PDFs onto the dashed area (or click to pick files — multiple files are supported), watch the progress, then hit **Download PPTX**. Close the terminal window to stop the server.

On Windows you can also double-click `启动网页版.bat`.

### HTTP API

| Method | Path | Description |
|---|---|---|
| GET | `/` | Upload page |
| POST | `/api/convert` | Multipart form with field `file`; returns `{"task_id": "..."}` |
| GET | `/api/status?task=...` | Progress and state (`queued` / `running` / `done` / `error`) |
| GET | `/api/download?task=...` | Download the generated PPTX |

Conversion runs in a background thread per task, each task gets its own temporary directory, so concurrent submissions just work.

---

## What you get

The default `native` mode **never lays down a full-page background image**. Every element is rebuilt as a native PowerPoint object, individually selectable and editable.

- **Style fidelity** — font size, typeface, colour, bold/italic restored per text run; `a:latin` / `a:ea` / `a:cs` are all written so CJK text doesn't fall back to the theme font
- **Bold detection** — combines the PDF `flags` bit with font-name keywords (`HES`, `Bold`, `Heavy`, `msyhbd`, …), because some exporters only encode weight in the font name and leave `flags` at 0
- **Font mapping** — HYQiHei → Microsoft YaHei, HYMediumLine → DengXian, Source Han Serif → SimSun, with graceful fallback
- **Paragraph aggregation** — consecutive PDF lines that belong to one paragraph are merged into a single text frame with multiple paragraphs, instead of one text box per line
- **Native bullets** — list markers use PowerPoint's own bullet properties (`a:buChar` + `a:buFont`), not characters stuffed into the body text
- **Native tables** — real grids are recovered by clustering vector h/v lines, merged cells are inferred from missing dividers, alignment is inferred from text position, and only edges that actually exist get borders
- **Shape reconstruction** — vector graphics become native shapes, including Bézier paths, semi-transparent fills and hairline borders
- **Z-order preservation** — the `spTree` is reordered according to the PDF content stream, so backgrounds, cards, tables and text keep their original stacking
- **Watermark removal** — three-layer detection (keywords, cross-page repetition, geometry); text watermarks simply aren't emitted, and PDF-level redaction is supported for the rest
- **Image decoding** — images go through `fitz.Pixmap(doc, xref)` for correct colour-space decoding and smask alpha compositing; inverted images are corrected
- **OCR completion** — some exporters slice text into per-glyph images; RapidOCR detects those clusters and turns them back into editable text boxes, degrading silently when the OCR dependency is absent
- **Layout** — keeps the PDF's original page size (`layout=auto`) and scales proportionally without stretching

---

## Project layout

```
pdf2ppt-web/
├── web_app.py            # HTTP server and API
├── engine.py             # fixed-parameter conversion entry point
├── convert.py            # conversion pipeline
├── web/
│   └── index.html        # single-page UI (zero external dependencies)
├── core/
│   ├── analyzer.py       # text / image / vector / table parsing
│   ├── native_builder.py # native PPTX reconstruction (the core)
│   ├── builder.py        # other modes and QA
│   ├── watermark.py      # watermark detection and removal
│   ├── ocr_overlay.py    # OCR text completion
│   ├── image_table.py    # bitmap table reconstruction
│   └── utils.py          # font mapping / colour / coordinate helpers
├── examples/             # sample PDF and its generator
├── tests/                # smoke test (no network required)
├── requirements.txt
└── 启动网页版.bat         # Windows launcher
```

---

## Dependencies

| Package | Purpose |
|---|---|
| `pymupdf` | PDF parsing and rendering |
| `python-pptx` | PPTX generation |
| `pillow` | image handling |
| `numpy` | numeric helpers |
| `rapidocr_onnxruntime` | OCR (optional — skipped automatically if missing) |

---

## FAQ

**The output still looks like images — why?**
Check whether the source PDF is a scan (no text layer). Those pages go through OCR; quality depends on resolution, so review important documents manually.

**I want 100% visual fidelity and don't need editing.**
Set `mode` to `"faithful"` in `FIXED` inside `engine.py`. Each page is rendered as a high-resolution image: identical appearance, but the text isn't editable.

**Conversion feels slow.**
Large files, or pages containing many per-glyph images, trigger OCR — that's where the time goes. Set `use_ocr` to `False` in `FIXED` if you don't need it.

**How large a file is supported?**
The server reads the entire multipart body into memory; documents of a few hundred pages are fine. Conversion runs in a background thread and the page polls progress every 500 ms.

---

## Known limitations

- Scanned PDFs (no text layer) rely on OCR; accuracy depends on image quality.
- Watermarks embedded as images need `--watermark-aggressive` and may over-match; the default rules target text watermarks.
- Complex formulas are preserved as text; heavy typesetting is better served by `faithful` mode.
- Glyph shapes may differ slightly from the original across fonts — use `faithful` mode for pixel-perfect output.

---

## License

MIT — see [LICENSE](LICENSE).
