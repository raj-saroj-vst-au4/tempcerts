# Certificate generator

A static web portal for producing certificates in bulk. Everything runs in the
browser (HTML + jQuery + Tailwind), so it can be hosted on Netlify or any static
host. Templates and data are never uploaded to a server.

## How it works

1. **Upload a template**
   - **Word (.docx) or PowerPoint (.pptx):** type each changing value as a
     placeholder in double braces, e.g. `{{Name}}`, `{{Course}}`, `{{Issue Date}}`.
     Output is one .docx/.pptx per row with the template's layout and fonts.
   - **PDF (.pdf) or image (.png/.jpg):** place a field for each value with
     the mouse, or upload a fillable PDF whose text fields are named after the
     placeholders. Output is one PDF per row. You can also get a combined PDF
     for printing and lock the filled-in text. Optionally upload a .ttf/.otf
     font: the standard PDF fonts can't show accented letters or Indian scripts.

   **Adding placeholders with the mouse** (Template view of the preview):
   - PDF/image: drag on the certificate to add a field. Drag a field to move it
     and its corner to resize it. Click it to rename it or set its font, size
     and color. Delete with the button or the Delete key.
   - Word/PowerPoint: select text on the certificate, such as a sample name,
     and choose *Make placeholder*. Every occurrence becomes `{{Name}}`.
   - Undo steps back through edits. *Download edited template* saves the
     template with its placeholders for reuse.

   **Text is always centered in its field.** In Word/PowerPoint, every paragraph
   holding a placeholder is centered, along with its text box or table cell.
   In PDFs, values are centered and long values shrink to fit the field.

   After upload, **Preview and test** shows the blank template, with
   placeholders highlighted or, for PDFs, the fields outlined. Type pilot values,
   or click *Fill with example values*, to see the finished certificate live. You
   can download that single test certificate too.
2. **Download the Excel template.** It has one column per placeholder. Add one
   row per certificate and upload it back (.xlsx, .xls or .csv).
   Each row in the data preview has a *Preview* button that shows that row's
   finished certificate.
3. **Generate.** You get a zip containing every certificate, named after the
   column you choose. Rows that fail are listed in `_errors.txt` in the zip.

Work in progress (template, edits, spreadsheet, font, test values and options)
is kept in the browser's IndexedDB for 15 minutes after the last change, so a
refresh restores it. *Start over* clears it. Nothing is sent to a server.

Placeholders match column names ignoring case and extra spaces. Values print
exactly as Excel displays them, so format dates in Excel the way they should
appear.

Sample templates are in `public/samples/` and linked from the page.

## Deploy to Netlify

The `public/` folder is committed fully built, so no build step is needed.

- **Git:** push this folder to a repo and create a Netlify site from it.
  `netlify.toml` sets `public` as the publish directory.
- **Drag and drop:** drag the `public/` folder onto https://app.netlify.com/drop

## Local development

```bash
npm install
npm run serve        # http://localhost:3140
npm run css:watch    # rebuild Tailwind while editing index.html / app.js
npm test             # smoke-test generation for the docx, pptx and pdf samples
npm run build        # re-copy vendor libs, rebuild CSS and sample templates
```

## Files

| Path | What it is |
| --- | --- |
| `public/index.html` | The portal page |
| `public/assets/app.js` | UI (jQuery) |
| `public/assets/core.js` | Template reading, Excel handling, generation (no DOM; unit-tested) |
| `public/assets/app.css` | Built Tailwind CSS (source: `src/app.css`) |
| `public/assets/preview.js` | Renders the template and test previews |
| `public/assets/session.js` | 15-minute session store (IndexedDB) |
| `deploy/` | Apache alias for hosting under `/certify` on a server |
| `public/vendor/` | Self-hosted libraries: jQuery, docxtemplater + PizZip, SheetJS, JSZip, pdf-lib, fontkit, FileSaver; previewers (loaded only when needed): pdf.js, docx-preview, pptx-preview |
| `scripts/make-samples.js` | Builds the sample templates |
| `scripts/test-core.js` | Smoke test |

## Limits

- Word and PowerPoint previews are drawn by the browser and are close to, but
  not identical to, Office's own rendering. For example, Word page borders
  aren't shown. Download the test certificate to check fonts and spacing. PDF
  previews are exact.
- Word/PowerPoint output stays in that format. A browser can't convert Office
  files to PDF faithfully. For PDFs, use a fillable-PDF template, or select all
  the generated files in Word and save them as PDF.
- Placeholder text takes the formatting of its first character. Keep each
  placeholder in a single style.
- Generation happens in memory. A few thousand certificates is fine on a normal
  laptop.
