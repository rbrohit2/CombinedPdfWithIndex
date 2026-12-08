# CombinedPDFwithIndex

Combine PDFs, images, emails (.eml) and Outlook messages (.msg) into one downloadable PDF, with an automatically generated index on page 1.

This is a single-page, browser-only tool. Nothing is uploaded: all processing happens in the browser.

## Use
1. Open the site and drag files in, or click to choose them.
2. Arrange the order with ▲ ▼ or by dragging rows.
3. Choose a page size and whether email attachments should be appended.
4. Click **Create combined PDF**, then **Download combined PDF**.

## Files
- `index.html`: page layout and CDN script tags
- `style.css`: styling
- `app.js`: parsing, PDF building and UI logic

## Libraries (loaded from CDN)
- [pdf-lib](https://pdf-lib.js.org/) 1.17.1: builds the PDF
- [postal-mime](https://github.com/postalsys/postal-mime) 2.7.6: parses .eml files
- [@kenjiuno/msgreader](https://www.npmjs.com/package/@kenjiuno/msgreader) 1.22.0: parses .msg files

## Publish with GitHub Pages
Settings → Pages → Deploy from a branch → `main` / `(root)` → Save.
