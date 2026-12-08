# DOCX to PDF

A small web page that converts Word (.docx) files to PDF, one PDF per file (not merged).
Everything runs in the browser: no server, no upload, no login.

## Use
- Drop .docx files on the page, click to choose them, or paste them with Ctrl+V (copy the files in File Explorer/Finder first).
- Each file converts on its own. Use **Download** on a row, or **Download all (.zip)** to get every PDF at once.

## Put it on GitHub Pages (so your team can use it)
1. Create a repo and upload everything in this folder (keep the folder structure).
2. Settings → Pages → Source: *Deploy from a branch* → `main` / `(root)`.
3. Share `https://<your-username>.github.io/<repo>/`.

## Good to know
- It redraws the Word file in the browser and saves each page as an image inside the PDF. Layout is close to Word but not
  identical (line spacing, uncommon fonts and complex features such as text boxes or charts can differ), and PDF text can't be selected.
  For an exact match, use Word → Save As → PDF.
- Fonts that are not installed on the computer doing the conversion are substituted, so convert on a machine that has the fonts the document uses.
- Only .docx is supported (not the old .doc).
- Quality/size: change `IMG_SCALE` and `JPEG_QUALITY` at the top of `js/app.js`.

## Files
`index.html` · `css/style.css` · `js/app.js` · `vendor/` (JSZip, docx-preview, html2canvas, jsPDF — bundled, with licenses)
