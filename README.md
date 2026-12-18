# DocReader

Ad-free Android document reader with a Word-style editor. One app opens:

- PDF (pdf.js: search, text selection, password PDFs)
- Word: .docx (page view + Word-style editor that saves back to .docx), .doc (text), .rtf, .odt
- Excel: .xlsx, .xls, .ods, .csv (sheets, merged cells)
- PowerPoint: .pptx (slides), .ppt (text), .odp
- EPUB, TXT, Markdown, HTML, JSON, XML, images

Everything runs offline in a WebView (`app/src/main/assets/web`). Remote content in documents is blocked.

The Word editor keeps the original XML and only rewrites what changed, so headers, footers,
images, shapes, footnotes and comments survive a save.

Build: GitHub Actions builds a signed APK on every push to `main` and publishes a release.
The signing key `app/signing.keystore` (password `android`, alias `docreader`) must not change,
or updates won't install over the previous version.

Third-party libraries in `assets/web/lib`: pdf.js (Apache-2.0), SheetJS CE (Apache-2.0),
JSZip (MIT), docx-preview (Apache-2.0), pptx-preview (free npm package, see its license).
