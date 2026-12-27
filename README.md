# Wordwise

**A private, local-first document reader and toolkit for reading, viewing, converting, and compressing files in your browser.**

Wordwise provides a customizable DOCX reading environment alongside practical document utilities. Files are processed on-device; there is no Wordwise account, application backend, or cloud upload workflow.

## Features

### 📖 Reading and library
- Import and read `.docx` documents (up to 40 MB).
- Save reading copies to a local document library using IndexedDB.
- Reopen or remove saved documents individually.
- Customize page width, font family, font size, line spacing, paragraph spacing, and reading theme.
- Upload custom `.woff2`, `.woff`, `.ttf`, or `.otf` fonts.
- Navigate document headings with the generated table of contents.
- Track reading progress and estimated reading time.

### 🛡️ Private sessions
- Open new documents and custom fonts in a temporary in-memory session.
- Private-session content is not written to the persistent library or browser file storage.
- Existing saved library items are not deleted when private mode is enabled.
- The private-session switch resets after a page reload.

### 🧰 Document viewer
- DOCX
- PDF
- PPTX
- PNG, JPG/JPEG, WebP, and GIF
- Full-screen reading mode for supported document previews.

### 🔄 Conversion tools
| Tool | Input | Output | Notes |
|---|---|---|---|
| PDF to PowerPoint | PDF | PPTX | One raster image per slide; not editable text/shapes |
| PowerPoint to PDF | PPTX | PDF | Slides are rasterized |
| Word to PDF | DOCX | Browser print / PDF | Choose **Save as PDF** in the browser print dialog |
| Merge Word documents | 2–10 DOCX files | DOCX | User-controlled order; page breaks between documents |
| Images to PDF | PNG/JPG/WebP/GIF | PDF | One image per page |
| Merge PDFs | 2–30 PDFs | PDF | Keeps the selected file order |
| Split PDF | PDF + page ranges | ZIP of PDFs | Example: `1-3,5,8-10` |
| Resize / convert image | Image | WebP/JPG/PNG | Maximum edge can be selected |

### 📦 Compression tools
- **Images:** resize large images to a maximum 3000 px edge and encode as WebP.
- **PDF:** rasterize pages and rebuild the PDF with adjustable image quality.
- **DOCX/PPTX:** repack the Office ZIP archive with DEFLATE compression.

## Run locally

### Requirements
- Node.js 22 or a compatible current LTS release.
- pnpm 11 (the package manager declared by this project).

### Install and start

If pnpm is not installed, install the package-manager version declared by the project:

```bash
npm install --global pnpm@11.25.0
```

Then clone and run the project (PowerShell, Command Prompt, macOS, or Linux):

```bash
git clone <your-repository-url>
cd wordwise
pnpm install
pnpm dev
```

Open **http://localhost:3000** in your browser.

### Production build

```bash
pnpm build
pnpm preview
```

The preview server runs at **http://localhost:4173** by default.

### Run tests

```bash
pnpm test
```

The current automated unit tests cover document-library filtering/key namespaces and PDF page-range parsing. The conversion workflows should also be exercised manually with representative DOCX, PDF, PPTX, and image files before a public release.

## Privacy and data storage

- Wordwise does not send imported files to a Wordwise server.
- Saved reading copies and custom font bytes are stored in IndexedDB on the current browser/device.
- Reader preferences are stored in localStorage.
- Private-session documents and fonts are held in memory only and are cleared when the page is reloaded or closed.
- Downloaded outputs are saved through the browser's normal download mechanism.
- Offline use is available after the app shell and the required feature assets have been loaded at least once.

Clearing browser site data can remove the local library and preferences. Removing a document from Wordwise does not delete the original file on the device.

## Important limitations

- **PDF → PPTX:** each page becomes a slide-sized image. Text and shapes cannot be edited as PowerPoint objects.
- **PPTX → PDF:** slides are rasterized into PDF pages.
- **PDF compression:** the output is image-based and loses selectable text, links, and screen-reader structure. Keep the original if those features matter.
- **DOCX → PDF:** Wordwise creates a print-ready browser document. Select **Save as PDF** in the print dialog. Page breaks, fonts, and layout may differ from Microsoft Word.
- **DOCX merging:** later documents' headers and footers may not be retained.
- **DOCX/PPTX compression:** these formats are already ZIP-compressed, so the output may be the same size or larger.
- Browser memory and device performance affect large files. The application enforces operation-specific file/page limits and reports failures in the interface.

## Technology stack

- React 19, TypeScript, Vite
- Mammoth, DOMPurify
- IndexedDB
- PDF.js, pdf-lib
- PptxGenJS, pptx-glimpse
- JSZip, browser-docx-merger
- Lucide React
- Fontsource Literata and Source Serif 4

## Repository layout

```text
wordwise/
├── public/
│   ├── manifest.webmanifest
│   └── service-worker.js
├── src/
│   ├── components/
│   │   └── Toolbox.tsx
│   ├── lib/
│   │   ├── document-library.mjs
│   │   ├── document-library.test.mjs
│   │   ├── page-ranges.mjs
│   │   ├── page-ranges.test.mjs
│   │   └── storage.ts
│   ├── App.tsx
│   ├── main.tsx
│   └── styles.css
├── architecture.md
├── requirements.md
├── package.json
├── pnpm-lock.yaml
└── vite.config.ts
```

## License

No project-level license is currently included. Add a license file before accepting external contributions or distributing the source under an open-source license.
