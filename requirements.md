# Product requirements

Wordwise is a local-first document reading and utility workspace. It runs as a standalone web application and does not require an account, application backend, or cloud document storage.

## Core reader
- Import `.docx` files up to 40 MB and convert them to sanitized HTML in the browser.
- Read documents in a focused viewer with adjustable page width, font family, font size, line spacing, paragraph spacing, and five color themes.
- Upload a custom `.woff2`, `.woff`, `.ttf`, or `.otf` font.
- Navigate detected headings through the table of contents.
- Save reading copies in the local document library and open or delete individual copies.
- Use a temporary private session for newly opened documents and custom fonts. Private-session content is held in memory and is not added to the persistent library.

## Document tools
- View DOCX, PDF, PPTX, PNG, JPG/JPEG, WebP, and GIF files.
- Convert PDF to PPTX, PPTX to PDF, DOCX to PDF, and multiple images to PDF.
- Merge DOCX files in a user-defined order, merge PDFs, split PDFs by page ranges, and resize/convert images.
- Compress images, PDFs, DOCX files, and PPTX files.
- Provide clear errors for unsupported, damaged, or over-limit files.

## Privacy and storage
- All document processing occurs in the browser. Files are not uploaded to a Wordwise server.
- IndexedDB stores saved Word reading copies and uploaded custom font bytes.
- Reader and appearance preferences are stored in localStorage.
- Private-session documents and fonts are kept in application memory only. The private-session switch resets when the page reloads.
- Files explicitly downloaded by the user are handled by the browser.
- The production service worker caches the app shell and same-origin assets after the first successful load, enabling offline use for previously loaded features.

## Important conversion limitations
- PDF-to-PPTX creates one raster image per slide; slide text and shapes are not editable.
- PPTX-to-PDF rasterizes slides into PDF pages.
- PDF compression rasterizes pages and removes selectable text, links, and screen-reader structure. The interface must disclose this before the user runs the operation.
- DOCX-to-PDF opens a browser print view. The user chooses **Save as PDF** in the print dialog; exact Word pagination and styling may differ.
- DOCX/PPTX files are already ZIP archives, so recompression may produce little or no size reduction.
- DOCX merging appends files in the chosen order with page breaks. Headers and footers from later documents may not be retained.

## User experience
- The application must remain usable in a normal browser without development-platform preview controls.
- Navigation, reader settings, file pickers, tool selectors, progress feedback, and downloads must be reachable through the application UI.
- Controls must have accessible names where their visible text does not adequately describe the action.
