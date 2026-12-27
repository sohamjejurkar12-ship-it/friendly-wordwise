# Wordwise — Architecture

## Overview

Wordwise is a client-only React and TypeScript application built with Vite. The application has no account system, application backend, or cloud document-storage service. Document parsing, rendering, conversion, and compression happen in the user's browser.

## Application structure

| Path | Responsibility |
|---|---|
| `src/main.tsx` | React entry point, global styles, production service-worker registration |
| `src/App.tsx` | Main library, DOCX import and reader, navigation, settings, private-session state |
| `src/components/Toolbox.tsx` | Local document viewer, file conversions, merging, splitting, resizing, compression |
| `src/lib/storage.ts` | IndexedDB persistence helpers |
| `src/lib/document-library.mjs` | Library filtering, sorting, and persistent/session key generation |
| `src/lib/page-ranges.mjs` | PDF page-range parsing and validation |
| `src/styles.css` | Responsive design system, themes, reader and toolbox layouts |
| `public/manifest.webmanifest` | Installable web-app metadata |
| `public/service-worker.js` | App-shell and same-origin asset caching |

## Main dependencies

- **React + TypeScript + Vite** — application UI and build pipeline.
- **Mammoth** — browser-side DOCX-to-HTML conversion.
- **DOMPurify** — sanitization of converted document HTML and rendered SVG.
- **IndexedDB** — persistent reading copies and custom font bytes.
- **PDF.js** — PDF rendering and rasterization.
- **pdf-lib** — PDF creation, merging, splitting, and image-based compression.
- **PptxGenJS** — browser-generated PPTX output.
- **pptx-glimpse** — PowerPoint slide rendering for previews and PDF conversion.
- **JSZip** — ZIP-based Office file repacking and split-PDF archives.
- **browser-docx-merger** — client-side DOCX merging.
- **Fontsource Literata and Source Serif 4** — locally bundled reader fonts under SIL OFL 1.1.

## Data and privacy model

Persistent library entries are stored in IndexedDB under the `wordwise-reader` database. Reader preferences are stored in localStorage. Private-session document records use a separate in-memory state collection and are not written to IndexedDB. The private-session toggle itself is not persisted. The original source file is not modified when a document is imported or removed from the Wordwise library.

The service worker is registered only in production. It caches the app shell and eligible same-origin assets after they have been requested. A feature that has not been loaded once may still require a network connection on its first use.

## Build and quality checks

- `pnpm test` runs the Node.js unit tests for document-library behavior and PDF page-range parsing.
- `pnpm build` runs TypeScript project checks and creates the production Vite bundle.
- `pnpm dev` starts the local development server on port `3000`.
- `pnpm preview` serves the production build on port `4173`.

## Conversion caveats

The product requirements document records format-specific trade-offs, including rasterized PDF/PPTX conversions, browser-print DOCX-to-PDF, PDF compression accessibility loss, and possible header/footer loss during DOCX merging. These are inherent to the current implementation and should remain visible to users.
