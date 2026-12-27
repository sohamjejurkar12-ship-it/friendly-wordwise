import { useEffect, useRef, useState, type ChangeEvent } from "react";
import { ArrowDown, ArrowLeft, ArrowRight, ArrowUp, Check, FileArchive, FileImage, FileText, FileType, LoaderCircle, Maximize2, Minimize2, RefreshCw, Settings2, ShieldCheck, Upload, X } from "lucide-react";
import DOMPurify from "dompurify";
import * as mammoth from "mammoth/mammoth.browser";
import { mergeDocxFromFiles } from "@jonathanhotono/browser-docx-merger";
import { PDFDocument } from "pdf-lib";
import JSZip from "jszip";
import pdfWorkerUrl from "pdfjs-dist/legacy/build/pdf.worker.mjs?url";

import { parsePageRanges } from "../lib/page-ranges.mjs";
import "@fontsource/literata/400.css";
import "@fontsource/source-serif-4/400.css";

type ToolTab = "view" | "convert" | "compress";
type ConvertKind = "pdf-pptx" | "pptx-pdf" | "images-pdf" | "pdf-merge" | "pdf-split" | "image-resize" | "docx-merge" | "docx-pdf";
type CompressKind = "image" | "pdf" | "docx" | "pptx";
type PdfModule = typeof import("pdfjs-dist/legacy/build/pdf.mjs");
type ImmersiveTheme = "paper" | "white" | "sage" | "dusk" | "midnight";
type ReaderFont = "literata" | "source-serif-4";
const immersiveThemes: { id: ImmersiveTheme; name: string; swatch: string }[] = [
  { id: "paper", name: "Paper", swatch: "#f5f0e5" },
  { id: "white", name: "Snow", swatch: "#ffffff" },
  { id: "sage", name: "Sage", swatch: "#e9efe6" },
  { id: "dusk", name: "Dusk", swatch: "#343b40" },
  { id: "midnight", name: "Night", swatch: "#191c22" },
];
const accepted = ".docx,.pdf,.pptx,.png,.jpg,.jpeg,.webp,.gif";
const convertOptions: { id: ConvertKind; name: string; detail: string; from: string; to: string; icon: typeof FileText }[] = [
  { id: "pdf-pptx", name: "PDF to PowerPoint", detail: "One slide per page", from: "PDF", to: "PPTX", icon: FileType },
  { id: "pptx-pdf", name: "PowerPoint to PDF", detail: "Export slides as a PDF", from: "PPTX", to: "PDF", icon: FileType },
  { id: "docx-merge", name: "Merge Word documents", detail: "Join DOCX files in chosen order", from: "DOCX", to: "DOCX", icon: FileText },
  { id: "docx-pdf", name: "Word to PDF", detail: "Prepare a print-ready PDF", from: "DOCX", to: "PDF", icon: FileType },
  { id: "images-pdf", name: "Images to PDF", detail: "Combine images into one PDF", from: "Images", to: "PDF", icon: FileImage },
  { id: "pdf-merge", name: "Merge PDFs", detail: "Join files in selected order", from: "PDFs", to: "PDF", icon: FileText },
  { id: "pdf-split", name: "Split PDF", detail: "Extract page ranges", from: "PDF", to: "PDFs", icon: FileText },
  { id: "image-resize", name: "Resize / convert image", detail: "Set size and output format", from: "Image", to: "Image", icon: FileImage },
];
const compressOptions: { id: CompressKind; name: string; detail: string; icon: typeof FileText }[] = [
  { id: "image", name: "Image", detail: "Re-encode to smaller WebP", icon: FileImage },
  { id: "pdf", name: "PDF", detail: "Reduce size by rasterizing pages", icon: FileText },
  { id: "docx", name: "Word", detail: "Re-compress the Office archive", icon: FileText },
  { id: "pptx", name: "PowerPoint", detail: "Re-compress the Office archive", icon: FileArchive },
];
const ext = (file: File) => file.name.split(".").pop()?.toLowerCase() || "";
const base = (file: File) => file.name.replace(/\.[^.]+$/, "");
const sizeLabel = (size: number) => size < 1024 * 1024 ? `${(size / 1024).toFixed(0)} KB` : `${(size / 1048576).toFixed(1)} MB`;
function download(blob: Blob, name: string) { const url = URL.createObjectURL(blob); const a = document.createElement("a"); a.href = url; a.download = name; a.click(); setTimeout(() => URL.revokeObjectURL(url), 1200); }
function pdfBlob(bytes: Uint8Array): Blob { const copy = new Uint8Array(bytes.byteLength); copy.set(bytes); return new Blob([copy.buffer], { type: "application/pdf" }); }
async function getPdfJs(): Promise<PdfModule> { const pdfjs = await import("pdfjs-dist/legacy/build/pdf.mjs"); pdfjs.GlobalWorkerOptions.workerSrc = pdfWorkerUrl; return pdfjs; }
function loadImage(file: File): Promise<HTMLImageElement> { return new Promise((resolve, reject) => { const url = URL.createObjectURL(file); const image = new Image(); image.onload = () => { URL.revokeObjectURL(url); resolve(image); }; image.onerror = () => { URL.revokeObjectURL(url); reject(new Error("This image could not be opened.")); }; image.src = url; }); }
function canvasBlob(canvas: HTMLCanvasElement, type: string, quality: number): Promise<Blob> { return new Promise((resolve, reject) => canvas.toBlob((blob) => blob ? resolve(blob) : reject(new Error("Browser could not encode this image.")), type, quality)); }

export default function Toolbox({ onBack, theme, onThemeChange, privateMode }: { onBack: () => void; theme: ImmersiveTheme; onThemeChange: (theme: ImmersiveTheme) => void; privateMode: boolean }) {
  const [tab, setTab] = useState<ToolTab>("view");
  const [convertKind, setConvertKind] = useState<ConvertKind | null>(null);
  const [compressKind, setCompressKind] = useState<CompressKind | null>(null);
  const [file, setFile] = useState<File | null>(null);
  const [imageFiles, setImageFiles] = useState<File[]>([]);
  const [pdfFiles, setPdfFiles] = useState<File[]>([]);
  const [docxFiles, setDocxFiles] = useState<File[]>([]);
  const [pageRanges, setPageRanges] = useState("1-3");
  const [imageFormat, setImageFormat] = useState<"webp" | "jpeg" | "png">("webp");
  const [imageMaxEdge, setImageMaxEdge] = useState(2000);
  const [docHtml, setDocHtml] = useState("");
  const [pptxSlides, setPptxSlides] = useState<string[]>([]);
  const [objectUrl, setObjectUrl] = useState("");
  const [busy, setBusy] = useState(false);
  const [ready, setReady] = useState(false);
  const [error, setError] = useState("");
  const [notice, setNotice] = useState("");
  const [quality, setQuality] = useState(0.72);
  const [progress, setProgress] = useState("");
  const [immersive, setImmersive] = useState(false);
  const [appearanceOpen, setAppearanceOpen] = useState(false);
  const [readerFont, setReaderFont] = useState<ReaderFont>(() => {
    try { return localStorage.getItem("wordwise-viewer-font") === "source-serif-4" ? "source-serif-4" : "literata"; }
    catch { return "literata"; }
  });
  const picker = useRef<HTMLInputElement>(null);
  const imageMode = useRef(false);
  const mergeMode = useRef(false);
  const docxMergeMode = useRef(false);

  useEffect(() => {
    if (objectUrl) return () => URL.revokeObjectURL(objectUrl);
  }, [objectUrl]);

  useEffect(() => {
    try { localStorage.setItem("wordwise-viewer-theme", theme); localStorage.setItem("wordwise-viewer-font", readerFont); }
    catch { /* Preferences still work for this session when storage is unavailable. */ }
  }, [theme, readerFont]);

  useEffect(() => {
    if (!immersive) return;
    const previousOverflow = document.body.style.overflow;
    document.body.style.overflow = "hidden";
    return () => { document.body.style.overflow = previousOverflow; };
  }, [immersive]);

  useEffect(() => {
    const selector = immersive ? ".immersive-exit" : ".viewer-expand";
    const timer = window.setTimeout(() => document.querySelector<HTMLElement>(selector)?.focus(), 0);
    return () => window.clearTimeout(timer);
  }, [immersive]);

  useEffect(() => {
    if (!immersive) return;
    const onKeyDown = (event: KeyboardEvent) => {
      if (event.key === "Tab") {
        const dialog = document.querySelector<HTMLElement>(".immersive-reader");
        const focusable = dialog ? Array.from(dialog.querySelectorAll<HTMLElement>("button:not([disabled]), select:not([disabled])")) : [];
        const first = focusable[0], last = focusable[focusable.length - 1];
        if (event.shiftKey && document.activeElement === first) { event.preventDefault(); last?.focus(); }
        else if (!event.shiftKey && document.activeElement === last) { event.preventDefault(); first?.focus(); }
      }
      if (event.key !== "Escape") return;
      if (appearanceOpen) setAppearanceOpen(false);
      else setImmersive(false);
    };
    window.addEventListener("keydown", onKeyDown);
    return () => window.removeEventListener("keydown", onKeyDown);
  }, [immersive, appearanceOpen]);

  useEffect(() => {
    const needsViewer = (tab === "view" || (tab === "convert" && convertKind === "pptx-pdf")) && file && ext(file) === "pptx";
    if (!needsViewer) return;
    let cancelled = false;
    setReady(false); setError(""); setPptxSlides([]);
    (async () => {
      try {
        const { convertPptxToSvg } = await import("pptx-glimpse");
        const result = await convertPptxToSvg(new Uint8Array(await file.arrayBuffer()), { textOutput: "text", skipSystemFonts: true });
        if (cancelled) return;
        if (!result.slides.length) throw new Error("No slides could be rendered from this presentation.");
        setPptxSlides(result.slides.map((slide) => DOMPurify.sanitize(slide.svg, { USE_PROFILES: { svg: true, svgFilters: true } }).toString()));
        setReady(true);
      } catch (reason) { if (!cancelled) setError(reason instanceof Error ? reason.message : "Could not render this presentation."); }
    })();
    return () => { cancelled = true; };
  }, [tab, file, convertKind]);

  async function selectFile(next: File | undefined, selectedTab = tab) {
    if (!next) return;
    setError(""); setNotice(""); setProgress(""); setFile(next); setImageFiles([]); setReady(false); setDocHtml(""); setPptxSlides([]); setObjectUrl("");
    if (selectedTab === "view") {
      if (ext(next) === "docx") {
        setBusy(true);
        try { const result = await mammoth.convertToHtml({ arrayBuffer: await next.arrayBuffer() }); setDocHtml(DOMPurify.sanitize(result.value, { USE_PROFILES: { html: true } })); setReady(true); }
        catch { setError("Could not read this Word document. Try another .docx file."); }
        finally { setBusy(false); }
      } else if (ext(next) === "pdf" || ["png", "jpg", "jpeg", "webp", "gif"].includes(ext(next))) { setObjectUrl(URL.createObjectURL(next)); setReady(true); }
    }
  }

  async function pdfToPptx(source: File) {
    setBusy(true); setError(""); setNotice("");
    try {
      const pdfjs = await getPdfJs(); const pdf = await pdfjs.getDocument({ data: new Uint8Array(await source.arrayBuffer()) }).promise;
      if (pdf.numPages > 100) throw new Error("This file has more than 100 pages. Split it into smaller files first.");
      const pptxModule = await import("pptxgenjs"); const pptx = new pptxModule.default(); pptx.layout = "LAYOUT_WIDE"; pptx.author = "Wordwise Reader";
      for (let n = 1; n <= pdf.numPages; n++) {
        setProgress(`Rendering page ${n} of ${pdf.numPages}…`);
        const page = await pdf.getPage(n); const viewport = page.getViewport({ scale: 1.55 });
        const canvas = document.createElement("canvas"); canvas.width = Math.ceil(viewport.width); canvas.height = Math.ceil(viewport.height);
        const context = canvas.getContext("2d"); if (!context) throw new Error("Could not create a rendering canvas.");
        await page.render({ canvas, canvasContext: context, viewport }).promise;
        const slide = pptx.addSlide(); const W = 13.333, H = 7.5, ratio = viewport.width / viewport.height;
        const w = Math.min(W, H * ratio), h = Math.min(H, W / ratio);
        slide.addImage({ data: canvas.toDataURL("image/jpeg", 0.9), x: (W - w) / 2, y: (H - h) / 2, w, h });
        canvas.width = 1; canvas.height = 1;
      }
      setProgress("Creating PowerPoint…"); await pptx.writeFile({ fileName: `${base(source)}.pptx` });
      setNotice(`Created ${pdf.numPages} slides. Each slide is a page image; text and shapes are not editable.`);
    } catch (reason) { setError(reason instanceof Error ? reason.message : "PDF to PowerPoint conversion failed."); }
    finally { setBusy(false); setProgress(""); }
  }

  async function imagesToPdf(files: File[]) {
    setBusy(true); setError(""); setNotice("");
    try {
      if (!files.length) throw new Error("Choose one or more images first.");
      if (files.length > 100) throw new Error("Choose 100 images or fewer at a time.");
      const doc = await PDFDocument.create();
      for (const [i, item] of files.entries()) {
        setProgress(`Adding image ${i + 1} of ${files.length}…`);
        const image = await loadImage(item); const maxW = 612, maxH = 792, margin = 24;
        const scale = Math.min((maxW - margin * 2) / image.naturalWidth, (maxH - margin * 2) / image.naturalHeight);
        const width = image.naturalWidth * scale, height = image.naturalHeight * scale;
        const page = doc.addPage([maxW, maxH]); const canvas = document.createElement("canvas"); canvas.width = image.naturalWidth; canvas.height = image.naturalHeight;
        const context = canvas.getContext("2d"); if (!context) throw new Error("Could not create a rendering canvas.");
        context.fillStyle = "#ffffff"; context.fillRect(0, 0, canvas.width, canvas.height); context.drawImage(image, 0, 0);
        const bytes = await (await canvasBlob(canvas, "image/jpeg", 0.92)).arrayBuffer(); const embedded = await doc.embedJpg(bytes);
        page.drawImage(embedded, { x: (maxW - width) / 2, y: (maxH - height) / 2, width, height }); canvas.width = 1; canvas.height = 1;
      }
      download(pdfBlob(await doc.save()), `${base(files[0])}-collection.pdf`);
      setNotice(`Combined ${files.length} images into one PDF. Transparent areas are filled white.`);
    } catch (reason) { setError(reason instanceof Error ? reason.message : "Image to PDF conversion failed."); }
    finally { setBusy(false); setProgress(""); }
  }

  async function mergePdfs(files: File[]) {
    setBusy(true); setError(""); setNotice("");
    try {
      if (files.length < 2) throw new Error("Choose at least two PDFs to merge.");
      if (files.length > 30) throw new Error("Choose 30 PDFs or fewer at a time.");
      const merged = await PDFDocument.create();
      for (const [index, source] of files.entries()) {
        setProgress(`Adding PDF ${index + 1} of ${files.length}…`);
        const pdf = await PDFDocument.load(await source.arrayBuffer());
        const pages = await merged.copyPages(pdf, pdf.getPageIndices());
        pages.forEach((page) => merged.addPage(page));
      }
      download(pdfBlob(await merged.save()), `${base(files[0])}-merged.pdf`);
      setNotice(`Merged ${files.length} PDFs into one file.`);
    } catch (reason) { setError(reason instanceof Error ? reason.message : "Could not merge these PDFs."); }
    finally { setBusy(false); setProgress(""); }
  }

  async function splitPdf(source: File) {
    setBusy(true); setError(""); setNotice("");
    try {
      const input = await PDFDocument.load(await source.arrayBuffer());
      const groups = parsePageRanges(pageRanges, input.getPageCount());
      const zip = new JSZip();
      for (const [index, group] of groups.entries()) {
        const { first, last, indexes } = group;
        setProgress(`Extracting range ${index + 1} of ${groups.length}…`);
        const output = await PDFDocument.create();
        (await output.copyPages(input, indexes)).forEach((page) => output.addPage(page));
        zip.file(`${base(source)}-pages-${first}${last !== first ? `-${last}` : ""}.pdf`, await output.save());
      }
      const archive = await zip.generateAsync({ type: "blob", compression: "DEFLATE", compressionOptions: { level: 6 } });
      download(archive, `${base(source)}-split.zip`);
      setNotice(`Created ${groups.length} PDF file${groups.length === 1 ? "" : "s"} from ${input.getPageCount()} pages.`);
    } catch (reason) { setError(reason instanceof Error ? reason.message : "Could not split this PDF."); }
    finally { setBusy(false); setProgress(""); }
  }

  async function resizeImage(source: File) {
    setBusy(true); setError(""); setNotice("");
    try {
      const image = await loadImage(source); const scale = Math.min(1, imageMaxEdge / Math.max(image.naturalWidth, image.naturalHeight));
      const canvas = document.createElement("canvas"); canvas.width = Math.max(1, Math.round(image.naturalWidth * scale)); canvas.height = Math.max(1, Math.round(image.naturalHeight * scale));
      const context = canvas.getContext("2d"); if (!context) throw new Error("Could not create a rendering canvas.");
      if (imageFormat === "jpeg") { context.fillStyle = "#fff"; context.fillRect(0, 0, canvas.width, canvas.height); }
      context.drawImage(image, 0, 0, canvas.width, canvas.height);
      const mime = imageFormat === "jpeg" ? "image/jpeg" : `image/${imageFormat}`;
      const result = await canvasBlob(canvas, mime, quality);
      const extName = imageFormat === "jpeg" ? "jpg" : imageFormat;
      download(result, `${base(source)}-${canvas.width}x${canvas.height}.${extName}`);
      setNotice(`Saved ${canvas.width}×${canvas.height} ${extName.toUpperCase()} image (${sizeLabel(result.size)}).`);
      canvas.width = 1; canvas.height = 1;
    } catch (reason) { setError(reason instanceof Error ? reason.message : "Image conversion failed."); }
    finally { setBusy(false); }
  }

  async function compressImage(source: File) {
    setBusy(true); setError(""); setNotice("");
    try {
      const image = await loadImage(source); const maxDimension = 3000; const scale = Math.min(1, maxDimension / Math.max(image.naturalWidth, image.naturalHeight));
      const canvas = document.createElement("canvas"); canvas.width = Math.max(1, Math.round(image.naturalWidth * scale)); canvas.height = Math.max(1, Math.round(image.naturalHeight * scale));
      const context = canvas.getContext("2d"); if (!context) throw new Error("Could not create a rendering canvas.");
      context.drawImage(image, 0, 0, canvas.width, canvas.height);
      const result = await canvasBlob(canvas, "image/webp", quality); download(result, `${base(source)}-compressed.webp`);
      const delta = Math.round((1 - result.size / source.size) * 100);
      setNotice(delta > 0 ? `WebP is ${delta}% smaller. Original: ${sizeLabel(source.size)}; output: ${sizeLabel(result.size)}.` : `WebP output is ${sizeLabel(result.size)}. The original was ${sizeLabel(source.size)}.`);
      canvas.width = 1; canvas.height = 1;
    } catch (reason) { setError(reason instanceof Error ? reason.message : "Image compression failed."); }
    finally { setBusy(false); }
  }

  async function compressPdf(source: File) {
    setBusy(true); setError(""); setNotice("");
    try {
      const pdfjs = await getPdfJs(); const input = await pdfjs.getDocument({ data: new Uint8Array(await source.arrayBuffer()) }).promise;
      if (input.numPages > 80) throw new Error("This file has more than 80 pages. Split it into smaller files first.");
      const output = await PDFDocument.create();
      for (let n = 1; n <= input.numPages; n++) {
        setProgress(`Optimizing page ${n} of ${input.numPages}…`); const page = await input.getPage(n);
        const scale = quality > 0.82 ? 1.25 : quality > 0.6 ? 0.95 : 0.68; const viewport = page.getViewport({ scale });
        const canvas = document.createElement("canvas"); canvas.width = Math.ceil(viewport.width); canvas.height = Math.ceil(viewport.height);
        const context = canvas.getContext("2d"); if (!context) throw new Error("Could not create a rendering canvas.");
        await page.render({ canvas, canvasContext: context, viewport }).promise;
        const image = await output.embedJpg(await (await canvasBlob(canvas, "image/jpeg", quality)).arrayBuffer());
        const originalViewport = page.getViewport({ scale: 1 }); const outPage = output.addPage([originalViewport.width, originalViewport.height]);
        outPage.drawImage(image, { x: 0, y: 0, width: originalViewport.width, height: originalViewport.height }); canvas.width = 1; canvas.height = 1;
      }
      const result = pdfBlob(await output.save()); download(result, `${base(source)}-compressed.pdf`);
      const delta = Math.round((1 - result.size / source.size) * 100);
      setNotice(`${delta > 0 ? `${delta}% smaller` : "File size did not decrease"}. This image-based PDF no longer has selectable text, links, or screen-reader structure.`);
    } catch (reason) { setError(reason instanceof Error ? reason.message : "PDF compression failed."); }
    finally { setBusy(false); setProgress(""); }
  }

  async function compressOffice(source: File, kind: "docx" | "pptx") {
    setBusy(true); setError(""); setNotice("");
    try {
      const zip = await JSZip.loadAsync(source); const blob = await zip.generateAsync({ type: "blob", compression: "DEFLATE", compressionOptions: { level: 9 }, mimeType: source.type || (kind === "docx" ? "application/vnd.openxmlformats-officedocument.wordprocessingml.document" : "application/vnd.openxmlformats-officedocument.presentationml.presentation") });
      download(blob, `${base(source)}-compressed.${kind}`); const delta = Math.round((1 - blob.size / source.size) * 100);
      setNotice(delta > 0 ? `${delta}% smaller. Office documents are already ZIP-compressed, so savings may be limited.` : `Repacked without reducing size (${sizeLabel(source.size)}). DOCX/PPTX are already ZIP-compressed.`);
    } catch (reason) { setError(reason instanceof Error ? reason.message : "Office file compression failed. The file may be damaged."); }
    finally { setBusy(false); }
  }

  async function pptxToPdf(source: File) {
    if (!pptxSlides.length || !ready) { setError("Wait for the presentation preview to finish loading."); return; }
    setBusy(true); setError(""); setNotice("");
    try {
      const output = await PDFDocument.create();
      for (const [index, svg] of pptxSlides.entries()) {
        setProgress(`Converting slide ${index + 1} of ${pptxSlides.length}…`);
        const image = new Image();
        image.src = `data:image/svg+xml;charset=utf-8,${encodeURIComponent(svg)}`;
        await image.decode();
        const width = 960, height = 540;
        const canvas = document.createElement("canvas"); canvas.width = width * 2; canvas.height = height * 2;
        const context = canvas.getContext("2d"); if (!context) throw new Error("Could not create a rendering canvas.");
        context.fillStyle = "#ffffff"; context.fillRect(0, 0, canvas.width, canvas.height); context.drawImage(image, 0, 0, canvas.width, canvas.height);
        const embedded = await output.embedJpg(await (await canvasBlob(canvas, "image/jpeg", 0.94)).arrayBuffer());
        const page = output.addPage([width, height]); page.drawImage(embedded, { x: 0, y: 0, width, height }); canvas.width = 1; canvas.height = 1;
      }
      download(pdfBlob(await output.save()), `${base(source)}.pdf`);
      setNotice(`Created a ${pptxSlides.length}-page PDF. Slides are raster images.`);
    } catch (reason) { setError(reason instanceof Error ? reason.message : "PowerPoint to PDF conversion failed."); }
    finally { setBusy(false); setProgress(""); }
  }

  function moveDocxFile(index: number, offset: -1 | 1) {
    setDocxFiles((current) => {
      const target = index + offset;
      if (target < 0 || target >= current.length) return current;
      const reordered = [...current];
      [reordered[index], reordered[target]] = [reordered[target], reordered[index]];
      return reordered;
    });
  }

  async function mergeWordDocuments() {
    setBusy(true); setError(""); setNotice("");
    try {
      if (docxFiles.length < 2) throw new Error("Choose at least two Word documents to merge.");
      if (docxFiles.length > 10) throw new Error("Choose 10 Word documents or fewer at a time.");
      if (docxFiles.some((item) => ext(item) !== "docx" || item.size > 40 * 1024 * 1024)) throw new Error("Choose valid .docx files under 40 MB each.");
      if (docxFiles.reduce((total, item) => total + item.size, 0) > 120 * 1024 * 1024) throw new Error("The combined files exceed 120 MB. Choose a smaller set of documents.");
      setProgress("Preparing Word documents…");
      const merged = await mergeDocxFromFiles(docxFiles, {
        insertEnd: true,
        pageBreaks: true,
        mergeStyles: true,
        mergeNumbering: true,
        mergeFootnotes: true,
        onLog: (message) => setProgress(message),
      });
      download(merged, `${base(docxFiles[0])}-merged.docx`);
      setNotice(`Merged ${docxFiles.length} Word documents in the listed order. Later documents’ headers and footers may not be retained.`);
    } catch (reason) { setError(reason instanceof Error ? reason.message : "Could not merge these Word documents."); }
    finally { setBusy(false); setProgress(""); }
  }

  async function docxToPdf(source: File) {
    const printWindow = window.open("", "_blank");
    if (!printWindow) { setError("Allow pop-ups for Wordwise, then try the PDF conversion again."); return; }
    setBusy(true); setError(""); setNotice("");
    try {
      if (source.size > 40 * 1024 * 1024) throw new Error("This file is over 40 MB. Try a smaller document.");
      setProgress("Preparing the print-ready document…");
      const result = await mammoth.convertToHtml({ arrayBuffer: await source.arrayBuffer() }, { includeDefaultStyleMap: true });
      const safeHtml = DOMPurify.sanitize(result.value, { USE_PROFILES: { html: true } });
      if (!new DOMParser().parseFromString(safeHtml, "text/html").body.textContent?.trim()) throw new Error("No readable text was found in this Word document.");
      const title = base(source).replace(/[&<>"']/g, (character) => ({ "&": "&amp;", "<": "&lt;", ">": "&gt;", '"': "&quot;", "'": "&#39;" })[character] || character);
      printWindow.document.open();
      printWindow.document.write(`<!doctype html><html lang="en"><head><meta charset="utf-8"><meta name="viewport" content="width=device-width,initial-scale=1"><title>${title}</title><style>
        @page { margin: 18mm 16mm; }
        * { box-sizing: border-box; }
        html { color: #222; background: #fff; font: 11pt Georgia, "Times New Roman", serif; }
        body { max-width: 180mm; margin: 0 auto; line-height: 1.5; overflow-wrap: anywhere; }
        h1, h2, h3, h4, h5, h6 { break-after: avoid-page; page-break-after: avoid; }
        p, li { widows: 3; orphans: 3; }
        table { max-width: 100%; border-collapse: collapse; break-inside: avoid; }
        tr, img { break-inside: avoid; }
        td, th { padding: 5px; border: 1px solid #aaa; }
        img { max-width: 100%; height: auto; }
        @media screen { body { margin: 24px auto; padding: 0 22px; } }
      </style></head><body>${safeHtml}</body></html>`);
      printWindow.document.close();
      await Promise.all(Array.from(printWindow.document.images, (image) => image.decode().catch(() => undefined)));
      await printWindow.document.fonts.ready;
      await new Promise<void>((resolve) => window.setTimeout(resolve, 180));
      printWindow.focus();
      printWindow.print();
      setNotice("Print dialog opened. Choose Save as PDF to download it. Some Word layout and pagination may differ.");
    } catch (reason) {
      printWindow.close();
      setError(reason instanceof Error ? reason.message : "Could not prepare a PDF from this Word document.");
    } finally { setBusy(false); setProgress(""); }
  }

  async function runCompression(source = file) {
    if (!source || !compressKind) { setError("Choose a file first."); return; }
    const expected = compressKind;
    const imageExtensions = ["png", "jpg", "jpeg", "webp", "gif"];
    if (expected === "image" ? !imageExtensions.includes(ext(source)) : ext(source) !== expected) { setError(expected === "image" ? "Choose a PNG, JPG, WebP, or GIF image." : `This tool expects a .${expected} file.`); return; }
    if (expected === "image") await compressImage(source);
    else if (expected === "pdf") await compressPdf(source);
    else await compressOffice(source, expected);
  }

  async function runConvert(source = file) {
    setError(""); setNotice("");
    if (convertKind === "pdf-pptx") { if (!source || ext(source) !== "pdf") { setError("Choose a PDF file first."); return; } await pdfToPptx(source); }
    else if (convertKind === "images-pdf") await imagesToPdf(imageFiles.length ? imageFiles : source ? [source] : []);
    else if (convertKind === "pdf-merge") await mergePdfs(pdfFiles);
    else if (convertKind === "pdf-split") { if (!source || ext(source) !== "pdf") { setError("Choose a PDF file first."); return; } await splitPdf(source); }
    else if (convertKind === "image-resize") { if (!source || !["png", "jpg", "jpeg", "webp", "gif"].includes(ext(source))) { setError("Choose an image file first."); return; } await resizeImage(source); }
    else if (convertKind === "docx-merge") await mergeWordDocuments();
    else if (convertKind === "docx-pdf") { if (!source || ext(source) !== "docx") { setError("Choose a .docx file first."); return; } await docxToPdf(source); }
    else if (convertKind === "pptx-pdf") {
      if (!source || ext(source) !== "pptx") { setError("Choose a PPTX file first."); return; }
      await pptxToPdf(source);
    }
  }

  function onChoose(event: ChangeEvent<HTMLInputElement>) {
    const files = Array.from(event.target.files || []); event.target.value = ""; if (!files.length) return;
    if (imageMode.current) { setImageFiles(files); setFile(files[0]); imageMode.current = false; }
    else if (mergeMode.current) { setPdfFiles(files); setFile(files[0]); mergeMode.current = false; }
    else if (docxMergeMode.current) {
      docxMergeMode.current = false;
      const invalidFile = files.find((item) => ext(item) !== "docx");
      if (invalidFile) { setError(`“${invalidFile.name}” is not a .docx file.`); return; }
      if (docxFiles.length + files.length > 10) { setError("Choose 10 Word documents or fewer at a time."); return; }
      if ([...docxFiles, ...files].reduce((total, item) => total + item.size, 0) > 120 * 1024 * 1024) { setError("The combined files exceed 120 MB. Choose a smaller set of documents."); return; }
      setError(""); setNotice(""); setDocxFiles((current) => [...current, ...files]);
    }
    else { void selectFile(files[0]); if (tab === "view") setFile(files[0]); }
  }

  const selection = tab === "convert" ? convertOptions.find((option) => option.id === convertKind) : undefined;
  const compressSelection = tab === "compress" ? compressOptions.find((option) => option.id === compressKind) : undefined;

  return <section className="toolbox-view">
    <header className="toolbox-header"><button className="back-library" onClick={onBack}><ArrowLeft size={16} />Back to library</button><span className={`toolbox-private${privateMode ? " private-on" : ""}`}><ShieldCheck size={14} />{privateMode ? "Private session · files are not retained" : "Files stay on your device"}</span></header>
    <div className="toolbox-main">
      <div className="toolbox-title"><p className="eyebrow">WORDWISE TOOLS</p><h1>Documents, your way<span className="heading-period">.</span></h1><p>Read, convert, and shrink files without sending them anywhere.</p></div>
      <nav className="tool-tabs" aria-label="Document tools">{([ ["view", "View documents"], ["convert", "Convert"], ["compress", "Compress"] ] as [ToolTab,string][]).map(([id,label]) => <button key={id} className={tab === id ? "active" : ""} onClick={() => { setTab(id); setError(""); setNotice(""); setFile(null); setImageFiles([]); setPdfFiles([]); setDocxFiles([]); setDocHtml(""); setObjectUrl(""); setReady(false); setConvertKind(null); setCompressKind(null); }}>{label}</button>)}</nav>
      {tab === "view" && <div className="tool-panel">
        <div className="tool-panel-heading"><div><h2>Document viewer</h2><p>Open Word, PDF, PowerPoint, or image files in your browser.</p></div><button className="button button-primary" onClick={() => picker.current?.click()}><Upload size={15} />Choose file</button></div>
        <input ref={picker} hidden type="file" accept={accepted} onChange={onChoose} />
        {!file ? <button className="tool-drop" onClick={() => picker.current?.click()}><span className="tool-drop-icon"><FileText size={22} /></span><strong>Choose a document to view</strong><small>DOCX · PDF · PPTX · PNG · JPG · WebP</small></button> : <div className="viewer-card"><div className="viewer-filebar"><span className="saved-file-icon"><FileText size={18} /></span><div><strong>{file.name}</strong><small>{sizeLabel(file.size)} · Local preview</small></div><button className="icon-button" aria-label="Close document" onClick={() => { setFile(null); setReady(false); setDocHtml(""); setObjectUrl(""); }}><X size={16} /></button></div>
          <button className="viewer-expand icon-button" title="Open full screen reader" aria-label="Open full screen reader" onClick={() => { setImmersive(true); setAppearanceOpen(false); }}><Maximize2 size={15} /></button>
          {busy && <div className="tool-loading"><LoaderCircle className="spin" size={18} />Opening document…</div>}
          {ext(file) === "docx" && ready && <article className="tool-doc-preview" dangerouslySetInnerHTML={{ __html: docHtml }} />}
          {ext(file) === "pdf" && objectUrl && <iframe className="pdf-preview" title={`PDF preview: ${file.name}`} src={objectUrl} />}
          {["png", "jpg", "jpeg", "webp", "gif"].includes(ext(file)) && objectUrl && <div className="image-preview"><img src={objectUrl} alt={file.name} /></div>}
          {ext(file) === "pptx" && <div className="pptx-slide-list">{pptxSlides.map((svg, index) => <div key={index} className="pptx-slide-preview" aria-label={`Slide ${index + 1}`} dangerouslySetInnerHTML={{ __html: svg }} />)}{!ready && !error && <div className="tool-loading"><LoaderCircle className="spin" size={18} />Rendering slides…</div>}</div>}
          {error && <div className="tool-error" role="alert">{error}</div>}
        </div>}
        <p className="tool-privacy"><ShieldCheck size={14} />{privateMode ? " Files are used only in this tab and are not kept by Wordwise. Downloads you choose are handled by your browser." : " Files are opened locally. Saved Word documents and preferences stay on this device."}</p>
      </div>}
      {tab === "convert" && <div className="tool-panel">
        <div className="tool-panel-heading"><div><h2>Convert a file</h2><p>Choose a conversion. Your original file stays unchanged.</p></div></div>
        <div className="tool-option-grid">{convertOptions.map((option) => <button key={option.id} className={`tool-option ${convertKind === option.id ? "selected" : ""}`} onClick={() => { setConvertKind(option.id); setFile(null); setImageFiles([]); setPdfFiles([]); setDocxFiles([]); setReady(false); setError(""); setNotice(""); }}><span className="tool-option-icon"><option.icon size={18} /></span><span className="tool-option-copy"><strong>{option.name}</strong><small>{option.detail}</small></span><span className="format-flow">{option.from}<ArrowRight size={12} />{option.to}</span></button>)}</div>
        {selection && <div className="tool-action-area">
          <input ref={picker} hidden type="file" accept={convertKind === "pdf-pptx" || convertKind === "pdf-split" || convertKind === "pdf-merge" ? ".pdf,application/pdf" : convertKind === "pptx-pdf" ? ".pptx,application/vnd.openxmlformats-officedocument.presentationml.presentation" : convertKind === "docx-merge" || convertKind === "docx-pdf" ? ".docx,application/vnd.openxmlformats-officedocument.wordprocessingml.document" : "image/*"} multiple={convertKind === "images-pdf" || convertKind === "pdf-merge" || convertKind === "docx-merge"} onChange={onChoose} />
          <div className="action-description"><strong>{selection.name}</strong><span>{convertKind === "pdf-pptx" ? "Each PDF page becomes a full-slide image. Text and shapes will not be editable in PowerPoint." : convertKind === "pptx-pdf" ? "Slides become rasterized PDF pages." : convertKind === "docx-merge" ? "Choose 2–10 DOCX files, then arrange their order. A page break separates each file; headers and footers from later documents may not carry over." : convertKind === "docx-pdf" ? "Wordwise prepares a local print-ready document. Use your browser’s print dialog and choose Save as PDF; some Word styling and pagination may differ." : convertKind === "images-pdf" ? "Select multiple images to place each one on its own PDF page." : convertKind === "pdf-merge" ? "Select two or more PDFs. Pages are kept in the order selected." : convertKind === "pdf-split" ? "Enter page groups below. Example: 1-3,5 creates two PDF files in one ZIP." : "Resize and convert a local image to WebP, JPG, or PNG."}</span></div>
          {convertKind === "pdf-split" && <div className="tool-inline-control"><label htmlFor="page-ranges">Page ranges</label><input id="page-ranges" value={pageRanges} onChange={(event) => setPageRanges(event.target.value)} placeholder="1-3,5" /><small>Example: 1-3,5,8-10</small></div>}
          {convertKind === "image-resize" && <div className="tool-inline-grid"><label>Output format<select value={imageFormat} onChange={(event) => setImageFormat(event.target.value as "webp" | "jpeg" | "png")}><option value="webp">WebP</option><option value="jpeg">JPG</option><option value="png">PNG</option></select></label><label>Maximum edge<select value={imageMaxEdge} onChange={(event) => setImageMaxEdge(Number(event.target.value))}><option value={800}>800 px</option><option value={1200}>1,200 px</option><option value={2000}>2,000 px</option><option value={3000}>3,000 px</option><option value={5000}>5,000 px</option></select></label></div>}
          {convertKind === "docx-merge" && docxFiles.length > 0 && <div className="docx-merge-list" aria-label="Word documents in merge order">{docxFiles.map((item, index) => <div className="docx-merge-row" key={`${item.name}-${item.size}-${item.lastModified}-${index}`}><span className="docx-merge-number">{index + 1}</span><div className="docx-merge-file"><strong>{item.name}</strong><small>{sizeLabel(item.size)}</small></div><div className="docx-merge-actions"><button className="icon-button" disabled={index === 0} aria-label={`Move ${item.name} earlier`} title="Move earlier" onClick={() => moveDocxFile(index, -1)}><ArrowUp size={14} /></button><button className="icon-button" disabled={index === docxFiles.length - 1} aria-label={`Move ${item.name} later`} title="Move later" onClick={() => moveDocxFile(index, 1)}><ArrowDown size={14} /></button><button className="icon-button" aria-label={`Remove ${item.name}`} title="Remove file" onClick={() => setDocxFiles((current) => current.filter((_, currentIndex) => currentIndex !== index))}><X size={14} /></button></div></div>)}</div>}
          {file && <div className="selected-file-line"><FileText size={15} /><span>{convertKind === "images-pdf" && imageFiles.length ? `${imageFiles.length} images selected` : convertKind === "pdf-merge" && pdfFiles.length ? `${pdfFiles.length} PDFs selected` : file.name}</span><small>{convertKind === "pdf-merge" ? sizeLabel(pdfFiles.reduce((total, entry) => total + entry.size, 0)) : sizeLabel(file.size)}</small><button className="icon-button" aria-label="Remove selected file" onClick={() => { setFile(null); setImageFiles([]); setPdfFiles([]); setReady(false); }}><X size={14} /></button></div>}
          <div className="tool-button-row"><button className="button" onClick={() => { imageMode.current = convertKind === "images-pdf"; mergeMode.current = convertKind === "pdf-merge"; docxMergeMode.current = convertKind === "docx-merge"; picker.current?.click(); }}><Upload size={14} />{convertKind === "docx-merge" ? "Add DOCX files" : file ? "Choose another" : convertKind === "images-pdf" ? "Choose images" : convertKind === "pdf-merge" ? "Choose PDFs" : "Choose file"}</button><button className="button button-primary" disabled={busy || (convertKind === "docx-merge" ? docxFiles.length < 2 : !file) || (convertKind === "pdf-merge" && pdfFiles.length < 2) || (convertKind === "pptx-pdf" && !ready)} onClick={() => void runConvert()}>{busy ? <><LoaderCircle className="spin" size={15} />{progress || "Working…"}</> : <><RefreshCw size={14} />{convertKind === "docx-merge" ? "Merge and download DOCX" : convertKind === "docx-pdf" ? "Prepare PDF" : convertKind === "pdf-merge" ? "Merge PDFs" : convertKind === "pdf-split" ? "Split and download ZIP" : convertKind === "image-resize" ? "Resize and download" : "Convert and download"}</>}</button></div>
          {convertKind === "pptx-pdf" && file && <div className="pptx-slide-list converter-slides">{pptxSlides.map((svg, index) => <div key={index} className="pptx-slide-preview" aria-label={`Slide ${index + 1}`} dangerouslySetInnerHTML={{ __html: svg }} />)}{!ready && !error && <div className="tool-loading"><LoaderCircle className="spin" size={18} />Rendering slides…</div>}</div>}
        </div>}
      </div>}
      {tab === "compress" && <div className="tool-panel">
        <div className="tool-panel-heading"><div><h2>Compress a file</h2><p>Reduce file size locally. Compare the result before replacing your original.</p></div></div>
        <div className="tool-option-grid compress-grid">{compressOptions.map((option) => <button key={option.id} className={`tool-option ${compressKind === option.id ? "selected" : ""}`} onClick={() => { setCompressKind(option.id); setFile(null); setError(""); setNotice(""); }}><span className="tool-option-icon"><option.icon size={18} /></span><span className="tool-option-copy"><strong>{option.name}</strong><small>{option.detail}</small></span><ArrowRight size={15} className="option-arrow" /></button>)}</div>
        {compressSelection && <div className="tool-action-area">
          <input ref={picker} hidden type="file" accept={compressKind === "image" ? "image/*" : compressKind === "pdf" ? ".pdf,application/pdf" : compressKind === "docx" ? ".docx,application/vnd.openxmlformats-officedocument.wordprocessingml.document" : ".pptx,application/vnd.openxmlformats-officedocument.presentationml.presentation"} onChange={onChoose} />
          <div className="action-description"><strong>{compressSelection.name} compression</strong><span>{compressKind === "pdf" ? "Pages are converted to images. Selectable text, links, and screen-reader structure are removed." : compressKind === "docx" || compressKind === "pptx" ? "Office files are already compressed archives. Repacking may produce minimal or no savings." : "Images are resized to a maximum 3000 px edge and encoded as WebP."}</span></div>
          {compressKind === "pdf" || compressKind === "image" ? <div className="quality-row"><label htmlFor="quality">{compressKind === "pdf" ? "PDF image quality" : "Image quality"}</label><input id="quality" type="range" min="0.4" max="0.92" step="0.04" value={quality} onChange={(event) => setQuality(Number(event.target.value))} /><span>{Math.round(quality * 100)}%</span></div> : null}
          {file && <div className="selected-file-line"><FileArchive size={15} /><span>{file.name}</span><small>{sizeLabel(file.size)}</small><button className="icon-button" aria-label="Remove selected file" onClick={() => setFile(null)}><X size={14} /></button></div>}
          <div className="tool-button-row"><button className="button" onClick={() => picker.current?.click()}><Upload size={14} />{file ? "Choose another" : "Choose file"}</button><button className="button button-primary" disabled={busy || !file} onClick={() => void runCompression()}>{busy ? <><LoaderCircle className="spin" size={15} />{progress || "Compressing…"}</> : <><FileArchive size={14} />Compress and download</>}</button></div>
        </div>}
      </div>}
      {error && <div className="tool-feedback tool-error" role="alert">{error}<button onClick={() => setError("")} aria-label="Dismiss"><X size={14} /></button></div>}
      {notice && <div className="tool-feedback tool-success" role="status"><Check size={16} /><span>{notice}</span><button onClick={() => setNotice("")} aria-label="Dismiss"><X size={14} /></button></div>}
      <div className="toolbox-footer"><span><ShieldCheck size={14} />Local processing</span><span>Files never leave this browser.</span></div>
    </div>
    {immersive && file && <div className={`immersive-reader immersive-${theme}`} role="dialog" aria-modal="true" aria-label={`Full screen reader: ${file.name}`}>
      <header className="immersive-header"><div className="immersive-file"><span className="immersive-kicker">WORDWISE READER</span><strong title={file.name}>{file.name}</strong></div><div className="immersive-header-actions"><span className="immersive-format">{ext(file).toUpperCase()}</span><button className="button immersive-exit" onClick={() => { setImmersive(false); setAppearanceOpen(false); }}><Minimize2 size={15} />Exit full screen</button></div></header>
      <main className="immersive-stage">
        {busy && <div className="tool-loading"><LoaderCircle className="spin" size={18} />Opening document…</div>}
        {ext(file) === "docx" && ready && <article className={`immersive-doc-preview immersive-font-${readerFont}`} dangerouslySetInnerHTML={{ __html: docHtml }} />}
        {ext(file) === "pdf" && objectUrl && <iframe className="immersive-pdf" title={`Full screen PDF: ${file.name}`} src={objectUrl} />}
        {["png", "jpg", "jpeg", "webp", "gif"].includes(ext(file)) && objectUrl && <div className="immersive-image"><img src={objectUrl} alt={file.name} /></div>}
        {ext(file) === "pptx" && <div className="immersive-slides">{pptxSlides.map((svg, index) => <div key={index} className="pptx-slide-preview" aria-label={`Slide ${index + 1}`} dangerouslySetInnerHTML={{ __html: svg }} />)}{!ready && !error && <div className="tool-loading"><LoaderCircle className="spin" size={18} />Rendering slides…</div>}</div>}
        {error && <div className="tool-feedback tool-error" role="alert">{error}</div>}
      </main>
      <button className="immersive-settings-toggle" aria-label="Reader appearance settings" aria-expanded={appearanceOpen} onClick={() => setAppearanceOpen(true)}><Settings2 size={18} /></button>
      {appearanceOpen && <aside className="immersive-settings" aria-label="Reader appearance settings"><div className="immersive-settings-heading"><div><strong>Reading appearance</strong><small>Saved on this device</small></div><button className="icon-button" aria-label="Close appearance settings" onClick={() => setAppearanceOpen(false)}><X size={15} /></button></div>
        <div className="immersive-setting-label">Background theme</div><div className="immersive-theme-options">{immersiveThemes.map((option) => <button key={option.id} className={`immersive-theme-option ${theme === option.id ? "selected" : ""}`} aria-pressed={theme === option.id} onClick={() => onThemeChange(option.id)}><span style={{ background: option.swatch }} /><small>{option.name}</small></button>)}</div>
        <label className="immersive-font-field"><span>Reader font</span><select value={readerFont} onChange={(event) => setReaderFont(event.target.value as ReaderFont)} disabled={ext(file) !== "docx"}><option value="literata">Literata · SIL OFL 1.1</option><option value="source-serif-4">Source Serif 4 · SIL OFL 1.1</option></select></label>
        <p className="immersive-font-note">{ext(file) === "docx" ? "Open-license fonts, bundled for offline use." : "Font changes apply to Word documents. Other formats keep their original typography."}</p>
      </aside>}
    </div>}
  </section>;
}
