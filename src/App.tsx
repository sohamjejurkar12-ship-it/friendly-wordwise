import { lazy, Suspense, useEffect, useMemo, useRef, useState, type ChangeEvent, type DragEvent, type CSSProperties } from "react";
import DOMPurify from "dompurify";
import * as mammoth from "mammoth/mammoth.browser";
import {
  BookOpen, Check, ChevronDown, ChevronLeft, ChevronRight, CircleHelp, CloudOff,
  FileText, Library, Maximize2, Minus, Moon, PanelLeftClose, PanelLeftOpen, PanelRightClose,
  Plus, Settings2, ShieldCheck, SlidersHorizontal, Sun, Trash2, Upload, Wifi, X,
} from "lucide-react";
import { getItem, getItems, removeItem, saveItem } from "./lib/storage";
import { createDocumentKey, getLibraryDocuments, sortDocuments } from "./lib/document-library.mjs";
const Toolbox = lazy(() => import("./components/Toolbox"));

type Theme = "paper" | "white" | "sage" | "dusk" | "midnight";
type ReaderSettings = { theme: Theme; font: string; fontSize: number; lineHeight: number; paragraphGap: number; pageWidth: number };
type SavedDocument = { key: string; fileName: string; title: string; html: string; text: string; savedAt: number };
const defaults: ReaderSettings = { theme: "paper", font: "Georgia", fontSize: 19, lineHeight: 1.78, paragraphGap: 1.05, pageWidth: 740 };
const themes: { id: Theme; name: string; swatches: string[] }[] = [
  { id: "paper", name: "Paper", swatches: ["#f8f6f0", "#24231f"] },
  { id: "white", name: "Snow", swatches: ["#ffffff", "#26313b"] },
  { id: "sage", name: "Sage", swatches: ["#edf1e8", "#29382d"] },
  { id: "dusk", name: "Dusk", swatches: ["#2e3337", "#e1e4dd"] },
  { id: "midnight", name: "Night", swatches: ["#1b1d22", "#e7e7e2"] },
];
const fonts = ["Georgia", "Palatino Linotype", "Arial", "Verdana", "WordwiseCustom"];

function safeSettings(): ReaderSettings {
  try {
    const stored = JSON.parse(localStorage.getItem("wordwise-prefs") || "{}") as Partial<ReaderSettings>;
    const theme = stored.theme || localStorage.getItem("wordwise-viewer-theme");
    return { ...defaults, ...stored, theme: themes.some((item) => item.id === theme) ? theme as Theme : defaults.theme };
  }
  catch { return defaults; }
}

function prepareHeadings(html: string) {
  const parsed = new DOMParser().parseFromString(html, "text/html");
  const headings = Array.from(parsed.body.querySelectorAll("h1,h2,h3")).map((node, index) => {
    const id = `wordwise-section-${index + 1}`;
    node.id = id;
    return { id, label: node.textContent?.trim() || "Untitled section", level: Number(node.tagName.slice(1)) };
  });
  return { html: parsed.body.innerHTML, headings };
}

function prettySize(bytes: number) {
  return bytes < 1024 * 1024 ? `${Math.max(1, Math.round(bytes / 1024))} KB` : `${(bytes / (1024 * 1024)).toFixed(1)} MB`;
}

export default function App() {
  const [settings, setSettings] = useState<ReaderSettings>(safeSettings);
  const [saved, setSaved] = useState<SavedDocument | null>(null);
  const [libraryDocuments, setLibraryDocuments] = useState<SavedDocument[]>([]);
  const [sessionDocuments, setSessionDocuments] = useState<SavedDocument[]>([]);
  const [privateMode, setPrivateMode] = useState(false);
  const [loadingSaved, setLoadingSaved] = useState(true);
  const [isReading, setIsReading] = useState(false);
  const [processing, setProcessing] = useState(false);
  const [message, setMessage] = useState("");
  const [error, setError] = useState("");
  const [online, setOnline] = useState(navigator.onLine);
  const [panelOpen, setPanelOpen] = useState(true);
  const [workspaceOpen, setWorkspaceOpen] = useState(true);
  const [fontName, setFontName] = useState("");
  const [fontLoaded, setFontLoaded] = useState(false);
  const [progress, setProgress] = useState(0);
  const [toolsOpen, setToolsOpen] = useState(false);
  const fileInput = useRef<HTMLInputElement>(null);
  const fontInput = useRef<HTMLInputElement>(null);
  const articleRef = useRef<HTMLElement>(null);

  useEffect(() => {
    getItems<SavedDocument>().then((items) => {
      const documents = getLibraryDocuments(items);
      setLibraryDocuments((current) => {
        const loadedKeys = new Set(documents.map((document) => document.key));
        return sortDocuments([...documents, ...current.filter((document) => !loadedKeys.has(document.key))]);
      });
      setSaved((current) => current ?? documents[0] ?? null);
    }).catch(() => setError("Local storage is unavailable in this browser.")).finally(() => setLoadingSaved(false));
    getItem<{ key: string; name: string; bytes: ArrayBuffer }>("custom-font").then(async (record) => {
      if (!record?.bytes) return;
      const face = await new FontFace("WordwiseCustom", record.bytes).load();
      document.fonts.add(face); setFontName(record.name); setFontLoaded(true);
    }).catch(() => undefined);
    const updateOnline = () => setOnline(navigator.onLine);
    window.addEventListener("online", updateOnline); window.addEventListener("offline", updateOnline);
    return () => { window.removeEventListener("online", updateOnline); window.removeEventListener("offline", updateOnline); };
  }, []);

  useEffect(() => { localStorage.setItem("wordwise-prefs", JSON.stringify(settings)); }, [settings]);
  useEffect(() => {
    const onScroll = () => {
      const doc = document.documentElement;
      const max = doc.scrollHeight - window.innerHeight;
      setProgress(max <= 0 ? 0 : Math.min(100, Math.round((window.scrollY / max) * 100)));
    };
    window.addEventListener("scroll", onScroll, { passive: true });
    return () => window.removeEventListener("scroll", onScroll);
  }, [saved]);

  const words = saved?.text.trim().split(/\s+/).filter(Boolean).length ?? 0;
  const readMinutes = Math.max(1, Math.ceil(words / 220));
  const isSavedOnDevice = saved ? libraryDocuments.some((document) => document.key === saved.key) : false;
  const headings = useMemo(() => saved ? prepareHeadings(saved.html).headings : [], [saved]);
  const readerStyle = {
    "--reader-size": `${settings.fontSize}px`, "--reader-line": settings.lineHeight,
    "--reader-gap": `${settings.paragraphGap}em`, "--page-width": `${settings.pageWidth}px`,
    "--reader-font": settings.font === "WordwiseCustom" && !fontLoaded ? "Georgia" : `"${settings.font}", Georgia, serif`,
  } as CSSProperties;

  async function importFile(file?: File) {
    if (!file) return;
    setError(""); setMessage("");
    if (!file.name.toLowerCase().endsWith(".docx")) { setError("Please choose a .docx file. Older .doc files are not supported yet."); return; }
    if (file.size > 40 * 1024 * 1024) { setError("This file is over 40 MB. Try a smaller document."); return; }
    setProcessing(true);
    try {
      const arrayBuffer = await file.arrayBuffer();
      const result = await mammoth.convertToHtml({ arrayBuffer }, { includeDefaultStyleMap: true });
      const cleaned = DOMPurify.sanitize(result.value, { USE_PROFILES: { html: true } });
      const prepared = prepareHeadings(cleaned);
      const text = new DOMParser().parseFromString(prepared.html, "text/html").body.textContent || "";
      if (!text.trim()) throw new Error("No readable text was found in this document.");
      const title = file.name.replace(/\.docx$/i, "");
      const record: SavedDocument = { key: createDocumentKey(privateMode, crypto.randomUUID()), fileName: file.name, title, html: prepared.html, text, savedAt: Date.now() };
      if (privateMode) setSessionDocuments((current) => sortDocuments([...current, record]));
      else {
        await saveItem(record);
        setLibraryDocuments((current) => sortDocuments([...current, record]));
      }
      setSaved(record); setIsReading(true);
      setMessage(privateMode
        ? "Opened for this private session only. Wordwise will not save this document to your library or browser storage."
        : result.messages.length ? "Document opened. Some original Word styling may not be available in reader mode. Saved in your library on this device." : "Document opened and saved in your library on this device.");
      window.scrollTo({ top: 0, behavior: "smooth" });
    } catch (caught) {
      setError(caught instanceof Error ? caught.message : "Could not open this document. Check that it is a valid .docx file.");
    } finally { setProcessing(false); if (fileInput.current) fileInput.current.value = ""; }
  }

  function onFileChange(event: ChangeEvent<HTMLInputElement>) { void importFile(event.target.files?.[0]); }
  function onDrop(event: DragEvent<HTMLElement>) { event.preventDefault(); event.currentTarget.classList.remove("is-dragging"); void importFile(event.dataTransfer.files?.[0]); }
  function onDragOver(event: DragEvent<HTMLElement>) { event.preventDefault(); event.currentTarget.classList.add("is-dragging"); }
  function onDragLeave(event: DragEvent<HTMLElement>) { if (!event.currentTarget.contains(event.relatedTarget as Node)) event.currentTarget.classList.remove("is-dragging"); }

  async function uploadFont(event: ChangeEvent<HTMLInputElement>) {
    const file = event.target.files?.[0]; if (!file) return;
    setError("");
    try {
      const bytes = await file.arrayBuffer();
      const face = await new FontFace("WordwiseCustom", bytes).load();
      document.fonts.add(face);
      if (!privateMode) await saveItem({ key: "custom-font", name: file.name, bytes });
      setFontName(file.name); setFontLoaded(true); setSettings((current) => ({ ...current, font: "WordwiseCustom" }));
      setMessage(privateMode ? `“${file.name}” is available for this private session only and was not saved.` : `“${file.name}” is ready to use and saved on this device.`);
    } catch { setError("This font could not be loaded. Try a .woff2, .woff, .ttf, or .otf file."); }
    finally { if (fontInput.current) fontInput.current.value = ""; }
  }

  async function removeDocument(document: SavedDocument) {
    const isSaved = libraryDocuments.some((item) => item.key === document.key);
    if (isSaved) {
      try { await removeItem(document.key); }
      catch { setError(`Could not remove “${document.title}” from this device.`); return; }
    }
    const nextLibrary = libraryDocuments.filter((item) => item.key !== document.key);
    const nextSession = sessionDocuments.filter((item) => item.key !== document.key);
    setLibraryDocuments(nextLibrary);
    setSessionDocuments(nextSession);
    if (saved?.key === document.key) {
      setSaved([...nextLibrary, ...nextSession][0] ?? null);
      setIsReading(false);
      window.scrollTo({ top: 0, behavior: "smooth" });
    }
    setMessage(isSaved
      ? `Removed “${document.title}” from the Wordwise library on this device. The original file was not affected.`
      : `Closed “${document.title}” from this private session.`);
  }

  function openDocument(document: SavedDocument) {
    setSaved(document);
    setIsReading(true);
    setToolsOpen(false);
    window.scrollTo({ top: 0, behavior: "smooth" });
  }

  function jumpTo(id: string) {
    const element = document.getElementById(id);
    if (element) window.scrollTo({ top: element.getBoundingClientRect().top + window.scrollY - 92, behavior: "smooth" });
  }

  return (
    <div className={`app theme-${settings.theme}${workspaceOpen ? "" : " workspace-is-collapsed"}${panelOpen ? "" : " reader-panel-is-closed"}`} style={readerStyle}>
      <div className="reading-progress" style={{ width: `${progress}%` }} />
      <header className="topbar">
        <a className="wordmark" href="#home" onClick={(event) => { event.preventDefault(); setToolsOpen(false); setIsReading(false); }} aria-label="Wordwise home">
          <span className="wordmark-mark"><BookOpen size={17} strokeWidth={1.8} /></span><span>wordwise</span>
        </a>
        <div className="topbar-center">{saved && isReading ? <><span className="crumb-muted">Library</span><ChevronRight size={14} /><span className="crumb-current">{saved.title}</span></> : <span className="workspace-label">Your reading space</span>}</div>
        <div className="topbar-actions">
          <button className="icon-button workspace-toggle" onClick={() => setWorkspaceOpen((open) => !open)} aria-label={workspaceOpen ? "Hide workspace sidebar" : "Show workspace sidebar"} title={workspaceOpen ? "Hide workspace sidebar" : "Show workspace sidebar"} aria-expanded={workspaceOpen}>{workspaceOpen ? <PanelLeftClose size={17} /> : <PanelLeftOpen size={17} />}</button>
          <button className={`nav-tools-button ${toolsOpen ? "active" : ""}`} onClick={() => setToolsOpen((open) => !open)}><FileText size={15} /><span>Tools</span></button>
          <span className={`connection-pill ${online ? "is-online" : "is-offline"}`} title={online ? "App ready; saved documents stay on this device" : "Offline — saved documents remain available"}>
            {online ? <Wifi size={13} /> : <CloudOff size={13} />}<span>{online ? "On device" : "Offline"}</span>
          </span>
          <button className={`private-mode-toggle${privateMode ? " is-active" : ""}`} onClick={() => setPrivateMode((active) => !active)} aria-pressed={privateMode} aria-label={privateMode ? "Turn private session off" : "Turn private session on"} title={privateMode ? "Private session is on. New files are not saved." : "Start a private session. New files will not be saved."}><ShieldCheck size={15} /><span>{privateMode ? "Private on" : "Private mode"}</span></button>
          {saved && <button className="icon-button top-settings" onClick={() => setPanelOpen(true)} aria-label="Open full reader settings" title="Reader settings" aria-expanded={panelOpen}><SlidersHorizontal size={17} /></button>}
          <button className="button button-small button-upload" onClick={() => fileInput.current?.click()}><Upload size={15} /><span>{saved ? "Open another" : "Open a document"}</span></button>
          <input ref={fileInput} type="file" accept=".docx,application/vnd.openxmlformats-officedocument.wordprocessingml.document" onChange={onFileChange} hidden />
        </div>
      </header>

      <div className={`workspace ${saved && isReading ? "has-document" : "is-empty"} ${panelOpen ? "with-panel" : "panel-closed"}`}>
        {workspaceOpen && <aside className="library-rail">
          <div className="rail-header"><div className="rail-section-label">WORKSPACE</div><button className="icon-button rail-close" onClick={() => setWorkspaceOpen(false)} aria-label="Hide workspace sidebar" title="Hide workspace sidebar"><PanelLeftClose size={16} /></button></div>
          <button className={`rail-link ${!isReading && !toolsOpen ? "active" : ""}`} onClick={() => { setToolsOpen(false); setIsReading(false); }}><Library size={16} /><span>Library</span><span className="rail-count">{libraryDocuments.length}</span></button>
          <button className={`rail-link ${toolsOpen ? "active" : ""}`} onClick={() => setToolsOpen(true)}><SlidersHorizontal size={16} /><span>Document tools</span></button>
          <div className="rail-document-list">{libraryDocuments.map((document) => <div className="rail-document-wrap" key={document.key}><button className={`rail-document ${saved?.key === document.key && isReading ? "selected" : ""}`} onClick={() => openDocument(document)} title={document.title}><span className="doc-icon"><FileText size={15} /></span><span className="rail-doc-title">{document.title}</span></button><button className="rail-document-delete" aria-label={`Remove ${document.title} from library`} title="Remove from library" onClick={() => void removeDocument(document)}><Trash2 size={13} /></button></div>)}</div>
          {sessionDocuments.length > 0 && <><div className="rail-section-label session-rail-label">SESSION ONLY</div><div className="rail-document-list">{sessionDocuments.map((document) => <div className="rail-document-wrap" key={document.key}><button className={`rail-document ${saved?.key === document.key && isReading ? "selected" : ""}`} onClick={() => openDocument(document)} title={`${document.title} · not saved`}><span className="doc-icon"><FileText size={15} /></span><span className="rail-doc-title">{document.title}</span></button><button className="rail-document-delete" aria-label={`Close ${document.title} from this session`} title="Close from session" onClick={() => void removeDocument(document)}><X size={13} /></button></div>)}</div></>}
          <div className="rail-spacer" />
          <div className="local-note"><span className="local-lock"><Check size={13} /></span><div><strong>{privateMode ? "Private session" : "On-device library"}</strong><span>{privateMode ? "New files stay in this tab." : "Saved files stay on this device."}</span></div></div>
          <div className="rail-footer"><span className="status-dot" />{online ? "Ready for offline reading" : "Reading offline"}</div>
        </aside>}

        <main className="main-area" onDrop={onDrop} onDragOver={onDragOver} onDragLeave={onDragLeave}>
          {privateMode && <div className="private-session-banner" role="status"><div><ShieldCheck size={16} /><span><strong>Private session is on.</strong> New documents and fonts stay in this tab only—not in your library or browser file storage. Existing saved items remain until you remove them. Preferences still save locally.</span></div><button onClick={() => setPrivateMode(false)}>Turn off</button></div>}
          {toolsOpen ? <Suspense fallback={<div className="tool-loading"><span>Loading document tools…</span></div>}><Toolbox onBack={() => setToolsOpen(false)} theme={settings.theme} onThemeChange={(theme) => setSettings((current) => ({ ...current, theme }))} privateMode={privateMode} /></Suspense> : <>
          {!saved || !isReading ? (
            <section className="library-view">
              <div className="view-heading"><div><p className="eyebrow">A quieter way to read</p><h1>Your library<span className="heading-period">.</span></h1><p className="view-subtitle">Your Word documents, made easier on the eyes.</p></div><button className="button button-primary" onClick={() => fileInput.current?.click()}><Plus size={17} />Add document</button></div>
              {libraryDocuments.length > 0 && <div className="library-document-list" aria-label="Saved Word documents">{libraryDocuments.map((document) => <div className="saved-doc-card" key={document.key}><span className="saved-file-icon"><FileText size={21} /></span><div className="saved-doc-info"><strong>{document.title}</strong><span>{document.fileName} <i /> {prettySize(new Blob([document.html]).size)} <i /> Saved {new Date(document.savedAt).toLocaleDateString()}</span></div><div className="saved-doc-actions"><button className="button button-small" onClick={() => openDocument(document)}>Open <ChevronRight size={14} /></button><button className="document-delete-button" aria-label={`Remove ${document.title} from library`} title="Remove from library" onClick={() => void removeDocument(document)}><Trash2 size={15} /><span>Remove</span></button></div></div>)}</div>}
              {sessionDocuments.length > 0 && <section className="session-document-section"><div className="session-section-heading"><h2>Private session</h2><span>Not saved · cleared when this page closes</span></div><div className="library-document-list" aria-label="Private session documents">{sessionDocuments.map((document) => <div className="saved-doc-card session-doc-card" key={document.key}><span className="saved-file-icon"><FileText size={21} /></span><div className="saved-doc-info"><strong>{document.title}</strong><span>{document.fileName} <i /> {prettySize(new Blob([document.html]).size)} <i /> Session only</span></div><div className="saved-doc-actions"><button className="button button-small" onClick={() => openDocument(document)}>Open <ChevronRight size={14} /></button><button className="document-delete-button" aria-label={`Close ${document.title} from this session`} title="Close from session" onClick={() => void removeDocument(document)}><X size={15} /><span>Close</span></button></div></div>)}</div></section>}
              <div className={`dropzone ${processing ? "is-processing" : ""}`} onClick={() => !processing && fileInput.current?.click()} role="button" tabIndex={0} onKeyDown={(event) => (event.key === "Enter" || event.key === " ") && fileInput.current?.click()} aria-label="Upload a Word document" aria-busy={processing}>
                <div className="drop-illustration"><div className="drop-page"><span /><span /><span /></div><span className="drop-plus"><Plus size={15} /></span></div>
                <h2>{processing ? "Opening your document…" : "Drop a document to begin"}</h2>
                <p>{processing ? "Reading it privately in your browser." : "Choose a .docx file from your device. It never leaves your browser."}</p>
                {!processing && <span className="drop-choose">Browse files <span>or drag and drop</span></span>}
                {!processing && <span className="drop-format">DOCX · Up to 40 MB</span>}
              </div>
              <div className="privacy-strip"><div className="privacy-lock"><Check size={13} /></div><span>Private by design</span><span className="privacy-sep">·</span><span>Documents are processed locally</span><span className="privacy-sep">·</span><span>Works offline after first load</span></div>
              <div className="library-empty-hint"><span className="hint-line" /><span>Made for reading, not uploading to the cloud.</span><span className="hint-line" /></div>
            </section>
          ) : (
            <section className="reader-view">
              <div className="reader-toolbar"><button className="back-library" onClick={() => setIsReading(false)}><ChevronLeft size={16} /> Library</button><span className="toolbar-divider" /><span className="reader-file-title">{saved.title}</span><span className="toolbar-meta">{readMinutes} min read</span><div className="toolbar-spacer" /><button className="icon-button" title="Decrease text size" onClick={() => setSettings((s) => ({ ...s, fontSize: Math.max(15, s.fontSize - 1) }))}><Minus size={15} /></button><span className="size-label">{settings.fontSize}</span><button className="icon-button" title="Increase text size" onClick={() => setSettings((s) => ({ ...s, fontSize: Math.min(32, s.fontSize + 1) }))}><Plus size={15} /></button><span className="toolbar-divider" /><button className="icon-button" title={settings.theme === "midnight" ? "Use light theme" : "Use dark theme"} onClick={() => setSettings((s) => ({ ...s, theme: s.theme === "midnight" ? "paper" : "midnight" }))}>{settings.theme === "midnight" ? <Sun size={16} /> : <Moon size={16} />}</button><button className="icon-button mobile-controls" onClick={() => setPanelOpen(true)} aria-label="Open full reader settings" title="Reader settings"><Settings2 size={16} /></button></div>
              <div className="reader-layout">
                <div className="reader-content-wrap"><article ref={articleRef} className="document-page" style={readerStyle}>
                  <div className="document-overline"><span className="file-type-mark">DOCX</span><span>{saved.fileName}</span></div>
                  <h1 className="document-title">{saved.title}</h1>
                  <div className="document-byline"><span>{words.toLocaleString()} words</span><span className="byline-dot">·</span><span>{readMinutes} min read</span><span className="byline-dot">·</span><span>{isSavedOnDevice ? "Saved on this device" : "Private session · not saved"}</span></div>
                  <div className="document-rule" />
                  <div className="document-body" dangerouslySetInnerHTML={{ __html: saved.html }} />
                  <div className="end-mark"><span /><BookOpen size={15} /><span /></div>
                </article></div>
                {panelOpen && <aside className="settings-panel">
                  <div className="settings-heading"><div><span className="settings-kicker">READING SPACE</span><h2>Make it yours</h2></div><button className="icon-button close-panel" onClick={() => setPanelOpen(false)} aria-label="Close settings"><PanelRightClose size={17} /></button></div>
                  <div className="settings-group"><div className="setting-label-row"><label>Page width</label><span>{settings.pageWidth}px</span></div><input aria-label="Page width" type="range" min="560" max="900" step="20" value={settings.pageWidth} onChange={(event) => setSettings((s) => ({ ...s, pageWidth: Number(event.target.value) }))} /></div>
                  <div className="settings-group"><div className="setting-label-row"><label>Text size</label><span>{settings.fontSize}px</span></div><div className="stepper"><button className="step-button" aria-label="Decrease text size" onClick={() => setSettings((s) => ({ ...s, fontSize: Math.max(15, s.fontSize - 1) }))}><Minus size={15} /></button><input aria-label="Text size" type="range" min="15" max="32" value={settings.fontSize} onChange={(event) => setSettings((s) => ({ ...s, fontSize: Number(event.target.value) }))} /><button className="step-button" aria-label="Increase text size" onClick={() => setSettings((s) => ({ ...s, fontSize: Math.min(32, s.fontSize + 1) }))}><Plus size={15} /></button></div></div>
                  <div className="settings-group"><div className="setting-label-row"><label htmlFor="reader-font">Reading font</label><span title="Your preference is saved on this device."><CircleHelp size={14} /></span></div><div className="select-wrap"><select id="reader-font" value={settings.font} onChange={(event) => setSettings((s) => ({ ...s, font: event.target.value }))}>{fonts.filter((font) => font !== "WordwiseCustom" || fontLoaded).map((font) => <option key={font} value={font}>{font === "WordwiseCustom" ? fontName.replace(/\.(woff2?|ttf|otf)$/i, "") : font}</option>)}</select><ChevronDown size={15} /></div><button className="font-upload" onClick={() => fontInput.current?.click()}><Upload size={14} />{fontLoaded ? "Replace custom font" : "Upload your own font"}</button><input ref={fontInput} hidden type="file" accept=".woff2,.woff,.ttf,.otf,font/woff2,font/woff,font/ttf,font/otf" onChange={uploadFont} /></div>
                  <div className="settings-group"><div className="setting-label-row"><label>Line spacing</label><span>{settings.lineHeight.toFixed(2)}</span></div><input aria-label="Line spacing" type="range" min="1.35" max="2.25" step="0.05" value={settings.lineHeight} onChange={(event) => setSettings((s) => ({ ...s, lineHeight: Number(event.target.value) }))} /></div>
                  <div className="settings-group"><div className="setting-label-row"><label>Paragraph spacing</label><span>{settings.paragraphGap.toFixed(2)}×</span></div><input aria-label="Paragraph spacing" type="range" min="0.5" max="2" step="0.05" value={settings.paragraphGap} onChange={(event) => setSettings((s) => ({ ...s, paragraphGap: Number(event.target.value) }))} /></div>
                  <div className="settings-group theme-group"><div className="setting-label-row"><label>App + reader theme</label></div><div className="theme-options">{themes.map((theme, index) => <button key={theme.id} className={`theme-option ${settings.theme === theme.id ? "selected" : ""}`} onClick={() => setSettings((s) => ({ ...s, theme: theme.id }))} aria-label={`${theme.name} theme`} aria-pressed={settings.theme === theme.id}><span className="theme-chip" style={{ background: theme.swatches[0], color: theme.swatches[1] }}><span /></span><span className="theme-name">{theme.name}</span>{settings.theme === theme.id && <Check size={12} className="theme-check" />}{index === 0 && <span className="sr-only">Default</span>}</button>)}</div></div>
                  {headings.length > 0 && <div className="settings-group contents-group"><div className="setting-label-row"><label>On this page</label><span>{headings.length} sections</span></div><div className="toc-list">{headings.slice(0, 8).map((heading) => <button key={heading.id} className={`toc-entry level-${heading.level}`} onClick={() => jumpTo(heading.id)}>{heading.label}</button>)}</div></div>}
                  <div className="settings-bottom"><span className="save-indicator"><span />{isSavedOnDevice ? "Saved on this device" : "Session only · not saved"}</span><button className="remove-document" onClick={() => void removeDocument(saved)}>{isSavedOnDevice ? <Trash2 size={14} /> : <X size={14} />}{isSavedOnDevice ? "Remove from library" : "Close session document"}</button></div>
                </aside>}
              </div>
              {!panelOpen && <button className="reader-settings-reopen" onClick={() => setPanelOpen(true)} aria-label="Open full reader settings" title="Open reader settings"><Settings2 size={17} /><span>Reader settings</span></button>}
            </section>
          )}
          </>}
        </main>
      </div>
      {(message || error) && <div className={`toast ${error ? "toast-error" : ""}`} role={error ? "alert" : "status"}><span>{error || message}</span><button className="icon-button" onClick={() => { setMessage(""); setError(""); }} aria-label="Dismiss message"><X size={15} /></button></div>}
      <footer className="global-footer"><span>wordwise reader</span><span>Made for the long read.</span><button onClick={() => setMessage("Wordwise processes files locally. Saved library copies can be removed anytime. Private sessions keep newly opened documents and fonts only in this tab; reading preferences still save on this device.")}><CircleHelp size={14} />How it works</button></footer>
      {loadingSaved && <div className="restore-state" aria-live="polite">Restoring your reading space…</div>}
    </div>
  );
}
