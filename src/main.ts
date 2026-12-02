/**
 * main.ts — UI iframe controller for Pixso IO.
 *
 * Bridges Pixso QuickJS sandbox <-> browser iframe via postMessage for:
 *  1) Export: Pixso frames -> editable .pptx (PptxGenJS)
 *  2) Import: .pptx / .pdf -> editable Pixso frames (progressive per-slide stream)
 */

import "./ui.css";
import { exportSlidesToPptx } from "./pptx-exporter";
import { parsePptx } from "./pptx-parser";
import { parsePdf } from "./pdf-parser";
import { decryptOffice, isOLE2 } from "./office-crypto";
import type {
  ExportMode,
  ExportOptions,
  FrameCandidate,
  ImportOptions,
  PluginMessage,
  SlideData,
  SlideSizePreset,
  SortOrder,
  UIMessage,
} from "./types";

// ─── DOM Elements ───────────────────────────────────────────────────────────

const pageMetaEl = document.getElementById("page-meta") as HTMLSpanElement;
const btnRefresh = document.getElementById("btn-refresh") as HTMLButtonElement;
const tabExportBtn = document.getElementById("tab-export") as HTMLButtonElement;
const tabImportBtn = document.getElementById("tab-import") as HTMLButtonElement;
const panelExportEl = document.getElementById("panel-export") as HTMLDivElement;
const panelImportEl = document.getElementById("panel-import") as HTMLDivElement;

// Export DOM
const frameCounterEl = document.getElementById("frame-counter") as HTMLSpanElement;
const framesListEl = document.getElementById("frames-list") as HTMLDivElement;
const btnSelectAll = document.getElementById("btn-select-all") as HTMLButtonElement;
const btnSelectNone = document.getElementById("btn-select-none") as HTMLButtonElement;
const slideSizeEl = document.getElementById("slide-size") as HTMLSelectElement;
const sortOrderEl = document.getElementById("sort-order") as HTMLSelectElement;
const rasterScaleEl = document.getElementById("raster-scale") as HTMLSelectElement;
const fileNameEl = document.getElementById("file-name") as HTMLInputElement;
const btnExport = document.getElementById("btn-export") as HTMLButtonElement;
const modeCards = Array.from(
  document.querySelectorAll<HTMLLabelElement>("#panel-export .mode-card")
);

// Import DOM
const dropZoneEl = document.getElementById("drop-zone") as HTMLLabelElement;
const importFileInput = document.getElementById("import-file-input") as HTMLInputElement;
const btnClearFile = document.getElementById("btn-clear-file") as HTMLButtonElement;
const fileSummaryEl = document.getElementById("file-summary") as HTMLDivElement;
const fileSummaryNameEl = document.getElementById("file-summary-name") as HTMLDivElement;
const fileSummaryMetaEl = document.getElementById("file-summary-meta") as HTMLDivElement;
const passwordSectionEl = document.getElementById("password-section") as HTMLElement;
const importPasswordEl = document.getElementById("import-password") as HTMLInputElement;
const btnUnlock = document.getElementById("btn-unlock") as HTMLButtonElement;
const pdfOptionsSectionEl = document.getElementById("pdf-options-section") as HTMLElement;
const pdfModeCards = Array.from(
  document.querySelectorAll<HTMLLabelElement>("#pdf-options-section .mode-card")
);
const pdfBgRowEl = document.getElementById("pdf-bg-row") as HTMLLabelElement;
const pdfWithBgEl = document.getElementById("pdf-with-bg") as HTMLInputElement;
const importLayoutEl = document.getElementById("import-layout") as HTMLSelectElement;
const importSpacingEl = document.getElementById("import-spacing") as HTMLInputElement;
const importScaleEl = document.getElementById("import-scale") as HTMLSelectElement;
const btnImport = document.getElementById("btn-import") as HTMLButtonElement;

// Shared status DOM
const statusBoxEl = document.getElementById("status-box") as HTMLElement;
const statusTextEl = document.getElementById("status-text") as HTMLSpanElement;
const statusPctEl = document.getElementById("status-pct") as HTMLSpanElement;
const progressBarEl = document.getElementById("progress-bar") as HTMLDivElement;

// ─── State ──────────────────────────────────────────────────────────────────

let activeTab: "export" | "import" = "export";
let frames: FrameCandidate[] = [];
const selectedIds = new Set<string>();
let userEditedFileName = false;
let isBusy = false;

// Import state
let loadedFileName = "";
let loadedFileExt: "pptx" | "pdf" | "" = "";
let loadedFileBuffer: ArrayBuffer | null = null;
let loadedPassword = "";
let parsedSlides: SlideData[] = [];

// Progressive import queue state
let importQueueSlides: SlideData[] = [];
let importQueueOptions: ImportOptions | null = null;
let importQueueIdx = 0;
let importTotalElements = 0;

// ─── Messaging Bridge ───────────────────────────────────────────────────────

function postToPlugin(message: UIMessage): void {
  window.parent.postMessage({ pluginMessage: message }, "*");
}

function setStatus(
  text: string,
  opts?: { pct?: number; state?: "normal" | "success" | "error" }
): void {
  statusBoxEl.classList.remove("hidden", "is-error", "is-success");
  if (opts?.state === "error") statusBoxEl.classList.add("is-error");
  if (opts?.state === "success") statusBoxEl.classList.add("is-success");

  statusTextEl.textContent = text;
  if (typeof opts?.pct === "number") {
    const clamped = Math.max(0, Math.min(100, Math.round(opts.pct)));
    statusPctEl.textContent = `${clamped}%`;
    progressBarEl.style.width = `${clamped}%`;
  } else {
    statusPctEl.textContent = "";
  }
}

function hideStatus(): void {
  statusBoxEl.classList.add("hidden");
}

// ─── Tabs ───────────────────────────────────────────────────────────────────

function setActiveTab(tab: "export" | "import"): void {
  activeTab = tab;
  const isExport = tab === "export";
  tabExportBtn.classList.toggle("is-active", isExport);
  tabExportBtn.setAttribute("aria-selected", String(isExport));
  tabImportBtn.classList.toggle("is-active", !isExport);
  tabImportBtn.setAttribute("aria-selected", String(!isExport));

  panelExportEl.classList.toggle("hidden", !isExport);
  panelImportEl.classList.toggle("hidden", isExport);
  btnExport.classList.toggle("hidden", !isExport);
  btnImport.classList.toggle("hidden", isExport);
}

// ─── Export UI Helpers ──────────────────────────────────────────────────────

function getSelectedMode(): ExportMode {
  const checked = document.querySelector<HTMLInputElement>(
    'input[name="export-mode"]:checked'
  );
  return (checked?.value as ExportMode) || "hybrid";
}

function syncModeCards(): void {
  const mode = getSelectedMode();
  for (const card of modeCards) {
    card.classList.toggle("is-active", card.dataset.mode === mode);
  }
}

function updateExportButton(): void {
  const count = selectedIds.size;
  frameCounterEl.textContent = `${count}/${frames.length}`;
  btnExport.disabled = isBusy || count === 0;
  if (isBusy && activeTab === "export") {
    btnExport.textContent = "Exporting…";
  } else if (count === 0) {
    btnExport.textContent = "Select frames to export";
  } else if (count === 1) {
    btnExport.textContent = "Export 1 slide (.pptx)";
  } else {
    btnExport.textContent = `Export ${count} slides (.pptx)`;
  }
}

function renderFramesList(): void {
  framesListEl.innerHTML = "";
  if (frames.length === 0) {
    const empty = document.createElement("div");
    empty.className = "empty-state";
    empty.textContent = "No top-level frames found on this page.";
    framesListEl.appendChild(empty);
    updateExportButton();
    return;
  }

  for (const frame of frames) {
    const label = document.createElement("label");
    label.className = "frame-item";
    label.setAttribute("role", "listitem");

    const checkbox = document.createElement("input");
    checkbox.type = "checkbox";
    checkbox.checked = selectedIds.has(frame.id);
    checkbox.addEventListener("change", () => {
      if (checkbox.checked) {
        selectedIds.add(frame.id);
      } else {
        selectedIds.delete(frame.id);
      }
      updateExportButton();
    });

    const nameSpan = document.createElement("span");
    nameSpan.className = "frame-name";
    nameSpan.textContent = frame.name;
    nameSpan.title = frame.name;

    const dimsSpan = document.createElement("span");
    dimsSpan.className = "frame-dims";
    dimsSpan.textContent = `${frame.width}×${frame.height}`;

    label.appendChild(checkbox);
    label.appendChild(nameSpan);
    label.appendChild(dimsSpan);
    framesListEl.appendChild(label);
  }

  updateExportButton();
}

function sanitizeFileName(raw: string): string {
  const cleaned = raw
    .trim()
    .replace(/[\\/:*?"<>|]+/g, "-")
    .replace(/\s+/g, " ")
    .replace(/\.pptx$/i, "");
  return cleaned || "presentation";
}

// ─── Import UI Helpers ──────────────────────────────────────────────────────

function getSelectedPdfMode(): "raster" | "vector" {
  const checked = document.querySelector<HTMLInputElement>(
    'input[name="pdf-mode"]:checked'
  );
  return checked?.value === "vector" ? "vector" : "raster";
}

function syncPdfModeCards(): void {
  const mode = getSelectedPdfMode();
  for (const card of pdfModeCards) {
    card.classList.toggle("is-active", card.dataset.pdfMode === mode);
  }
  pdfBgRowEl.classList.toggle("hidden", mode !== "vector");
}

function updateImportButton(): void {
  const n = parsedSlides.length;
  btnImport.disabled = isBusy || n === 0;
  if (isBusy && activeTab === "import") {
    btnImport.textContent = "Importing…";
  } else if (n === 0) {
    btnImport.textContent = "Choose a .pptx or .pdf file";
  } else if (n === 1) {
    btnImport.textContent = "Import 1 slide to Pixso";
  } else {
    btnImport.textContent = `Import ${n} slides to Pixso`;
  }
}

function clearLoadedFile(): void {
  loadedFileName = "";
  loadedFileExt = "";
  loadedFileBuffer = null;
  loadedPassword = "";
  parsedSlides = [];
  importFileInput.value = "";
  importPasswordEl.value = "";
  dropZoneEl.classList.remove("hidden");
  btnClearFile.classList.add("hidden");
  fileSummaryEl.classList.add("hidden");
  passwordSectionEl.classList.add("hidden");
  pdfOptionsSectionEl.classList.add("hidden");
  hideStatus();
  updateImportButton();
}

async function parseLoadedFile(password?: string): Promise<void> {
  if (!loadedFileBuffer || !loadedFileExt) return;
  isBusy = true;
  parsedSlides = [];
  updateImportButton();
  passwordSectionEl.classList.add("hidden");

  try {
    if (loadedFileExt === "pptx") {
      let bufferToParse = loadedFileBuffer;
      const header = new Uint8Array(loadedFileBuffer.slice(0, 8));
      if (isOLE2(header)) {
        if (!password) {
          passwordSectionEl.classList.remove("hidden");
          setStatus("Encrypted .pptx — enter password to unlock", {
            pct: 0,
            state: "normal",
          });
          isBusy = false;
          updateImportButton();
          return;
        }
        setStatus("Decrypting .pptx…", { pct: 15, state: "normal" });
        const decrypted = await decryptOffice(loadedFileBuffer, password);
        bufferToParse = decrypted.buffer.slice(
          decrypted.byteOffset,
          decrypted.byteOffset + decrypted.byteLength
        ) as ArrayBuffer;
      }

      setStatus("Parsing .pptx slides…", { pct: 35, state: "normal" });
      const res = await parsePptx(bufferToParse, (m) => {
        setStatus(m, { pct: 60, state: "normal" });
      });
      parsedSlides = res.slides;
    } else if (loadedFileExt === "pdf") {
      const textAsCurves = getSelectedPdfMode() === "vector";
      const withBg = pdfWithBgEl.checked;
      setStatus("Parsing .pdf pages…", { pct: 25, state: "normal" });
      parsedSlides = await parsePdf(
        loadedFileBuffer,
        (m) => setStatus(m, { pct: 65, state: "normal" }),
        password || undefined,
        textAsCurves,
        withBg
      );
    }

    const totalEls = parsedSlides.reduce((s, sl) => s + sl.elements.length, 0);
    const first = parsedSlides[0];
    const dims = first ? `${first.width}×${first.height} px` : "";
    fileSummaryNameEl.textContent = loadedFileName;
    fileSummaryMetaEl.textContent = `${parsedSlides.length} ${
      loadedFileExt === "pdf" ? "page(s)" : "slide(s)"
    } · ${totalEls} elements${dims ? ` · ${dims}` : ""}`;
    fileSummaryEl.classList.remove("hidden");
    dropZoneEl.classList.add("hidden");
    btnClearFile.classList.remove("hidden");

    setStatus(
      `Ready: ${parsedSlides.length} ${
        loadedFileExt === "pdf" ? "page(s)" : "slide(s)"
      } parsed (${totalEls} elements)`,
      { pct: 100, state: "success" }
    );
  } catch (err: any) {
    const msg = err?.message || String(err);
    if (
      err?.name === "PasswordException" ||
      /password/i.test(msg)
    ) {
      passwordSectionEl.classList.remove("hidden");
      setStatus("Password required or incorrect — please try again", {
        pct: 0,
        state: "error",
      });
    } else {
      setStatus(`Parse failed: ${msg}`, { pct: 100, state: "error" });
    }
  } finally {
    isBusy = false;
    updateImportButton();
  }
}

async function handleSelectedFile(file: File): Promise<void> {
  const lower = file.name.toLowerCase();
  if (!lower.endsWith(".pptx") && !lower.endsWith(".pdf")) {
    setStatus("Unsupported file type. Select a .pptx or .pdf file.", {
      pct: 0,
      state: "error",
    });
    return;
  }

  loadedFileName = file.name;
  loadedFileExt = lower.endsWith(".pdf") ? "pdf" : "pptx";
  loadedPassword = "";
  loadedFileBuffer = await file.arrayBuffer();

  pdfOptionsSectionEl.classList.toggle("hidden", loadedFileExt !== "pdf");
  syncPdfModeCards();

  await parseLoadedFile();
}

function sendNextImportSlide(): void {
  if (!importQueueOptions || importQueueIdx >= importQueueSlides.length) {
    const totalSlides = importQueueSlides.length;
    const totalEls = importTotalElements;
    postToPlugin({
      kind: "finishImport",
      slideCount: totalSlides,
      elementCount: totalEls,
    });
    setStatus(
      `Imported ${totalSlides} slide(s) (${totalEls} elements)`,
      { pct: 100, state: "success" }
    );
    isBusy = false;
    updateImportButton();
    updateExportButton();
    return;
  }

  const slide = importQueueSlides[importQueueIdx];
  const slideNum = importQueueIdx + 1;
  const totalSlides = importQueueSlides.length;
  const pct = Math.round(((slideNum - 1) / totalSlides) * 90) + 5;
  setStatus(`Creating slide ${slideNum}/${totalSlides} in Pixso…`, {
    pct,
    state: "normal",
  });

  postToPlugin({
    kind: "importSlide",
    slide,
    slideNum,
    totalSlides,
    options: importQueueOptions,
  });
}

// ─── Incoming Sandbox Messages ──────────────────────────────────────────────

window.addEventListener("message", async (event: MessageEvent) => {
  const raw = event.data;
  const msg: PluginMessage | undefined = raw?.pluginMessage ?? raw;
  if (!msg || typeof msg !== "object" || !("kind" in msg)) return;

  switch (msg.kind) {
    case "framesList": {
      frames = msg.frames || [];
      pageMetaEl.textContent = `${msg.pageName || "Page"} · ${frames.length} frame(s)`;

      if (!userEditedFileName && msg.fileName) {
        fileNameEl.value = sanitizeFileName(msg.fileName);
      }

      selectedIds.clear();
      const canvasSelected = frames.filter((f) => f.selected);
      const defaults = canvasSelected.length > 0 ? canvasSelected : frames;
      for (const f of defaults) {
        selectedIds.add(f.id);
      }

      renderFramesList();
      break;
    }

    case "exportProgress": {
      const pct =
        msg.total > 0 ? Math.round((msg.current / msg.total) * 70) : 10;
      setStatus(msg.message, { pct, state: "normal" });
      break;
    }

    case "exportData": {
      try {
        setStatus("Generating .pptx presentation…", { pct: 75, state: "normal" });
        const result = await exportSlidesToPptx(
          msg.slides,
          msg.options,
          (progressText) => {
            setStatus(progressText, { pct: 88, state: "normal" });
          }
        );
        setStatus(
          `Saved ${result.fileName} (${msg.slides.length} slides, ${result.elementCount} elements)`,
          { pct: 100, state: "success" }
        );
        postToPlugin({
          kind: "notify",
          message: `Exported ${result.fileName} (${msg.slides.length} slides)`,
        });
      } catch (err) {
        const message = err instanceof Error ? err.message : String(err);
        setStatus(`Export failed: ${message}`, { pct: 100, state: "error" });
        postToPlugin({
          kind: "notify",
          message: `PPTX export failed: ${message}`,
          error: true,
        });
      } finally {
        isBusy = false;
        updateExportButton();
        updateImportButton();
      }
      break;
    }

    case "exportError": {
      isBusy = false;
      setStatus(`Error: ${msg.error}`, { pct: 100, state: "error" });
      updateExportButton();
      updateImportButton();
      break;
    }

    case "importReady": {
      importQueueIdx = 0;
      importTotalElements = 0;
      sendNextImportSlide();
      break;
    }

    case "slideImported": {
      if (!msg.success) {
        isBusy = false;
        setStatus(`Import failed on slide ${msg.slideNum}: ${msg.error}`, {
          pct: 100,
          state: "error",
        });
        updateImportButton();
        updateExportButton();
        return;
      }
      importTotalElements += msg.elementCount;
      importQueueIdx++;
      sendNextImportSlide();
      break;
    }
  }
});

// ─── UI Events ──────────────────────────────────────────────────────────────

tabExportBtn.addEventListener("click", () => setActiveTab("export"));
tabImportBtn.addEventListener("click", () => setActiveTab("import"));

for (const card of modeCards) {
  const radio = card.querySelector<HTMLInputElement>('input[type="radio"]');
  radio?.addEventListener("change", syncModeCards);
}

for (const card of pdfModeCards) {
  const radio = card.querySelector<HTMLInputElement>('input[type="radio"]');
  radio?.addEventListener("change", () => {
    syncPdfModeCards();
    if (loadedFileExt === "pdf" && loadedFileBuffer) {
      void parseLoadedFile(loadedPassword);
    }
  });
}

pdfWithBgEl.addEventListener("change", () => {
  if (loadedFileExt === "pdf" && loadedFileBuffer) {
    void parseLoadedFile(loadedPassword);
  }
});

btnRefresh.addEventListener("click", () => {
  postToPlugin({ kind: "refreshFrames" });
});

btnSelectAll.addEventListener("click", () => {
  for (const f of frames) selectedIds.add(f.id);
  renderFramesList();
});

btnSelectNone.addEventListener("click", () => {
  selectedIds.clear();
  renderFramesList();
});

fileNameEl.addEventListener("input", () => {
  userEditedFileName = true;
});

btnExport.addEventListener("click", () => {
  if (isBusy || selectedIds.size === 0) return;

  const options: ExportOptions = {
    frameIds: Array.from(selectedIds),
    fileName: sanitizeFileName(fileNameEl.value),
    mode: getSelectedMode(),
    rasterScale: Number(rasterScaleEl.value) || 2,
    slideSize: (slideSizeEl.value as SlideSizePreset) || "original",
    sortOrder: (sortOrderEl.value as SortOrder) || "reading",
  };

  isBusy = true;
  updateExportButton();
  updateImportButton();
  setStatus("Extracting frames from Pixso…", { pct: 5, state: "normal" });
  postToPlugin({ kind: "startExport", options });
});

// Import file events
importFileInput.addEventListener("change", () => {
  const file = importFileInput.files?.[0];
  if (file) void handleSelectedFile(file);
});

dropZoneEl.addEventListener("dragover", (e) => {
  e.preventDefault();
  dropZoneEl.classList.add("is-dragover");
});

dropZoneEl.addEventListener("dragleave", () => {
  dropZoneEl.classList.remove("is-dragover");
});

dropZoneEl.addEventListener("drop", (e) => {
  e.preventDefault();
  dropZoneEl.classList.remove("is-dragover");
  const file = e.dataTransfer?.files?.[0];
  if (file) void handleSelectedFile(file);
});

btnClearFile.addEventListener("click", clearLoadedFile);

btnUnlock.addEventListener("click", () => {
  loadedPassword = importPasswordEl.value;
  void parseLoadedFile(loadedPassword);
});

importPasswordEl.addEventListener("keydown", (e) => {
  if (e.key === "Enter") {
    loadedPassword = importPasswordEl.value;
    void parseLoadedFile(loadedPassword);
  }
});

btnImport.addEventListener("click", () => {
  if (isBusy || parsedSlides.length === 0) return;

  const spacing = Math.max(0, Number(importSpacingEl.value) || 80);
  const scale = Number(importScaleEl.value) || 1;
  const layout =
    (importLayoutEl.value as ImportOptions["layout"]) || "horizontal";

  const options: ImportOptions = {
    slideSpacing: spacing,
    layout,
    createFrames: true,
    scale,
    textAsCurves: getSelectedPdfMode() === "vector",
    withBackground: pdfWithBgEl.checked,
  };

  importQueueSlides = parsedSlides;
  importQueueOptions = options;
  importQueueIdx = 0;
  importTotalElements = 0;

  isBusy = true;
  updateImportButton();
  updateExportButton();
  setStatus("Preparing Pixso canvas…", { pct: 2, state: "normal" });

  const first = parsedSlides[0];
  const baseSource = loadedFileName.replace(/\.(pptx|pdf)$/i, "") || "Import";
  postToPlugin({
    kind: "startImport",
    totalSlides: parsedSlides.length,
    slideWidth: first.width,
    slideHeight: first.height,
    sourceName: baseSource,
    options,
  });
});

// ─── Init ───────────────────────────────────────────────────────────────────

syncModeCards();
syncPdfModeCards();
setActiveTab("export");
updateImportButton();
postToPlugin({ kind: "ready" });
