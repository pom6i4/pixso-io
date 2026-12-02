/**
 * main.ts — UI iframe controller for Pixso IO.
 *
 * Bridges Pixso QuickJS sandbox <-> browser iframe via postMessage and builds
 * downloadable .pptx presentations using PptxGenJS.
 */

import "./ui.css";
import { exportSlidesToPptx } from "./pptx-exporter";
import type {
  ExportMode,
  ExportOptions,
  FrameCandidate,
  PluginMessage,
  SlideSizePreset,
  SortOrder,
  UIMessage,
} from "./types";

// ─── DOM Elements ───────────────────────────────────────────────────────────

const pageMetaEl = document.getElementById("page-meta") as HTMLSpanElement;
const frameCounterEl = document.getElementById("frame-counter") as HTMLSpanElement;
const framesListEl = document.getElementById("frames-list") as HTMLDivElement;
const btnRefresh = document.getElementById("btn-refresh") as HTMLButtonElement;
const btnSelectAll = document.getElementById("btn-select-all") as HTMLButtonElement;
const btnSelectNone = document.getElementById("btn-select-none") as HTMLButtonElement;
const slideSizeEl = document.getElementById("slide-size") as HTMLSelectElement;
const sortOrderEl = document.getElementById("sort-order") as HTMLSelectElement;
const rasterScaleEl = document.getElementById("raster-scale") as HTMLSelectElement;
const fileNameEl = document.getElementById("file-name") as HTMLInputElement;
const statusBoxEl = document.getElementById("status-box") as HTMLElement;
const statusTextEl = document.getElementById("status-text") as HTMLSpanElement;
const statusPctEl = document.getElementById("status-pct") as HTMLSpanElement;
const progressBarEl = document.getElementById("progress-bar") as HTMLDivElement;
const btnExport = document.getElementById("btn-export") as HTMLButtonElement;
const modeCards = Array.from(
  document.querySelectorAll<HTMLLabelElement>(".mode-card")
);

// ─── State ──────────────────────────────────────────────────────────────────

let frames: FrameCandidate[] = [];
const selectedIds = new Set<string>();
let userEditedFileName = false;
let isExporting = false;

// ─── Messaging Bridge ───────────────────────────────────────────────────────

function postToPlugin(message: UIMessage): void {
  window.parent.postMessage({ pluginMessage: message }, "*");
}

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

function updateExportButton(): void {
  const count = selectedIds.size;
  frameCounterEl.textContent = `${count}/${frames.length}`;
  btnExport.disabled = isExporting || count === 0;
  if (isExporting) {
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

      // Sync selection: if canvas has selected frames, check those; otherwise check all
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
        isExporting = false;
        updateExportButton();
      }
      break;
    }

    case "exportError": {
      isExporting = false;
      setStatus(`Error: ${msg.error}`, { pct: 100, state: "error" });
      updateExportButton();
      break;
    }
  }
});

// ─── UI Events ──────────────────────────────────────────────────────────────

for (const card of modeCards) {
  const radio = card.querySelector<HTMLInputElement>('input[type="radio"]');
  radio?.addEventListener("change", syncModeCards);
}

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
  if (isExporting || selectedIds.size === 0) return;

  const options: ExportOptions = {
    frameIds: Array.from(selectedIds),
    fileName: sanitizeFileName(fileNameEl.value),
    mode: getSelectedMode(),
    rasterScale: Number(rasterScaleEl.value) || 2,
    slideSize: (slideSizeEl.value as SlideSizePreset) || "original",
    sortOrder: (sortOrderEl.value as SortOrder) || "reading",
  };

  isExporting = true;
  updateExportButton();
  setStatus("Extracting frames from Pixso…", { pct: 5, state: "normal" });
  postToPlugin({ kind: "startExport", options });
});

// ─── Init ───────────────────────────────────────────────────────────────────

syncModeCards();
postToPlugin({ kind: "ready" });
