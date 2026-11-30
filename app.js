/**
 * Adaptador de Exámenes iLERNA (Arial 20pt · Modo Accesibilidad + · Lotes ZIP)
 * 100% en navegador (GitHub Pages) sin servidor externo:
 * - PDF.js: extrae texto con coordenadas, recorta imágenes/código a alta resolución
 *   y renderiza la previsualización real página a página del PDF adaptado.
 * - Pyodide (motor_pyodide.py): fuente única de verdad en Python para estructurar el examen,
 *   limpiar '::' -> ':', generar los archivos Word (.docx) Adaptado y Original sin editar,
 *   y empaquetar descargas por lotes en .ZIP en memoria.
 * - jsPDF con fuentes TTF Unicode reales: Arial, Atkinson Hyperlegible (Braille Institute) y Times Bold.
 */

pdfjsLib.GlobalWorkerOptions.workerSrc =
  "https://cdnjs.cloudflare.com/ajax/libs/pdf.js/3.11.174/pdf.worker.min.js";

let pyodideInstance = null;
let pyInitPromise = null;
let loadedTtfFonts = null; // { arialReg, arialBold, atkinsonReg, atkinsonBold, timesBold }
const processedFilesStore = new Map();

// Estado de la previsualización real del PDF
let previewState = {
  activeDocId: null,
  pdfDoc: null,
  currentPage: 1,
  totalPages: 1,
  zoom: 1.0,
  showAll: false,
  renderTask: null,
  renderSeq: 0,
};

// ---------------------------------------------------------------------------
// SELECTOR DE MODO OSCURO / CLARO (con persistencia en localStorage)
// ---------------------------------------------------------------------------
function applyTheme(theme) {
  const isDark = theme === "dark";
  document.documentElement.setAttribute("data-theme", isDark ? "dark" : "light");
  const btn = document.getElementById("btnThemeToggle");
  if (btn) {
    btn.textContent = isDark ? "☀️ Modo claro" : "🌙 Modo oscuro";
  }
  try {
    localStorage.setItem("ilerna_nee_theme", isDark ? "dark" : "light");
  } catch (_) {}
}

(function initTheme() {
  let saved = null;
  try {
    saved = localStorage.getItem("ilerna_nee_theme");
  } catch (_) {}
  if (!saved && window.matchMedia && window.matchMedia("(prefers-color-scheme: dark)").matches) {
    saved = "dark";
  }
  applyTheme(saved === "dark" ? "dark" : "light");
  const btn = document.getElementById("btnThemeToggle");
  if (btn) {
    btn.addEventListener("click", () => {
      const current = document.documentElement.getAttribute("data-theme");
      applyTheme(current === "dark" ? "light" : "dark");
    });
  }
})();

// ---------------------------------------------------------------------------
// UTILIDADES DE INTERFAZ Y OPCIONES
// ---------------------------------------------------------------------------
function getCurrentOptions() {
  const fontSizeInput = document.getElementById("fontSizeInput");
  const fontSize = Math.max(20, parseInt(fontSizeInput.value, 10) || 20);
  fontSizeInput.value = fontSize;
  return {
    fontSize,
    accessibilityPlus: document.getElementById("chkAccesibilidadPlus").checked,
    boldEnunciado: document.getElementById("chkBoldEnunciado").checked,
    boldOptionLetters: document.getElementById("chkBoldOptionLetters").checked,
    zoomImages: document.getElementById("chkZoomImagenes").checked,
  };
}

function setBadge(state, text) {
  const badge = document.getElementById("pyStatusBadge");
  badge.className = `badge-estado ${state}`;
  badge.innerHTML = `<span class="dot"></span> ${escapeHtml(text)}`;
}

function showToast(msg) {
  const el = document.getElementById("toast");
  el.textContent = msg;
  el.style.opacity = "1";
  clearTimeout(showToast._t);
  showToast._t = setTimeout(() => (el.style.opacity = "0"), 2600);
}

function setProcessingState(active, text = "") {
  const alertBox = document.getElementById("processingAlert");
  const alertText = document.getElementById("processingText");
  if (active) {
    alertText.textContent = text;
    alertBox.classList.remove("oculto");
  } else {
    alertBox.classList.add("oculto");
  }
}

function escapeHtml(str) {
  return String(str).replace(/[&<>"']/g, (c) => ({
    "&": "&amp;",
    "<": "&lt;",
    ">": "&gt;",
    '"': "&quot;",
    "'": "&#39;",
  })[c]);
}

function uint8ToBase64(bytes) {
  let binary = "";
  const chunk = 0x8000;
  for (let i = 0; i < bytes.length; i += chunk) {
    binary += String.fromCharCode.apply(null, bytes.subarray(i, i + chunk));
  }
  return btoa(binary);
}

function base64ToUint8Array(base64) {
  const binary = atob(base64);
  const len = binary.length;
  const bytes = new Uint8Array(len);
  for (let i = 0; i < len; i++) {
    bytes[i] = binary.charCodeAt(i);
  }
  return bytes;
}

async function blobToBase64(blob) {
  const buf = await blob.arrayBuffer();
  return uint8ToBase64(new Uint8Array(buf));
}

async function fetchAsBase64(url) {
  const resp = await fetch(url);
  if (!resp.ok) throw new Error(`No se pudo cargar ${url}`);
  const buf = await resp.arrayBuffer();
  return uint8ToBase64(new Uint8Array(buf));
}

// ---------------------------------------------------------------------------
// INICIALIZACIÓN DE PYODIDE Y FUENTES TTF (ARIAL + ATKINSON HYPERLEGIBLE)
// ---------------------------------------------------------------------------
async function loadFontsOnce() {
  if (loadedTtfFonts) return loadedTtfFonts;
  const fonts = {};
  const entries = [
    ["arialReg", "fonts/Arial.ttf"],
    ["arialBold", "fonts/Arial-Bold.ttf"],
    ["atkinsonReg", "fonts/AtkinsonHyperlegible-Regular.ttf"],
    ["atkinsonBold", "fonts/AtkinsonHyperlegible-Bold.ttf"],
    ["timesBold", "fonts/Times-Bold.ttf"],
  ];
  await Promise.all(
    entries.map(async ([key, url]) => {
      try {
        fonts[key] = await fetchAsBase64(url);
      } catch (e) {
        console.warn(`No se pudo cargar fuente ${url}:`, e);
      }
    })
  );
  loadedTtfFonts = fonts;
  return loadedTtfFonts;
}

async function ensurePyodideReady() {
  if (pyodideInstance) return pyodideInstance;
  if (!pyInitPromise) {
    pyInitPromise = (async () => {
      setBadge("cargando", "Cargando motor Python (Pyodide)…");
      const py = await loadPyodide();
      const resp = await fetch("motor_pyodide.py");
      if (!resp.ok) {
        throw new Error("No se encontró motor_pyodide.py. Sirve la web mediante HTTP/GitHub Pages.");
      }
      const pySource = await resp.text();
      await py.runPythonAsync(pySource);
      pyodideInstance = py;
      setBadge("ok", "Motor Python activo (Pyodide · WebAssembly)");
      return py;
    })().catch((err) => {
      pyInitPromise = null;
      setBadge("err", "Error al iniciar Pyodide");
      throw err;
    });
  }
  return pyInitPromise;
}

ensurePyodideReady().catch((e) => console.error(e));
loadFontsOnce();

// ---------------------------------------------------------------------------
// EVENTOS DRAG & DROP (ARCHIVOS Y CARPETAS COMPLETAS) + CONTROLES
// ---------------------------------------------------------------------------
const dropZone = document.getElementById("dropZone");
const fileInput = document.getElementById("fileInput");
const folderInput = document.getElementById("folderInput");

dropZone.addEventListener("dragover", (e) => {
  e.preventDefault();
  dropZone.classList.add("over");
});
dropZone.addEventListener("dragleave", () => {
  dropZone.classList.remove("over");
});

// Lectura recursiva de carpetas arrastradas con webkitGetAsEntry
async function collectPdfFilesFromDataTransfer(dataTransfer) {
  const pdfFiles = [];
  const items = Array.from(dataTransfer.items || []);

  async function traverseEntry(entry) {
    if (!entry) return;
    if (entry.isFile) {
      await new Promise((resolve) => {
        entry.file(
          (f) => {
            if (f.type === "application/pdf" || f.name.toLowerCase().endsWith(".pdf")) {
              pdfFiles.push(f);
            }
            resolve();
          },
          () => resolve()
        );
      });
    } else if (entry.isDirectory) {
      const reader = entry.createReader();
      await new Promise((resolve) => {
        const readBatch = () => {
          reader.readEntries(
            async (entries) => {
              if (!entries.length) {
                resolve();
                return;
              }
              for (const child of entries) {
                await traverseEntry(child);
              }
              readBatch();
            },
            () => resolve()
          );
        };
        readBatch();
      });
    }
  }

  if (items.length > 0 && typeof items[0].webkitGetAsEntry === "function") {
    for (const item of items) {
      const entry = item.webkitGetAsEntry();
      if (entry) await traverseEntry(entry);
    }
  } else {
    for (const f of Array.from(dataTransfer.files || [])) {
      if (f.type === "application/pdf" || f.name.toLowerCase().endsWith(".pdf")) {
        pdfFiles.push(f);
      }
    }
  }
  return pdfFiles;
}

dropZone.addEventListener("drop", async (e) => {
  e.preventDefault();
  dropZone.classList.remove("over");
  const files = await collectPdfFilesFromDataTransfer(e.dataTransfer);
  if (files.length > 0) {
    await processPdfFiles(files);
  } else {
    showToast("No se encontraron archivos PDF en la selección o carpeta.");
  }
});

fileInput.addEventListener("change", async (e) => {
  const files = Array.from(e.target.files).filter((f) =>
    f.name.toLowerCase().endsWith(".pdf")
  );
  if (files.length > 0) {
    await processPdfFiles(files);
    fileInput.value = "";
  }
});

folderInput.addEventListener("change", async (e) => {
  const files = Array.from(e.target.files).filter((f) =>
    f.name.toLowerCase().endsWith(".pdf")
  );
  if (files.length > 0) {
    await processPdfFiles(files);
    folderInput.value = "";
  } else {
    showToast("La carpeta seleccionada no contiene archivos PDF.");
  }
});

// Mostrar botón de reaplicar cuando cambian las opciones y ya hay documentos cargados
["chkAccesibilidadPlus", "fontSizeInput", "chkBoldEnunciado", "chkBoldOptionLetters", "chkZoomImagenes"].forEach(
  (id) => {
    document.getElementById(id).addEventListener("change", () => {
      if (processedFilesStore.size > 0) {
        document.getElementById("reapplyBox").classList.remove("oculto");
      }
    });
  }
);

document.getElementById("btnReapply").addEventListener("click", async () => {
  if (processedFilesStore.size === 0) return;
  await regenerateAllWithCurrentOptions();
});

// Controles de previsualización de páginas
document.getElementById("previewDocSelect").addEventListener("change", (e) => {
  openDocumentPreview(e.target.value);
});
document.getElementById("btnPrevPage").addEventListener("click", () => {
  if (previewState.currentPage > 1) {
    previewState.currentPage--;
    renderPreviewStage();
  }
});
document.getElementById("btnNextPage").addEventListener("click", () => {
  if (previewState.currentPage < previewState.totalPages) {
    previewState.currentPage++;
    renderPreviewStage();
  }
});
document.getElementById("chkAllPagesPreview").addEventListener("change", (e) => {
  previewState.showAll = e.target.checked;
  renderPreviewStage();
});
document.getElementById("btnZoomOut").addEventListener("click", () => {
  previewState.zoom = Math.max(0.5, Math.round((previewState.zoom - 0.15) * 100) / 100);
  renderPreviewStage();
});
document.getElementById("btnZoomIn").addEventListener("click", () => {
  previewState.zoom = Math.min(2.0, Math.round((previewState.zoom + 0.15) * 100) / 100);
  renderPreviewStage();
});

// ---------------------------------------------------------------------------
// EXTRACCIÓN DE TEXTO E IMÁGENES DEL PDF CON PDF.JS
// ---------------------------------------------------------------------------
async function extractRawPdfData(arrayBuffer, prefixLabel = "") {
  const pdf = await pdfjsLib.getDocument({ data: arrayBuffer }).promise;
  const numPages = pdf.numPages;
  const pagesData = [];

  for (let pno = 1; pno <= numPages; pno++) {
    setProcessingState(
      true,
      `${prefixLabel}Extrayendo texto e imágenes (pág. ${pno}/${numPages})…`
    );
    const page = await pdf.getPage(pno);
    const viewport = page.getViewport({ scale: 1.0 });
    const pageHeight = viewport.height;
    const textContent = await page.getTextContent();

    const rawSpans = [];
    for (const item of textContent.items) {
      if (!item.str || !item.str.trim()) continue;
      const tx = item.transform;
      const x = tx[4];
      const baselineY = tx[5];
      const fontSize = Math.round(Math.hypot(tx[0], tx[1]) * 10) / 10;
      const topY = pageHeight - baselineY - fontSize * 0.82;
      const x1 = x + (item.width || item.str.length * fontSize * 0.5);
      rawSpans.push({
        x: Math.round(x * 10) / 10,
        y: Math.round(topY * 10) / 10,
        x1: Math.round(x1 * 10) / 10,
        size: fontSize,
        text: item.str,
      });
    }

    rawSpans.sort((a, b) => (Math.abs(a.y - b.y) <= 3.0 ? a.x - b.x : a.y - b.y));
    const mergedLines = [];
    for (const sp of rawSpans) {
      if (
        mergedLines.length > 0 &&
        Math.abs(sp.y - mergedLines[mergedLines.length - 1].y) <= 3.0
      ) {
        const last = mergedLines[mergedLines.length - 1];
        if (Math.abs(sp.x - last.x) < 2.0 && sp.text.trim() === last.text.trim()) {
          continue;
        }
        const needSpace =
          !last.text.endsWith(" ") && !sp.text.startsWith(" ") && sp.x - last.x1 > 1.5;
        last.text += (needSpace ? " " : "") + sp.text;
        last.x1 = Math.max(last.x1, sp.x1);
      } else {
        mergedLines.push({ ...sp });
      }
    }

    const headerLines = mergedLines.filter((l) => l.y < 75);
    const footerLines = mergedLines.filter((l) => l.y > 760);
    const bodyTextLines = mergedLines
      .filter((l) => l.y >= 75 && l.y <= 760)
      .map((l) => ({
        type: "text",
        x: l.x,
        y: l.y,
        x1: l.x1,
        size: l.size,
        text: l.text.trim(),
      }));

    const bodyImages = pno >= 2 ? await extractPageImagesViaCanvas(page, pageHeight) : [];

    const bodyElements = [...bodyTextLines, ...bodyImages];
    bodyElements.sort((a, b) => (Math.abs(a.y - b.y) <= 2 ? a.x - b.x : a.y - b.y));

    pagesData.push({
      pno,
      all_lines: mergedLines,
      header_lines: headerLines,
      footer_lines: footerLines,
      body_elements: bodyElements,
    });
  }

  return { pages: pagesData };
}

async function extractPageImagesViaCanvas(page, pageHeight) {
  const opList = await page.getOperatorList();
  const fnArray = opList.fnArray;
  const argsArray = opList.argsArray;

  const ctmStack = [];
  let ctm = [1, 0, 0, 1, 0, 0];

  function multiplyMatrix(m1, m2) {
    return [
      m1[0] * m2[0] + m1[2] * m2[1],
      m1[1] * m2[0] + m1[3] * m2[1],
      m1[0] * m2[2] + m1[2] * m2[3],
      m1[1] * m2[2] + m1[3] * m2[3],
      m1[0] * m2[4] + m1[2] * m2[5] + m1[4],
      m1[1] * m2[4] + m1[3] * m2[5] + m1[5],
    ];
  }

  function transformPoint(m, px, py) {
    return [m[0] * px + m[2] * py + m[4], m[1] * px + m[3] * py + m[5]];
  }

  const imageBoxes = [];
  for (let i = 0; i < fnArray.length; i++) {
    const fn = fnArray[i];
    const args = argsArray[i];
    if (fn === pdfjsLib.OPS.save) {
      ctmStack.push([...ctm]);
    } else if (fn === pdfjsLib.OPS.restore) {
      if (ctmStack.length > 0) ctm = ctmStack.pop();
    } else if (fn === pdfjsLib.OPS.transform) {
      ctm = multiplyMatrix(ctm, args);
    } else if (fn === pdfjsLib.OPS.paintFormXObjectBegin) {
      ctmStack.push([...ctm]);
      if (args && Array.isArray(args[0]) && args[0].length === 6) {
        ctm = multiplyMatrix(ctm, args[0]);
      }
    } else if (fn === pdfjsLib.OPS.paintFormXObjectEnd) {
      if (ctmStack.length > 0) ctm = ctmStack.pop();
    } else if (
      fn === pdfjsLib.OPS.paintImageXObject ||
      fn === pdfjsLib.OPS.paintInlineImageXObject ||
      fn === pdfjsLib.OPS.paintImageMaskXObject
    ) {
      const corners = [
        transformPoint(ctm, 0, 0),
        transformPoint(ctm, 1, 0),
        transformPoint(ctm, 0, 1),
        transformPoint(ctm, 1, 1),
      ];
      const xs = corners.map((c) => c[0]);
      const ys = corners.map((c) => c[1]);
      const minX = Math.min(...xs);
      const maxX = Math.max(...xs);
      const minY = Math.min(...ys);
      const maxY = Math.max(...ys);
      const w = maxX - minX;
      const h = maxY - minY;
      const topY = pageHeight - maxY;

      if (w > 40 && h > 30 && topY >= 70 && topY <= 750) {
        const dup = imageBoxes.some(
          (b) => Math.abs(b.x - minX) < 3 && Math.abs(b.y - topY) < 3 && Math.abs(b.disp_w - w) < 3
        );
        if (!dup) {
          imageBoxes.push({
            x: Math.round(minX * 10) / 10,
            y: Math.round(topY * 10) / 10,
            disp_w: Math.round(w * 10) / 10,
            disp_h: Math.round(h * 10) / 10,
          });
        }
      }
    }
  }

  if (imageBoxes.length === 0) return [];

  // Resolución 3.0x para máxima nitidez en texto de código al ampliar/imprimir
  const scale = 3.0;
  const vp = page.getViewport({ scale });
  const canvas = document.createElement("canvas");
  canvas.width = vp.width;
  canvas.height = vp.height;
  const ctx = canvas.getContext("2d", { willReadFrequently: true });
  await page.render({ canvasContext: ctx, viewport: vp }).promise;

  // Recorta bordes blancos sobrantes para maximizar el tamaño útil del código/imagen
  function trimWhiteMargins(srcCanvas) {
    const w = srcCanvas.width;
    const h = srcCanvas.height;
    const sctx = srcCanvas.getContext("2d", { willReadFrequently: true });
    const data = sctx.getImageData(0, 0, w, h).data;
    let top = h, bottom = 0, left = w, right = 0;
    let found = false;

    for (let y = 0; y < h; y++) {
      for (let x = 0; x < w; x++) {
        const idx = (y * w + x) * 4;
        const a = data[idx + 3];
        if (a > 10 && (data[idx] < 248 || data[idx + 1] < 248 || data[idx + 2] < 248)) {
          if (y < top) top = y;
          if (y > bottom) bottom = y;
          if (x < left) left = x;
          if (x > right) right = x;
          found = true;
        }
      }
    }
    if (!found) return { canvas: srcCanvas, trimW: w, trimH: h };

    const pad = Math.round(scale * 4);
    left = Math.max(0, left - pad);
    top = Math.max(0, top - pad);
    right = Math.min(w - 1, right + pad);
    bottom = Math.min(h - 1, bottom + pad);
    const tw = right - left + 1;
    const th = bottom - top + 1;
    if (tw <= 10 || th <= 10) return { canvas: srcCanvas, trimW: w, trimH: h };

    const trimmed = document.createElement("canvas");
    trimmed.width = tw;
    trimmed.height = th;
    trimmed.getContext("2d").drawImage(srcCanvas, left, top, tw, th, 0, 0, tw, th);
    return { canvas: trimmed, trimW: tw, trimH: th };
  }

  const extractedImages = [];
  for (const box of imageBoxes) {
    const sx = Math.max(0, Math.floor(box.x * scale));
    const sy = Math.max(0, Math.floor(box.y * scale));
    const sw = Math.min(canvas.width - sx, Math.ceil(box.disp_w * scale));
    const sh = Math.min(canvas.height - sy, Math.ceil(box.disp_h * scale));
    if (sw <= 10 || sh <= 10) continue;

    const cropCanvas = document.createElement("canvas");
    cropCanvas.width = sw;
    cropCanvas.height = sh;
    const cropCtx = cropCanvas.getContext("2d", { willReadFrequently: true });
    cropCtx.drawImage(canvas, sx, sy, sw, sh, 0, 0, sw, sh);

    const trimmed = trimWhiteMargins(cropCanvas);

    extractedImages.push({
      type: "image",
      x: box.x,
      y: box.y,
      disp_w: box.disp_w,
      disp_h: box.disp_h,
      trim_disp_w: Math.round((trimmed.trimW / scale) * 10) / 10,
      trim_disp_h: Math.round((trimmed.trimH / scale) * 10) / 10,
      width: sw,
      height: sh,
      data_url: cropCanvas.toDataURL("image/png"),
      trimmed_data_url: trimmed.canvas.toDataURL("image/png"),
    });
  }

  return extractedImages;
}

// ---------------------------------------------------------------------------
// GENERACIÓN DEL PDF ADAPTADO (Arial o Atkinson Hyperlegible TTF Unicode)
// ---------------------------------------------------------------------------
async function buildAdaptedPdfBlob(parsed, opts) {
  const { fontSize, accessibilityPlus, boldEnunciado, boldOptionLetters, zoomImages } = opts;
  const { jsPDF } = window.jspdf;
  const doc = new jsPDF({ unit: "pt", format: "a4", orientation: "portrait" });

  const ttf = await loadFontsOnce();
  let HEADER_FONT = "helvetica";
  let BODY_FONT = "helvetica";
  let TITLE_FONT = "times";

  if (ttf) {
    if (ttf.arialReg && ttf.arialBold) {
      doc.addFileToVFS("Arial.ttf", ttf.arialReg);
      doc.addFont("Arial.ttf", "Arial", "normal");
      doc.addFileToVFS("Arial-Bold.ttf", ttf.arialBold);
      doc.addFont("Arial-Bold.ttf", "Arial", "bold");
      HEADER_FONT = "Arial";
      BODY_FONT = "Arial";
    }
    if (accessibilityPlus && ttf.atkinsonReg && ttf.atkinsonBold) {
      doc.addFileToVFS("AtkinsonHyperlegible-Regular.ttf", ttf.atkinsonReg);
      doc.addFont("AtkinsonHyperlegible-Regular.ttf", "Atkinson", "normal");
      doc.addFileToVFS("AtkinsonHyperlegible-Bold.ttf", ttf.atkinsonBold);
      doc.addFont("AtkinsonHyperlegible-Bold.ttf", "Atkinson", "bold");
      BODY_FONT = "Atkinson";
      TITLE_FONT = "Atkinson";
    } else if (ttf.timesBold) {
      doc.addFileToVFS("Times-Bold.ttf", ttf.timesBold);
      doc.addFont("Times-Bold.ttf", "TimesNewRoman", "bold");
      TITLE_FONT = "TimesNewRoman";
    }
  }

  const pageW = 595.28;
  const marginL = 56.7;
  const marginR = 36.0;
  const maxW = pageW - marginL - marginR; // 502.58 pt
  const topYStart = 96.0;
  const bottomYLimit = 752.0;
  const lineFactor = accessibilityPlus ? 1.6 : 1.5;
  const lineH = fontSize * lineFactor;
  const charSpace = accessibilityPlus ? 0.5 : 0;

  // --- PÁGINA 1: PORTADA ---
  const cov = parsed.cover;
  const fCover = Math.max(20, fontSize);
  doc.setFont(BODY_FONT, "normal");
  doc.setFontSize(fCover);
  doc.setTextColor(0, 0, 0);
  doc.text(cov.cfgs || "CFGS", 28.35, 34.5 + fCover * 0.82, { charSpace });

  doc.setFont(TITLE_FONT, "bold");
  doc.setFontSize(30);
  let yTitle = 60.9;
  for (const tline of cov.title_lines) {
    doc.text(tline, 28.35, yTitle + 30 * 0.82);
    yTitle += 35.6;
  }

  doc.setFont(BODY_FONT, "normal");
  doc.setFontSize(fCover);
  doc.text(cov.code || "", 28.35, 148.7 + fCover * 0.82, { charSpace });
  doc.text(cov.subject || "", 28.35, 203.7 + fCover * 0.82, { charSpace });

  doc.setDrawColor(100, 99, 99);
  doc.setLineWidth(0.6);
  doc.line(28.35, 250.7, 566.93, 250.7);

  doc.setTextColor(100, 99, 99);
  doc.setFontSize(fCover);
  doc.text(cov.student_header || "DATOS DEL ALUMNO", 28.35, 415.0 + fCover * 0.82, { charSpace });

  doc.setTextColor(0, 0, 0);
  const fields = [
    ["Nombre:", 480.0, 527.8],
    ["Apellidos:", 545.0, 592.8],
    ["DNI:", 610.0, 657.8],
  ];
  doc.setLineWidth(0.5);
  for (const [label, ty, ly] of fields) {
    doc.text(label, 28.35, ty + fCover * 0.82, { charSpace });
    doc.line(28.35, ly, 320.0, ly);
  }

  doc.setDrawColor(0, 0, 0);
  doc.setLineWidth(1.2);
  doc.line(28.35, 784.7, 566.93, 784.7);

  // --- PÁGINAS PREVIAS (En blanco intencionales, Instrucciones) ---
  for (const pp of parsed.pre_pages) {
    doc.addPage();
    if (pp.type === "blank") continue;

    if (pp.type === "instructions") {
      const idata = pp.data;
      let curY = topYStart + 8;
      const titleSize = Math.max(22, fontSize + 2);
      doc.setFont(BODY_FONT, "bold");
      doc.setFontSize(titleSize);
      const tWidth = doc.getTextWidth(idata.title);
      const tx = (pageW - tWidth) / 2;
      doc.text(idata.title, tx, curY);
      doc.setLineWidth(1.0);
      doc.line(tx, curY + 3, tx + tWidth, curY + 3);
      curY += titleSize * 1.65;

      doc.setFont(BODY_FONT, "normal");
      doc.setFontSize(fontSize);
      const bulletIndent = 20;
      const bulletWrapW = maxW - bulletIndent - (accessibilityPlus ? 16 : 0);

      for (const btxt of idata.bullets) {
        const lines = doc.splitTextToSize(btxt, bulletWrapW);
        const neededH = lines.length * lineH + 8;
        if (curY + neededH > bottomYLimit) {
          doc.addPage();
          curY = topYStart + fontSize;
        }
        doc.text("•", marginL + 4, curY);
        for (const l of lines) {
          doc.text(l, marginL + bulletIndent, curY, { charSpace });
          curY += lineH;
        }
        curY += 8;
      }

      if (idata.closing && idata.closing.length > 0) {
        curY += 8;
        for (const ctxt of idata.closing) {
          const cLines = doc.splitTextToSize(ctxt, maxW - (accessibilityPlus ? 16 : 0));
          const neededH = cLines.length * lineH + 6;
          if (curY + neededH > bottomYLimit) {
            doc.addPage();
            curY = topYStart + fontSize;
          }
          for (const cl of cLines) {
            const cw = doc.getTextWidth(cl) + cl.length * charSpace;
            doc.text(cl, Math.max(marginL, (pageW - cw) / 2), curY, { charSpace });
            curY += lineH;
          }
          curY += 6;
        }
      }
    }
  }

  // --- PÁGINAS DE PREGUNTAS (KeepTogether: pregunta + imagen + opciones juntas) ---
  doc.addPage();
  let curY = topYStart + fontSize * 0.85;
  const optLetterX = marginL + 14.0;
  const optTextX = marginL + 40.0;
  const optWrapW = pageW - optTextX - marginR - (accessibilityPlus ? 16 : 0);
  const enunWrapW = maxW - (accessibilityPlus ? 16 : 0);
  const questionGap = accessibilityPlus ? 34 : 28;
  const optGap = accessibilityPlus ? 8 : 6;

  for (const q of parsed.questions) {
    doc.setFont(BODY_FONT, boldEnunciado ? "bold" : "normal");
    doc.setFontSize(fontSize);
    const enunLines = doc.splitTextToSize(q.enunciado, enunWrapW);
    const enunH = enunLines.length * lineH + 8;

    doc.setFont(BODY_FONT, "normal");
    doc.setFontSize(fontSize);
    const optWrappedList = [];
    let optsH = 0;
    for (const opt of q.options) {
      const oLines = doc.splitTextToSize(opt.text, optWrapW);
      optWrappedList.push({ letter: opt.letter, lines: oLines });
      optsH += oLines.length * lineH + optGap;
    }

    // Calcular altura máxima segura para imágenes dentro de la misma página sin separar enunciado ni opciones
    const pageBodyH = bottomYLimit - topYStart;
    const imgCount = Math.max(1, q.images.length);
    const availHForImgs = Math.max(120, pageBodyH - enunH - optsH - 28 * imgCount);
    const maxSingleImgH = zoomImages
      ? availHForImgs / imgCount
      : Math.min(pageBodyH * 0.45, availHForImgs / imgCount);

    let imgsTotalH = 0;
    const scaledImgs = [];
    for (const img of q.images) {
      const useTrim = zoomImages && img.trimmed_data_url && img.trim_disp_w > 0;
      const srcUrl = useTrim ? img.trimmed_data_url : img.data_url;
      const baseW = useTrim ? img.trim_disp_w : img.disp_w;
      const baseH = useTrim ? img.trim_disp_h : img.disp_h;
      const targetMaxW = maxW - 8;

      let dw, dh;
      if (zoomImages) {
        // Ampliar aprovechando al máximo el ancho y el alto disponible de esa pregunta (hasta 1.85x)
        const scaleW = baseW > 0 ? targetMaxW / baseW : 1;
        const scaleH = baseH > 0 ? maxSingleImgH / baseH : 1;
        const bestScale = Math.min(scaleW, scaleH, 1.85);
        dw = baseW * bestScale;
        dh = baseH * bestScale;
      } else {
        dw = Math.min(baseW * 1.15, targetMaxW);
        const scale = baseW > 0 ? dw / baseW : 1;
        dh = baseH * scale;
        if (dh > maxSingleImgH) {
          const s2 = maxSingleImgH / dh;
          dh *= s2;
          dw *= s2;
        }
      }
      scaledImgs.push({ data_url: srcUrl, dw, dh });
      imgsTotalH += dh + 16;
    }

    const blockH = enunH + imgsTotalH + optsH;

    const isAtPageTop = curY <= topYStart + fontSize + 5;
    if (!isAtPageTop && curY + blockH - lineH * 0.8 > bottomYLimit) {
      doc.addPage();
      curY = topYStart + fontSize * 0.85;
    }

    // Enunciado (negrita según casilla)
    doc.setFont(BODY_FONT, boldEnunciado ? "bold" : "normal");
    doc.setFontSize(fontSize);
    for (const eline of enunLines) {
      if (curY > bottomYLimit) {
        doc.addPage();
        curY = topYStart + fontSize * 0.85;
      }
      doc.text(eline, marginL, curY, { charSpace });
      curY += lineH;
    }
    curY += 4;

    // Imágenes / código centrados
    for (const simg of scaledImgs) {
      if (curY + simg.dh > bottomYLimit) {
        doc.addPage();
        curY = topYStart + fontSize * 0.85;
      }
      const imgX = marginL + (maxW - simg.dw) / 2;
      doc.addImage(simg.data_url, "PNG", imgX, curY - fontSize * 0.6, simg.dw, simg.dh);
      curY += simg.dh + 16;
    }

    // Opciones con sangría: letra (a., b., c., d. / a), b), c), d)) en negrita según casilla, texto normal
    for (const ow of optWrappedList) {
      if (curY + ow.lines.length * lineH - lineH * 0.8 > bottomYLimit) {
        doc.addPage();
        curY = topYStart + fontSize * 0.85;
      }
      doc.setFont(BODY_FONT, boldOptionLetters ? "bold" : "normal");
      doc.text(ow.letter, optLetterX, curY);

      doc.setFont(BODY_FONT, "normal");
      for (const ol of ow.lines) {
        doc.text(ol, optTextX, curY, { charSpace });
        curY += lineH;
      }
      curY += optGap;
    }

    curY += questionGap;
  }

  // --- PÁGINAS POSTERIORES (Hojas borrador / en blanco) ---
  for (const postp of parsed.post_pages) {
    doc.addPage();
    if (postp.type === "draft") {
      doc.setFont(BODY_FONT, "normal");
      doc.setFontSize(fontSize);
      doc.text(postp.title, marginL, topYStart + fontSize, { charSpace });
    }
  }

  // --- CABECERA (8pt) Y PIE DE PÁGINA (9pt, alineado a la derecha) EN PÁGINAS 2..N ---
  const totalPages = doc.getNumberOfPages();
  for (let p = 2; p <= totalPages; p++) {
    doc.setPage(p);
    doc.setFont(HEADER_FONT, "normal");
    doc.setFontSize(8);
    doc.setTextColor(0, 0, 0);
    for (const hl of parsed.header_lines) {
      doc.text(hl.text, hl.x, hl.y + 7.2);
    }
    doc.setFontSize(9);
    doc.setTextColor(77, 77, 77);
    doc.text(`${p} / ${totalPages}`, 552.0, 780.2, { align: "right" });
  }

  return {
    blob: doc.output("blob"),
    totalPages,
  };
}

// ---------------------------------------------------------------------------
// GENERACIÓN DE SALIDAS PARA UN EXAMEN YA PARSEADO
// ---------------------------------------------------------------------------
async function generateOutputsForRecord(py, record, opts) {
  const pdfResult = await buildAdaptedPdfBlob(record.parsed, opts);

  const docxOptsAdapted = JSON.stringify({
    font_size: opts.fontSize,
    is_adapted: true,
    accessibility_plus: opts.accessibilityPlus,
    bold_enunciado: opts.boldEnunciado,
    bold_option_letters: opts.boldOptionLetters,
    zoom_images: opts.zoomImages,
  });
  const docxOptsOriginal = JSON.stringify({
    font_size: opts.fontSize,
    is_adapted: false,
  });

  py.globals.set("parsed_exam_json", record.parsedJson);
  py.globals.set("docx_opts_adapted", docxOptsAdapted);
  py.globals.set("docx_opts_original", docxOptsOriginal);

  const b64Adapted = await py.runPythonAsync(
    "build_docx_in_python(parsed_exam_json, docx_opts_adapted)"
  );
  const b64Original = await py.runPythonAsync(
    "build_docx_in_python(parsed_exam_json, docx_opts_original)"
  );

  const docxMime =
    "application/vnd.openxmlformats-officedocument.wordprocessingml.document";

  record.opts = { ...opts };
  record.newPages = pdfResult.totalPages;
  record.pdfBlob = pdfResult.blob;
  record.docxAdaptedBlob = new Blob([base64ToUint8Array(b64Adapted)], { type: docxMime });
  record.docxOriginalBlob = new Blob([base64ToUint8Array(b64Original)], { type: docxMime });
}

// ---------------------------------------------------------------------------
// PROCESAMIENTO POR LOTES Y REGENERACIÓN AL CAMBIAR OPCIONES
// ---------------------------------------------------------------------------
async function processPdfFiles(files) {
  const opts = getCurrentOptions();

  let py;
  try {
    setProcessingState(true, "Preparando motor Python (Pyodide)…");
    py = await ensurePyodideReady();
  } catch (err) {
    setProcessingState(false);
    alert(err.message);
    return;
  }

  let lastId = null;
  const total = files.length;

  for (let i = 0; i < total; i++) {
    const file = files[i];
    const prefix = total > 1 ? `[${i + 1}/${total}] ${file.name} · ` : `${file.name} · `;
    try {
      setProcessingState(true, `${prefix}Leyendo PDF…`);
      const arrayBuffer = await file.arrayBuffer();
      const rawData = await extractRawPdfData(arrayBuffer, prefix);

      setProcessingState(true, `${prefix}Estructurando preguntas e imágenes en Python…`);
      py.globals.set("raw_pdf_json", JSON.stringify(rawData));
      const resJson = await py.runPythonAsync("structurize_exam(raw_pdf_json)");
      const parsed = JSON.parse(resJson);

      setProcessingState(
        true,
        `${prefix}Generando PDF (${opts.accessibilityPlus ? "Atkinson" : "Arial"} ${opts.fontSize}pt) y Word…`
      );

      const baseName = file.name.replace(/\.pdf$/i, "");
      const id = "doc_" + Date.now() + "_" + Math.random().toString(36).slice(2, 7);

      const record = {
        id,
        fileName: file.name,
        baseName,
        parsed,
        parsedJson: resJson,
        origPages: parsed.orig_page_count,
        newPages: 0,
        opts: { ...opts },
        pdfBlob: null,
        docxAdaptedBlob: null,
        docxOriginalBlob: null,
      };

      await generateOutputsForRecord(py, record, opts);
      processedFilesStore.set(id, record);
      lastId = id;
    } catch (err) {
      console.error(err);
      alert(`Error al procesar ${file.name}: ${err.message}`);
    }
  }

  renderAllResults();
  if (lastId) {
    await openDocumentPreview(lastId);
  }
  document.getElementById("reapplyBox").classList.add("oculto");
  setProcessingState(false);
  showToast(
    total > 1
      ? `Lote completado: ${total} exámenes procesados`
      : `Examen procesado correctamente`
  );
}

async function regenerateAllWithCurrentOptions() {
  const opts = getCurrentOptions();
  let py;
  try {
    py = await ensurePyodideReady();
  } catch (err) {
    alert(err.message);
    return;
  }

  const records = Array.from(processedFilesStore.values());
  for (let i = 0; i < records.length; i++) {
    const rec = records[i];
    setProcessingState(
      true,
      `Aplicando nueva configuración (${i + 1}/${records.length}): ${rec.fileName}…`
    );
    await generateOutputsForRecord(py, rec, opts);
  }

  renderAllResults();
  if (previewState.activeDocId && processedFilesStore.has(previewState.activeDocId)) {
    const keepPage = previewState.currentPage;
    await openDocumentPreview(previewState.activeDocId, keepPage);
  }
  document.getElementById("reapplyBox").classList.add("oculto");
  setProcessingState(false);
  showToast("Configuración aplicada a todos los exámenes cargados.");
}

// ---------------------------------------------------------------------------
// DESCARGAS INDIVIDUALES Y EXPORTACIÓN POR LOTES (.ZIP EN PYODIDE)
// ---------------------------------------------------------------------------
function downloadBlob(blob, filename) {
  const url = URL.createObjectURL(blob);
  const a = document.createElement("a");
  a.href = url;
  a.download = filename;
  document.body.appendChild(a);
  a.click();
  a.remove();
  setTimeout(() => URL.revokeObjectURL(url), 5000);
}

function getAdaptedSuffix(opts) {
  return opts.accessibilityPlus
    ? `AccesibilidadPlus_${opts.fontSize}pt`
    : `Adaptado_${opts.fontSize}pt`;
}

function triggerDownload(id, kind) {
  const rec = processedFilesStore.get(id);
  if (!rec) return;
  const suf = getAdaptedSuffix(rec.opts);
  if (kind === "pdf_adapted") {
    downloadBlob(rec.pdfBlob, `${rec.baseName}_${suf}.pdf`);
  } else if (kind === "docx_adapted") {
    downloadBlob(rec.docxAdaptedBlob, `${rec.baseName}_${suf}.docx`);
  } else if (kind === "docx_original") {
    downloadBlob(rec.docxOriginalBlob, `${rec.baseName}_Original_Sin_Editar.docx`);
  }
}

async function downloadBatchZip(mode) {
  if (processedFilesStore.size === 0) return;
  let py;
  try {
    py = await ensurePyodideReady();
  } catch (err) {
    alert(err.message);
    return;
  }

  setProcessingState(true, "Empaquetando archivos en ZIP con Python…");
  try {
    const filesPayload = [];
    for (const rec of processedFilesStore.values()) {
      const suf = getAdaptedSuffix(rec.opts);
      if (mode === "pdf_adapted" || mode === "all") {
        const prefix = mode === "all" ? "PDF_Adaptados/" : "";
        filesPayload.push({
          name: `${prefix}${rec.baseName}_${suf}.pdf`,
          b64: await blobToBase64(rec.pdfBlob),
        });
      }
      if (mode === "docx_adapted" || mode === "all") {
        const prefix = mode === "all" ? "Word_Adaptados/" : "";
        filesPayload.push({
          name: `${prefix}${rec.baseName}_${suf}.docx`,
          b64: await blobToBase64(rec.docxAdaptedBlob),
        });
      }
      if (mode === "docx_original" || mode === "all") {
        const prefix = mode === "all" ? "Word_Originales/" : "";
        filesPayload.push({
          name: `${prefix}${rec.baseName}_Original_Sin_Editar.docx`,
          b64: await blobToBase64(rec.docxOriginalBlob),
        });
      }
    }

    py.globals.set("batch_files_json", JSON.stringify(filesPayload));
    const zipB64 = await py.runPythonAsync("build_batch_zip_in_python(batch_files_json)");
    const zipBlob = new Blob([base64ToUint8Array(zipB64)], { type: "application/zip" });

    const labelMap = {
      pdf_adapted: "Lote_PDF_Adaptados.zip",
      docx_adapted: "Lote_Word_Adaptados.zip",
      docx_original: "Lote_Word_Originales.zip",
      all: "Lote_Examenes_Completo.zip",
    };
    downloadBlob(zipBlob, labelMap[mode] || "Lote_Examenes.zip");
    showToast(`Descargado ${labelMap[mode]} (${filesPayload.length} archivos)`);
  } catch (err) {
    console.error(err);
    alert("Error al generar el ZIP del lote: " + err.message);
  }
  setProcessingState(false);
}

// ---------------------------------------------------------------------------
// RENDERIZADO DE LA LISTA DE RESULTADOS
// ---------------------------------------------------------------------------
function renderAllResults() {
  const section = document.getElementById("resultsSection");
  const list = document.getElementById("resultsList");
  const countEl = document.getElementById("countProcessed");
  const batchSummary = document.getElementById("batchSummaryText");
  const sel = document.getElementById("previewDocSelect");

  const records = Array.from(processedFilesStore.values());
  countEl.textContent = records.length;

  if (records.length === 0) {
    section.classList.add("oculto");
    document.getElementById("previewSection").classList.add("oculto");
    return;
  }

  section.classList.remove("oculto");
  const totalQs = records.reduce((s, r) => s + r.parsed.questions.length, 0);
  batchSummary.textContent = `${records.length} examen(es) · ${totalQs} preguntas en total`;

  // Actualizar selector de previsualización
  sel.innerHTML = records
    .map(
      (r) =>
        `<option value="${r.id}" ${r.id === previewState.activeDocId ? "selected" : ""}>${escapeHtml(
          r.fileName
        )}</option>`
    )
    .join("");

  list.innerHTML = "";
  for (const rec of [...records].reverse()) {
    const totalImgs = rec.parsed.questions.reduce((acc, q) => acc + q.images.length, 0);
    const fontLabel = rec.opts.accessibilityPlus
      ? `Atkinson Hyperlegible ${rec.opts.fontSize}pt · 1,6x`
      : `Arial ${rec.opts.fontSize}pt · 1,5x`;

    const card = document.createElement("div");
    card.className = "doc-item" + (rec.id === previewState.activeDocId ? " activo" : "");
    card.dataset.id = rec.id;

    card.innerHTML = `
      <div class="doc-head">
        <div>
          <div class="doc-title">${escapeHtml(rec.fileName)}</div>
          <div class="muted">${escapeHtml(rec.parsed.cover.subject || "Examen")}</div>
          <div class="chips">
            <span class="chip">${escapeHtml(fontLabel)}</span>
            <span class="chip">${rec.parsed.questions.length} preguntas</span>
            <span class="chip">${totalImgs} imágenes / código</span>
            <span class="chip morado">${rec.parsed.double_colons_fixed} «::» corregidos</span>
            <span class="chip morado">${rec.origPages} págs. → ${rec.newPages} págs.</span>
          </div>
        </div>
        <div class="row">
          <button type="button" onclick="openDocumentPreview('${rec.id}')">
            👁 Previsualizar
          </button>
          <button type="button" class="primary" onclick="triggerDownload('${rec.id}', 'pdf_adapted')">
            ⬇ PDF Adaptado
          </button>
          <button type="button" class="purple" onclick="triggerDownload('${rec.id}', 'docx_adapted')">
            ⬇ Word Adaptado
          </button>
          <button type="button" onclick="triggerDownload('${rec.id}', 'docx_original')">
            ⬇ Word Original
          </button>
        </div>
      </div>
    `;
    list.appendChild(card);
  }
}

// ---------------------------------------------------------------------------
// PREVISUALIZACIÓN REAL DEL PDF ADAPTADO (PÁGINA A PÁGINA CON PDF.JS)
// ---------------------------------------------------------------------------
async function openDocumentPreview(docId, startPage = 1) {
  const rec = processedFilesStore.get(docId);
  if (!rec) return;

  previewState.activeDocId = docId;
  document.getElementById("previewSection").classList.remove("oculto");
  document.getElementById("previewTitle").innerHTML =
    `<span class="n">4</span>Previsualización real: ${escapeHtml(rec.fileName)}`;
  const fontDesc = rec.opts.accessibilityPlus
    ? `Modo Accesibilidad + (Atkinson Hyperlegible ${rec.opts.fontSize}pt · 1,6x)`
    : `Arial ${rec.opts.fontSize}pt · 1,5x`;
  document.getElementById("previewSubtitle").textContent =
    `${rec.parsed.cover.subject || ""} · ${fontDesc} · ${rec.newPages} páginas finales`;

  // Marcar tarjeta activa y sincronizar desplegable
  document.querySelectorAll(".doc-item").forEach((el) => {
    el.classList.toggle("activo", el.dataset.id === docId);
  });
  document.getElementById("previewDocSelect").value = docId;

  const buf = await rec.pdfBlob.arrayBuffer();
  previewState.pdfDoc = await pdfjsLib.getDocument({ data: buf }).promise;
  previewState.totalPages = previewState.pdfDoc.numPages;
  previewState.currentPage = Math.min(Math.max(1, startPage), previewState.totalPages);

  await renderPreviewStage();
}

async function renderPreviewStage() {
  const stage = document.getElementById("previewStage");
  const ind = document.getElementById("pageIndicator");
  const prevBtn = document.getElementById("btnPrevPage");
  const nextBtn = document.getElementById("btnNextPage");
  const zoomLabel = document.getElementById("zoomLabel");

  if (!previewState.pdfDoc) return;

  const mySeq = ++previewState.renderSeq;
  if (previewState.renderTask) {
    try {
      previewState.renderTask.cancel();
    } catch (_) {}
    previewState.renderTask = null;
  }

  zoomLabel.textContent = `${Math.round(previewState.zoom * 100)}%`;
  ind.textContent = `Página ${previewState.currentPage} / ${previewState.totalPages}`;
  prevBtn.disabled = previewState.showAll || previewState.currentPage <= 1;
  nextBtn.disabled = previewState.showAll || previewState.currentPage >= previewState.totalPages;

  const dpr = Math.min(window.devicePixelRatio || 1, 2);

  // Modo de página única: ajustar la página entera al alto/ancho del visor y reutilizar el mismo canvas sin vaciar el DOM
  if (!previewState.showAll) {
    stage.classList.add("single-page");
    const page = await previewState.pdfDoc.getPage(previewState.currentPage);
    if (mySeq !== previewState.renderSeq) return;

    const baseVp = page.getViewport({ scale: 1.0 });
    const availH = Math.max(360, stage.clientHeight - 36);
    const availW = Math.max(300, stage.clientWidth - 36);
    const fitScale = Math.min(availH / baseVp.height, availW / baseVp.width);
    const displayScale = fitScale * previewState.zoom;

    const cssW = Math.round(baseVp.width * displayScale);
    const cssH = Math.round(baseVp.height * displayScale);
    const renderVp = page.getViewport({ scale: displayScale * dpr });

    // Reutilizar wrapper/canvas existente para evitar que el contenedor colapse y salte el scroll
    let wrap = stage.querySelector("#singlePageWrap");
    if (!wrap) {
      stage.innerHTML = "";
      wrap = document.createElement("div");
      wrap.id = "singlePageWrap";
      wrap.className = "preview-page-wrap";
      wrap.innerHTML = `<span class="preview-page-tag"></span><canvas></canvas>`;
      stage.appendChild(wrap);
    }

    const tag = wrap.querySelector(".preview-page-tag");
    const canvas = wrap.querySelector("canvas");
    tag.textContent = `Pág. ${previewState.currentPage} / ${previewState.totalPages}`;

    // Renderizar en un canvas offscreen y copiar de golpe para evitar parpadeo en blanco
    const offCanvas = document.createElement("canvas");
    offCanvas.width = Math.ceil(renderVp.width);
    offCanvas.height = Math.ceil(renderVp.height);
    const offCtx = offCanvas.getContext("2d");

    const task = page.render({ canvasContext: offCtx, viewport: renderVp });
    previewState.renderTask = task;
    try {
      await task.promise;
    } catch (err) {
      if (err && err.name === "RenderingCancelledException") return;
      throw err;
    }
    if (mySeq !== previewState.renderSeq) return;

    canvas.width = offCanvas.width;
    canvas.height = offCanvas.height;
    canvas.style.width = `${cssW}px`;
    canvas.style.height = `${cssH}px`;
    canvas.getContext("2d").drawImage(offCanvas, 0, 0);
    return;
  }

  // Modo todas las páginas seguidas
  stage.classList.remove("single-page");
  stage.innerHTML = "";
  const availW = Math.max(300, stage.clientWidth - 48);

  for (let pno = 1; pno <= previewState.totalPages; pno++) {
    if (mySeq !== previewState.renderSeq) return;
    const page = await previewState.pdfDoc.getPage(pno);
    const baseVp = page.getViewport({ scale: 1.0 });
    const fitWScale = Math.min(1.15, availW / baseVp.width);
    const displayScale = fitWScale * previewState.zoom;
    const cssW = Math.round(baseVp.width * displayScale);
    const cssH = Math.round(baseVp.height * displayScale);
    const renderVp = page.getViewport({ scale: displayScale * dpr });

    const wrap = document.createElement("div");
    wrap.className = "preview-page-wrap";

    const tag = document.createElement("span");
    tag.className = "preview-page-tag";
    tag.textContent = `Pág. ${pno} / ${previewState.totalPages}`;
    wrap.appendChild(tag);

    const canvas = document.createElement("canvas");
    canvas.width = Math.ceil(renderVp.width);
    canvas.height = Math.ceil(renderVp.height);
    canvas.style.width = `${cssW}px`;
    canvas.style.height = `${cssH}px`;
    wrap.appendChild(canvas);
    stage.appendChild(wrap);

    await page.render({ canvasContext: canvas.getContext("2d"), viewport: renderVp }).promise;
  }
}

function clearResults() {
  processedFilesStore.clear();
  previewState.activeDocId = null;
  previewState.pdfDoc = null;
  document.getElementById("resultsList").innerHTML = "";
  document.getElementById("resultsSection").classList.add("oculto");
  document.getElementById("previewSection").classList.add("oculto");
  document.getElementById("reapplyBox").classList.add("oculto");
}
