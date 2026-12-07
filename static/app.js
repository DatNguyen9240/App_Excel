/* PDF to Excel Studio — Hybrid Frontend Controller (Local Windows + Vercel Cloud) */

const state = {
  runtime: "local", // "local" | "vercel"
  supportsLocalClipboard: true,
  supportsLocalOutput: true,
  maxUploadMb: 100,
  files: [], // Local: {id, filename, file_size, page_count, pdf_type, is_scanned, source} | Cloud: includes rawFile
  lastJob: null,
  cloudExtracted: [],
  primaryBlobUrl: null,
  activePreviewIndex: 0,
  hasEnvGeminiKey: false,
  lastPasteTs: 0,
  isConverting: false,
};

// Elements
const serverStatus = document.getElementById("serverStatus");
const dropzone = document.getElementById("dropzone");
const dropzoneTitle = document.getElementById("dropzoneTitle");
const dropzoneHint = document.getElementById("dropzoneHint");
const fileInput = document.getElementById("fileInput");
const btnPasteClipboard = document.getElementById("btnPasteClipboard");
const btnPickFiles = document.getElementById("btnPickFiles");
const pathExpander = document.getElementById("pathExpander");
const manualPathInput = document.getElementById("manualPathInput");
const btnAddManualPath = document.getElementById("btnAddManualPath");
const queueList = document.getElementById("queueList");
const queueCount = document.getElementById("queueCount");
const queueMeta = document.getElementById("queueMeta");
const btnClearQueue = document.getElementById("btnClearQueue");

const outputModeGroup = document.getElementById("outputModeGroup");
const extractionMode = document.getElementById("extractionMode");
const chkMergeMultipage = document.getElementById("chkMergeMultipage");
const chkDedupeHeaders = document.getElementById("chkDedupeHeaders");
const chkSmartNumbers = document.getElementById("chkSmartNumbers");
const numberLocale = document.getElementById("numberLocale");
const pageRange = document.getElementById("pageRange");
const ocrKeyBox = document.getElementById("ocrKeyBox");
const geminiApiKey = document.getElementById("geminiApiKey");
const ocrEnvHint = document.getElementById("ocrEnvHint");

const btnConvert = document.getElementById("btnConvert");
const convertLabel = document.getElementById("convertLabel");
const convertSpinner = document.getElementById("convertSpinner");

const resultsPanel = document.getElementById("resultsPanel");
const resultStatsPill = document.getElementById("resultStatsPill");
const resultOutputPath = document.getElementById("resultOutputPath");
const btnDownloadPrimary = document.getElementById("btnDownloadPrimary");
const downloadPrimaryLabel = document.getElementById("downloadPrimaryLabel");
const btnOpenJobFolder = document.getElementById("btnOpenJobFolder");
const btnOpenOutputTop = document.getElementById("btnOpenOutputTop");
const individualDownloads = document.getElementById("individualDownloads");
const previewTabs = document.getElementById("previewTabs");
const previewWarnings = document.getElementById("previewWarnings");
const previewBody = document.getElementById("previewBody");
const toastContainer = document.getElementById("toastContainer");

// Helpers
function formatSize(bytes) {
  if (bytes < 1024) return `${bytes} B`;
  if (bytes < 1024 * 1024) return `${(bytes / 1024).toFixed(1)} KB`;
  return `${(bytes / (1024 * 1024)).toFixed(2)} MB`;
}

function escapeHtml(str) {
  return String(str ?? "")
    .replace(/&/g, "&amp;")
    .replace(/</g, "&lt;")
    .replace(/>/g, "&gt;")
    .replace(/"/g, "&quot;");
}

function showToast(message, type = "info", duration = 3500) {
  const el = document.createElement("div");
  el.className = `toast ${type}`;
  el.textContent = message;
  toastContainer.appendChild(el);
  setTimeout(() => {
    el.style.opacity = "0";
    el.style.transition = "opacity 0.25s";
    setTimeout(() => el.remove(), 260);
  }, duration);
}

function flashDropzone() {
  dropzone.classList.add("paste-flash");
  setTimeout(() => dropzone.classList.remove("paste-flash"), 450);
}

function isEditableFocused() {
  const el = document.activeElement;
  if (!el) return false;
  const tag = el.tagName;
  return tag === "INPUT" || tag === "TEXTAREA" || el.isContentEditable;
}

function applyRuntimeUI() {
  if (state.runtime === "vercel") {
    serverStatus.textContent = "Cloud (Vercel)";
    btnOpenOutputTop.classList.add("hidden");
    btnOpenJobFolder.classList.add("hidden");
    pathExpander.classList.add("hidden");
    btnPasteClipboard.classList.add("hidden");
    btnPickFiles.classList.remove("btn-outline");
    btnPickFiles.classList.add("btn-primary");
    dropzoneTitle.innerHTML = "Kéo thả hoặc chọn nhiều file PDF / Word cùng lúc";
    dropzoneHint.innerHTML =
      `Hỗ trợ kéo thả hàng loạt PDF, Word (.docx), chọn nhiều file hoặc bấm <strong>Ctrl+V</strong> trên trình duyệt (tối đa ${state.maxUploadMb} MB/file trên Vercel).`;
  } else {
    serverStatus.textContent = "Sẵn sàng (Local)";
  }
}

function mergeIntoQueue(newFiles) {
  let addedCount = 0;
  const existingIds = new Set(state.files.map((f) => f.id));
  for (const f of newFiles) {
    if (!existingIds.has(f.id)) {
      state.files.push(f);
      existingIds.add(f.id);
      addedCount++;
    }
  }
  renderQueue();
  updateOcrVisibility();
  return addedCount;
}

function updateOcrVisibility() {
  const hasScanned = state.files.some((f) => f.is_scanned || f.pdf_type === "scanned");
  const isOcrMode = extractionMode.value === "gemini_ocr";
  if (hasScanned || isOcrMode) {
    ocrKeyBox.classList.remove("hidden");
    if (state.hasEnvGeminiKey) {
      ocrEnvHint.textContent =
        "Đã phát hiện GEMINI_API_KEY trong biến môi trường (bạn có thể để trống ô trên).";
    } else if (hasScanned) {
      ocrEnvHint.textContent =
        "Phát hiện file PDF Scan/Ảnh trong hàng đợi. Nhập Gemini API Key để tự động OCR bảng.";
    } else {
      ocrEnvHint.textContent = "Chế độ AI OCR dùng Gemini Vision để đọc bảng từ ảnh scan.";
    }
  } else {
    ocrKeyBox.classList.add("hidden");
  }
}

function renderQueue() {
  const count = state.files.length;
  queueCount.textContent = `${count} file`;
  btnClearQueue.disabled = count === 0;
  btnConvert.disabled = count === 0 || state.isConverting;

  if (count === 0) {
    queueMeta.textContent = "";
    convertLabel.textContent = "Chuyển đổi sang Excel";
    const emptyHint =
      state.runtime === "vercel"
        ? "Hãy kéo thả nhiều file PDF vào vùng trên, bấm <strong>Chọn file PDF</strong> hoặc <strong>Ctrl+V</strong>."
        : "Hãy chọn nhiều file PDF trong Explorer → bấm <strong>Ctrl+C</strong> → quay lại đây bấm <strong>Ctrl+V</strong>.";
    queueList.innerHTML = `
      <div class="empty-queue">
        <p>Chưa có file PDF nào.</p>
        <span>${emptyHint}</span>
      </div>`;
    return;
  }

  const totalBytes = state.files.reduce((sum, f) => sum + (f.file_size || 0), 0);
  const knownPages = state.files.reduce((sum, f) => sum + (f.page_count || 0), 0);
  queueMeta.textContent =
    knownPages > 0
      ? `• ${knownPages} trang • ${formatSize(totalBytes)}`
      : `• ${formatSize(totalBytes)}`;
  convertLabel.textContent = `Chuyển đổi ${count} file sang Excel`;

  queueList.innerHTML = state.files
    .map((f) => {
      let typeTag = "";
      const isDocx = f.pdf_type === "docx" || f.filename.toLowerCase().endsWith(".docx");
      const isDoc = f.pdf_type === "doc" || f.filename.toLowerCase().endsWith(".doc");
      const chipLabel = isDocx ? "DOCX" : isDoc ? "DOC" : "PDF";
      const chipClass = isDocx || isDoc ? "pdf-chip doc-chip" : "pdf-chip";

      if (f.pdf_type === "scanned") {
        typeTag = `<span class="tag tag-scanned">PDF Scan</span>`;
      } else if (f.pdf_type === "mixed") {
        typeTag = `<span class="tag tag-mixed">Hỗn hợp</span>`;
      } else if (isDocx) {
        typeTag = `<span class="tag tag-mixed">Word DOCX</span>`;
      } else if (isDoc) {
        typeTag = `<span class="tag tag-mixed">Word DOC</span>`;
      } else if (f.pdf_type === "text") {
        typeTag = `<span class="tag tag-text">Text PDF</span>`;
      } else {
        typeTag = `<span class="tag tag-source">Chờ xử lý</span>`;
      }

      const sourceLabel =
        f.source === "clipboard" ? "Clipboard" : f.source === "path" ? "Đường dẫn" : "Upload";
      const pageSpan = f.page_count ? `<span>${f.page_count} ${isDocx || isDoc ? "bảng" : "trang"}</span><span>•</span>` : "";

      return `
        <div class="queue-item" data-id="${escapeHtml(f.id)}">
          <div class="queue-item-left">
            <div class="${chipClass}">${chipLabel}</div>
            <div class="queue-item-info">
              <div class="queue-item-name" title="${escapeHtml(f.filename)}">${escapeHtml(f.filename)}</div>
              <div class="queue-item-sub">
                ${pageSpan}
                <span>${formatSize(f.file_size)}</span>
                ${typeTag}
                <span class="tag tag-source">${sourceLabel}</span>
              </div>
            </div>
          </div>
          <button type="button" class="btn-remove-item" title="Xóa khỏi danh sách" data-remove="${escapeHtml(f.id)}">×</button>
        </div>`;
    })
    .join("");
}

// Health check & runtime detection
async function checkHealth() {
  try {
    const res = await fetch("/api/health");
    if (res.ok) {
      const data = await res.json();
      state.runtime = data.runtime || "local";
      state.supportsLocalClipboard = !!data.supports_local_clipboard;
      state.supportsLocalOutput = !!data.supports_local_output;
      state.maxUploadMb = Number(data.max_upload_mb || 100);
      state.hasEnvGeminiKey = !!data.has_env_gemini_key;
      applyRuntimeUI();
      renderQueue();
    }
  } catch {
    serverStatus.textContent = "Mất kết nối server";
  }
}

// Cloud-mode local queue addition (zero upload until Convert; respects per-file Vercel size cap)
function addFilesLocallyForCloud(fileList, source = "upload") {
  const arr = Array.from(fileList || []);
  if (arr.length === 0) return;

  const maxBytes = state.maxUploadMb * 1024 * 1024;
  const toAdd = [];
  let skippedNonPdf = 0;
  let skippedTooLarge = 0;

  for (const file of arr) {
    if (!/\.(pdf|docx|doc)$/i.test(file.name)) {
      skippedNonPdf++;
      continue;
    }
    if (file.size > maxBytes) {
      skippedTooLarge++;
      continue;
    }
    const id = `cloud_${file.name}_${file.size}_${file.lastModified}`;
    toAdd.push({
      id,
      filename: file.name,
      file_size: file.size,
      page_count: 0,
      pdf_type: "pending",
      is_scanned: false,
      source,
      rawFile: file,
    });
  }

  const newlyAdded = mergeIntoQueue(toAdd);
  const notes = [];
  if (newlyAdded > 0) notes.push(`Đã thêm ${newlyAdded} file PDF`);
  if (skippedNonPdf > 0) notes.push(`bỏ qua ${skippedNonPdf} file không phải PDF`);
  if (skippedTooLarge > 0) {
    notes.push(`bỏ qua ${skippedTooLarge} file vượt quá ${state.maxUploadMb} MB (giới hạn Vercel)`);
  }

  if (notes.length > 0) {
    showToast(notes.join(" • "), newlyAdded > 0 ? "success" : "warning", 4500);
  } else {
    showToast("Các file này đã có sẵn trong danh sách.", "info");
  }
}

async function pasteFromWindowsClipboard(fallbackBrowserFiles = null) {
  flashDropzone();

  // In Cloud / non-Windows mode, use browser clipboard files directly
  if (!state.supportsLocalClipboard) {
    if (fallbackBrowserFiles && fallbackBrowserFiles.length > 0) {
      addFilesLocallyForCloud(fallbackBrowserFiles, "clipboard");
    } else {
      showToast(
        "Trình duyệt không nhận được file từ Ctrl+V. Hãy kéo thả nhiều file PDF hoặc bấm Chọn file PDF!",
        "warning",
        4000
      );
    }
    return;
  }

  try {
    const res = await fetch("/api/clipboard-files", { method: "POST" });
    const data = await res.json();
    if (!res.ok) {
      throw new Error(data.detail || "Lỗi đọc Clipboard");
    }

    if (data.files && data.files.length > 0) {
      const newlyAdded = mergeIntoQueue(data.files);
      const parts = [];
      if (newlyAdded > 0) {
        parts.push(`Đã dán ${newlyAdded} file PDF từ Clipboard`);
      } else {
        parts.push(`Tất cả ${data.files.length} file trong Clipboard đã có sẵn trong danh sách`);
      }
      if (data.folders_scanned > 0) parts.push(`quét ${data.folders_scanned} thư mục`);
      if (data.skipped_non_pdf > 0) parts.push(`bỏ qua ${data.skipped_non_pdf} file không phải PDF`);
      showToast(parts.join(" • "), newlyAdded > 0 ? "success" : "info");
      if (data.errors && data.errors.length > 0) {
        showToast(`Một số file lỗi: ${data.errors[0]}`, "warning", 4500);
      }
      return;
    }

    if (fallbackBrowserFiles && fallbackBrowserFiles.length > 0) {
      await uploadFiles(fallbackBrowserFiles);
      return;
    }

    if (data.skipped_non_pdf > 0) {
      showToast(`Clipboard có ${data.skipped_non_pdf} file nhưng không có file .PDF nào.`, "warning");
    } else {
      showToast("Clipboard chưa có file PDF. Hãy Ctrl+C các file PDF trong Explorer trước!", "warning");
    }
  } catch (err) {
    if (fallbackBrowserFiles && fallbackBrowserFiles.length > 0) {
      await uploadFiles(fallbackBrowserFiles);
    } else {
      showToast(`Không đọc được Clipboard: ${err.message}`, "error");
    }
  }
}

async function uploadFiles(fileList) {
  if (state.runtime === "vercel") {
    addFilesLocallyForCloud(fileList, "upload");
    return;
  }

  const arr = Array.from(fileList || []);
  if (arr.length === 0) return;

  const formData = new FormData();
  for (const f of arr) {
    formData.append("files", f);
  }

  try {
    const res = await fetch("/api/upload", { method: "POST", body: formData });
    const data = await res.json();
    if (!res.ok) throw new Error(data.detail || "Upload thất bại");

    const newlyAdded = mergeIntoQueue(data.files || []);
    if (newlyAdded > 0) {
      let msg = `Đã thêm ${newlyAdded} file PDF`;
      if (data.skipped_non_pdf > 0) {
        msg += ` (bỏ qua ${data.skipped_non_pdf} file không phải PDF)`;
      }
      showToast(msg, "success");
    } else if (data.skipped_non_pdf > 0) {
      showToast("Chỉ hỗ trợ file định dạng .PDF!", "warning");
    }
  } catch (err) {
    showToast(`Lỗi tải file: ${err.message}`, "error");
  }
}

async function addManualPaths() {
  const text = manualPathInput.value.trim();
  if (!text) return;
  try {
    const res = await fetch("/api/add-paths", {
      method: "POST",
      headers: { "Content-Type": "application/json" },
      body: JSON.stringify({ text }),
    });
    const data = await res.json();
    if (!res.ok) throw new Error(data.detail || "Lỗi đọc đường dẫn");
    const added = mergeIntoQueue(data.files || []);
    if (added > 0) {
      showToast(`Đã thêm ${added} file PDF từ đường dẫn`, "success");
      manualPathInput.value = "";
    } else {
      showToast("Không tìm thấy file PDF hợp lệ tại đường dẫn đó.", "warning");
    }
  } catch (err) {
    showToast(err.message, "error");
  }
}

async function exportStatelessBlob(resultsPayload, outputMode, bundleName) {
  const res = await fetch("/api/export-stateless", {
    method: "POST",
    headers: { "Content-Type": "application/json" },
    body: JSON.stringify({
      results: resultsPayload,
      output_mode: outputMode,
      bundle_name: bundleName,
    }),
  });
  if (!res.ok) {
    const errText = await res.text();
    throw new Error(errText || "Lỗi tạo file Excel");
  }
  const encodedName = res.headers.get("X-Output-Filename");
  const filename = encodedName
    ? decodeURIComponent(encodedName)
    : outputMode === "separate" && resultsPayload.length > 1
    ? `${bundleName}.zip`
    : `${bundleName}.xlsx`;
  const blob = await res.blob();
  return { blob, filename };
}

async function convertBatchCloud(selectedOutput) {
  const started = performance.now();
  const total = state.files.length;
  let completed = 0;

  const extractedResults = new Array(total);
  const errors = [];

  // Controlled concurrency (3 files at a time) so Vercel scales cleanly without browser congestion
  let cursor = 0;
  const concurrency = Math.min(3, total);

  async function worker() {
    while (cursor < total) {
      const idx = cursor++;
      const item = state.files[idx];
      const fd = new FormData();
      fd.append("file", item.rawFile, item.filename);
      fd.append("mode", extractionMode.value);
      fd.append("merge_multipage", String(chkMergeMultipage.checked));
      fd.append("dedupe_headers", String(chkDedupeHeaders.checked));
      fd.append("smart_numbers", String(chkSmartNumbers.checked));
      fd.append("number_locale", numberLocale.value);
      fd.append("page_range", pageRange.value.trim());
      fd.append("gemini_api_key", geminiApiKey.value.trim());

      try {
        const res = await fetch("/api/extract-stateless", { method: "POST", body: fd });
        const data = await res.json();
        if (!res.ok) throw new Error(data.detail || "Trích xuất thất bại");
        extractedResults[idx] = data;
        // Update queue item metadata with inspected info
        item.page_count = data.page_count;
        item.pdf_type = data.pdf_type;
        item.is_scanned = data.is_scanned;
      } catch (err) {
        errors.push({ filename: item.filename, error: err.message });
      } finally {
        completed++;
        convertLabel.textContent = `Đang trích xuất ${completed}/${total} file...`;
      }
    }
  }

  await Promise.all(Array.from({ length: concurrency }, () => worker()));

  const validResults = extractedResults.filter(Boolean);
  if (validResults.length === 0) {
    throw new Error(errors[0]?.error || "Không thể trích xuất file PDF nào.");
  }

  convertLabel.textContent = "Đang tạo file Excel...";
  const now = new Date();
  const stamp = `${now.getFullYear()}${String(now.getMonth() + 1).padStart(2, "0")}${String(
    now.getDate()
  ).padStart(2, "0")}_${String(now.getHours()).padStart(2, "0")}${String(
    now.getMinutes()
  ).padStart(2, "0")}`;
  const bundleName =
    validResults.length === 1
      ? validResults[0].filename.replace(/\.(pdf|docx|doc)$/i, "")
      : `PDF_to_Excel_${stamp}`;

  const { blob, filename } = await exportStatelessBlob(validResults, selectedOutput, bundleName);

  if (state.primaryBlobUrl) {
    URL.revokeObjectURL(state.primaryBlobUrl);
  }
  state.primaryBlobUrl = URL.createObjectURL(blob);
  state.cloudExtracted = validResults;

  const elapsedMs = Math.round(performance.now() - started);

  // Build preview structure matching local mode
  const previewResults = validResults.map((res) => {
    let layoutPreview = null;
    if (res.layout) {
      const ly = res.layout;
      const maxPrevRows = 100;
      layoutPreview = {
        num_rows: Math.min(ly.num_rows, maxPrevRows),
        total_rows: ly.num_rows,
        num_cols: ly.num_cols,
        truncated: ly.num_rows > maxPrevRows,
        cells: (ly.cells || []).filter((c) => c.row_start <= maxPrevRows),
        images: (ly.images || []).filter((img) => img.row_start <= maxPrevRows),
      };
    }
    return {
      filename: res.filename,
      page_count: res.page_count,
      pages_processed: res.pages_processed,
      pdf_type: res.pdf_type,
      methods_used: res.methods_used,
      warnings: res.warnings,
      total_tables: res.total_tables,
      total_rows: res.total_rows,
      layout: layoutPreview,
      tables: (res.tables || []).map((t) => ({
        title: t.title,
        page_start: t.page_start,
        page_end: t.page_end,
        total_rows: t.rows.length,
        total_cols: t.rows.reduce((m, r) => Math.max(m, r.length), 0),
        rows: t.rows.slice(0, 80),
        truncated: t.rows.length > 80,
      })),
    };
  });

  const downloadFiles =
    selectedOutput === "separate" && validResults.length > 1
      ? validResults.map((r, idx) => ({
          index: idx,
          filename: r.filename.replace(/\.(pdf|docx|doc)$/i, ".xlsx"),
          cloudIndex: idx,
        }))
      : [];

  return {
    job_id: null,
    elapsed_ms: elapsedMs,
    output_dir: "",
    output_mode: selectedOutput,
    primary_filename: filename,
    primary_download_url: state.primaryBlobUrl,
    download_files: downloadFiles,
    results: previewResults,
    errors,
  };
}

async function convertBatch() {
  if (state.files.length === 0 || state.isConverting) return;

  state.isConverting = true;
  btnConvert.disabled = true;
  convertSpinner.classList.remove("hidden");
  convertLabel.textContent = `Đang chuyển đổi ${state.files.length} file...`;

  const selectedOutput =
    document.querySelector('input[name="outputMode"]:checked')?.value || "separate";

  try {
    let data;
    if (state.runtime === "vercel") {
      data = await convertBatchCloud(selectedOutput);
    } else {
      const payload = {
        file_ids: state.files.map((f) => f.id),
        mode: extractionMode.value,
        output_mode: selectedOutput,
        merge_multipage: chkMergeMultipage.checked,
        dedupe_headers: chkDedupeHeaders.checked,
        smart_numbers: chkSmartNumbers.checked,
        number_locale: numberLocale.value,
        page_range: pageRange.value.trim(),
        gemini_api_key: geminiApiKey.value.trim(),
      };
      const res = await fetch("/api/convert", {
        method: "POST",
        headers: { "Content-Type": "application/json" },
        body: JSON.stringify(payload),
      });
      data = await res.json();
      if (!res.ok) {
        throw new Error(data.detail || "Chuyển đổi thất bại");
      }
    }

    state.lastJob = data;
    state.activePreviewIndex = 0;
    renderResults(data);
    showToast(
      `Hoàn tất chuyển ${data.results.length} file trong ${(data.elapsed_ms / 1000).toFixed(2)}s!`,
      "success"
    );
    if (data.errors && data.errors.length > 0) {
      showToast(`Có ${data.errors.length} file lỗi: ${data.errors[0].filename}`, "warning", 5000);
    }
    resultsPanel.scrollIntoView({ behavior: "smooth", block: "start" });
  } catch (err) {
    showToast(`Lỗi chuyển đổi: ${err.message}`, "error", 5000);
  } finally {
    state.isConverting = false;
    convertSpinner.classList.add("hidden");
    renderQueue();
    updateOcrVisibility();
  }
}

function renderResults(job) {
  resultsPanel.classList.remove("hidden");
  const totalTables = job.results.reduce((s, r) => s + r.total_tables, 0);
  const totalRows = job.results.reduce((s, r) => s + r.total_rows, 0);
  resultStatsPill.textContent = `${job.results.length} file • ${totalTables} bảng • ${totalRows} dòng • ${(
    job.elapsed_ms / 1000
  ).toFixed(2)}s`;

  resultOutputPath.textContent = job.output_dir
    ? `Đã lưu tại: ${job.output_dir}`
    : "File Excel đã sẵn sàng tải xuống trực tiếp về máy của bạn.";

  btnDownloadPrimary.href = job.primary_download_url;
  btnDownloadPrimary.setAttribute("download", job.primary_filename);
  downloadPrimaryLabel.textContent = `Tải ${job.primary_filename}`;

  if (job.download_files && job.download_files.length > 1) {
    individualDownloads.classList.remove("hidden");
    individualDownloads.innerHTML = job.download_files
      .map((f) => {
        if (typeof f.cloudIndex === "number") {
          return `<button type="button" class="download-chip" data-cloud-dl="${f.cloudIndex}">↓ ${escapeHtml(
            f.filename
          )}</button>`;
        }
        return `<a class="download-chip" href="${escapeHtml(f.download_url)}" download="${escapeHtml(
          f.filename
        )}">↓ ${escapeHtml(f.filename)} (${formatSize(f.size)})</a>`;
      })
      .join("");
  } else {
    individualDownloads.classList.add("hidden");
    individualDownloads.innerHTML = "";
  }

  previewTabs.innerHTML = job.results
    .map(
      (r, idx) => `
        <button type="button" class="preview-tab ${
          idx === state.activePreviewIndex ? "active" : ""
        }" data-tab="${idx}">
          ${escapeHtml(r.filename)} (${r.total_rows} dòng)
        </button>`
    )
    .join("");

  renderPreviewTable(job.results[state.activePreviewIndex]);
}

function renderExactLayoutPreview(ly) {
  const numRows = ly.num_rows || 0;
  const numCols = ly.num_cols || 1;
  const startMap = new Map();
  const covered = new Set();

  for (const c of ly.cells || []) {
    const r0 = c.row_start;
    const r1 = Math.min(c.row_end, numRows);
    const c0 = c.col_start;
    const c1 = Math.min(c.col_end, numCols);
    if (r0 > numRows || c0 > numCols) continue;
    startMap.set(`${r0},${c0}`, { ...c, row_end: r1, col_end: c1 });
    for (let r = r0; r <= r1; r++) {
      for (let col = c0; col <= c1; col++) {
        if (r !== r0 || col !== c0) covered.add(`${r},${col}`);
      }
    }
  }

  const imgMap = new Map();
  for (const img of ly.images || []) {
    const key = `${img.row_start},${img.col_start}`;
    if (!imgMap.has(key)) imgMap.set(key, []);
    imgMap.get(key).push(img);
  }

  let rowsHtml = "";
  for (let r = 1; r <= numRows; r++) {
    let tds = `<td class="col-rownum">${r}</td>`;
    for (let col = 1; col <= numCols; col++) {
      const key = `${r},${col}`;
      if (covered.has(key)) continue;
      const cell = startMap.get(key);
      const imgs = imgMap.get(key) || [];
      const imgHtml = imgs
        .map((im) => `<img class="cell-qr" src="data:image/png;base64,${im.png_b64}" alt="QR/Image" />`)
        .join("");

      if (cell) {
        const rs = cell.row_end - cell.row_start + 1;
        const cs = cell.col_end - cell.col_start + 1;
        const attrs = [
          rs > 1 ? `rowspan="${rs}"` : "",
          cs > 1 ? `colspan="${cs}"` : "",
        ]
          .filter(Boolean)
          .join(" ");
        const styles = [
          cell.align ? `text-align:${cell.align}` : "",
          cell.bold ? "font-weight:700" : "",
          cell.fill_color ? `background:#${cell.fill_color}` : "",
          cell.text_color ? `color:#${cell.text_color}` : "",
        ]
          .filter(Boolean)
          .join(";");
        const val = cell.value !== undefined ? cell.value : cell.text;
        const display =
          typeof val === "number" ? val.toLocaleString("vi-VN") : escapeHtml(val ?? "");
        const cls = cell.bordered ? "has-border" : "";
        tds += `<td class="${cls}" ${attrs} style="${styles}">${display}${imgHtml}</td>`;
      } else {
        tds += `<td>${imgHtml}</td>`;
      }
    }
    rowsHtml += `<tr>${tds}</tr>`;
  }

  const truncNote = ly.truncated
    ? `<span>Hiển thị ${numRows} / ${ly.total_rows} dòng đầu (file Excel chứa đủ ${ly.total_rows} dòng)</span>`
    : `<span>${numRows} dòng × ${numCols} cột • Giữ nguyên bố cục 1:1 (có gộp ô & viền gốc)</span>`;

  return `
    <div class="preview-table-block">
      <div class="preview-table-title">
        <span>Bố cục gốc 1:1</span>
        ${truncNote}
      </div>
      <div class="table-scroll" style="max-height: 520px;">
        <table class="exact-layout-table">
          <tbody>${rowsHtml}</tbody>
        </table>
      </div>
    </div>`;
}

function renderPreviewTable(item) {
  if (!item) {
    previewBody.innerHTML = "";
    return;
  }

  if (item.warnings && item.warnings.length > 0) {
    previewWarnings.classList.remove("hidden");
    previewWarnings.innerHTML = item.warnings.map((w) => `<div>⚠ ${escapeHtml(w)}</div>`).join("");
  } else {
    previewWarnings.classList.add("hidden");
    previewWarnings.innerHTML = "";
  }

  if (item.layout && item.layout.cells && item.layout.cells.length > 0) {
    previewBody.innerHTML = renderExactLayoutPreview(item.layout);
    return;
  }

  if (!item.tables || item.tables.length === 0) {
    previewBody.innerHTML = `<div class="empty-queue"><p>Không trích xuất được dữ liệu bảng nào từ file này.</p><span>Nếu đây là PDF Scan/Ảnh, hãy chọn chế độ <strong>AI OCR — Gemini Vision</strong> ở cột bên phải.</span></div>`;
    return;
  }

  previewBody.innerHTML = item.tables
    .map((tbl) => {
      const rows = tbl.rows || [];
      if (rows.length === 0) return "";
      const header = rows[0];
      const bodyRows = rows.slice(1);
      const colCount = tbl.total_cols || header.length;

      const headCells = [`<th class="col-rownum">#</th>`]
        .concat(
          Array.from({ length: colCount }, (_, i) => `<th>${escapeHtml(header[i] ?? "")}</th>`)
        )
        .join("");

      const bodyHtml = bodyRows
        .map((r, rIdx) => {
          const tds = [`<td class="col-rownum">${rIdx + 2}</td>`]
            .concat(
              Array.from({ length: colCount }, (_, cIdx) => {
                const v = r[cIdx];
                const isNum = typeof v === "number";
                const formatted = isNum ? v.toLocaleString("vi-VN") : escapeHtml(v ?? "");
                return `<td class="${isNum ? "num-cell" : ""}">${formatted}</td>`;
              })
            )
            .join("");
          return `<tr>${tds}</tr>`;
        })
        .join("");

      const truncNote = tbl.truncated
        ? `<span>Hiển thị 80 / ${tbl.total_rows} dòng đầu (file Excel chứa đủ ${tbl.total_rows} dòng)</span>`
        : `<span>${tbl.total_rows} dòng × ${colCount} cột</span>`;

      return `
        <div class="preview-table-block">
          <div class="preview-table-title">
            <span>${escapeHtml(tbl.title)}</span>
            ${truncNote}
          </div>
          <div class="table-scroll">
            <table class="excel-table">
              <thead><tr>${headCells}</tr></thead>
              <tbody>${bodyHtml}</tbody>
            </table>
          </div>
        </div>`;
    })
    .join("");
}

async function openOutputFolder(jobId = null) {
  if (!state.supportsLocalOutput) return;
  try {
    const res = await fetch("/api/open-output", {
      method: "POST",
      headers: { "Content-Type": "application/json" },
      body: JSON.stringify({ job_id: jobId }),
    });
    if (!res.ok) {
      const data = await res.json();
      throw new Error(data.detail || "Không mở được thư mục");
    }
  } catch (err) {
    showToast(err.message, "error");
  }
}

// Event Listeners
btnPasteClipboard.addEventListener("click", () => pasteFromWindowsClipboard());
btnPickFiles.addEventListener("click", () => fileInput.click());
fileInput.addEventListener("change", (e) => {
  uploadFiles(e.target.files);
  fileInput.value = "";
});

btnAddManualPath.addEventListener("click", addManualPaths);
manualPathInput.addEventListener("keydown", (e) => {
  if (e.key === "Enter") {
    e.preventDefault();
    addManualPaths();
  }
});

// Global Ctrl+V multi-file paste
window.addEventListener("keydown", (e) => {
  if (!state.supportsLocalClipboard) return; // In Cloud mode, let native browser 'paste' event deliver clipboardData.files
  if ((e.ctrlKey || e.metaKey) && e.key.toLowerCase() === "v" && !isEditableFocused()) {
    e.preventDefault();
    state.lastPasteTs = Date.now();
    pasteFromWindowsClipboard();
  }
});

window.addEventListener("paste", (e) => {
  if (isEditableFocused()) return;
  if (Date.now() - state.lastPasteTs < 350) return;
  e.preventDefault();
  state.lastPasteTs = Date.now();
  const browserFiles = e.clipboardData?.files?.length ? e.clipboardData.files : null;
  pasteFromWindowsClipboard(browserFiles);
});

// Drag & Drop
["dragenter", "dragover"].forEach((evt) => {
  dropzone.addEventListener(evt, (e) => {
    e.preventDefault();
    e.stopPropagation();
    dropzone.classList.add("drag-over");
  });
});

["dragleave", "drop"].forEach((evt) => {
  dropzone.addEventListener(evt, (e) => {
    e.preventDefault();
    e.stopPropagation();
    dropzone.classList.remove("drag-over");
  });
});

dropzone.addEventListener("drop", (e) => {
  const files = e.dataTransfer?.files;
  if (files && files.length > 0) {
    uploadFiles(files);
  }
});

window.addEventListener("dragover", (e) => e.preventDefault());
window.addEventListener("drop", (e) => {
  e.preventDefault();
  if (e.target.closest("#dropzone")) return;
  if (e.dataTransfer?.files?.length) {
    uploadFiles(e.dataTransfer.files);
  }
});

// Queue removal
queueList.addEventListener("click", async (e) => {
  const btn = e.target.closest("[data-remove]");
  if (!btn) return;
  const id = btn.getAttribute("data-remove");
  state.files = state.files.filter((f) => f.id !== id);
  renderQueue();
  updateOcrVisibility();
  if (state.runtime === "local") {
    try {
      await fetch(`/api/queue/${encodeURIComponent(id)}`, { method: "DELETE" });
    } catch {
      // ignore
    }
  }
});

btnClearQueue.addEventListener("click", async () => {
  state.files = [];
  renderQueue();
  updateOcrVisibility();
  if (state.runtime === "local") {
    try {
      await fetch("/api/queue/clear", { method: "POST" });
    } catch {
      // ignore
    }
  }
});

// Individual Cloud file download chips
individualDownloads.addEventListener("click", async (e) => {
  const btn = e.target.closest("[data-cloud-dl]");
  if (!btn) return;
  const idx = Number(btn.getAttribute("data-cloud-dl"));
  const extracted = state.cloudExtracted[idx];
  if (!extracted) return;

  try {
    const stem = extracted.filename.replace(/\.(pdf|docx|doc)$/i, "");
    const { blob, filename } = await exportStatelessBlob([extracted], "separate", stem);
    const url = URL.createObjectURL(blob);
    const a = document.createElement("a");
    a.href = url;
    a.download = filename;
    document.body.appendChild(a);
    a.click();
    a.remove();
    setTimeout(() => URL.revokeObjectURL(url), 10000);
  } catch (err) {
    showToast(`Lỗi tải file: ${err.message}`, "error");
  }
});

// Settings & Actions
outputModeGroup.addEventListener("change", () => {
  document.querySelectorAll(".radio-card").forEach((card) => {
    const input = card.querySelector("input");
    card.classList.toggle("selected", !!input?.checked);
  });
});

extractionMode.addEventListener("change", updateOcrVisibility);
btnConvert.addEventListener("click", convertBatch);

btnOpenOutputTop.addEventListener("click", () => openOutputFolder(null));
btnOpenJobFolder.addEventListener("click", () => openOutputFolder(state.lastJob?.job_id || null));

previewTabs.addEventListener("click", (e) => {
  const tab = e.target.closest("[data-tab]");
  if (!tab || !state.lastJob) return;
  state.activePreviewIndex = Number(tab.getAttribute("data-tab"));
  document.querySelectorAll(".preview-tab").forEach((el, idx) => {
    el.classList.toggle("active", idx === state.activePreviewIndex);
  });
  renderPreviewTable(state.lastJob.results[state.activePreviewIndex]);
});

// Init
checkHealth();
renderQueue();
