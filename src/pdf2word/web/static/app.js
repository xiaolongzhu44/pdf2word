/* ==========================================================================
   pdf2word Web UI — Client Application (Zero Dependencies)
   ========================================================================== */

(() => {
  "use strict";

  const MAX_FILE_SIZE = 100 * 1024 * 1024; // 100 MB
  const POLL_INTERVAL_MS = 650;

  // ------------------------------------------------------------------------
  // Bilingual Dictionary (zh / en)
  // ------------------------------------------------------------------------
  const I18N = {
    zh: {
      pageTitle: "PDF 转 Word — pdf2word",
      appTitle: "PDF 转 Word",
      appSubtitle: "本地高保真文档转换 · 表格 / 图片 / 样式 / OCR",
      ocrChecking: "检测 OCR 中...",
      ocrReady: (b) => `OCR 就绪 (${b})`,
      ocrUnavailable: "OCR 未安装",
      ocrUnavailableTitle: "未检测到 rapidocr / pytesseract / easyocr，纯文本 PDF 不受影响",
      dropTitle: "拖拽 PDF 文件到此处，或点击选择",
      dropHint: "支持批量上传多个 .pdf 文件 · 单文件最大 100 MB · 全程本地离线处理",
      browseBtn: "选择 PDF 文件",
      selectedFiles: "已选择文件",
      addMore: "继续添加",
      clearAll: "清空",
      startConvert: "开始转换",
      uploading: "正在上传...",
      totalSize: (count, size) => `共 ${count} 个文件 · 总大小 ${size}`,
      settingsTitle: "转换选项",
      optPagesLabel: "页码范围",
      optPagesPlaceholder: "例如: 1-3,5,8- (留空为全部)",
      optPasswordLabel: "PDF 密码（加密文档）",
      optPasswordPlaceholder: "无密码请留空",
      optOcrModeLabel: "OCR 识别模式",
      ocrAuto: "自动（扫描页启用 OCR）",
      ocrAlways: "始终启用（所有页面 OCR）",
      ocrNever: "关闭（仅提取文本层）",
      optOcrLangLabel: "OCR 语言",
      optExtractTables: "提取表格与合并单元格",
      optExtractImages: "提取内嵌图片",
      optDetectHeadings: "智能识别多级标题",
      optDetectLists: "智能识别项目符号与编号列表",
      optHeadersFooters: "保留页眉与页脚",
      optPageBreaks: "保留原始分页符",
      optRemoveWatermarks: "去除水印",
      optRemoveWatermarksHint: "自动识别斜向、浅灰及重复水印",
      optWatermarkKeywordsLabel: "水印关键词（可选，逗号分隔）",
      optWatermarkKeywordsPlaceholder: "机密, 内部资料, DRAFT",
      optWatermarkRemoveImages: "去除图片水印",
      optWatermarkCleanScanned: "扫描件去水印 (OCR)",
      queueTitle: "转换任务队列",
      clearFinished: "清除已完成",
      footerText: "所有文件仅在本机处理并在 1 小时后自动清理 · 保护您的文档隐私",
      jobPrefix: "任务",
      jobCounts: (done, total) => `${done} / ${total} 已完成`,
      cancelBtn: "取消任务",
      cancelling: "正在取消...",
      downloadDocx: "下载 .docx",
      downloadAllZip: "全部下载 (.zip)",
      stageQueued: "排队中",
      stageInit: "准备中",
      stageRead: "读取 PDF",
      stageExtract: "提取内容",
      stageOcr: "OCR 识别",
      stageWrite: "生成 Word",
      stageRunning: "转换中",
      stageCompleted: "已完成",
      stageFailed: "失败",
      stageCancelled: "已取消",
      statPages: (n) => `${n} 页`,
      statTables: (n) => `${n} 表格`,
      statImages: (n) => `${n} 图片`,
      statOcr: (n) => `OCR ${n} 页`,
      statWatermarks: (n) => `去水印 ${n}`,
      statTime: (s) => `${s.toFixed(2)}s`,
      pageProgress: (cur, tot, pct) => (tot > 0 ? `${cur}/${tot} 页 · ${Math.round(pct)}%` : `${Math.round(pct)}%`),
      warningPrefix: "提示：",
      errNotPdf: (name) => `已忽略非 PDF 文件：${name}`,
      errTooLarge: (name) => `文件超过 100 MB 限制：${name}`,
      errUploadFailed: (msg) => `创建任务失败：${msg}`,
      errCancelFailed: "取消任务失败",
      toastJobStarted: (n) => `已提交 ${n} 个文件开始转换`,
      toastJobCancelled: "已发送取消请求",
      summaryOcr: { auto: "OCR: 自动", always: "OCR: 强制", never: "OCR: 关闭" },
      summaryPages: (p) => `页码: ${p}`,
      summaryAllPages: "全部页面",
      summaryWatermarkOn: "去水印: 开",
      summaryWatermarkOff: "去水印: 关",
    },
    en: {
      pageTitle: "PDF to Word — pdf2word",
      appTitle: "PDF to Word",
      appSubtitle: "Local High-Fidelity Converter · Tables / Images / Styles / OCR",
      ocrChecking: "Checking OCR...",
      ocrReady: (b) => `OCR Ready (${b})`,
      ocrUnavailable: "OCR Unavailable",
      ocrUnavailableTitle: "No rapidocr / pytesseract / easyocr detected; text-based PDFs work normally",
      dropTitle: "Drop PDF files here, or click to browse",
      dropHint: "Batch .pdf uploads supported · Max 100 MB per file · 100% local & private",
      browseBtn: "Select PDF Files",
      selectedFiles: "Selected Files",
      addMore: "Add More",
      clearAll: "Clear",
      startConvert: "Start Conversion",
      uploading: "Uploading...",
      totalSize: (count, size) => `${count} file${count > 1 ? "s" : ""} · Total ${size}`,
      settingsTitle: "Conversion Options",
      optPagesLabel: "Page Range",
      optPagesPlaceholder: "e.g. 1-3,5,8- (blank for all)",
      optPasswordLabel: "PDF Password (encrypted)",
      optPasswordPlaceholder: "Leave blank if unprotected",
      optOcrModeLabel: "OCR Mode",
      ocrAuto: "Auto (scanned pages only)",
      ocrAlways: "Always (OCR every page)",
      ocrNever: "Never (text layer only)",
      optOcrLangLabel: "OCR Language",
      optExtractTables: "Extract tables & merged cells",
      optExtractImages: "Extract embedded images",
      optDetectHeadings: "Detect headings",
      optDetectLists: "Detect bullet & numbered lists",
      optHeadersFooters: "Preserve headers & footers",
      optPageBreaks: "Keep original page breaks",
      optRemoveWatermarks: "Remove Watermarks",
      optRemoveWatermarksHint: "Auto-detect rotated, faint & repeated watermarks",
      optWatermarkKeywordsLabel: "Watermark Keywords (optional, comma-separated)",
      optWatermarkKeywordsPlaceholder: "机密, 内部资料, DRAFT",
      optWatermarkRemoveImages: "Remove Image Watermarks",
      optWatermarkCleanScanned: "Clean Scanned OCR",
      queueTitle: "Conversion Queue",
      clearFinished: "Clear Finished",
      footerText: "All files are processed locally and automatically cleaned up after 1 hour",
      jobPrefix: "Job",
      jobCounts: (done, total) => `${done} / ${total} done`,
      cancelBtn: "Cancel",
      cancelling: "Cancelling...",
      downloadDocx: "Download .docx",
      downloadAllZip: "Download All (.zip)",
      stageQueued: "Queued",
      stageInit: "Starting",
      stageRead: "Reading PDF",
      stageExtract: "Extracting",
      stageOcr: "OCR",
      stageWrite: "Building .docx",
      stageRunning: "Converting",
      stageCompleted: "Completed",
      stageFailed: "Failed",
      stageCancelled: "Cancelled",
      statPages: (n) => `${n} pg`,
      statTables: (n) => `${n} tbl`,
      statImages: (n) => `${n} img`,
      statOcr: (n) => `${n} OCR`,
      statWatermarks: (n) => `${n} WM removed`,
      statTime: (s) => `${s.toFixed(2)}s`,
      pageProgress: (cur, tot, pct) => (tot > 0 ? `${cur}/${tot} pg · ${Math.round(pct)}%` : `${Math.round(pct)}%`),
      warningPrefix: "Note: ",
      errNotPdf: (name) => `Skipped non-PDF file: ${name}`,
      errTooLarge: (name) => `File exceeds 100 MB limit: ${name}`,
      errUploadFailed: (msg) => `Upload failed: ${msg}`,
      errCancelFailed: "Failed to cancel job",
      toastJobStarted: (n) => `Started converting ${n} file${n > 1 ? "s" : ""}`,
      toastJobCancelled: "Cancellation requested",
      summaryOcr: { auto: "OCR: Auto", always: "OCR: Always", never: "OCR: Off" },
      summaryPages: (p) => `Pages: ${p}`,
      summaryAllPages: "All pages",
      summaryWatermarkOn: "Watermarks: Remove",
      summaryWatermarkOff: "Watermarks: Keep",
    },
  };

  // ------------------------------------------------------------------------
  // State
  // ------------------------------------------------------------------------
  const state = {
    lang: localStorage.getItem("pdf2word_lang") || "zh",
    theme:
      localStorage.getItem("pdf2word_theme") ||
      (window.matchMedia && window.matchMedia("(prefers-color-scheme: dark)").matches
        ? "dark"
        : "light"),
    ocrBackend: undefined, // undefined = checking, null = unavailable, string = backend
    stagedFiles: [], // File[]
    jobs: [], // Job DTOs ordered newest first
    pollingTimers: new Map(), // job_id -> timeout id
    isUploading: false,
  };

  // ------------------------------------------------------------------------
  // DOM References
  // ------------------------------------------------------------------------
  const el = {
    versionBadge: document.getElementById("versionBadge"),
    ocrBadge: document.getElementById("ocrBadge"),
    ocrBadgeText: document.getElementById("ocrBadgeText"),
    langToggle: document.getElementById("langToggle"),
    langToggleLabel: document.getElementById("langToggleLabel"),
    themeToggle: document.getElementById("themeToggle"),
    dropZone: document.getElementById("dropZone"),
    fileInput: document.getElementById("fileInput"),
    browseBtn: document.getElementById("browseBtn"),
    stagedSection: document.getElementById("stagedSection"),
    stagedCount: document.getElementById("stagedCount"),
    stagedList: document.getElementById("stagedList"),
    stagedTotalSize: document.getElementById("stagedTotalSize"),
    addMoreBtn: document.getElementById("addMoreBtn"),
    clearStagedBtn: document.getElementById("clearStagedBtn"),
    convertBtn: document.getElementById("convertBtn"),
    settingsToggle: document.getElementById("settingsToggle"),
    settingsBody: document.getElementById("settingsBody"),
    settingsSummary: document.getElementById("settingsSummary"),
    optPages: document.getElementById("optPages"),
    optPassword: document.getElementById("optPassword"),
    togglePasswordBtn: document.getElementById("togglePasswordBtn"),
    optOcrMode: document.getElementById("optOcrMode"),
    optOcrLang: document.getElementById("optOcrLang"),
    optExtractTables: document.getElementById("optExtractTables"),
    optExtractImages: document.getElementById("optExtractImages"),
    optDetectHeadings: document.getElementById("optDetectHeadings"),
    optDetectLists: document.getElementById("optDetectLists"),
    optHeadersFooters: document.getElementById("optHeadersFooters"),
    optPageBreaks: document.getElementById("optPageBreaks"),
    optRemoveWatermarks: document.getElementById("optRemoveWatermarks"),
    watermarkSubOptions: document.getElementById("watermarkSubOptions"),
    optWatermarkKeywords: document.getElementById("optWatermarkKeywords"),
    optWatermarkRemoveImages: document.getElementById("optWatermarkRemoveImages"),
    optWatermarkCleanScanned: document.getElementById("optWatermarkCleanScanned"),
    queueSection: document.getElementById("queueSection"),
    clearDoneJobsBtn: document.getElementById("clearDoneJobsBtn"),
    jobsList: document.getElementById("jobsList"),
    toastContainer: document.getElementById("toastContainer"),
  };

  // ------------------------------------------------------------------------
  // Utilities
  // ------------------------------------------------------------------------
  function t(key, ...args) {
    const dict = I18N[state.lang] || I18N.zh;
    const val = dict[key];
    return typeof val === "function" ? val(...args) : val ?? key;
  }

  function formatBytes(bytes) {
    if (bytes < 1024) return `${bytes} B`;
    if (bytes < 1024 * 1024) return `${(bytes / 1024).toFixed(1)} KB`;
    return `${(bytes / (1024 * 1024)).toFixed(2)} MB`;
  }

  function showToast(message, type = "info") {
    const node = document.createElement("div");
    node.className = `toast toast-${type}`;
    node.textContent = message;
    el.toastContainer.appendChild(node);
    setTimeout(() => {
      node.style.opacity = "0";
      node.style.transition = "opacity 200ms ease";
      setTimeout(() => node.remove(), 220);
    }, 3600);
  }

  function isJobActive(job) {
    return job.status === "queued" || job.status === "running";
  }

  // ------------------------------------------------------------------------
  // Theme & Language
  // ------------------------------------------------------------------------
  function applyTheme() {
    document.documentElement.setAttribute("data-theme", state.theme);
    localStorage.setItem("pdf2word_theme", state.theme);
  }

  function applyLanguage() {
    document.documentElement.lang = state.lang === "zh" ? "zh-CN" : "en";
    document.title = t("pageTitle");
    el.langToggleLabel.textContent = state.lang === "zh" ? "EN" : "中文";
    localStorage.setItem("pdf2word_lang", state.lang);

    document.querySelectorAll("[data-i18n]").forEach((node) => {
      const key = node.getAttribute("data-i18n");
      if (key) node.textContent = t(key);
    });
    document.querySelectorAll("[data-i18n-placeholder]").forEach((node) => {
      const key = node.getAttribute("data-i18n-placeholder");
      if (key) node.setAttribute("placeholder", t(key));
    });

    renderOcrBadge();
    renderSettingsSummary();
    renderStagedFiles();
    renderJobs();
  }

  // ------------------------------------------------------------------------
  // Health / OCR Backend
  // ------------------------------------------------------------------------
  async function loadHealth() {
    try {
      const resp = await fetch("/api/health", { cache: "no-store" });
      if (!resp.ok) throw new Error(`HTTP ${resp.status}`);
      const data = await resp.json();
      if (data.version) {
        const ver = String(data.version).replace(/^v/i, "");
        el.versionBadge.textContent = `v${ver}`;
      }
      state.ocrBackend = data.ocr_backend || null;
    } catch {
      state.ocrBackend = null;
    }
    renderOcrBadge();
  }

  function renderOcrBadge() {
    el.ocrBadge.classList.remove("ocr-loading", "ocr-ready", "ocr-none");
    if (state.ocrBackend === undefined) {
      el.ocrBadge.classList.add("ocr-loading");
      el.ocrBadgeText.textContent = t("ocrChecking");
      el.ocrBadge.title = "";
    } else if (state.ocrBackend) {
      el.ocrBadge.classList.add("ocr-ready");
      el.ocrBadgeText.textContent = t("ocrReady", state.ocrBackend);
      el.ocrBadge.title = state.ocrBackend;
    } else {
      el.ocrBadge.classList.add("ocr-none");
      el.ocrBadgeText.textContent = t("ocrUnavailable");
      el.ocrBadge.title = t("ocrUnavailableTitle");
    }
  }

  // ------------------------------------------------------------------------
  // Settings Summary
  // ------------------------------------------------------------------------
  function renderSettingsSummary() {
    const dict = I18N[state.lang] || I18N.zh;
    const pages = el.optPages.value.trim();
    const parts = [
      pages ? t("summaryPages", pages) : t("summaryAllPages"),
      dict.summaryOcr[el.optOcrMode.value] || el.optOcrMode.value,
      el.optRemoveWatermarks.checked ? t("summaryWatermarkOn") : t("summaryWatermarkOff"),
    ];
    el.settingsSummary.textContent = parts.join(" · ");
  }

  function syncWatermarkSubOptions() {
    const enabled = el.optRemoveWatermarks.checked;
    el.watermarkSubOptions.classList.toggle("is-disabled", !enabled);
    el.optWatermarkKeywords.disabled = !enabled;
    el.optWatermarkRemoveImages.disabled = !enabled;
    el.optWatermarkCleanScanned.disabled = !enabled;
  }

  // ------------------------------------------------------------------------
  // File Staging
  // ------------------------------------------------------------------------
  function addFiles(fileList) {
    let added = 0;
    for (const file of Array.from(fileList)) {
      if (!file.name.toLowerCase().endsWith(".pdf")) {
        showToast(t("errNotPdf", file.name), "warning");
        continue;
      }
      if (file.size > MAX_FILE_SIZE) {
        showToast(t("errTooLarge", file.name), "error");
        continue;
      }
      if (file.size === 0) {
        showToast(t("errNotPdf", file.name), "warning");
        continue;
      }
      state.stagedFiles.push(file);
      added += 1;
    }
    if (added > 0) {
      renderStagedFiles();
    }
  }

  function renderStagedFiles() {
    const files = state.stagedFiles;
    if (files.length === 0) {
      el.stagedSection.classList.add("hidden");
      return;
    }

    el.stagedSection.classList.remove("hidden");
    el.stagedCount.textContent = String(files.length);

    const totalBytes = files.reduce((acc, f) => acc + f.size, 0);
    el.stagedTotalSize.textContent = t("totalSize", files.length, formatBytes(totalBytes));

    el.stagedList.innerHTML = "";
    files.forEach((file, idx) => {
      const li = document.createElement("li");
      li.className = "staged-item";

      const info = document.createElement("div");
      info.className = "staged-file-info";

      const badge = document.createElement("span");
      badge.className = "pdf-pill";
      badge.textContent = "PDF";

      const name = document.createElement("span");
      name.className = "staged-file-name";
      name.textContent = file.name;
      name.title = file.name;

      const size = document.createElement("span");
      size.className = "staged-file-size";
      size.textContent = formatBytes(file.size);

      info.append(badge, name, size);

      const removeBtn = document.createElement("button");
      removeBtn.type = "button";
      removeBtn.className = "remove-file-btn";
      removeBtn.textContent = "×";
      removeBtn.setAttribute("aria-label", `Remove ${file.name}`);
      removeBtn.addEventListener("click", () => {
        state.stagedFiles.splice(idx, 1);
        renderStagedFiles();
      });

      li.append(info, removeBtn);
      el.stagedList.appendChild(li);
    });

    el.convertBtn.disabled = state.isUploading;
    const span = el.convertBtn.querySelector("span");
    if (span) {
      span.textContent = state.isUploading ? t("uploading") : t("startConvert");
    }
  }

  // ------------------------------------------------------------------------
  // Job Submission & Polling
  // ------------------------------------------------------------------------
  async function startConversion() {
    if (state.isUploading || state.stagedFiles.length === 0) return;

    state.isUploading = true;
    renderStagedFiles();

    const fd = new FormData();
    const count = state.stagedFiles.length;
    for (const file of state.stagedFiles) {
      fd.append("files", file, file.name);
    }

    fd.append("pages", el.optPages.value.trim());
    fd.append("password", el.optPassword.value);
    fd.append("ocr_mode", el.optOcrMode.value);
    fd.append("ocr_lang", el.optOcrLang.value.trim() || "chi_sim+eng");
    fd.append("extract_tables", String(el.optExtractTables.checked));
    fd.append("extract_images", String(el.optExtractImages.checked));
    fd.append("detect_headings", String(el.optDetectHeadings.checked));
    fd.append("detect_lists", String(el.optDetectLists.checked));
    fd.append("preserve_headers_footers", String(el.optHeadersFooters.checked));
    fd.append("keep_page_breaks", String(el.optPageBreaks.checked));
    fd.append("remove_watermarks", String(el.optRemoveWatermarks.checked));
    fd.append("watermark_keywords", el.optWatermarkKeywords.value.trim());
    fd.append("watermark_remove_images", String(el.optWatermarkRemoveImages.checked));
    fd.append("watermark_clean_scanned", String(el.optWatermarkCleanScanned.checked));

    try {
      const resp = await fetch("/api/jobs", {
        method: "POST",
        body: fd,
      });
      const data = await resp.json().catch(() => ({}));
      if (!resp.ok) {
        throw new Error(data.error || `HTTP ${resp.status}`);
      }

      state.stagedFiles = [];
      state.jobs.unshift(data);
      showToast(t("toastJobStarted", count), "success");
      renderStagedFiles();
      renderJobs();
      schedulePoll(data.job_id);
    } catch (err) {
      showToast(t("errUploadFailed", err.message || String(err)), "error");
    } finally {
      state.isUploading = false;
      renderStagedFiles();
    }
  }

  function schedulePoll(jobId) {
    if (state.pollingTimers.has(jobId)) return;
    const timerId = setTimeout(() => pollJob(jobId), POLL_INTERVAL_MS);
    state.pollingTimers.set(jobId, timerId);
  }

  async function pollJob(jobId) {
    state.pollingTimers.delete(jobId);
    const idx = state.jobs.findIndex((j) => j.job_id === jobId);
    if (idx === -1) return;

    try {
      const resp = await fetch(`/api/jobs/${encodeURIComponent(jobId)}`, {
        cache: "no-store",
      });
      if (!resp.ok) return;
      const updated = await resp.json();
      state.jobs[idx] = updated;
      renderJobs();
      if (isJobActive(updated)) {
        schedulePoll(jobId);
      }
    } catch {
      // Transient network hiccup — retry once
      schedulePoll(jobId);
    }
  }

  async function cancelJob(jobId, buttonEl) {
    if (buttonEl) {
      buttonEl.disabled = true;
      buttonEl.textContent = t("cancelling");
    }
    try {
      const resp = await fetch(`/api/jobs/${encodeURIComponent(jobId)}/cancel`, {
        method: "POST",
      });
      if (!resp.ok) throw new Error(`HTTP ${resp.status}`);
      const updated = await resp.json();
      const idx = state.jobs.findIndex((j) => j.job_id === jobId);
      if (idx !== -1) {
        state.jobs[idx] = updated;
      }
      showToast(t("toastJobCancelled"), "warning");
      renderJobs();
      if (isJobActive(updated)) {
        schedulePoll(jobId);
      }
    } catch {
      showToast(t("errCancelFailed"), "error");
      renderJobs();
    }
  }

  // ------------------------------------------------------------------------
  // Render Jobs Queue
  // ------------------------------------------------------------------------
  function stageInfo(file) {
    if (file.status === "completed") {
      return { label: t("stageCompleted"), cls: "stage-completed" };
    }
    if (file.status === "failed") {
      return { label: t("stageFailed"), cls: "stage-failed" };
    }
    if (file.status === "cancelled") {
      return { label: t("stageCancelled"), cls: "stage-cancelled" };
    }
    if (file.status === "queued") {
      return { label: t("stageQueued"), cls: "stage-queued" };
    }
    const stageMap = {
      init: "stageInit",
      read: "stageRead",
      extract: "stageExtract",
      ocr: "stageOcr",
      write: "stageWrite",
    };
    const key = stageMap[file.stage] || "stageRunning";
    return { label: t(key), cls: "stage-running" };
  }

  function renderJobs() {
    if (state.jobs.length === 0) {
      el.queueSection.classList.add("hidden");
      return;
    }

    el.queueSection.classList.remove("hidden");
    const hasFinished = state.jobs.some((j) => !isJobActive(j));
    el.clearDoneJobsBtn.classList.toggle("hidden", !hasFinished);

    el.jobsList.innerHTML = "";

    for (const job of state.jobs) {
      const card = document.createElement("article");
      card.className = "job-card";

      // Header
      const header = document.createElement("div");
      header.className = "job-header";

      const meta = document.createElement("div");
      meta.className = "job-meta";

      const idChip = document.createElement("span");
      idChip.className = "job-id";
      idChip.textContent = `${t("jobPrefix")} #${job.job_id.slice(0, 8)}`;

      const summary = document.createElement("span");
      summary.className = "job-summary";
      summary.textContent = t("jobCounts", job.completed_count || 0, job.total_count || job.files.length);

      meta.append(idChip, summary);

      const actions = document.createElement("div");
      actions.className = "job-actions";

      if (isJobActive(job)) {
        const cancelBtn = document.createElement("button");
        cancelBtn.type = "button";
        cancelBtn.className = "btn btn-danger-soft btn-sm";
        cancelBtn.textContent = t("cancelBtn");
        cancelBtn.addEventListener("click", () => cancelJob(job.job_id, cancelBtn));
        actions.appendChild(cancelBtn);
      }

      if (job.download_all_url && (job.total_count > 1 || job.completed_count > 1)) {
        const zipLink = document.createElement("a");
        zipLink.className = "btn btn-primary btn-sm";
        zipLink.href = job.download_all_url;
        zipLink.download = "";
        zipLink.textContent = t("downloadAllZip");
        actions.appendChild(zipLink);
      }

      header.append(meta, actions);
      card.appendChild(header);

      // File rows
      const rows = document.createElement("div");
      rows.className = "file-rows";

      for (const file of job.files) {
        const row = document.createElement("div");
        row.className = "file-row";

        // Top line: filename + stage badge + download button
        const top = document.createElement("div");
        top.className = "file-row-top";

        const titleWrap = document.createElement("div");
        titleWrap.className = "file-title-wrap";

        const nameEl = document.createElement("span");
        nameEl.className = "file-name";
        nameEl.textContent = file.filename;
        nameEl.title = file.filename;

        const sizeEl = document.createElement("span");
        sizeEl.className = "staged-file-size";
        sizeEl.textContent = formatBytes(file.size_bytes || 0);

        titleWrap.append(nameEl, sizeEl);

        const right = document.createElement("div");
        right.className = "file-right";

        const st = stageInfo(file);
        const badge = document.createElement("span");
        badge.className = `stage-badge ${st.cls}`;
        badge.textContent = st.label;
        right.appendChild(badge);

        if (file.download_url) {
          const dlLink = document.createElement("a");
          dlLink.className = "btn btn-success btn-sm";
          dlLink.href = file.download_url;
          dlLink.download = file.output_filename || "";
          dlLink.textContent = t("downloadDocx");
          right.appendChild(dlLink);
        }

        top.append(titleWrap, right);
        row.appendChild(top);

        // Progress bar
        const pct =
          file.status === "completed"
            ? 100
            : Math.max(0, Math.min(100, Number(file.percent) || 0));

        const progWrap = document.createElement("div");
        progWrap.className = "progress-wrap";

        const track = document.createElement("div");
        track.className = "progress-track";

        const fill = document.createElement("div");
        fill.className = `progress-fill is-${file.status}`;
        fill.style.width = `${file.status === "running" ? Math.max(6, pct) : pct}%`;
        track.appendChild(fill);

        const progText = document.createElement("span");
        progText.className = "progress-text";
        progText.textContent = t("pageProgress", file.current_page || 0, file.total_pages || 0, pct);

        progWrap.append(track, progText);
        row.appendChild(progWrap);

        // Stats pills (when completed or elapsed > 0)
        if (file.status === "completed" || file.pages_converted > 0) {
          const stats = document.createElement("div");
          stats.className = "stats-row";

          const pills = [
            t("statPages", file.pages_converted || 0),
            t("statTables", file.tables_extracted || 0),
            t("statImages", file.images_extracted || 0),
          ];
          if (file.ocr_pages > 0) {
            pills.push({ text: t("statOcr", file.ocr_pages), accent: false });
          }
          if (file.watermarks_removed > 0) {
            pills.push({ text: t("statWatermarks", file.watermarks_removed), accent: true });
          }
          if (file.elapsed_seconds > 0) {
            pills.push({ text: t("statTime", file.elapsed_seconds), accent: false });
          }
          for (const item of pills) {
            const pill = document.createElement("span");
            const isObj = typeof item === "object" && item !== null;
            pill.className = isObj && item.accent ? "stat-pill stat-pill-accent" : "stat-pill";
            pill.textContent = isObj ? item.text : item;
            stats.appendChild(pill);
          }
          row.appendChild(stats);
        }

        // Warnings
        if (Array.isArray(file.warnings) && file.warnings.length > 0) {
          const warnBox = document.createElement("div");
          warnBox.className = "file-alert file-alert-warning";
          warnBox.textContent = `${t("warningPrefix")}${file.warnings.join(" | ")}`;
          row.appendChild(warnBox);
        }

        // Error
        if (file.error) {
          const errBox = document.createElement("div");
          errBox.className = "file-alert file-alert-error";
          errBox.textContent = file.error;
          row.appendChild(errBox);
        }

        rows.appendChild(row);
      }

      card.appendChild(rows);
      el.jobsList.appendChild(card);
    }
  }

  // ------------------------------------------------------------------------
  // Event Bindings
  // ------------------------------------------------------------------------
  function bindEvents() {
    el.langToggle.addEventListener("click", () => {
      state.lang = state.lang === "zh" ? "en" : "zh";
      applyLanguage();
    });

    el.themeToggle.addEventListener("click", () => {
      state.theme = state.theme === "dark" ? "light" : "dark";
      applyTheme();
    });

    // Drop zone interactions
    el.browseBtn.addEventListener("click", (e) => {
      e.stopPropagation();
      el.fileInput.click();
    });

    el.dropZone.addEventListener("click", () => {
      el.fileInput.click();
    });

    el.dropZone.addEventListener("keydown", (e) => {
      if (e.key === "Enter" || e.key === " ") {
        e.preventDefault();
        el.fileInput.click();
      }
    });

    el.fileInput.addEventListener("change", () => {
      if (el.fileInput.files && el.fileInput.files.length > 0) {
        addFiles(el.fileInput.files);
        el.fileInput.value = "";
      }
    });

    ["dragenter", "dragover"].forEach((evt) => {
      el.dropZone.addEventListener(evt, (e) => {
        e.preventDefault();
        e.stopPropagation();
        el.dropZone.classList.add("drag-over");
      });
    });

    ["dragleave", "drop"].forEach((evt) => {
      el.dropZone.addEventListener(evt, (e) => {
        e.preventDefault();
        e.stopPropagation();
        el.dropZone.classList.remove("drag-over");
      });
    });

    el.dropZone.addEventListener("drop", (e) => {
      const dt = e.dataTransfer;
      if (dt && dt.files && dt.files.length > 0) {
        addFiles(dt.files);
      }
    });

    el.addMoreBtn.addEventListener("click", () => el.fileInput.click());
    el.clearStagedBtn.addEventListener("click", () => {
      state.stagedFiles = [];
      renderStagedFiles();
    });
    el.convertBtn.addEventListener("click", startConversion);

    // Collapsible settings
    el.settingsToggle.addEventListener("click", () => {
      const expanded = el.settingsToggle.getAttribute("aria-expanded") === "true";
      el.settingsToggle.setAttribute("aria-expanded", String(!expanded));
      el.settingsBody.classList.toggle("collapsed", expanded);
    });

    el.optPages.addEventListener("input", renderSettingsSummary);
    el.optOcrMode.addEventListener("change", renderSettingsSummary);
    el.optRemoveWatermarks.addEventListener("change", () => {
      syncWatermarkSubOptions();
      renderSettingsSummary();
    });

    el.togglePasswordBtn.addEventListener("click", () => {
      const isPwd = el.optPassword.type === "password";
      el.optPassword.type = isPwd ? "text" : "password";
    });

    el.clearDoneJobsBtn.addEventListener("click", () => {
      state.jobs = state.jobs.filter((j) => isJobActive(j));
      renderJobs();
    });
  }

  // ------------------------------------------------------------------------
  // Init
  // ------------------------------------------------------------------------
  applyTheme();
  bindEvents();
  syncWatermarkSubOptions();
  applyLanguage();
  loadHealth();
})();
