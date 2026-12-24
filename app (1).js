(() => {
  "use strict";

  const STORAGE_KEYS = {
    apiKey: "lecture_selector_gemini_api_key",
    modelName: "lecture_selector_gemini_model",
    settings: "lecture_selector_step1_settings",
  };

  const DEFAULT_MODEL = "gemini-2.5-flash-lite";

  const DEFAULT_SETTINGS = {
    targetCount: 50,
    displayMode: "reading", // "reading" | "verification"
    themeKeyword: "",
    minChars: 400,
    deduplicate: true,
  };

  // Step 2: Evaluation Engine Constants
  const BATCH_SIZE = 25;
  const MAX_RETRIES = 5;
  const RETRY_BASE_DELAY_MS = 4000; // 4s -> 8s -> 12s -> 16s -> 20s
  const THEME_SAMPLE_LIMIT = 6;
  const THEME_SAMPLE_CHARS = 200;

  const SCORE_DIMENSIONS = [
    { key: "s1", label: "情報の理解度", shortLabel: "理解", gateMin: 2.0 },
    { key: "s2", label: "内省・定着", shortLabel: "内省", gateMin: 3.0 },
    { key: "s3", label: "経験の接続", shortLabel: "経験", gateMin: null },
    { key: "s4", label: "論理性", shortLabel: "論理", gateMin: 2.8 },
    { key: "s5", label: "発展・行動", shortLabel: "発展", gateMin: null },
    { key: "s6", label: "伝達力", shortLabel: "伝達", gateMin: 2.8 },
    { key: "s7", label: "独自の切り口・生々しい本音", shortLabel: "独自", gateMin: null },
  ];

  // Priority order for the 5 specialist tracks (each 10% of targetCount)
  const SPECIALIST_TRACKS = [
    { key: "s7", label: "独自・本音", badgeClass: "badge-track-s7" },
    { key: "s3", label: "経験接続", badgeClass: "badge-track-s3" },
    { key: "s2", label: "内省定着", badgeClass: "badge-track-s2" },
    { key: "s5", label: "発展行動", badgeClass: "badge-track-s5" },
    { key: "s1", label: "情報理解", badgeClass: "badge-track-s1" },
  ];

  const TRACK_META = {
    overall: { label: "総合上位", badgeClass: "badge-track-overall" },
    s7: { label: "独自・本音", badgeClass: "badge-track-s7" },
    s3: { label: "経験接続", badgeClass: "badge-track-s3" },
    s2: { label: "内省定着", badgeClass: "badge-track-s2" },
    s5: { label: "発展行動", badgeClass: "badge-track-s5" },
    s1: { label: "情報理解", badgeClass: "badge-track-s1" },
    fill: { label: "合格補充", badgeClass: "badge-track-fill" },
  };

  const MAPPING_FIELDS = [
    {
      key: "timestamp",
      label: "提出日時（タイムスタンプ）",
      required: false,
      description: "提出順での表示・同文字数時の比較に使用",
    },
    {
      key: "studentId",
      label: "学籍番号",
      required: true,
      description: "同一人物の重複判定に使用",
    },
    {
      key: "name",
      label: "名前 / 氏名",
      required: true,
      description: "同一人物の重複判定・表示に使用",
    },
    {
      key: "finalReport",
      label: "最終レポート",
      required: true,
      description: "文字数判定・AI選出の主な対象",
    },
    {
      key: "draft",
      label: "下書き",
      required: false,
      description: "「下書き」を含む列（任意）",
    },
    {
      key: "question",
      label: "質問",
      required: false,
      description: "「質問」を含む列（任意）",
    },
  ];

  // Application State
  const state = {
    apiKey: "",
    modelName: DEFAULT_MODEL,
    settings: { ...DEFAULT_SETTINGS },
    file: {
      name: "",
      type: "",
      size: 0,
      workbook: null,
      sheetNames: [],
      selectedSheet: "",
    },
    headers: [],
    rows: [], // Array of string arrays (data rows after header)
    mapping: {
      timestamp: -1,
      studentId: -1,
      name: -1,
      finalReport: -1,
      draft: -1,
      question: -1,
    },
    mappingSource: {}, // fieldKey -> "auto" | "manual" | "none"
    processed: {
      all: [],
      eligible: [],
      short: [],
      duplicate: [],
      rawTotal: 0,
    },
    activeFilter: "eligible",
    searchQuery: "",
    // Step 2 & 3: AI Evaluation & Final Selection State
    eval: {
      isRunning: false,
      abortController: null,
      modelUsed: "",
      items: [], // Evaluated records with scores, passed, track, trackRank, rejectionReasons
      selected: [],
      reserve: [],
      rejected: [],
      trackCounts: {},
      filter: "selected",
      viewMode: "cards", // "cards" | "table"
      adoptedIds: new Set(), // Set of record.rowNumber
      search: "",
    },
  };

  // DOM References
  const el = {};

  function cacheElements() {
    const ids = [
      "step-nav-1",
      "step-nav-2",
      "step-nav-2-desc",
      "api-status-indicator",
      "api-status-label",
      "api-status-model",
      "open-api-settings-btn",
      "dropzone",
      "file-input",
      "load-sample-btn",
      "import-error",
      "file-summary",
      "file-name",
      "file-details",
      "sheet-picker-wrap",
      "sheet-select",
      "replace-file-btn",
      "clear-file-btn",
      "mapping-container",
      "mapping-grid",
      "mapping-warnings",
      "auto-remap-btn",
      "setting-target-count",
      "setting-min-chars",
      "setting-theme-keyword",
      "setting-dedup",
      "preview-mode-badge",
      "preview-empty",
      "preview-content",
      "metric-total",
      "metric-deduped",
      "metric-short",
      "metric-short-sub",
      "metric-eligible",
      "metric-eligible-sub",
      "tab-count-eligible",
      "tab-count-short",
      "tab-count-duplicate",
      "tab-count-all",
      "table-search",
      "preview-tbody",
      "table-foot-note",
      "ready-summary-title",
      "ready-summary-desc",
      "run-eval-btn",
      "run-eval-btn-label",
      "results-section",
      "results-subtitle",
      "result-mode-reading",
      "result-mode-verification",
      "result-view-cards",
      "result-view-table",
      "adoption-counter",
      "clear-adoption-btn",
      "export-scope-select",
      "copy-slides-btn",
      "export-csv-btn",
      "eval-progress-box",
      "eval-progress-label",
      "cancel-eval-btn",
      "eval-progress-bar-wrap",
      "eval-progress-fill",
      "eval-progress-detail",
      "eval-error-box",
      "results-body",
      "res-metric-evaluated",
      "res-metric-model",
      "res-metric-passed",
      "res-metric-rejected",
      "res-metric-rejected-sub",
      "res-metric-selected",
      "res-metric-selected-sub",
      "excluded-summary-strip",
      "track-breakdown",
      "result-filter-tabs",
      "res-tab-selected",
      "res-tab-adopted",
      "res-tab-reserve",
      "res-tab-rejected",
      "res-tab-all",
      "result-search",
      "results-cards",
      "results-table-wrap",
      "results-thead",
      "results-tbody",
      "results-foot-note",
      "excluded-drawer",
      "excluded-drawer-count",
      "excluded-drawer-body",
      "api-modal",
      "api-modal-subtitle",
      "close-api-modal-btn",
      "api-settings-form",
      "api-key-input",
      "toggle-key-visibility-btn",
      "eye-icon-show",
      "eye-icon-hide",
      "model-name-input",
      "api-modal-feedback",
      "delete-api-key-btn",
      "skip-api-modal-btn",
      "detail-modal",
      "close-detail-modal-btn",
      "detail-status-badge",
      "detail-row-index",
      "detail-modal-title",
      "detail-modal-subtitle",
      "detail-reason-box",
      "detail-eval-section",
      "detail-eval-total",
      "detail-score-bars",
      "detail-final-chars",
      "detail-final-text",
      "detail-draft-section",
      "detail-draft-chars",
      "detail-draft-text",
      "detail-question-section",
      "detail-question-text",
      "detail-adopt-footer",
      "detail-adopt-checkbox",
      "toast",
    ];
    for (const id of ids) {
      el[id] = document.getElementById(id);
    }
  }

  // ==========================================================================
  // Utilities
  // ==========================================================================

  function normalizeText(value) {
    if (value == null) return "";
    return String(value).normalize("NFKC").trim();
  }

  function normalizeHeader(value) {
    return normalizeText(value).toLowerCase().replace(/\s+/g, "");
  }

  function normalizeStudentId(value) {
    return normalizeText(value).replace(/\s+/g, "").toUpperCase();
  }

  function normalizeName(value) {
    return normalizeText(value).replace(/[\s　]+/g, "").toLowerCase();
  }

  function countEffectiveChars(value) {
    if (value == null) return 0;
    return String(value).replace(/[\s　\r\n\t]+/g, "").length;
  }

  function parseDateValue(value) {
    const s = normalizeText(value);
    if (!s) return NaN;
    // Handle common Japanese/Google Forms formats like "2026/12/20 15:30:12" or "2026-12-20 15:30"
    const normalized = s.replace(/\//g, "-").replace(/年|月/g, "-").replace(/日/g, " ");
    const ts = Date.parse(normalized);
    return Number.isFinite(ts) ? ts : NaN;
  }

  function formatFileSize(bytes) {
    if (!bytes) return "";
    if (bytes < 1024) return `${bytes} B`;
    if (bytes < 1024 * 1024) return `${(bytes / 1024).toFixed(1)} KB`;
    return `${(bytes / (1024 * 1024)).toFixed(2)} MB`;
  }

  function formatShortDate(raw) {
    const s = normalizeText(raw);
    if (!s) return "—";
    return s.length > 19 ? s.slice(0, 19) : s;
  }

  let toastTimer = null;
  function showToast(message) {
    if (!el.toast) return;
    el.toast.textContent = message;
    el.toast.classList.remove("hidden");
    clearTimeout(toastTimer);
    toastTimer = setTimeout(() => {
      el.toast.classList.add("hidden");
    }, 2800);
  }

  function setAlert(node, message, type = "error") {
    if (!node) return;
    if (!message) {
      node.textContent = "";
      node.classList.add("hidden");
      return;
    }
    node.className = `alert alert-${type}`;
    node.textContent = message;
    node.classList.remove("hidden");
  }

  // ==========================================================================
  // Local Storage (API Key, Model, Settings)
  // ==========================================================================

  function loadPersistedState() {
    try {
      state.apiKey = localStorage.getItem(STORAGE_KEYS.apiKey) || "";
      state.modelName = localStorage.getItem(STORAGE_KEYS.modelName) || DEFAULT_MODEL;

      const savedSettings = localStorage.getItem(STORAGE_KEYS.settings);
      if (savedSettings) {
        const parsed = JSON.parse(savedSettings);
        state.settings = {
          targetCount: clampInt(parsed.targetCount, 1, 1000, DEFAULT_SETTINGS.targetCount),
          displayMode: parsed.displayMode === "verification" ? "verification" : "reading",
          themeKeyword: typeof parsed.themeKeyword === "string" ? parsed.themeKeyword : "",
          minChars: clampInt(parsed.minChars, 0, 10000, DEFAULT_SETTINGS.minChars),
          deduplicate: typeof parsed.deduplicate === "boolean" ? parsed.deduplicate : true,
        };
      }
    } catch {
      // Ignore storage access errors (e.g. restricted browsing mode)
    }
  }

  function saveSettings() {
    try {
      localStorage.setItem(STORAGE_KEYS.settings, JSON.stringify(state.settings));
    } catch {
      // Ignore
    }
  }

  function clampInt(val, min, max, fallback) {
    const n = parseInt(val, 10);
    if (!Number.isFinite(n)) return fallback;
    return Math.min(max, Math.max(min, n));
  }

  // ==========================================================================
  // API Settings Modal
  // ==========================================================================

  function renderApiStatus() {
    const hasKey = Boolean(state.apiKey.trim());
    el["api-status-indicator"].classList.toggle("is-configured", hasKey);
    el["api-status-label"].textContent = hasKey ? "APIキー設定済み" : "APIキー未設定";
    el["api-status-model"].textContent = hasKey ? (state.modelName.trim() || "モデル自動選択") : "";
    el["delete-api-key-btn"].classList.toggle("hidden", !hasKey);
  }

  function openApiModal({ onboarding = false } = {}) {
    el["api-key-input"].value = state.apiKey;
    el["model-name-input"].value = state.modelName || "";
    el["api-key-input"].type = "password";
    el["eye-icon-show"].classList.remove("hidden");
    el["eye-icon-hide"].classList.add("hidden");
    el["toggle-key-visibility-btn"].setAttribute("aria-pressed", "false");
    el["toggle-key-visibility-btn"].setAttribute("aria-label", "APIキーを表示");
    setAlert(el["api-modal-feedback"], "");

    el["api-modal-subtitle"].textContent = onboarding
      ? "初回利用の設定です。ご自身の Gemini APIキーを入力・保存してください（モデルは自動で最適なものが選ばれます）。"
      : "保存済みのAPIキーやモデル設定を変更・削除できます。";
    el["skip-api-modal-btn"].textContent = onboarding ? "あとで設定" : "キャンセル";

    el["api-modal"].classList.remove("hidden");
    setTimeout(() => {
      el["api-key-input"].focus();
    }, 50);
  }

  function closeApiModal() {
    el["api-modal"].classList.add("hidden");
  }

  function handleSaveApiSettings(event) {
    event.preventDefault();
    const key = el["api-key-input"].value.trim();
    const model = el["model-name-input"].value.trim();

    if (!key) {
      setAlert(
        el["api-modal-feedback"],
        "Gemini APIキーを入力してください。未設定のまま閉じる場合は「あとで設定」を押してください。",
        "warning"
      );
      el["api-key-input"].focus();
      return;
    }

    try {
      localStorage.setItem(STORAGE_KEYS.apiKey, key);
      if (model) {
        localStorage.setItem(STORAGE_KEYS.modelName, model);
      } else {
        localStorage.removeItem(STORAGE_KEYS.modelName);
      }
    } catch {
      setAlert(
        el["api-modal-feedback"],
        "ブラウザの localStorage に保存できませんでした。ブラウザのストレージ設定をご確認ください。",
        "error"
      );
      return;
    }

    state.apiKey = key;
    state.modelName = model;
    renderApiStatus();
    updateReadinessBar();
    closeApiModal();
    showToast(`API設定を保存しました（モデル: ${model || "自動選択"}）`);
  }

  function handleDeleteApiKey() {
    const confirmed = window.confirm("保存されている Gemini APIキーをこのブラウザから削除しますか？");
    if (!confirmed) return;

    try {
      localStorage.removeItem(STORAGE_KEYS.apiKey);
    } catch {
      // Ignore
    }

    state.apiKey = "";
    el["api-key-input"].value = "";
    renderApiStatus();
    updateReadinessBar();
    setAlert(el["api-modal-feedback"], "APIキーを削除しました。", "success");
    showToast("APIキーを削除しました");
  }

  function toggleKeyVisibility() {
    const isPassword = el["api-key-input"].type === "password";
    el["api-key-input"].type = isPassword ? "text" : "password";
    el["eye-icon-show"].classList.toggle("hidden", isPassword);
    el["eye-icon-hide"].classList.toggle("hidden", !isPassword);
    el["toggle-key-visibility-btn"].setAttribute("aria-pressed", String(isPassword));
    el["toggle-key-visibility-btn"].setAttribute(
      "aria-label",
      isPassword ? "APIキーを隠す" : "APIキーを表示"
    );
  }

  // ==========================================================================
  // File Parsing (CSV via PapaParse, Excel via SheetJS)
  // ==========================================================================

  async function handleFileSelected(file) {
    if (!file) return;
    setAlert(el["import-error"], "");

    const ext = file.name.split(".").pop().toLowerCase();
    const isCsv = ext === "csv" || file.type === "text/csv";
    const isExcel = ext === "xlsx" || ext === "xls";

    if (!isCsv && !isExcel) {
      setAlert(
        el["import-error"],
        `非対応のファイル形式です（${file.name}）。Googleスプレッドシートからダウンロードした .csv または .xlsx ファイルを選択してください。`,
        "error"
      );
      return;
    }

    try {
      if (isCsv) {
        if (typeof window.Papa === "undefined") {
          throw new Error("CSV解析ライブラリ（PapaParse）を読み込めませんでした。ネットワーク接続をご確認ください。");
        }
        const table = await parseCsvFile(file);
        applyParsedTable(table, {
          name: file.name,
          type: "CSV",
          size: file.size,
          workbook: null,
          sheetNames: [],
          selectedSheet: "",
        });
      } else {
        if (typeof window.XLSX === "undefined") {
          throw new Error("Excel解析ライブラリ（SheetJS）を読み込めませんでした。ネットワーク接続をご確認ください。");
        }
        const { workbook, table, sheetName } = await parseExcelFile(file);
        applyParsedTable(table, {
          name: file.name,
          type: ext.toUpperCase(),
          size: file.size,
          workbook,
          sheetNames: workbook.SheetNames,
          selectedSheet: sheetName,
        });
      }
      showToast(`「${file.name}」を読み込みました`);
    } catch (err) {
      setAlert(el["import-error"], err.message || "ファイルの読み込み中にエラーが発生しました。", "error");
    }
  }

  function decodeBufferSmart(arrayBuffer) {
    // Try UTF-8 strict first (Google Sheets exports UTF-8 CSV). Fall back to Shift_JIS if invalid bytes appear.
    try {
      const utf8 = new TextDecoder("utf-8", { fatal: true });
      return utf8.decode(arrayBuffer).replace(/^\uFEFF/, "");
    } catch {
      try {
        const sjis = new TextDecoder("shift_jis");
        return sjis.decode(arrayBuffer);
      } catch {
        return new TextDecoder("utf-8").decode(arrayBuffer).replace(/^\uFEFF/, "");
      }
    }
  }

  async function parseCsvFile(file) {
    const buffer = await file.arrayBuffer();
    const text = decodeBufferSmart(buffer);
    const result = window.Papa.parse(text, {
      skipEmptyLines: "greedy",
      header: false,
    });
    if (result.errors && result.errors.length > 0 && (!result.data || result.data.length === 0)) {
      throw new Error(`CSVの解析に失敗しました: ${result.errors[0].message}`);
    }
    return result.data || [];
  }

  async function parseExcelFile(file) {
    const buffer = await file.arrayBuffer();
    const workbook = window.XLSX.read(buffer, { type: "array", cellDates: false });
    if (!workbook.SheetNames || workbook.SheetNames.length === 0) {
      throw new Error("Excelファイルにシートが見つかりません。");
    }
    const sheetName = workbook.SheetNames[0];
    const table = sheetToTable(workbook, sheetName);
    return { workbook, table, sheetName };
  }

  function sheetToTable(workbook, sheetName) {
    const worksheet = workbook.Sheets[sheetName];
    return window.XLSX.utils.sheet_to_json(worksheet, {
      header: 1,
      defval: "",
      raw: false,
    });
  }

  function applyParsedTable(table, fileMeta) {
    if (!table || table.length < 2) {
      throw new Error("ヘッダー行とデータ行が不足しています。1行目に項目名、2行目以降に回答があるファイルを選択してください。");
    }

    const rawHeaders = table[0].map((h, idx) => {
      const text = normalizeText(h);
      return text || `（無題の列 ${idx + 1}）`;
    });

    const dataRows = table
      .slice(1)
      .filter((row) => Array.isArray(row) && row.some((cell) => normalizeText(cell) !== ""));

    state.file = fileMeta;
    state.headers = rawHeaders;
    state.rows = dataRows;

    autoMapColumns();
    renderFileSummary();
    renderMappingUI();
    runPreprocessing();
    renderPreview();
    updateReadinessBar();
  }

  function clearLoadedFile() {
    state.file = { name: "", type: "", size: 0, workbook: null, sheetNames: [], selectedSheet: "" };
    state.headers = [];
    state.rows = [];
    state.mapping = { timestamp: -1, studentId: -1, name: -1, finalReport: -1, draft: -1, question: -1 };
    state.mappingSource = {};
    state.processed = { all: [], eligible: [], short: [], duplicate: [], rawTotal: 0 };
    el["file-input"].value = "";
    setAlert(el["import-error"], "");

    renderFileSummary();
    renderMappingUI();
    renderPreview();
    updateReadinessBar();
  }

  // ==========================================================================
  // Auto Header Mapping
  // ==========================================================================

  function autoMapColumns() {
    const normHeaders = state.headers.map(normalizeHeader);
    const used = new Set();

    const mapping = {
      timestamp: -1,
      studentId: -1,
      name: -1,
      finalReport: -1,
      draft: -1,
      question: -1,
    };

    const findBest = (matchers) => {
      for (const predicate of matchers) {
        const idx = normHeaders.findIndex((h, i) => !used.has(i) && predicate(h));
        if (idx !== -1) {
          used.add(idx);
          return idx;
        }
      }
      return -1;
    };

    // 1. Draft (detect before final report so it doesn't collide, though finalReport also excludes "下書き")
    mapping.draft = findBest([
      (h) => h.includes("下書き") || h.includes("draft"),
      (h) => h.includes("途中経過") || h.includes("メモ"),
    ]);

    // 2. Final Report ("最終レポート" / "最終リポート" priority, never containing "下書き")
    mapping.finalReport = findBest([
      (h) => (h.includes("最終レポート") || h.includes("最終リポート")) && !h.includes("下書き"),
      (h) => (h.includes("レポート") || h.includes("リポート")) && !h.includes("下書き") && !h.includes("質問") && !h.includes("コメント"),
      (h) => (h.includes("本文") || h.includes("提出内容") || h.includes("課題")) && !h.includes("下書き") && !h.includes("質問"),
    ]);

    // 3. Question
    mapping.question = findBest([
      (h) => h.includes("質問") || h.includes("疑問") || h.includes("q&a") || h.includes("question"),
      (h) => h.includes("聞きたいこと"),
    ]);

    // 4. Timestamp
    mapping.timestamp = findBest([
      (h) => h.includes("タイムスタンプ") || h.includes("timestamp"),
      (h) => h.includes("提出日時") || h.includes("送信日時") || h.includes("回答日時") || h.includes("日時") || h.includes("submitted"),
    ]);

    // 5. Student ID
    mapping.studentId = findBest([
      (h) => h.includes("学籍番号") || h.includes("学生番号") || h.includes("studentid"),
      (h) => h.includes("学籍") || h === "id" || h.includes("id番号"),
    ]);

    // 6. Name (exclude lecturer/course/file names)
    const isExcludedName = (h) =>
      h.includes("講師") || h.includes("教員") || h.includes("先生") || h.includes("講義") || h.includes("授業") || h.includes("ファイル") || h.includes("科目");
    mapping.name = findBest([
      (h) => !isExcludedName(h) && (h === "氏名" || h === "名前" || h === "お名前" || h === "フルネーム" || h === "name"),
      (h) => !isExcludedName(h) && (h.includes("氏名") || h.includes("名前") || h.includes("受講者") || h.includes("学生名")),
    ]);

    state.mapping = mapping;
    state.mappingSource = {};
    for (const field of MAPPING_FIELDS) {
      state.mappingSource[field.key] = mapping[field.key] !== -1 ? "auto" : "none";
    }
  }

  function renderFileSummary() {
    const hasData = state.headers.length > 0;
    el["dropzone"].classList.toggle("hidden", hasData);
    el["file-summary"].classList.toggle("hidden", !hasData);
    el["mapping-container"].classList.toggle("hidden", !hasData);

    if (!hasData) return;

    el["file-name"].textContent = state.file.name;
    const sizePart = state.file.size ? `・${formatFileSize(state.file.size)}` : "";
    el["file-details"].textContent = `${state.file.type}${sizePart}・全 ${state.rows.length} 行・${state.headers.length} 列`;

    const multiSheet = state.file.workbook && state.file.sheetNames.length > 1;
    el["sheet-picker-wrap"].classList.toggle("hidden", !multiSheet);
    if (multiSheet) {
      el["sheet-select"].innerHTML = "";
      for (const name of state.file.sheetNames) {
        const opt = document.createElement("option");
        opt.value = name;
        opt.textContent = name;
        opt.selected = name === state.file.selectedSheet;
        el["sheet-select"].appendChild(opt);
      }
    }
  }

  function getColumnSamplePreview(colIndex) {
    if (colIndex < 0) return "未割り当て";
    const samples = [];
    for (let i = 0; i < state.rows.length && samples.length < 2; i++) {
      const val = normalizeText(state.rows[i][colIndex]);
      if (val) {
        const truncated = val.length > 26 ? `${val.slice(0, 26)}…` : val;
        samples.push(truncated);
      }
    }
    return samples.length ? samples.join(" / ") : "（先頭付近のデータが空です）";
  }

  function renderMappingUI() {
    const grid = el["mapping-grid"];
    grid.innerHTML = "";

    if (state.headers.length === 0) return;

    const missingRequired = [];

    for (const field of MAPPING_FIELDS) {
      const selectedIdx = state.mapping[field.key];
      const source = state.mappingSource[field.key];
      const isMissing = field.required && selectedIdx === -1;
      if (isMissing) missingRequired.push(field.label);

      const card = document.createElement("div");
      card.className = `mapping-field${isMissing ? " is-missing" : ""}`;

      const head = document.createElement("div");
      head.className = "mapping-field-head";

      const label = document.createElement("label");
      label.className = "mapping-field-label";
      label.htmlFor = `map-select-${field.key}`;
      label.textContent = field.label;

      if (!field.required) {
        const optBadge = document.createElement("span");
        optBadge.className = "badge-mini badge-optional";
        optBadge.textContent = "任意";
        label.appendChild(optBadge);
      }

      const statusBadge = document.createElement("span");
      if (selectedIdx !== -1 && source === "auto") {
        statusBadge.className = "badge-mini badge-auto";
        statusBadge.textContent = "自動判定";
      } else if (selectedIdx !== -1 && source === "manual") {
        statusBadge.className = "badge-mini badge-manual";
        statusBadge.textContent = "手動設定";
      } else if (field.required) {
        statusBadge.className = "badge-mini badge-required";
        statusBadge.textContent = "要選択";
      }

      head.appendChild(label);
      if (statusBadge.textContent) head.appendChild(statusBadge);

      const select = document.createElement("select");
      select.id = `map-select-${field.key}`;
      select.className = "input-select";

      const noneOpt = document.createElement("option");
      noneOpt.value = "-1";
      noneOpt.textContent = field.required ? "— 列を選択してください —" : "— 使用しない —";
      noneOpt.selected = selectedIdx === -1;
      select.appendChild(noneOpt);

      state.headers.forEach((headerText, idx) => {
        const opt = document.createElement("option");
        opt.value = String(idx);
        opt.textContent = `${String.fromCharCode(65 + (idx % 26))}${idx >= 26 ? Math.floor(idx / 26) : ""}: ${headerText}`;
        opt.selected = selectedIdx === idx;
        select.appendChild(opt);
      });

      select.addEventListener("change", () => {
        const newIdx = parseInt(select.value, 10);
        state.mapping[field.key] = newIdx;
        state.mappingSource[field.key] = newIdx === -1 ? "none" : "manual";
        renderMappingUI();
        runPreprocessing();
        renderPreview();
        updateReadinessBar();
      });

      const sample = document.createElement("div");
      sample.className = "mapping-sample";
      const sampleLabel = document.createElement("strong");
      sampleLabel.textContent = "例: ";
      sample.appendChild(sampleLabel);
      sample.appendChild(document.createTextNode(getColumnSamplePreview(selectedIdx)));

      card.appendChild(head);
      card.appendChild(select);
      card.appendChild(sample);
      grid.appendChild(card);
    }

    if (missingRequired.length > 0) {
      setAlert(
        el["mapping-warnings"],
        `必須の列が未選択です: ${missingRequired.join("、")}。ドロップダウンから該当する列を選択してください。`,
        "warning"
      );
    } else {
      setAlert(el["mapping-warnings"], "");
    }
  }

  // ==========================================================================
  // Preprocessing Pipeline (Deduplication + Min Length Filter)
  // ==========================================================================

  function runPreprocessing() {
    if (state.rows.length === 0) {
      state.processed = { all: [], eligible: [], short: [], duplicate: [], rawTotal: 0 };
      return;
    }

    const { timestamp, studentId, name, finalReport, draft, question } = state.mapping;
    const records = state.rows.map((row, idx) => {
      const finalRaw = finalReport >= 0 ? normalizeText(row[finalReport]) : "";
      const draftRaw = draft >= 0 ? normalizeText(row[draft]) : "";
      const questionRaw = question >= 0 ? normalizeText(row[question]) : "";
      const timestampRaw = timestamp >= 0 ? normalizeText(row[timestamp]) : "";
      const studentIdRaw = studentId >= 0 ? normalizeText(row[studentId]) : "";
      const nameRaw = name >= 0 ? normalizeText(row[name]) : "";

      return {
        rowNumber: idx + 2, // 1-indexed spreadsheet row number (header = row 1)
        orderIndex: idx,
        timestampRaw,
        timestampMs: parseDateValue(timestampRaw),
        studentId: studentIdRaw,
        studentIdKey: normalizeStudentId(studentIdRaw),
        name: nameRaw,
        nameKey: normalizeName(nameRaw),
        finalReport: finalRaw,
        finalChars: countEffectiveChars(finalRaw),
        draft: draftRaw,
        draftChars: countEffectiveChars(draftRaw),
        question: questionRaw,
        status: "eligible", // "eligible" | "short" | "duplicate"
        reason: "",
      };
    });

    // Step 1: Deduplication using Union-Find (matches same studentId OR same name)
    if (state.settings.deduplicate && (studentId >= 0 || name >= 0)) {
      const parent = records.map((_, i) => i);
      const find = (x) => {
        while (parent[x] !== x) {
          parent[x] = parent[parent[x]];
          x = parent[x];
        }
        return x;
      };
      const union = (a, b) => {
        const ra = find(a);
        const rb = find(b);
        if (ra !== rb) parent[rb] = ra;
      };

      const idMap = new Map();
      const nameMap = new Map();

      records.forEach((rec, i) => {
        if (rec.studentIdKey) {
          if (idMap.has(rec.studentIdKey)) {
            union(i, idMap.get(rec.studentIdKey));
          } else {
            idMap.set(rec.studentIdKey, i);
          }
        }
        if (rec.nameKey) {
          if (nameMap.has(rec.nameKey)) {
            union(i, nameMap.get(rec.nameKey));
          } else {
            nameMap.set(rec.nameKey, i);
          }
        }
      });

      const groups = new Map();
      records.forEach((_, i) => {
        const root = find(i);
        if (!groups.has(root)) groups.set(root, []);
        groups.get(root).push(i);
      });

      for (const indices of groups.values()) {
        if (indices.length <= 1) continue;
        // Pick winner: longest finalReport -> newest timestamp -> later row
        let winnerIdx = indices[0];
        for (let k = 1; k < indices.length; k++) {
          const cur = records[indices[k]];
          const win = records[winnerIdx];
          if (cur.finalChars > win.finalChars) {
            winnerIdx = indices[k];
          } else if (cur.finalChars === win.finalChars) {
            const curHasTs = Number.isFinite(cur.timestampMs);
            const winHasTs = Number.isFinite(win.timestampMs);
            if (curHasTs && winHasTs && cur.timestampMs > win.timestampMs) {
              winnerIdx = indices[k];
            } else if (cur.orderIndex > win.orderIndex) {
              winnerIdx = indices[k];
            }
          }
        }

        const winner = records[winnerIdx];
        for (const idx of indices) {
          if (idx === winnerIdx) continue;
          const r = records[idx];
          r.status = "duplicate";
          const matchBasis =
            r.studentIdKey && winner.studentIdKey && r.studentIdKey === winner.studentIdKey
              ? `学籍番号「${r.studentId}」`
              : `氏名「${r.name}」`;
          r.reason = `${matchBasis}が同一のため重複除外。行 #${winner.rowNumber}（${winner.finalChars}文字）を採用しました。`;
        }
      }
    }

    // Step 2: Minimum character length filter on non-duplicate entries
    const minChars = state.settings.minChars;
    for (const rec of records) {
      if (rec.status !== "eligible") continue;
      if (minChars > 0 && rec.finalChars < minChars) {
        rec.status = "short";
        rec.reason = `最終レポートが最低文字数（${minChars}文字）未満のため事前除外されました（現在: ${rec.finalChars}文字）。`;
      }
    }

    state.processed = {
      all: records,
      eligible: records.filter((r) => r.status === "eligible"),
      short: records.filter((r) => r.status === "short"),
      duplicate: records.filter((r) => r.status === "duplicate"),
      rawTotal: records.length,
    };
  }

  // ==========================================================================
  // Preview Rendering
  // ==========================================================================

  function renderPreview() {
    const hasData = state.rows.length > 0;
    el["preview-empty"].classList.toggle("hidden", hasData);
    el["preview-content"].classList.toggle("hidden", !hasData);

    const modeLabel =
      state.settings.displayMode === "reading"
        ? "表示モード: 精読用（提出順・点数非表示）"
        : "表示モード: 検証用（点数・選出枠を表示）";
    el["preview-mode-badge"].textContent = modeLabel;

    if (!hasData) return;

    const { all, eligible, short, duplicate, rawTotal } = state.processed;

    el["metric-total"].textContent = rawTotal.toLocaleString();
    el["metric-deduped"].textContent = duplicate.length.toLocaleString();
    el["metric-short"].textContent = short.length.toLocaleString();
    el["metric-short-sub"].textContent =
      state.settings.minChars > 0 ? `${state.settings.minChars}文字未満` : "フィルター無効";
    el["metric-eligible"].textContent = eligible.length.toLocaleString();
    el["metric-eligible-sub"].textContent = `抽出上限 ${state.settings.targetCount}件`;

    el["tab-count-eligible"].textContent = eligible.length;
    el["tab-count-short"].textContent = short.length;
    el["tab-count-duplicate"].textContent = duplicate.length;
    el["tab-count-all"].textContent = all.length;

    const sourceList = state.processed[state.activeFilter] || eligible;
    const query = state.searchQuery.trim().toLowerCase();
    const filtered = query
      ? sourceList.filter(
          (r) =>
            r.studentId.toLowerCase().includes(query) ||
            r.name.toLowerCase().includes(query) ||
            r.finalReport.toLowerCase().includes(query) ||
            r.question.toLowerCase().includes(query)
        )
      : sourceList;

    // In reading mode, display chronologically by timestamp when available; otherwise file order
    const sorted = [...filtered].sort((a, b) => {
      if (Number.isFinite(a.timestampMs) && Number.isFinite(b.timestampMs)) {
        return a.timestampMs - b.timestampMs;
      }
      return a.orderIndex - b.orderIndex;
    });

    const MAX_PREVIEW_ROWS = 100;
    const visible = sorted.slice(0, MAX_PREVIEW_ROWS);
    const tbody = el["preview-tbody"];
    tbody.innerHTML = "";

    if (visible.length === 0) {
      const tr = document.createElement("tr");
      const td = document.createElement("td");
      td.colSpan = 7;
      td.className = "table-empty-cell";
      td.textContent = query
        ? "検索条件に一致するレポートはありません。"
        : "この区分に該当するレポートはありません。";
      tr.appendChild(td);
      tbody.appendChild(tr);
    } else {
      for (const rec of visible) {
        const tr = document.createElement("tr");
        if (rec.status !== "eligible") tr.classList.add("is-excluded");

        // Status
        const tdStatus = document.createElement("td");
        tdStatus.className = "col-status";
        const badge = document.createElement("span");
        if (rec.status === "eligible") {
          badge.className = "badge badge-eligible";
          badge.textContent = "対象";
        } else if (rec.status === "short") {
          badge.className = "badge badge-short";
          badge.textContent = "文字数未満";
        } else {
          badge.className = "badge badge-duplicate";
          badge.textContent = "重複除外";
        }
        tdStatus.appendChild(badge);

        // Date
        const tdDate = document.createElement("td");
        tdDate.className = "col-date";
        tdDate.textContent = formatShortDate(rec.timestampRaw);

        // Student ID
        const tdId = document.createElement("td");
        tdId.className = "col-id";
        tdId.textContent = rec.studentId || "—";

        // Name
        const tdName = document.createElement("td");
        tdName.className = "col-name";
        tdName.textContent = rec.name || "—";

        // Chars
        const tdChars = document.createElement("td");
        tdChars.className = "col-chars";
        tdChars.textContent = `${rec.finalChars}`;

        // Excerpt
        const tdExcerpt = document.createElement("td");
        tdExcerpt.className = "col-excerpt";
        const spanEx = document.createElement("span");
        spanEx.className = "excerpt-text";
        spanEx.textContent = rec.finalReport || "（本文なし）";
        tdExcerpt.appendChild(spanEx);

        // Flags
        const tdFlags = document.createElement("td");
        tdFlags.className = "col-flags";
        if (rec.draftChars > 0) {
          const f = document.createElement("span");
          f.className = "flag-tag";
          f.textContent = "下書き";
          tdFlags.appendChild(f);
        }
        if (rec.question) {
          const f = document.createElement("span");
          f.className = "flag-tag";
          f.textContent = "質問";
          tdFlags.appendChild(f);
        }
        if (!rec.draftChars && !rec.question) {
          tdFlags.textContent = "—";
        }

        tr.appendChild(tdStatus);
        tr.appendChild(tdDate);
        tr.appendChild(tdId);
        tr.appendChild(tdName);
        tr.appendChild(tdChars);
        tr.appendChild(tdExcerpt);
        tr.appendChild(tdFlags);

        tr.addEventListener("click", () => openDetailModal(rec));
        tbody.appendChild(tr);
      }
    }

    if (sorted.length > MAX_PREVIEW_ROWS) {
      el["table-foot-note"].textContent = `全 ${sorted.length} 件中、先頭 ${MAX_PREVIEW_ROWS} 件を表示しています（検索で絞り込めます）。`;
    } else {
      el["table-foot-note"].textContent = `表示中: ${sorted.length} 件（クリックで全文を確認）`;
    }
  }

  function openDetailModal(rec, evalItem = null, hideScores = false) {
    el["detail-row-index"].textContent = `行 #${rec.rowNumber}`;
    const badge = el["detail-status-badge"];
    const evalSection = el["detail-eval-section"];

    if (evalItem && !hideScores) {
      if (evalItem.selected) {
        badge.className = `badge ${TRACK_META[evalItem.track]?.badgeClass || "badge-eligible"}`;
        badge.textContent = TRACK_META[evalItem.track]?.label || "最終選出";
      } else if (evalItem.passed) {
        badge.className = "badge badge-track-reserve";
        badge.textContent = "合格・未選出";
      } else {
        badge.className = "badge badge-track-rejected";
        badge.textContent = "AI評価で除外";
      }

      // Render score bars
      evalSection.classList.remove("hidden");
      el["detail-eval-total"].textContent = `${evalItem.total.toFixed(1)} / 35.0`;
      const barsWrap = el["detail-score-bars"];
      barsWrap.innerHTML = "";
      for (const dim of SCORE_DIMENSIONS) {
        const val = evalItem.scores[dim.key];
        const isLow = dim.gateMin !== null && val < dim.gateMin;
        const row = document.createElement("div");
        row.className = "score-bar-row";

        const label = document.createElement("div");
        label.className = "score-bar-label";
        const nameSpan = document.createElement("span");
        nameSpan.textContent = `${dim.key.toUpperCase()} ${dim.label}`;
        const valStrong = document.createElement("strong");
        valStrong.textContent = val.toFixed(1);
        label.appendChild(nameSpan);
        label.appendChild(valStrong);

        const track = document.createElement("div");
        track.className = "score-bar-track";
        const fill = document.createElement("div");
        fill.className = `score-bar-fill${isLow ? " is-low" : ""}`;
        fill.style.width = `${Math.min(100, Math.max(0, (val / 5) * 100))}%`;
        track.appendChild(fill);

        row.appendChild(label);
        row.appendChild(track);
        barsWrap.appendChild(row);
      }
    } else {
      evalSection.classList.add("hidden");
      if (evalItem && hideScores) {
        badge.className = "badge badge-eligible";
        badge.textContent = "選出レポート";
      } else if (rec.status === "eligible") {
        badge.className = "badge badge-eligible";
        badge.textContent = "選出対象";
      } else if (rec.status === "short") {
        badge.className = "badge badge-short";
        badge.textContent = "文字数未満で除外";
      } else {
        badge.className = "badge badge-duplicate";
        badge.textContent = "重複で除外";
      }
    }

    const titleName = rec.name || "氏名未記入";
    const idLabel = rec.studentId ? `（${rec.studentId}）` : "";
    el["detail-modal-title"].textContent = `${titleName}${idLabel}`;
    el["detail-modal-subtitle"].textContent = `提出日時: ${rec.timestampRaw || "記録なし"}`;

    if (evalItem && !hideScores && !evalItem.passed) {
      setAlert(
        el["detail-reason-box"],
        `除外理由: ${evalItem.rejectionReasons.join(" / ")}`,
        "error"
      );
    } else if (evalItem && !hideScores && evalItem.selected) {
      const trackInfo = formatTrackLabel(evalItem);
      setAlert(
        el["detail-reason-box"],
        `選出トラック: ${trackInfo}（合計 ${evalItem.total.toFixed(1)}点）`,
        "success"
      );
    } else if (rec.reason) {
      setAlert(el["detail-reason-box"], rec.reason, rec.status === "short" ? "warning" : "success");
      if (rec.status === "duplicate") {
        el["detail-reason-box"].className = "alert alert-warning";
      }
    } else {
      setAlert(el["detail-reason-box"], "");
    }

    el["detail-final-chars"].textContent = `${rec.finalChars} 文字`;
    el["detail-final-text"].textContent = rec.finalReport || "（本文がありません）";

    const hasDraft = Boolean(rec.draft && rec.draft.trim());
    const isIdentical = hasDraft && isSameTextIgnoreWhitespace(rec.draft, rec.finalReport);
    el["detail-draft-section"].classList.remove("hidden");
    el["detail-draft-chars"].textContent = hasDraft ? `${rec.draftChars} 文字` : "未記入";
    el["detail-draft-text"].innerHTML = "";
    el["detail-draft-text"].classList.toggle("is-empty", !hasDraft);
    if (!hasDraft) {
      el["detail-draft-text"].textContent = "（下書き未記入）";
    } else {
      if (isIdentical) {
        const warn = document.createElement("div");
        warn.className = "badge-identical";
        warn.textContent = "※最終リポートと同一文章";
        el["detail-draft-text"].appendChild(warn);
        el["detail-draft-text"].appendChild(document.createElement("br"));
      }
      el["detail-draft-text"].appendChild(document.createTextNode(rec.draft));
    }

    const hasQuestion = Boolean(rec.question);
    el["detail-question-section"].classList.toggle("hidden", !hasQuestion);
    if (hasQuestion) {
      el["detail-question-text"].textContent = rec.question;
    }

    // Adoption checkbox inside modal when viewing an evaluated report
    const adoptFooter = el["detail-adopt-footer"];
    const adoptCb = el["detail-adopt-checkbox"];
    if (evalItem && evalItem.passed) {
      adoptFooter.classList.remove("hidden");
      adoptCb.checked = state.eval.adoptedIds.has(rec.rowNumber);
      adoptCb.onchange = () => {
        toggleAdoption(rec.rowNumber, adoptCb.checked);
      };
    } else {
      adoptFooter.classList.add("hidden");
      adoptCb.onchange = null;
    }

    el["detail-modal"].classList.remove("hidden");
  }

  function closeDetailModal() {
    el["detail-modal"].classList.add("hidden");
  }

  // ==========================================================================
  // Readiness Summary (Step 1 -> Step 2 Run)
  // ==========================================================================

  function updateReadinessBar() {
    const hasKey = Boolean(state.apiKey.trim());
    const hasFile = state.rows.length > 0;
    const mappingOk =
      state.mapping.studentId >= 0 &&
      state.mapping.name >= 0 &&
      state.mapping.finalReport >= 0;
    const eligibleCount = state.processed.eligible.length;

    const btn = el["run-eval-btn"];
    const btnLabel = el["run-eval-btn-label"];
    const title = el["ready-summary-title"];
    const desc = el["ready-summary-desc"];

    if (state.eval.isRunning) {
      btn.disabled = true;
      btnLabel.textContent = "AI評価を実行中...";
      return;
    }

    if (!hasFile) {
      title.textContent = "準備状況: レポートデータ未読み込み";
      desc.textContent = "CSV または Excel ファイルを読み込むと、自動マッピングと事前抽出が開始されます。";
      btnLabel.textContent = "AI自動選出を実行";
      btn.disabled = true;
      return;
    }

    if (!mappingOk) {
      title.textContent = "準備状況: 列マッピングを確認してください";
      desc.textContent = "学籍番号・氏名・最終レポートの列を選択してください。";
      btnLabel.textContent = "AI自動選出を実行";
      btn.disabled = true;
      return;
    }

    if (eligibleCount === 0) {
      title.textContent = "準備状況: 対象レポートが0件です";
      desc.textContent = "最低文字数フィルターを緩めるか、最終レポートの列マッピングを確認してください。";
      btnLabel.textContent = "AI自動選出を実行";
      btn.disabled = true;
      return;
    }

    if (!hasKey) {
      title.textContent = `事前処理完了（対象 ${eligibleCount}件）— APIキー未設定`;
      desc.textContent = "「API設定」から Gemini APIキーを保存すると実行できます。";
      btnLabel.textContent = "APIキーを設定して実行";
      btn.disabled = false;
      return;
    }

    const batchCount = Math.ceil(eligibleCount / BATCH_SIZE);
    title.textContent = `実行準備完了: AI評価対象 ${eligibleCount}件（${batchCount}バッチ / 抽出上限 ${state.settings.targetCount}件）`;
    const themeInfo = state.settings.themeKeyword.trim()
      ? `テーマ「${state.settings.themeKeyword.trim()}」`
      : "テーマ自動特定";
    desc.textContent = `モデル: ${state.modelName.trim() || "自動選択（実行時に最適なモデルを取得）"} ／ ${themeInfo} ／ ${
      state.settings.displayMode === "reading" ? "精読用" : "検証用"
    }`;
    btnLabel.textContent = state.eval.items.length > 0 ? "AI自動選出を再実行" : "AI自動選出を実行";
    btn.disabled = false;
  }

  // ==========================================================================
  // Sample Data Generator (for immediate Step 1 verification)
  // ==========================================================================

  function loadSampleData() {
    const sampleHeaders = [
      "タイムスタンプ",
      "学籍番号",
      "氏名",
      "下書き（メモ）",
      "最終レポート（400字以上）",
      "講師への質問",
    ];

    const sampleRows = [
      [
        "2026/12/20 14:05:12",
        "24A1001",
        "佐藤 蓮",
        "構成メモ：生成AIの教育利用、メリットと課題、評価方法の転換。",
        "本日の講義「生成AIと大学教育の未来」を受講し、大学におけるレポート課題のあり方を根本から問い直す必要があると感じた。従来は知識を整理して文章化する能力が評価の中心であったが、生成AIが瞬時に構造化された文章を出力できる現在、教員が問うべきは「どの問いを立て、自らの経験や一次資料とどう結びつけて検証するか」という思考のプロセスである。特に講義で紹介された「AIとの対話履歴を付録として提出させ、批判的に修正した根拠を論述させる」という実践例は、禁止一辺倒の対策よりもはるかに建設的で学生の主体性を育むと感じた。一方で、AIへの過度な依存が初年次学生の基礎的な読解力や文章構成力の習得を阻害するリスクも無視できない。したがって、低年次では手書きや対面ディスカッションを併用して思考の土台を鍛え、高年次ではAIを思考の拡張ツールとして使いこなす段階的なカリキュラム設計が重要であると考える。私自身も今後の課題では、まず一次資料を読み込んで自分の立場を言語化したうえで、論点の抜け漏れを点検する補助として活用していきたい。",
        "評価ルーブリックを学生に事前共有する際、AI利用の許容範囲をどこまで具体的に書くのが効果的でしょうか？",
      ],
      [
        "2026/12/20 14:12:40",
        "24A1002",
        "高橋 美咲",
        "",
        "非常に勉強になりました。AIは便利ですが、使い方に気をつけたいと思います。",
        "",
      ],
      [
        "2026/12/20 14:18:05",
        "24A1003",
        "伊藤 健太",
        "地方自治体の事例をメモ。窓口業務と福祉分野。",
        "今日の講義で印象的だったのは、生成AIの導入が単なる業務効率化にとどまらず、専門職の役割そのものを再定義しているという指摘である。講義の後半で議論された医療・福祉・法務などの対人支援領域では、定型文書の作成や情報検索に費やしていた時間を削減することで、本来の核である「相手との対話」や「文脈に応じた判断」に資源を戻せる可能性が示された。しかし同時に、AIが提示する最も確からしい回答に人間が引きずられるオートメーション・バイアスの危険性も指摘されており、特に責任の所在が重大な領域では人間の最終判断を担保する仕組みが不可欠である。私は以前アルバイト先の事務作業で要約ツールを試した際、一見もっともらしい文章の中に重要な日付の誤りを見逃しかけた経験がある。この実体験からも、AIの出力を鵜呑みにせず一次情報と照合するリテラシー教育を社会全体で進めるべきだと強く思った。今後は効率化の指標だけでなく、判断の透明性や説明責任をどう評価するかも重要な研究テーマになると感じる。",
        "自治体における生成AI導入で、住民からの信頼を得るための情報公開の方法について教えてください。",
      ],
      [
        "2026/12/20 14:25:19",
        "24A1001",
        "佐藤蓮",
        "追記版を下書き",
        "誤送信のため短いです。後ほど提出し直します。",
        "",
      ],
      [
        "2026/12/20 14:33:50",
        "24A1004",
        "渡辺 結衣",
        "著作権と学習データの論点を整理。",
        "講義を通じて、生成AIを巡る最大の倫理的課題の一つが「学習データの透明性とクリエイターへの還元」であることを深く理解した。現在の基盤モデルの多くはインターネット上の膨大なテキストや画像を学習しているが、制作者の意図しない形でスタイルや知識が再利用されることに対する不公平感は根強い。講義では法制度による規制の難しさに加え、オプトアウトの仕組みや利用実績に応じた報酬分配モデルの試みが紹介された。技術革新の速度に法整備が追いつかない現状においては、プラットフォーム企業任せにするのではなく、利用者側も出典の確認や権利意識を持つことが重要である。また、大学という知の生産・共有の場においてこそ、引用ルールをアップデートし、AI生成物と人間の独創的貢献の境界を丁寧に議論し続ける意義がある。今後は自分の専門分野であるデザイン領域でも、制作過程の記録を残すワークフローを意識して取り入れていきたい。あわせて、制作者側の視点から公正な利用ガイドラインの策定にも関心を持って追っていきたい。",
        "オプトイン方式とオプトアウト方式の国際的な議論の現状について、参考文献があれば知りたいです。",
      ],
      [
        "2026/12/20 14:41:02",
        "24A1005",
        "山本 大輝",
        "",
        "本日の講義「生成AIと大学教育の未来」では、AIを「答えを出す機械」としてではなく「問いを磨く壁打ち相手」として位置づける視点が非常に新鮮であった。普段の学習を振り返ると、レポートの構成に迷った際に思考停止してAIに結論まで求めてしまう場面があったと反省している。講義内で実践された「まず自分の仮説を3行で書き、その反論をAIに挙げさせる」というワークでは、自分では気づかなかった前提の曖昧さが露呈し、結果として議論の深みが格段に増した。この経験から、AIの活用価値は出力の正確さそのものよりも、人間の思考の盲点を照らし出す機能にあるのではないかと考えた。一方で、反論を自動で生成させることに慣れすぎると、他者との実際の対話で生じる摩擦や感情の機微に向き合う力が弱まる懸念もある。AIとの対話で仮説を鍛えたうえで、最終的にはゼミや講義での人間同士の議論へ持ち込むという循環を意識していきたい。こうした主体的な活用法を身につけることで、技術の変化に振り回されない学び方を確立したい。",
        "",
      ],
      [
        "2026/12/20 14:50:11",
        "24A1006",
        "中村 さくら",
        "",
        "講義の内容は興味深かった。特にAIと人間の協働についての話が心に残った。もう少し具体例があると良かったと思う。",
        "",
      ],
      [
        "2026/12/20 14:58:27",
        "24A1007",
        "小林 翔太",
        "最初の送信",
        "講義で学んだ大規模言語モデルの限界について考察した。特にハルシネーションが起きる仕組みを確率的な次トークン予測という観点から説明された点が分かりやすかった。",
        "",
      ],
      [
        "2026/12/20 15:10:44",
        "24A1007",
        "小林 翔太",
        "書き直し版",
        "講義で学んだ大規模言語モデルの限界、とりわけハルシネーションが発生する構造的な理由について整理したい。言語モデルは事実データベースを検索しているのではなく、文脈から統計的に最も確からしい次のトークンを予測し続ける仕組みであるため、「知らないことを知らないと答える」よりも「もっともらしい続きを生成する」性質を本質的に持っている。この点を理解していなければ、流暢な日本語で書かれた誤情報をそのまま引用してしまう危険が高い。講義で紹介されたRAG（検索拡張生成）は、外部の信頼できる文書を参照させることでこの弱点を大幅に軽減するアプローチだが、検索元となる資料の質が低ければ結局誤った結論が導かれる点には注意が必要だ。したがって技術的な改善と並行して、利用者自身が複数の一次資料を横断的に検証する姿勢を保ち続けることこそが、AI時代におけるリテラシーの中核であると感じた。次回は実際にRAGを用いた文献調査の事例をさらに詳しく学びたい。",
        "RAGを使う場合でも誤引用を防ぐためのチェック手順があれば教えてください。",
      ],
    ];

    applyParsedTable([sampleHeaders, ...sampleRows], {
      name: "サンプル講義レポート_第10回.csv",
      type: "CSV（サンプル）",
      size: 0,
      workbook: null,
      sheetNames: [],
      selectedSheet: "",
    });
    showToast("サンプルデータ（9件・重複2組・文字数未満2件）を読み込みました");
  }

  // ==========================================================================
  // Event Binding
  // ==========================================================================

  function syncSettingsToUI() {
    el["setting-target-count"].value = state.settings.targetCount;
    el["setting-min-chars"].value = state.settings.minChars;
    el["setting-theme-keyword"].value = state.settings.themeKeyword;
    el["setting-dedup"].checked = state.settings.deduplicate;
    const modeRadio = document.querySelector(
      `input[name="displayMode"][value="${state.settings.displayMode}"]`
    );
    if (modeRadio) modeRadio.checked = true;
  }

  function bindEvents() {
    // API Modal
    el["open-api-settings-btn"].addEventListener("click", () => openApiModal({ onboarding: false }));
    el["close-api-modal-btn"].addEventListener("click", closeApiModal);
    el["skip-api-modal-btn"].addEventListener("click", closeApiModal);
    el["api-settings-form"].addEventListener("submit", handleSaveApiSettings);
    el["delete-api-key-btn"].addEventListener("click", handleDeleteApiKey);
    el["toggle-key-visibility-btn"].addEventListener("click", toggleKeyVisibility);

    el["api-modal"].addEventListener("click", (e) => {
      if (e.target === el["api-modal"]) closeApiModal();
    });

    document.querySelectorAll(".chip[data-model]").forEach((chip) => {
      chip.addEventListener("click", () => {
        el["model-name-input"].value = chip.dataset.model;
        el["model-name-input"].focus();
      });
    });

    // Detail Modal
    el["close-detail-modal-btn"].addEventListener("click", closeDetailModal);
    el["detail-modal"].addEventListener("click", (e) => {
      if (e.target === el["detail-modal"]) closeDetailModal();
    });

    // Escape key closes modals
    document.addEventListener("keydown", (e) => {
      if (e.key === "Escape") {
        if (!el["detail-modal"].classList.contains("hidden")) closeDetailModal();
        else if (!el["api-modal"].classList.contains("hidden")) closeApiModal();
      }
    });

    // File Dropzone & Selection
    const dz = el["dropzone"];
    dz.addEventListener("click", () => el["file-input"].click());
    dz.addEventListener("keydown", (e) => {
      if (e.key === "Enter" || e.key === " ") {
        e.preventDefault();
        el["file-input"].click();
      }
    });
    dz.addEventListener("dragover", (e) => {
      e.preventDefault();
      dz.classList.add("is-dragover");
    });
    dz.addEventListener("dragleave", () => dz.classList.remove("is-dragover"));
    dz.addEventListener("drop", (e) => {
      e.preventDefault();
      dz.classList.remove("is-dragover");
      const file = e.dataTransfer && e.dataTransfer.files && e.dataTransfer.files[0];
      if (file) handleFileSelected(file);
    });

    el["file-input"].addEventListener("change", (e) => {
      const file = e.target.files && e.target.files[0];
      if (file) handleFileSelected(file);
    });

    el["replace-file-btn"].addEventListener("click", () => el["file-input"].click());
    el["clear-file-btn"].addEventListener("click", clearLoadedFile);
    el["load-sample-btn"].addEventListener("click", loadSampleData);

    el["sheet-select"].addEventListener("change", () => {
      if (!state.file.workbook) return;
      const sheetName = el["sheet-select"].value;
      const table = sheetToTable(state.file.workbook, sheetName);
      applyParsedTable(table, {
        ...state.file,
        selectedSheet: sheetName,
      });
    });

    el["auto-remap-btn"].addEventListener("click", () => {
      autoMapColumns();
      renderMappingUI();
      runPreprocessing();
      renderPreview();
      updateReadinessBar();
      showToast("ヘッダーから列マッピングを再判定しました");
    });

    // Settings
    el["setting-target-count"].addEventListener("input", () => {
      state.settings.targetCount = clampInt(
        el["setting-target-count"].value,
        1,
        1000,
        DEFAULT_SETTINGS.targetCount
      );
      saveSettings();
      renderPreview();
      updateReadinessBar();
    });

    el["setting-min-chars"].addEventListener("input", () => {
      state.settings.minChars = clampInt(
        el["setting-min-chars"].value,
        0,
        10000,
        DEFAULT_SETTINGS.minChars
      );
      saveSettings();
      runPreprocessing();
      renderPreview();
      updateReadinessBar();
    });

    el["setting-theme-keyword"].addEventListener("input", () => {
      state.settings.themeKeyword = el["setting-theme-keyword"].value;
      saveSettings();
      updateReadinessBar();
    });

    el["setting-dedup"].addEventListener("change", () => {
      state.settings.deduplicate = el["setting-dedup"].checked;
      saveSettings();
      runPreprocessing();
      renderPreview();
      updateReadinessBar();
    });

    document.querySelectorAll('input[name="displayMode"]').forEach((radio) => {
      radio.addEventListener("change", () => {
        if (!radio.checked) return;
        state.settings.displayMode = radio.value === "verification" ? "verification" : "reading";
        saveSettings();
        renderPreview();
        updateReadinessBar();
        if (state.eval.items.length > 0) renderEvaluationResults();
      });
    });

    // Preview Filter Tabs & Search (scoped to #preview-content)
    document.querySelectorAll("#preview-content .filter-tab").forEach((tab) => {
      tab.addEventListener("click", () => {
        document.querySelectorAll("#preview-content .filter-tab").forEach((t) => {
          t.classList.remove("is-active");
          t.setAttribute("aria-selected", "false");
        });
        tab.classList.add("is-active");
        tab.setAttribute("aria-selected", "true");
        state.activeFilter = tab.dataset.filter;
        renderPreview();
      });
    });

    el["table-search"].addEventListener("input", () => {
      state.searchQuery = el["table-search"].value;
      renderPreview();
    });

    // Run AI Evaluation button
    el["run-eval-btn"].addEventListener("click", () => {
      if (!state.apiKey.trim()) {
        openApiModal({ onboarding: false });
        return;
      }
      runEvaluation();
    });

    el["cancel-eval-btn"].addEventListener("click", () => {
      if (state.eval.abortController) {
        state.eval.abortController.abort();
      }
    });

    // Result display mode toggle
    [el["result-mode-reading"], el["result-mode-verification"]].forEach((btn) => {
      btn.addEventListener("click", () => {
        const mode = btn.dataset.resultMode === "verification" ? "verification" : "reading";
        state.settings.displayMode = mode;
        const radio = document.querySelector(`input[name="displayMode"][value="${mode}"]`);
        if (radio) radio.checked = true;
        saveSettings();
        renderPreview();
        updateReadinessBar();
        renderEvaluationResults();
      });
    });

    // Result view mode toggle (cards / table)
    [el["result-view-cards"], el["result-view-table"]].forEach((btn) => {
      btn.addEventListener("click", () => {
        state.eval.viewMode = btn.dataset.resultView === "table" ? "table" : "cards";
        renderEvaluationResults();
      });
    });

    el["clear-adoption-btn"].addEventListener("click", () => {
      state.eval.adoptedIds.clear();
      updateAdoptionUI();
      renderEvaluationResults();
      showToast("採用チェックをクリアしました");
    });

    // Result filter tabs & search
    document.querySelectorAll("#result-filter-tabs .filter-tab").forEach((tab) => {
      tab.addEventListener("click", () => {
        document.querySelectorAll("#result-filter-tabs .filter-tab").forEach((t) => {
          t.classList.remove("is-active");
          t.setAttribute("aria-selected", "false");
        });
        tab.classList.add("is-active");
        tab.setAttribute("aria-selected", "true");
        state.eval.filter = tab.dataset.resFilter;
        renderEvaluationResults();
      });
    });

    el["result-search"].addEventListener("input", () => {
      state.eval.search = el["result-search"].value;
      renderEvaluationResults();
    });

    el["copy-slides-btn"].addEventListener("click", copySlidesText);
    el["export-csv-btn"].addEventListener("click", exportResultsCsv);
  }

  // ==========================================================================
  // Step 3 Helpers: Comparison, Track Rank Label & Adoption State
  // ==========================================================================

  function isSameTextIgnoreWhitespace(a, b) {
    const na = String(a || "").replace(/[\s　\r\n\t]+/g, "");
    const nb = String(b || "").replace(/[\s　\r\n\t]+/g, "");
    return na.length > 0 && na === nb;
  }

  function formatTrackLabel(item) {
    if (!item || !item.selected) return "";
    if (item.track === "overall") return "総合上位";
    if (item.track === "fill") return "合格補充";
    const meta = TRACK_META[item.track];
    if (!meta) return "";
    const rankPart = item.trackRank ? `${item.trackRank}位` : "";
    const scoreVal = item.scores?.[item.track];
    const scorePart = typeof scoreVal === "number" ? `(${scoreVal.toFixed(1)})` : "";
    return `${meta.label}${rankPart}${scorePart}`;
  }

  function updateAdoptionUI() {
    const count = state.eval.adoptedIds.size;
    const counter = el["adoption-counter"];
    counter.innerHTML = "";
    counter.appendChild(document.createTextNode("選択中："));
    const num = document.createElement("strong");
    num.textContent = String(count);
    counter.appendChild(num);
    counter.appendChild(document.createTextNode(" / 10件"));

    el["clear-adoption-btn"].classList.toggle("hidden", count === 0);
    el["res-tab-adopted"].textContent = String(count);
  }

  function toggleAdoption(rowNumber, isChecked) {
    if (isChecked) {
      state.eval.adoptedIds.add(rowNumber);
    } else {
      state.eval.adoptedIds.delete(rowNumber);
    }
    updateAdoptionUI();
    renderEvaluationResults();
  }

  // ==========================================================================
  // Step 2: Gemini API Evaluation & Multi-Track Selection Engine
  // ==========================================================================

  function buildThemeSamples(eligibleRecords) {
    if (eligibleRecords.length === 0) return [];
    const count = Math.min(THEME_SAMPLE_LIMIT, eligibleRecords.length);
    const step = eligibleRecords.length / count;
    const samples = [];
    for (let i = 0; i < count; i++) {
      const idx = Math.min(eligibleRecords.length - 1, Math.floor(i * step));
      const rec = eligibleRecords[idx];
      const snippet = rec.finalReport.replace(/\s+/g, " ").slice(0, THEME_SAMPLE_CHARS);
      samples.push({ sampleNo: i + 1, snippet });
    }
    return samples;
  }

  function buildEvaluationPrompt(batchPayload, themeSamples, themeKeyword) {
    const sampleBlock = themeSamples
      .map((s) => `- サンプル${s.sampleNo}: ${s.snippet}`)
      .join("\n");

    const themeSection = themeKeyword.trim()
      ? `【指定された講義テーマ・講師名】\n${themeKeyword.trim()}\n\n【今回の講義テーマを特定するためのサンプル（最大6件・各冒頭200文字）】\n${sampleBlock}`
      : `【今回の講義テーマを特定するためのサンプル（最大6件・各冒頭200文字）】\n${sampleBlock}\n（※手入力のテーマ指定はありません。上記サンプルの多数決から今回の講義テーマを特定してください。）`;

    return `あなたは大学講義のレポート評価・選抜を担当する厳密で公平な採点者です。
以下の講義テーマ情報と評価基準に基づき、JSON配列で与えられる各レポート（id, text, draft）を個別に採点してください。

${themeSection}

【除外フラグ判定ルール】
1. offTopic（bool）
   - 大多数のレポートや指定テーマと全く異なる別回の授業・別科目のレポートであれば true。
   - true の場合、s1 は 10 以下にすること。
2. noOpinion（bool）
   - 講義資料をAIに要約させただけで自身の見解・実体験・独自考察がないレポート（例：下書きが空欄・短文メモなのに最終本文だけ無機質な要約＋「多角的な視点の重要性を学んだ」等の定型文で終わっているケース等）であれば true。
   - true の場合、s2 は 25 以下にすること。

【7項目の採点ルール（各項目 0〜50 の整数）】
- 5や10の倍数の連続使用を禁止し、1の位まで細かく差をつけること（例: 42, 37, 29, 44 のように自然に散らす）。
- ハロー効果を禁止し、各項目を独立に採点すること（ある項目が高くても他を高く引き上げない）。
  - s1: 情報の理解度（講義要点の把握と再現性）
  - s2: 内省・定着（自己言語化・自身の見解の深さ）
  - s3: 経験の接続（実体験との紐付け）
  - s4: 論理性（因果関係の筋道）
  - s5: 発展・行動（将来への転用と問い）
  - s6: 伝達力（文章構成・可読性）
  - s7: 独自の切り口・生々しい本音（きれいごとではない人間くさい葛藤や癖）

【出力JSON形式】
説明文やマークダウンは含めず、入力と同じ件数・同じ id のJSON配列のみを返してください。
[{"id": 0, "offTopic": false, "noOpinion": false, "s1": 42, "s2": 44, "s3": 31, "s4": 39, "s5": 27, "s6": 41, "s7": 34}]

【採点対象レポート】
${JSON.stringify(batchPayload)}`;
  }

  function sleepWithAbort(ms, signal) {
    return new Promise((resolve, reject) => {
      if (signal?.aborted) {
        reject(new DOMException("Aborted", "AbortError"));
        return;
      }
      const timer = setTimeout(() => {
        if (signal) signal.removeEventListener("abort", onAbort);
        resolve();
      }, ms);
      function onAbort() {
        clearTimeout(timer);
        reject(new DOMException("Aborted", "AbortError"));
      }
      if (signal) signal.addEventListener("abort", onAbort, { once: true });
    });
  }

  function parseGeminiJsonResponse(rawText) {
    let cleaned = String(rawText || "").trim();
    cleaned = cleaned.replace(/^```(?:json)?\s*/i, "").replace(/\s*```$/i, "").trim();

    let parsed;
    try {
      parsed = JSON.parse(cleaned);
    } catch {
      const start = cleaned.indexOf("[");
      const end = cleaned.lastIndexOf("]");
      if (start !== -1 && end > start) {
        parsed = JSON.parse(cleaned.slice(start, end + 1));
      } else {
        throw new Error("Gemini APIの応答をJSON配列として解析できませんでした。");
      }
    }

    if (!Array.isArray(parsed)) {
      throw new Error("Gemini APIの応答形式が不正です（配列が期待されました）。");
    }
    return parsed;
  }

  async function callGeminiBatch({ model, apiKey, prompt, signal, onRetry }) {
    const endpoint = `https://generativelanguage.googleapis.com/v1beta/models/${encodeURIComponent(
      model
    )}:generateContent?key=${encodeURIComponent(apiKey)}`;

    const body = {
      contents: [{ role: "user", parts: [{ text: prompt }] }],
      generationConfig: {
        responseMimeType: "application/json",
        temperature: 0.2,
      },
    };

    const retryableStatuses = new Set([429, 500, 503]);

    for (let attempt = 0; attempt <= MAX_RETRIES; attempt++) {
      let response;
      try {
        response = await fetch(endpoint, {
          method: "POST",
          headers: { "Content-Type": "application/json" },
          body: JSON.stringify(body),
          signal,
        });
      } catch (err) {
        if (err.name === "AbortError") throw err;
        if (attempt < MAX_RETRIES) {
          const waitMs = RETRY_BASE_DELAY_MS * (attempt + 1);
          if (onRetry) onRetry({ attempt: attempt + 1, waitSec: waitMs / 1000, reason: "通信エラー" });
          await sleepWithAbort(waitMs, signal);
          continue;
        }
        throw new Error(`通信エラーが連続したため中断しました: ${err.message}`);
      }

      if (!response.ok) {
        if (retryableStatuses.has(response.status) && attempt < MAX_RETRIES) {
          const waitMs = RETRY_BASE_DELAY_MS * (attempt + 1);
          if (onRetry) {
            onRetry({
              attempt: attempt + 1,
              waitSec: waitMs / 1000,
              reason: `HTTP ${response.status}`,
            });
          }
          await sleepWithAbort(waitMs, signal);
          continue;
        }
        let errDetail = "";
        try {
          const errJson = await response.json();
          errDetail = errJson?.error?.message || "";
        } catch {
          // Ignore parse failure
        }
        throw new Error(
          `Gemini APIエラー（HTTP ${response.status}）${errDetail ? `: ${errDetail}` : ""}`
        );
      }

      const data = await response.json();
      const candidateText = data?.candidates?.[0]?.content?.parts?.[0]?.text;
      if (!candidateText) {
        throw new Error("Gemini APIから空のレスポンスが返されました（安全フィルターまたは上限の可能性があります）。");
      }
      return parseGeminiJsonResponse(candidateText);
    }

    throw new Error("最大リトライ回数を超えました。");
  }

  function toScale5(rawScore) {
    const num = Number(rawScore);
    const clamped = Number.isFinite(num) ? Math.min(50, Math.max(0, Math.round(num))) : 0;
    return Math.round(clamped) / 10; // Exact 0.0 - 5.0 with 1 decimal place
  }

  function round1(value) {
    return Math.round(value * 10) / 10;
  }

  function evaluateAndGate(record, rawResult) {
    const offTopic = Boolean(rawResult?.offTopic);
    const noOpinion = Boolean(rawResult?.noOpinion);

    const scores = {
      s1: toScale5(rawResult?.s1),
      s2: toScale5(rawResult?.s2),
      s3: toScale5(rawResult?.s3),
      s4: toScale5(rawResult?.s4),
      s5: toScale5(rawResult?.s5),
      s6: toScale5(rawResult?.s6),
      s7: toScale5(rawResult?.s7),
    };

    const total = round1(
      scores.s1 + scores.s2 + scores.s3 + scores.s4 + scores.s5 + scores.s6 + scores.s7
    );

    // Gatekeeper rule: !offTopic && !noOpinion && s1 >= 2.0 && s2 >= 3.0 && s4 >= 2.8 && s6 >= 2.8
    const rejectionReasons = [];
    if (offTopic) rejectionReasons.push("テーマ外（別回・別科目の疑い）");
    if (noOpinion) rejectionReasons.push("自身の見解なし（AI要約疑い）");
    if (scores.s1 < 2.0) rejectionReasons.push(`s1理解不足(${scores.s1.toFixed(1)} < 2.0)`);
    if (scores.s2 < 3.0) rejectionReasons.push(`s2内省不足(${scores.s2.toFixed(1)} < 3.0)`);
    if (scores.s4 < 2.8) rejectionReasons.push(`s4論理不足(${scores.s4.toFixed(1)} < 2.8)`);
    if (scores.s6 < 2.8) rejectionReasons.push(`s6伝達不足(${scores.s6.toFixed(1)} < 2.8)`);

    const passed =
      !offTopic &&
      !noOpinion &&
      scores.s1 >= 2.0 &&
      scores.s2 >= 3.0 &&
      scores.s4 >= 2.8 &&
      scores.s6 >= 2.8;

    return {
      record,
      offTopic,
      noOpinion,
      scores,
      total,
      passed,
      rejectionReasons,
      selected: false,
      track: null, // "overall" | "s7" | "s3" | "s2" | "s5" | "s1" | "fill"
      trackOrder: 999,
    };
  }

  function runMultiTrackSelection(items, targetCount) {
    const passedPool = items.filter((item) => item.passed);
    const rejected = items.filter((item) => !item.passed);
    const selectedSet = new Set();
    const selected = [];
    const trackCounts = {
      overall: 0,
      s7: 0,
      s3: 0,
      s2: 0,
      s5: 0,
      s1: 0,
      fill: 0,
    };

    const byOrderAsc = (a, b) => a.record.orderIndex - b.record.orderIndex;

    // 1. Overall top 50% (total desc, tie-breaker: s7 + s3 desc)
    const overallQuota = Math.round(targetCount * 0.5);
    const overallSorted = [...passedPool].sort((a, b) => {
      if (b.total !== a.total) return b.total - a.total;
      const bTie = round1(b.scores.s7 + b.scores.s3);
      const aTie = round1(a.scores.s7 + a.scores.s3);
      if (bTie !== aTie) return bTie - aTie;
      return byOrderAsc(a, b);
    });

    for (const item of overallSorted) {
      if (trackCounts.overall >= overallQuota || selected.length >= targetCount) break;
      item.selected = true;
      item.track = "overall";
      item.trackOrder = 0;
      selectedSet.add(item);
      selected.push(item);
      trackCounts.overall++;
    }

    // 2. Remaining 50% across 5 specialist tracks in priority order (s7 -> s3 -> s2 -> s5 -> s1)
    const remainingQuota = Math.max(0, targetCount - overallQuota);
    const baseTrackQuota = Math.floor(remainingQuota / SPECIALIST_TRACKS.length);
    const remainder = remainingQuota % SPECIALIST_TRACKS.length;

    SPECIALIST_TRACKS.forEach((trackDef, idx) => {
      const quota = baseTrackQuota + (idx < remainder ? 1 : 0);
      if (quota <= 0) return;

      const key = trackDef.key;
      const candidates = passedPool
        .filter((item) => !selectedSet.has(item))
        .sort((a, b) => {
          if (b.scores[key] !== a.scores[key]) return b.scores[key] - a.scores[key];
          // Tie-breaker: specialist gap = (trackScore * 7) - total
          const bGap = round1(b.scores[key] * 7 - b.total);
          const aGap = round1(a.scores[key] * 7 - a.total);
          if (bGap !== aGap) return bGap - aGap;
          if (b.total !== a.total) return b.total - a.total;
          return byOrderAsc(a, b);
        });

      for (const item of candidates) {
        if (trackCounts[key] >= quota || selected.length >= targetCount) break;
        item.selected = true;
        item.track = key;
        item.trackOrder = idx + 1;
        trackCounts[key]++;
        item.trackRank = trackCounts[key];
        selectedSet.add(item);
        selected.push(item);
      }
    });

    // 3. Backfill ONLY from remaining passed pool (never from rejected reports)
    if (selected.length < targetCount) {
      const fillers = passedPool
        .filter((item) => !selectedSet.has(item))
        .sort((a, b) => {
          if (b.total !== a.total) return b.total - a.total;
          const bTie = round1(b.scores.s7 + b.scores.s3);
          const aTie = round1(a.scores.s7 + a.scores.s3);
          if (bTie !== aTie) return bTie - aTie;
          return byOrderAsc(a, b);
        });

      for (const item of fillers) {
        if (selected.length >= targetCount) break;
        item.selected = true;
        item.track = "fill";
        item.trackOrder = 10;
        trackCounts.fill++;
        item.trackRank = trackCounts.fill;
        selectedSet.add(item);
        selected.push(item);
      }
    }

    const reserve = passedPool.filter((item) => !selectedSet.has(item));
    return { selected, reserve, rejected, trackCounts };
  }

  function updateStepNav(phase) {
    const s1 = el["step-nav-1"];
    const s2 = el["step-nav-2"];
    const s2Desc = el["step-nav-2-desc"];
    if (phase === "running") {
      s1.className = "step-item is-done";
      s1.removeAttribute("aria-current");
      s2.className = "step-item is-active";
      s2.setAttribute("aria-current", "step");
      s2Desc.textContent = "AI評価を実行中...";
    } else if (phase === "done") {
      s1.className = "step-item is-done";
      s1.removeAttribute("aria-current");
      s2.className = "step-item is-active";
      s2.setAttribute("aria-current", "step");
      s2Desc.textContent = "評価完了・結果確認";
    } else {
      s1.className = "step-item is-active";
      s1.setAttribute("aria-current", "step");
      s2.className = "step-item is-upcoming";
      s2.removeAttribute("aria-current");
      s2Desc.textContent = "Gemini APIで自動評価・選抜";
    }
  }

  function setProgressUI(percent, label, detail = "") {
    const pct = Math.min(100, Math.max(0, Math.round(percent)));
    el["eval-progress-fill"].style.width = `${pct}%`;
    el["eval-progress-bar-wrap"].setAttribute("aria-valuenow", String(pct));
    el["eval-progress-label"].textContent = label;
    el["eval-progress-detail"].textContent = detail;
  }

  const PREFERRED_BASELINE_MODEL = "gemini-3.8-flash";
  const PREFERRED_BASELINE_VER = 3.8;

  function parseGeminiVersion(lowerId) {
    const verMatch = lowerId.match(/^gemini-(\d+)(?:\.(\d+))?/);
    if (!verMatch) return { major: 0, minor: 0, numeric: 0 };
    const major = parseInt(verMatch[1], 10);
    const minor = verMatch[2] ? parseInt(verMatch[2], 10) : 0;
    return { major, minor, numeric: major + minor / 10 };
  }

  function scoreGeminiModelCandidate(modelObj) {
    const rawName = String(modelObj?.name || "");
    const id = rawName.replace(/^models\//, "");
    const lower = id.toLowerCase();
    const methods = Array.isArray(modelObj?.supportedGenerationMethods)
      ? modelObj.supportedGenerationMethods
      : [];

    if (!lower.startsWith("gemini-")) return null;
    if (!methods.includes("generateContent")) return null;

    // Exclude non-text / specialized models unsuitable for batch JSON grading
    const excludedPatterns = [
      "embedding",
      "imagen",
      "veo",
      "tts",
      "audio",
      "robotics",
      "computer-use",
      "live",
      "aqa",
      "gemma",
      "learnlm",
      "nano-banana",
      "transcribe",
      "-image",
    ];
    if (excludedPatterns.some((pat) => lower.includes(pat))) return null;

    const { major, minor, numeric } = parseGeminiVersion(lower);
    const isPreview = lower.includes("preview");
    const isExp = lower.includes("exp") || lower.includes("experimental");
    const isThinking = lower.includes("thinking");
    const isStable = !isPreview && !isExp && !isThinking;
    const isFlash = lower.includes("flash") && !lower.includes("flash-lite");
    const isFlashLite = lower.includes("flash-lite");
    const isPro = lower.includes("pro");
    const isExactBaseline = lower === PREFERRED_BASELINE_MODEL;
    const isNewerThanBaseline = numeric > PREFERRED_BASELINE_VER;

    // Tier priority:
    // 3: Stable models newer than gemini-3.8-flash (higher/more appropriate successor)
    // 2: gemini-3.8-flash itself (exact match preferred)
    // 1: Fallback (best available stable/preview flash/pro model if 3.8-flash is unavailable)
    let tier = 1;
    if (isNewerThanBaseline && isStable && (isFlash || isPro || isFlashLite)) {
      tier = 3;
    } else if (isExactBaseline || (numeric === PREFERRED_BASELINE_VER && isFlash && isStable)) {
      tier = 2;
    }

    let score = major * 1000 + minor * 100;

    if (isExactBaseline) score += 200;
    if (isFlash) score += 60;
    else if (isFlashLite) score += 45;
    else if (isPro) score += 35;

    if (isStable) score += 30;
    else if (isPreview) score += 10;
    else if (isExp) score -= 20;

    if (lower.includes("latest")) score += 5;
    if (/-\d{2}-\d{2}|-\d{3}$/.test(lower)) score -= 8;

    return { id, tier, score, isNewerThanBaseline, isExactBaseline };
  }

  async function resolveBestGeminiModel(apiKey, signal) {
    const url = `https://generativelanguage.googleapis.com/v1beta/models?key=${encodeURIComponent(
      apiKey
    )}&pageSize=200`;

    let response;
    try {
      response = await fetch(url, { method: "GET", signal });
    } catch (err) {
      if (err.name === "AbortError") throw err;
      throw new Error(`モデル一覧の取得に失敗しました（通信エラー）: ${err.message}`);
    }

    if (!response.ok) {
      let detail = "";
      try {
        const json = await response.json();
        detail = json?.error?.message || "";
      } catch {
        // Ignore parse failure
      }
      throw new Error(
        `モデル一覧の取得に失敗しました（HTTP ${response.status}）${detail ? `: ${detail}` : ""}`
      );
    }

    const data = await response.json();
    const models = Array.isArray(data?.models) ? data.models : [];
    const ranked = models
      .map(scoreGeminiModelCandidate)
      .filter(Boolean)
      .sort((a, b) => b.tier - a.tier || b.score - a.score || a.id.localeCompare(b.id));

    if (ranked.length === 0) {
      throw new Error("このAPIキーで利用可能なテキスト評価用 Gemini モデルが見つかりませんでした。");
    }

    const chosen = ranked[0];
    let reason = "自動選択";
    if (chosen.isNewerThanBaseline && chosen.tier === 3) {
      reason = "3.8 Flash以降の新世代モデルを自動選択";
    } else if (chosen.isExactBaseline || chosen.tier === 2) {
      reason = "原則モデル";
    } else {
      reason = "3.8 Flash未対応のため代替を自動選択";
    }

    return {
      modelId: chosen.id,
      reason,
      candidates: ranked.map((r) => r.id),
    };
  }

  async function runEvaluation() {
    if (state.eval.isRunning) return;

    runPreprocessing();
    const eligible = state.processed.eligible;
    if (eligible.length === 0) {
      showToast("評価対象のレポートがありません。");
      return;
    }

    const apiKey = state.apiKey.trim();
    const manualModel = state.modelName.trim();
    if (!apiKey) {
      openApiModal({ onboarding: false });
      return;
    }

    const controller = new AbortController();
    state.eval.isRunning = true;
    state.eval.abortController = controller;
    state.eval.modelUsed = manualModel || "自動選択中...";
    state.eval.items = [];
    state.eval.selected = [];
    state.eval.reserve = [];
    state.eval.rejected = [];
    state.eval.adoptedIds.clear();
    state.eval.filter = "selected";

    el["results-section"].classList.remove("hidden");
    el["eval-progress-box"].classList.remove("hidden");
    el["results-body"].classList.add("hidden");
    setAlert(el["eval-error-box"], "");
    updateStepNav("running");
    updateReadinessBar();

    el["results-section"].scrollIntoView({ behavior: "smooth", block: "start" });

    const totalBatches = Math.ceil(eligible.length / BATCH_SIZE);
    const themeSamples = buildThemeSamples(eligible);
    const evaluatedItems = [];

    try {
      let model = manualModel;
      let isAutoSelected = false;
      if (!model) {
        setProgressUI(2, "最適なGeminiモデルを選定しています...", "原則 gemini-3.8-flash（より新しい適切なモデルがあれば自動切替）");
        const resolved = await resolveBestGeminiModel(apiKey, controller.signal);
        model = resolved.modelId;
        state.eval.modelUsed = `${model}（${resolved.reason}）`;
        isAutoSelected = true;
      }
      if (!isAutoSelected) {
        state.eval.modelUsed = model;
      }

      for (let b = 0; b < totalBatches; b++) {
        const start = b * BATCH_SIZE;
        const chunk = eligible.slice(start, start + BATCH_SIZE);
        const batchNo = b + 1;

        setProgressUI(
          (b / totalBatches) * 100,
          `AI評価中... バッチ ${batchNo} / ${totalBatches} を送信中`,
          `対象: ${start + 1}〜${start + chunk.length} 件目（モデル: ${state.eval.modelUsed}）`
        );

        const payload = chunk.map((rec, localId) => ({
          id: localId,
          text: rec.finalReport,
          draft: rec.draft || "",
        }));

        const prompt = buildEvaluationPrompt(payload, themeSamples, state.settings.themeKeyword);
        const rawResults = await callGeminiBatch({
          model,
          apiKey,
          prompt,
          signal: controller.signal,
          onRetry: ({ attempt, waitSec, reason }) => {
            setProgressUI(
              (b / totalBatches) * 100,
              `AI評価中... バッチ ${batchNo} / ${totalBatches} 再試行待機中`,
              `${reason} のため ${waitSec} 秒待機してからリトライします（${attempt} / ${MAX_RETRIES} 回目）`
            );
          },
        });

        // Map returned array by id back to chunk records
        const resultMap = new Map();
        rawResults.forEach((entry, arrIdx) => {
          const entryId = Number.isInteger(entry?.id) ? entry.id : arrIdx;
          resultMap.set(entryId, entry);
        });

        chunk.forEach((rec, localId) => {
          const raw = resultMap.get(localId) || {};
          evaluatedItems.push(evaluateAndGate(rec, raw));
        });

        setProgressUI(
          (batchNo / totalBatches) * 100,
          `AI評価中... バッチ ${batchNo} / ${totalBatches} 完了`,
          `${Math.min(eligible.length, start + chunk.length)} / ${eligible.length} 件を評価しました`
        );
      }

      // Run multi-track selection
      const { selected, reserve, rejected, trackCounts } = runMultiTrackSelection(
        evaluatedItems,
        state.settings.targetCount
      );

      state.eval.items = evaluatedItems;
      state.eval.selected = selected;
      state.eval.reserve = reserve;
      state.eval.rejected = rejected;
      state.eval.trackCounts = trackCounts;

      el["eval-progress-box"].classList.add("hidden");
      el["results-body"].classList.remove("hidden");
      updateStepNav("done");
      updateAdoptionUI();
      renderEvaluationResults();
      showToast(`AI評価完了: ${eligible.length}件中 ${selected.length}件を選出しました`);
    } catch (err) {
      el["eval-progress-box"].classList.add("hidden");
      if (err.name === "AbortError") {
        setAlert(el["eval-error-box"], "AI評価を中止しました。必要に応じて再実行できます。", "warning");
        showToast("AI評価を中止しました");
      } else {
        setAlert(el["eval-error-box"], err.message || "AI評価中にエラーが発生しました。", "error");
      }
      updateStepNav("idle");
    } finally {
      state.eval.isRunning = false;
      state.eval.abortController = null;
      updateReadinessBar();
    }
  }

  function renderExcludedSummaryAndDrawer() {
    const shortPre = state.processed.short || [];
    const dupPre = state.processed.duplicate || [];
    const aiRejected = state.eval.rejected || [];

    const offTopicCount = aiRejected.filter((x) => x.offTopic).length;
    const noOpinionCount = aiRejected.filter((x) => x.noOpinion || (!x.offTopic && x.scores.s2 < 3.0)).length;
    const lowReadabilityCount = aiRejected.filter((x) => x.scores.s6 < 2.8).length;
    const otherGateCount = aiRejected.filter(
      (x) => !x.offTopic && !x.noOpinion && x.scores.s2 >= 3.0 && x.scores.s6 >= 2.8
    ).length;

    const totalExcluded = shortPre.length + dupPre.length + aiRejected.length;
    const strip = el["excluded-summary-strip"];
    strip.innerHTML = "";
    strip.classList.toggle("is-none", totalExcluded === 0);

    const title = document.createElement("span");
    title.className = "excluded-summary-title";
    title.textContent = "除外内訳:";
    strip.appendChild(title);

    if (totalExcluded === 0) {
      strip.appendChild(document.createTextNode("除外されたレポートはありません"));
    } else {
      const pills = [
        { label: `${state.settings.minChars}字未満`, count: shortPre.length },
        { label: "重複除外", count: dupPre.length },
        { label: "講義内容不一致", count: offTopicCount },
        { label: "自己見解不足", count: noOpinionCount },
        { label: "可読性未満", count: lowReadabilityCount },
      ];
      if (otherGateCount > 0) {
        pills.push({ label: "その他基準未達", count: otherGateCount });
      }
      for (const p of pills) {
        const pill = document.createElement("span");
        pill.className = "excluded-pill";
        pill.textContent = `${p.label} ${p.count}件`;
        strip.appendChild(pill);
      }
    }

    // Collapsible Drawer (contains pre-excluded + AI-rejected records for review)
    const drawer = el["excluded-drawer"];
    const drawerBody = el["excluded-drawer-body"];
    const drawerCount = el["excluded-drawer-count"];
    const allExcluded = [
      ...shortPre.map((r) => ({ record: r, evalItem: null, category: `${state.settings.minChars}字未満`, detail: r.reason })),
      ...dupPre.map((r) => ({ record: r, evalItem: null, category: "重複除外", detail: r.reason })),
      ...aiRejected.map((item) => ({
        record: item.record,
        evalItem: item,
        category: item.offTopic
          ? "講義内容不一致"
          : item.noOpinion
          ? "自己見解不足（AI要約疑い）"
          : item.scores.s6 < 2.8
          ? "可読性未満"
          : "基準未達",
        detail: item.rejectionReasons.join(" / "),
      })),
    ];

    drawer.classList.toggle("hidden", allExcluded.length === 0);
    drawerCount.textContent = `${allExcluded.length}件`;
    drawerBody.innerHTML = "";

    const isReading = state.settings.displayMode === "reading";
    for (const ex of allExcluded) {
      const rec = ex.record;
      const div = document.createElement("div");
      div.className = "excluded-item";

      const head = document.createElement("div");
      head.className = "excluded-item-head";

      const badge = document.createElement("span");
      badge.className = "badge badge-track-rejected";
      badge.textContent = ex.category;

      const who = document.createElement("strong");
      who.textContent = `${rec.name || "氏名未記入"}（${rec.studentId || "学籍番号なし"}）`;

      const chars = document.createElement("span");
      chars.className = "char-pill";
      chars.textContent = `${rec.finalChars}字`;

      head.append(badge, who, chars);

      const reason = document.createElement("div");
      reason.style.fontSize = "0.78rem";
      reason.style.color = "var(--text-secondary)";
      reason.textContent = ex.detail;

      const excerpt = document.createElement("div");
      excerpt.className = "excluded-item-excerpt";
      excerpt.textContent = rec.finalReport || "（本文なし）";

      div.append(head, reason, excerpt);
      div.addEventListener("click", () => openDetailModal(rec, ex.evalItem, isReading && Boolean(ex.evalItem)));
      drawerBody.appendChild(div);
    }
  }

  function renderResultCards(sorted, isReading) {
    const container = el["results-cards"];
    container.innerHTML = "";

    if (sorted.length === 0) {
      const empty = document.createElement("div");
      empty.className = "empty-state";
      empty.textContent = state.eval.search.trim()
        ? "検索条件に一致するレポートはありません。"
        : "該当するレポートがありません。";
      container.appendChild(empty);
      return;
    }

    sorted.forEach((item, index) => {
      const rec = item.record;
      const isAdopted = state.eval.adoptedIds.has(rec.rowNumber);

      const card = document.createElement("article");
      card.className = `report-card${isAdopted ? " is-adopted" : ""}${
        !isReading && !item.passed ? " is-excluded" : ""
      }`;

      // Header
      const head = document.createElement("div");
      head.className = "report-card-head";

      const meta = document.createElement("div");
      meta.className = "report-card-meta";

      // Adoption checkbox (for passed pool items)
      if (item.passed) {
        const adoptLabel = document.createElement("label");
        adoptLabel.className = "adopt-checkbox-label";
        const cb = document.createElement("input");
        cb.type = "checkbox";
        cb.checked = isAdopted;
        cb.setAttribute("aria-label", `${rec.name || rec.studentId} を採用`);
        cb.addEventListener("change", () => toggleAdoption(rec.rowNumber, cb.checked));
        const cbText = document.createElement("span");
        cbText.textContent = "採用";
        adoptLabel.append(cb, cbText);
        meta.appendChild(adoptLabel);
      }

      // Sequence number (verification mode only)
      if (!isReading) {
        const seq = document.createElement("span");
        seq.className = "card-seq-num";
        seq.textContent = `#${index + 1}`;
        meta.appendChild(seq);
      }

      const nameEl = document.createElement("span");
      nameEl.className = "card-student-name";
      nameEl.textContent = rec.name || "氏名未記入";

      const idEl = document.createElement("span");
      idEl.className = "card-student-id";
      idEl.textContent = rec.studentId || "—";

      const dateEl = document.createElement("span");
      dateEl.className = "card-date";
      dateEl.textContent = formatShortDate(rec.timestampRaw);

      meta.append(nameEl, idEl, dateEl);

      // Right side (Verification mode shows total score + track label; Reading mode keeps completely clean)
      const right = document.createElement("div");
      right.className = "report-card-right";

      if (!isReading) {
        const trackBadge = document.createElement("span");
        if (item.selected) {
          trackBadge.className = `badge ${TRACK_META[item.track].badgeClass}`;
          trackBadge.textContent = formatTrackLabel(item);
        } else if (item.passed) {
          trackBadge.className = "badge badge-track-reserve";
          trackBadge.textContent = "合格・未選出";
        } else {
          trackBadge.className = "badge badge-track-rejected";
          trackBadge.textContent = item.offTopic
            ? "講義内容不一致"
            : item.noOpinion
            ? "自己見解不足"
            : "基準未達";
        }
        const scorePill = document.createElement("span");
        scorePill.className = "card-score-pill";
        scorePill.textContent = `${item.total.toFixed(1)} / 35.0`;
        right.append(trackBadge, scorePill);
      }

      const detailBtn = document.createElement("button");
      detailBtn.type = "button";
      detailBtn.className = "btn btn-ghost btn-sm";
      detailBtn.textContent = "拡大表示";
      detailBtn.addEventListener("click", () => openDetailModal(rec, item, isReading));
      right.appendChild(detailBtn);

      head.append(meta, right);

      // Body (Side-by-side Final Report vs Draft)
      const body = document.createElement("div");
      body.className = "report-card-body";

      if (!isReading && !item.passed) {
        const reasonBox = document.createElement("div");
        reasonBox.className = "report-card-reason";
        reasonBox.textContent = `除外理由: ${item.rejectionReasons.join(" / ")}`;
        body.appendChild(reasonBox);
      }

      const compare = document.createElement("div");
      compare.className = "compare-grid";

      // Final Report Column
      const finalCol = document.createElement("div");
      finalCol.className = "compare-col";
      const finalHead = document.createElement("div");
      finalHead.className = "compare-col-head";
      const finalTitle = document.createElement("span");
      finalTitle.className = "compare-col-title";
      finalTitle.textContent = "最終レポート";
      const finalChars = document.createElement("span");
      finalChars.className = "char-pill";
      finalChars.textContent = `${rec.finalChars}字`;
      finalHead.append(finalTitle, finalChars);

      const finalText = document.createElement("div");
      finalText.className = "compare-text";
      finalText.textContent = rec.finalReport || "（本文なし）";
      finalCol.append(finalHead, finalText);

      // Draft Column (AI使用前)
      const draftCol = document.createElement("div");
      draftCol.className = "compare-col";
      const draftHead = document.createElement("div");
      draftHead.className = "compare-col-head";
      const draftTitle = document.createElement("span");
      draftTitle.className = "compare-col-title";
      draftTitle.textContent = "下書き（AI使用前）";
      const hasDraft = Boolean(rec.draft && rec.draft.trim());
      const draftChars = document.createElement("span");
      draftChars.className = "char-pill";
      draftChars.textContent = hasDraft ? `${rec.draftChars}字` : "未記入";
      draftHead.append(draftTitle, draftChars);

      const draftText = document.createElement("div");
      draftText.className = `compare-text is-draft${hasDraft ? "" : " is-empty"}`;
      if (!hasDraft) {
        draftText.textContent = "（下書き未記入）";
      } else {
        const isIdentical = isSameTextIgnoreWhitespace(rec.draft, rec.finalReport);
        if (isIdentical) {
          const warn = document.createElement("div");
          warn.className = "badge-identical";
          warn.textContent = "※最終リポートと同一文章";
          draftText.appendChild(warn);
          draftText.appendChild(document.createElement("br"));
        }
        draftText.appendChild(document.createTextNode(rec.draft));
      }
      draftCol.append(draftHead, draftText);

      compare.append(finalCol, draftCol);
      body.appendChild(compare);

      if (rec.question) {
        const qBox = document.createElement("div");
        qBox.className = "report-card-question";
        const qStrong = document.createElement("strong");
        qStrong.textContent = "質問:";
        qBox.append(qStrong, document.createTextNode(rec.question));
        body.appendChild(qBox);
      }

      card.append(head, body);
      container.appendChild(card);
    });
  }

  function renderEvaluationResults() {
    const { items, selected, reserve, rejected, trackCounts, modelUsed, viewMode } = state.eval;
    if (items.length === 0) return;

    const isReading = state.settings.displayMode === "reading";
    const isCards = viewMode === "cards";

    // Sync mode & view pills
    el["result-mode-reading"].classList.toggle("is-active", isReading);
    el["result-mode-verification"].classList.toggle("is-active", !isReading);
    el["result-view-cards"].classList.toggle("is-active", isCards);
    el["result-view-table"].classList.toggle("is-active", !isCards);

    el["results-subtitle"].textContent = isReading
      ? "精読用モード: AIの点数・順位・選出部門を完全に伏せて提出日時順で表示しています。"
      : "検証用モード: 通し番号・合計点（35.0点満点）・選出枠ラベルを表示しています。";

    // Summary metrics
    const totalPreExcluded = (state.processed.short?.length || 0) + (state.processed.duplicate?.length || 0);
    el["res-metric-evaluated"].textContent = items.length.toLocaleString();
    el["res-metric-model"].textContent = modelUsed || state.modelName.trim() || "自動選択";
    el["res-metric-passed"].textContent = (selected.length + reserve.length).toLocaleString();
    el["res-metric-rejected"].textContent = (totalPreExcluded + rejected.length).toLocaleString();
    el["res-metric-rejected-sub"].textContent = `事前除外 ${totalPreExcluded}・AI除外 ${rejected.length}`;
    el["res-metric-selected"].textContent = selected.length.toLocaleString();
    el["res-metric-selected-sub"].textContent = `目標 ${state.settings.targetCount}件`;

    updateAdoptionUI();
    renderExcludedSummaryAndDrawer();

    // Track breakdown chips (verification mode only)
    const breakdown = el["track-breakdown"];
    breakdown.classList.toggle("hidden", isReading);
    if (!isReading) {
      breakdown.innerHTML = "";
      const keys = ["overall", "s7", "s3", "s2", "s5", "s1", "fill"];
      for (const k of keys) {
        const count = trackCounts[k] || 0;
        if (k === "fill" && count === 0) continue;
        const chip = document.createElement("span");
        chip.className = "track-chip";
        const label = document.createElement("span");
        label.textContent = TRACK_META[k].label;
        const num = document.createElement("strong");
        num.textContent = `${count}件`;
        chip.append(label, num);
        breakdown.appendChild(chip);
      }
    }

    // Filter tabs visibility
    document.querySelectorAll("#result-filter-tabs .verification-only").forEach((t) => {
      t.classList.toggle("hidden", isReading);
    });
    if (isReading && !["selected", "adopted"].includes(state.eval.filter)) {
      state.eval.filter = "selected";
      document.querySelectorAll("#result-filter-tabs .filter-tab").forEach((t) => {
        const active = t.dataset.resFilter === "selected";
        t.classList.toggle("is-active", active);
        t.setAttribute("aria-selected", String(active));
      });
    }

    el["res-tab-selected"].textContent = selected.length;
    el["res-tab-adopted"].textContent = state.eval.adoptedIds.size;
    el["res-tab-reserve"].textContent = reserve.length;
    el["res-tab-rejected"].textContent = rejected.length;
    el["res-tab-all"].textContent = items.length;

    // Pick dataset by filter
    let source = selected;
    if (state.eval.filter === "adopted") {
      source = items.filter((item) => state.eval.adoptedIds.has(item.record.rowNumber));
    } else if (!isReading) {
      if (state.eval.filter === "reserve") source = reserve;
      else if (state.eval.filter === "rejected") source = rejected;
      else if (state.eval.filter === "all") source = items;
    }

    // Search filter
    const q = state.eval.search.trim().toLowerCase();
    const filtered = q
      ? source.filter(
          (item) =>
            item.record.studentId.toLowerCase().includes(q) ||
            item.record.name.toLowerCase().includes(q) ||
            item.record.finalReport.toLowerCase().includes(q) ||
            item.record.draft.toLowerCase().includes(q) ||
            item.record.question.toLowerCase().includes(q)
        )
      : source;

    // Sort: Reading mode => chronological submission order; Verification mode => trackOrder then trackRank then total desc
    const sorted = [...filtered].sort((a, b) => {
      if (isReading) {
        if (Number.isFinite(a.record.timestampMs) && Number.isFinite(b.record.timestampMs)) {
          return a.record.timestampMs - b.record.timestampMs;
        }
        return a.record.orderIndex - b.record.orderIndex;
      }
      if (a.selected !== b.selected) return a.selected ? -1 : 1;
      if (a.selected && a.trackOrder !== b.trackOrder) return a.trackOrder - b.trackOrder;
      if (a.selected && (a.trackRank || 0) !== (b.trackRank || 0)) {
        return (a.trackRank || 0) - (b.trackRank || 0);
      }
      if (b.total !== a.total) return b.total - a.total;
      return a.record.orderIndex - b.record.orderIndex;
    });

    // Toggle Card vs Table container
    el["results-cards"].classList.toggle("hidden", !isCards);
    el["results-table-wrap"].classList.toggle("hidden", isCards);

    if (isCards) {
      renderResultCards(sorted, isReading);
      el["results-foot-note"].textContent = `表示中: ${sorted.length} 件（左右並列: 最終レポート / 下書き）`;
      return;
    }

    // Build table header
    const thead = el["results-thead"];
    thead.innerHTML = "";
    const headRow = document.createElement("tr");
    const columns = isReading
      ? [
          { label: "採用", cls: "col-adopt" },
          { label: "提出日時", cls: "col-date" },
          { label: "学籍番号", cls: "col-id" },
          { label: "氏名", cls: "col-name" },
          { label: "文字数", cls: "col-chars" },
          { label: "最終レポート冒頭", cls: "col-excerpt" },
          { label: "下書き状態", cls: "col-flags" },
        ]
      : [
          { label: "採用", cls: "col-adopt" },
          { label: "No.", cls: "col-seq" },
          { label: "選出枠 / 状態", cls: "col-track" },
          { label: "学籍番号", cls: "col-id" },
          { label: "氏名", cls: "col-name" },
          { label: "合計", cls: "col-score" },
          { label: "s1", cls: "col-subscore" },
          { label: "s2", cls: "col-subscore" },
          { label: "s3", cls: "col-subscore" },
          { label: "s4", cls: "col-subscore" },
          { label: "s5", cls: "col-subscore" },
          { label: "s6", cls: "col-subscore" },
          { label: "s7", cls: "col-subscore" },
          { label: "最終レポート冒頭 / 除外理由", cls: "col-excerpt" },
        ];

    for (const c of columns) {
      const th = document.createElement("th");
      th.className = c.cls;
      th.textContent = c.label;
      headRow.appendChild(th);
    }
    thead.appendChild(headRow);

    // Build table body
    const tbody = el["results-tbody"];
    tbody.innerHTML = "";

    if (sorted.length === 0) {
      const tr = document.createElement("tr");
      const td = document.createElement("td");
      td.colSpan = columns.length;
      td.className = "table-empty-cell";
      td.textContent = q
        ? "検索条件に一致するレポートはありません。"
        : "該当するレポートがありません。";
      tr.appendChild(td);
      tbody.appendChild(tr);
    } else {
      sorted.forEach((item, index) => {
        const rec = item.record;
        const tr = document.createElement("tr");
        if (!isReading && !item.passed) tr.classList.add("is-excluded");

        // Adopt checkbox cell
        const tdAdopt = document.createElement("td");
        tdAdopt.className = "col-adopt";
        if (item.passed) {
          const cb = document.createElement("input");
          cb.type = "checkbox";
          cb.checked = state.eval.adoptedIds.has(rec.rowNumber);
          cb.setAttribute("aria-label", `${rec.name || rec.studentId} を採用`);
          cb.addEventListener("click", (e) => e.stopPropagation());
          cb.addEventListener("change", () => toggleAdoption(rec.rowNumber, cb.checked));
          tdAdopt.appendChild(cb);
        } else {
          tdAdopt.textContent = "—";
        }
        tr.appendChild(tdAdopt);

        if (isReading) {
          const tdDate = document.createElement("td");
          tdDate.className = "col-date";
          tdDate.textContent = formatShortDate(rec.timestampRaw);

          const tdId = document.createElement("td");
          tdId.className = "col-id";
          tdId.textContent = rec.studentId || "—";

          const tdName = document.createElement("td");
          tdName.className = "col-name";
          tdName.textContent = rec.name || "—";

          const tdChars = document.createElement("td");
          tdChars.className = "col-chars";
          tdChars.textContent = String(rec.finalChars);

          const tdEx = document.createElement("td");
          tdEx.className = "col-excerpt";
          const spanEx = document.createElement("span");
          spanEx.className = "excerpt-text";
          spanEx.textContent = rec.finalReport || "（本文なし）";
          tdEx.appendChild(spanEx);

          const tdFlags = document.createElement("td");
          tdFlags.className = "col-flags";
          const hasDraft = Boolean(rec.draft && rec.draft.trim());
          if (!hasDraft) {
            const f = document.createElement("span");
            f.className = "flag-tag";
            f.textContent = "下書き未記入";
            tdFlags.appendChild(f);
          } else if (isSameTextIgnoreWhitespace(rec.draft, rec.finalReport)) {
            const f = document.createElement("span");
            f.className = "badge badge-short";
            f.textContent = "同一文章";
            tdFlags.appendChild(f);
          } else {
            const f = document.createElement("span");
            f.className = "flag-tag";
            f.textContent = "下書きあり";
            tdFlags.appendChild(f);
          }

          tr.append(tdDate, tdId, tdName, tdChars, tdEx, tdFlags);
        } else {
          const tdSeq = document.createElement("td");
          tdSeq.className = "col-seq";
          tdSeq.textContent = String(index + 1);

          const tdTrack = document.createElement("td");
          tdTrack.className = "col-track";
          const badge = document.createElement("span");
          if (item.selected) {
            badge.className = `badge ${TRACK_META[item.track].badgeClass}`;
            badge.textContent = formatTrackLabel(item);
          } else if (item.passed) {
            badge.className = "badge badge-track-reserve";
            badge.textContent = "合格・未選出";
          } else {
            badge.className = "badge badge-track-rejected";
            badge.textContent = item.offTopic
              ? "講義内容不一致"
              : item.noOpinion
              ? "自己見解不足"
              : "基準未達";
          }
          tdTrack.appendChild(badge);

          const tdId = document.createElement("td");
          tdId.className = "col-id";
          tdId.textContent = rec.studentId || "—";

          const tdName = document.createElement("td");
          tdName.className = "col-name";
          tdName.textContent = rec.name || "—";

          const tdTotal = document.createElement("td");
          tdTotal.className = "col-score";
          tdTotal.textContent = item.total.toFixed(1);

          tr.append(tdSeq, tdTrack, tdId, tdName, tdTotal);

          for (const dim of SCORE_DIMENSIONS) {
            const tdS = document.createElement("td");
            tdS.className = "col-subscore";
            tdS.textContent = item.scores[dim.key].toFixed(1);
            tr.appendChild(tdS);
          }

          const tdEx = document.createElement("td");
          tdEx.className = "col-excerpt";
          const spanEx = document.createElement("span");
          spanEx.className = "excerpt-text";
          spanEx.textContent = !item.passed
            ? `[${item.rejectionReasons.join(" / ")}] ${rec.finalReport}`
            : rec.finalReport || "（本文なし）";
          tdEx.appendChild(spanEx);
          tr.appendChild(tdEx);
        }

        tr.addEventListener("click", () => openDetailModal(rec, item, isReading));
        tbody.appendChild(tr);
      });
    }

    el["results-foot-note"].textContent = `表示中: ${sorted.length} 件（行クリックで最終レポートと下書きを並列確認）`;
  }

  function getExportTargetItems() {
    const scope = el["export-scope-select"].value;
    if (scope === "adopted") {
      const adopted = state.eval.items.filter((item) =>
        state.eval.adoptedIds.has(item.record.rowNumber)
      );
      if (adopted.length === 0) {
        showToast("採用チェック済みのレポートがありません。チェックを入れるか「選出された全件」を選んでください。");
        return null;
      }
      return adopted;
    }
    return state.eval.selected;
  }

  function csvCell(val) {
    const str = String(val ?? "");
    return `"${str.replace(/"/g, '""')}"`;
  }

  function exportResultsCsv() {
    if (state.eval.items.length === 0) return;
    const targets = getExportTargetItems();
    if (!targets) return;

    const isReading = state.settings.displayMode === "reading";
    const sorted = [...targets].sort((a, b) => {
      if (isReading) {
        if (Number.isFinite(a.record.timestampMs) && Number.isFinite(b.record.timestampMs)) {
          return a.record.timestampMs - b.record.timestampMs;
        }
        return a.record.orderIndex - b.record.orderIndex;
      }
      if (a.trackOrder !== b.trackOrder) return a.trackOrder - b.trackOrder;
      return b.total - a.total;
    });

    let header;
    let rows;

    if (isReading) {
      header = ["提出日時", "学籍番号", "氏名", "文字数", "最終レポート", "下書き", "質問"];
      rows = sorted.map((item) => [
        item.record.timestampRaw,
        item.record.studentId,
        item.record.name,
        item.record.finalChars,
        item.record.finalReport,
        item.record.draft || "（下書き未記入）",
        item.record.question,
      ]);
    } else {
      header = [
        "通し番号",
        "採用",
        "選出枠",
        "提出日時",
        "学籍番号",
        "氏名",
        "合計(35満点)",
        "s1_理解",
        "s2_内省",
        "s3_経験",
        "s4_論理",
        "s5_発展",
        "s6_伝達",
        "s7_独自",
        "最終レポート",
        "下書き",
        "質問",
      ];
      rows = sorted.map((item, idx) => [
        idx + 1,
        state.eval.adoptedIds.has(item.record.rowNumber) ? "採用" : "",
        formatTrackLabel(item) || (item.passed ? "合格・未選出" : "除外"),
        item.record.timestampRaw,
        item.record.studentId,
        item.record.name,
        item.total.toFixed(1),
        item.scores.s1.toFixed(1),
        item.scores.s2.toFixed(1),
        item.scores.s3.toFixed(1),
        item.scores.s4.toFixed(1),
        item.scores.s5.toFixed(1),
        item.scores.s6.toFixed(1),
        item.scores.s7.toFixed(1),
        item.record.finalReport,
        item.record.draft || "（下書き未記入）",
        item.record.question,
      ]);
    }

    const csv = [header, ...rows].map((r) => r.map(csvCell).join(",")).join("\r\n");
    const bom = "\uFEFF";
    const blob = new Blob([bom + csv], { type: "text/csv;charset=utf-8;" });
    const url = URL.createObjectURL(blob);
    const a = document.createElement("a");
    const scopeLabel = el["export-scope-select"].value === "adopted" ? "採用済み" : "選出全件";
    a.href = url;
    a.download = `選出レポート_${scopeLabel}_${isReading ? "精読用" : "検証用"}.csv`;
    document.body.appendChild(a);
    a.click();
    document.body.removeChild(a);
    URL.revokeObjectURL(url);
    showToast(`CSV出力しました（${sorted.length}件・${a.download}）`);
  }

  async function copySlidesText() {
    if (state.eval.items.length === 0) return;
    const targets = getExportTargetItems();
    if (!targets) return;

    const isReading = state.settings.displayMode === "reading";
    const sorted = [...targets].sort((a, b) => {
      if (isReading) {
        if (Number.isFinite(a.record.timestampMs) && Number.isFinite(b.record.timestampMs)) {
          return a.record.timestampMs - b.record.timestampMs;
        }
        return a.record.orderIndex - b.record.orderIndex;
      }
      if (a.trackOrder !== b.trackOrder) return a.trackOrder - b.trackOrder;
      return b.total - a.total;
    });

    const formatted = sorted
      .map((item, idx) => {
        const rec = item.record;
        const idText = rec.studentId || "学籍番号なし";
        const nameText = rec.name || "氏名未記入";
        return `【${idx + 1}】${idText} ${nameText}\n${rec.finalReport}`;
      })
      .join("\n\n----------------------------------------\n\n");

    try {
      await navigator.clipboard.writeText(formatted);
      showToast(`スライド用テキスト（${sorted.length}件）をクリップボードにコピーしました`);
    } catch {
      // Fallback for non-secure or restricted clipboard contexts
      const textarea = document.createElement("textarea");
      textarea.value = formatted;
      textarea.style.position = "fixed";
      textarea.style.opacity = "0";
      document.body.appendChild(textarea);
      textarea.focus();
      textarea.select();
      try {
        document.execCommand("copy");
        showToast(`スライド用テキスト（${sorted.length}件）をコピーしました`);
      } catch {
        showToast("コピーに失敗しました。ブラウザのクリップボード権限をご確認ください。");
      }
      document.body.removeChild(textarea);
    }
  }

  // ==========================================================================
  // Init
  // ==========================================================================

  function init() {
    cacheElements();
    loadPersistedState();
    syncSettingsToUI();
    renderApiStatus();
    bindEvents();
    renderPreview();
    updateReadinessBar();

    // First-visit onboarding modal if no API key saved
    if (!state.apiKey.trim()) {
      openApiModal({ onboarding: true });
    }
  }

  if (document.readyState === "loading") {
    document.addEventListener("DOMContentLoaded", init);
  } else {
    init();
  }
})();
