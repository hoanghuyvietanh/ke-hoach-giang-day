/* 100% Client-Side Weekly Teaching Plan App (Simple Vietnamese UI + Auto-Save) */

import {
  DAYS,
  DEFAULT_GSHEET_URL,
  buildDefaultWeekPlan,
  fetchGsheetArrayBuffer,
  makeThemeAbbrev,
  makeThemeKey,
  parseCurriculumFileList,
  parseGsheetWorkbook,
} from "./parsers.js";

import {
  generateFourWeeksZipBlob,
  generateMultiWeekBuffer,
  generateSingleWeekBuffer,
  safeFilename,
} from "./excel_exporter.js";

const DAY_NAMES = {
  mon: "Thứ 2",
  tue: "Thứ 3",
  wed: "Thứ 4",
  thu: "Thứ 5",
  fri: "Thứ 6",
};

const STORAGE_KEYS = {
  prefs: "khgd_prefs_v2",
  themes: "khgd_themes_v2",
  gsheet: "khgd_gsheet_v2",
  drafts: "khgd_drafts_v2",
};

const state = {
  gsheetData: null,
  selectedTabIdx: 0,
  selectedEceWeekIdx: 0,
  themes: [],
  selectedThemeIdx: 0,
  weekNumber: 1,
  drafts: {}, // { "<themeKey>::w<1..4>": planObject }
  holidays: { mon: false, tue: false, wed: false, thu: false, fri: false },
  plan: null,
  syncPractice: true,
  filenameManuallyEdited: false,
  modalTarget: null,
  modalActiveSubject: "NTST",
};

const $ = (id) => document.getElementById(id);

const els = {
  noCurriculumBanner: $("noCurriculumBanner"),
  detailsSources: $("detailsSources"),
  detailsMore: $("detailsMore"),

  gsheetUrl: $("gsheetUrl"),
  btnFetchGsheet: $("btnFetchGsheet"),
  gsheetFileInput: $("gsheetFileInput"),
  gsheetStatus: $("gsheetStatus"),
  selectEceTab: $("selectEceTab"),
  selectEceWeek: $("selectEceWeek"),

  poriDropzone: $("poriDropzone"),
  poriFolderInput: $("poriFolderInput"),
  poriFilesInput: $("poriFilesInput"),
  poriStatus: $("poriStatus"),
  selectTheme: $("selectTheme"),
  selectWeekNum: $("selectWeekNum"),
  weekButtons: Array.from(document.querySelectorAll(".week-btn")),
  holidayButtons: Array.from(document.querySelectorAll(".holiday-btn")),

  inputClassName: $("inputClassName"),
  inputDateRange: $("inputDateRange"),
  inputThemeName: $("inputThemeName"),
  inputFileName: $("inputFileName"),
  previewFileName: $("previewFileName"),
  chkSyncPractice: $("chkSyncPractice"),
  btnAutoFill: $("btnAutoFill"),
  draftStatus: $("draftStatus"),

  cellTitle: $("cellTitle"),
  cellTeachers: $("cellTeachers"),
  previewWeekLabel: $("previewWeekLabel"),
  previewDateRange: $("previewDateRange"),
  previewThemeName: $("previewThemeName"),
  previewClassName: $("previewClassName"),

  hdrEceVn: $("hdrEceVn"),
  hdrEceForeign: $("hdrEceForeign"),
  hdrEcePractice: $("hdrEcePractice"),

  btnExportSingle: $("btnExportSingle"),
  btnExportSingleBottom: $("btnExportSingleBottom"),
  btnExportMulti: $("btnExportMulti"),
  btnExportZip: $("btnExportZip"),
  btnOpenCatalog: $("btnOpenCatalog"),

  lessonModal: $("lessonModal"),
  modalTitle: $("modalTitle"),
  modalSubtitle: $("modalSubtitle"),
  modalSubjectTabs: $("modalSubjectTabs"),
  modalLessonList: $("modalLessonList"),
  btnCloseModal: $("btnCloseModal"),

  toast: $("toast"),
};

// ---------------------------------------------------------------------------
// Vietnamese Error & Notification Helpers
// ---------------------------------------------------------------------------

let toastTimer = null;
function showToast(msg, type = "info") {
  els.toast.textContent = msg;
  els.toast.className = `toast ${type === "success" ? "toast-success" : type === "error" ? "toast-error" : ""}`;
  clearTimeout(toastTimer);
  toastTimer = setTimeout(() => els.toast.classList.add("hidden"), 5500);
}

function setStatus(el, text, kind) {
  el.textContent = text;
  el.className = `status-pill status-${kind}`;
}

function toFriendlyVietnameseError(err, context = "general") {
  const raw = String((err && err.message) || err || "").trim();
  // If already a clear Vietnamese sentence (contains Vietnamese diacritics and no JS/network jargon)
  const hasEnglishJargon =
    /failed to fetch|networkerror|load failed|typeerror|syntaxerror|abort|cors|unexpected token|quotaexceeded|not readable|end of central/i.test(
      raw
    );
  const hasVietnamese = /[àáạảãâầấậẩẫăằắặẳẵèéẹẻẽêềếệểễìíịỉĩòóọỏõôồốộổỗơờớợởỡùúụủũưừứựửữỳýỵỷỹđ]/i.test(raw);
  if (hasVietnamese && !hasEnglishJargon) {
    return raw;
  }

  if (context === "gsheet") {
    return "Không tải được link Google Sheets. Hãy kiểm tra lại kết nối mạng, bật quyền chia sẻ công khai cho link, hoặc bấm 'Chọn file Excel từ máy'.";
  }
  if (context === "gsheet_file") {
    return "Không đọc được file Excel vừa chọn. Hãy kiểm tra lại xem đúng file .xlsx chưa bị hỏng hay chưa.";
  }
  if (context === "curriculum") {
    return "Không đọc được bộ giáo án vừa chọn. Hãy chọn đúng thư mục PORI, file .docx hoặc file nén .zip hợp lệ.";
  }
  if (context === "export") {
    return "Không tạo được file Excel. Hãy kiểm tra lại kết nối mạng rồi tải lại trang và thử lại.";
  }
  return "Có trục trặc xảy ra. Cô vui lòng kiểm tra lại kết nối mạng và thử lại.";
}

// ---------------------------------------------------------------------------
// LocalStorage Persistence
// ---------------------------------------------------------------------------

function safeReadJson(key, fallback) {
  try {
    const raw = localStorage.getItem(key);
    return raw ? JSON.parse(raw) : fallback;
  } catch {
    return fallback;
  }
}

function safeWriteJson(key, value) {
  try {
    localStorage.setItem(key, JSON.stringify(value));
    return true;
  } catch {
    return false;
  }
}

function getThemeKey(theme) {
  if (!theme) return "no_theme";
  if (theme.key) return theme.key;
  return makeThemeKey(theme, theme.folder_name || theme.theme_name);
}

function draftKeyFor(theme, weekNum) {
  return `${getThemeKey(theme)}::w${weekNum}`;
}

function currentDraftKey() {
  return draftKeyFor(getSelectedTheme(), state.weekNumber);
}

function savePrefs() {
  const tab = getSelectedEceTab();
  const theme = getSelectedTheme();
  safeWriteJson(STORAGE_KEYS.prefs, {
    gsheetUrl: els.gsheetUrl.value.trim(),
    selectedThemeKey: theme ? getThemeKey(theme) : "",
    weekNumber: state.weekNumber,
    selectedTabName: tab ? tab.name : "",
    selectedEceWeekIdx: state.selectedEceWeekIdx,
    className: els.inputClassName.value.trim(),
    teachers: els.cellTeachers.value,
    eceVnHeader: els.hdrEceVn.value.trim(),
    eceForeignHeader: els.hdrEceForeign.value.trim(),
    ecePracticeHeader: els.hdrEcePractice.value.trim(),
    syncPractice: state.syncPractice,
  });
}

function saveCurrentDraft() {
  const plan = collectCurrentPlanFromUI();
  state.plan = plan;
  const key = currentDraftKey();
  state.drafts[key] = plan;
  const ok = safeWriteJson(STORAGE_KEYS.drafts, state.drafts);
  if (els.draftStatus) {
    els.draftStatus.textContent = ok
      ? "Đã tự động lưu bài tuần này"
      : "Bộ nhớ trình duyệt đã đầy, hãy tải file Excel ngay";
  }
}

// ---------------------------------------------------------------------------
// State Accessors
// ---------------------------------------------------------------------------

function getSelectedEceTab() {
  if (!state.gsheetData || !state.gsheetData.tabs || !state.gsheetData.tabs.length) return null;
  return state.gsheetData.tabs[state.selectedTabIdx] || state.gsheetData.tabs[0];
}

function getSelectedEceWeek() {
  const tab = getSelectedEceTab();
  if (!tab || !tab.weeks || !tab.weeks.length) return null;
  return tab.weeks[state.selectedEceWeekIdx] || tab.weeks[0];
}

function getSelectedTheme() {
  if (!state.themes.length) return null;
  return state.themes[state.selectedThemeIdx] || state.themes[0];
}

function updateSuggestedFilename() {
  if (!state.filenameManuallyEdited) {
    const cls = (els.inputClassName.value || "Pori").trim();
    const w = state.weekNumber || 1;
    const theme = getSelectedTheme();
    const abbrev = theme ? theme.abbrev : makeThemeAbbrev(els.inputThemeName.value);
    els.inputFileName.value = `${cls}-Tuan${w}-${abbrev}.xlsx`;
  }
  if (els.previewFileName) {
    els.previewFileName.textContent = els.inputFileName.value.trim() || "KeHoachGiangDay.xlsx";
  }
}

function syncWeekButtonsUI() {
  els.selectWeekNum.value = String(state.weekNumber);
  els.weekButtons.forEach((btn) => {
    const isActive = Number(btn.dataset.week) === state.weekNumber;
    btn.classList.toggle("active", isActive);
    btn.setAttribute("aria-pressed", isActive ? "true" : "false");
  });
}

function normalizeHolidays(raw) {
  const out = { mon: false, tue: false, wed: false, thu: false, fri: false };
  if (!raw) return out;
  if (Array.isArray(raw)) {
    for (const d of DAYS) out[d] = raw.includes(d);
    return out;
  }
  for (const d of DAYS) out[d] = Boolean(raw[d]);
  return out;
}

function syncHolidaysUI() {
  els.holidayButtons.forEach((btn) => {
    const d = btn.dataset.holidayDay;
    const isHol = Boolean(state.holidays[d]);
    btn.classList.toggle("active", isHol);
    btn.setAttribute("aria-pressed", isHol ? "true" : "false");
  });

  for (const d of DAYS) {
    const isHol = Boolean(state.holidays[d]);
    const th = document.querySelector(`th[data-day-th="${d}"]`);
    if (th) th.classList.toggle("is-holiday-th", isHol);

    document.querySelectorAll(`td[data-day-subhdr="${d}"]`).forEach((subTd) => {
      subTd.classList.toggle("is-holiday-subhdr", isHol);
    });

    document.querySelectorAll(`textarea[data-day="${d}"]`).forEach((ta) => {
      const td = ta.closest("td.editable-td");
      if (!td) return;
      td.classList.toggle("is-holiday-cell", isHol);
      let overlay = td.querySelector(".holiday-overlay");
      if (isHol) {
        if (!overlay) {
          overlay = document.createElement("div");
          overlay.className = "holiday-overlay";
          overlay.textContent = "NGHỈ LỄ";
          td.appendChild(overlay);
        }
      } else if (overlay) {
        overlay.remove();
        autoResizeTextarea(ta);
      }
    });
  }
}

function updateCurriculumGuidanceUI() {
  const hasThemes = state.themes.length > 0;
  els.noCurriculumBanner.classList.toggle("hidden", hasThemes);
  if (!hasThemes) {
    els.detailsSources.open = true;
  }
}

// ---------------------------------------------------------------------------
// English (Google Sheets) Data Loading — ONLY updates English cells!
// ---------------------------------------------------------------------------

async function fetchGoogleSheet({ silent = false } = {}) {
  const url = els.gsheetUrl.value.trim();
  if (!url) {
    if (!silent) showToast("Cô chưa nhập link Google Sheets bài tiếng Anh.", "error");
    return;
  }
  savePrefs();
  setStatus(els.gsheetStatus, "Đang tải tiếng Anh...", "loading");
  els.btnFetchGsheet.disabled = true;
  try {
    const buf = await fetchGsheetArrayBuffer(url);
    const data = await parseGsheetWorkbook(buf);
    safeWriteJson(STORAGE_KEYS.gsheet, data);
    applyGsheetData(data, { updateCurrentEnglishCells: true });
    if (!silent) {
      showToast("Đã tải xong bài tiếng Anh từ Google Sheets!", "success");
    }
  } catch (err) {
    setStatus(els.gsheetStatus, "Lỗi tải tiếng Anh", "err");
    if (!silent) {
      showToast(toFriendlyVietnameseError(err, "gsheet"), "error");
    }
  } finally {
    els.btnFetchGsheet.disabled = false;
  }
}

async function loadGoogleSheetFile(file) {
  setStatus(els.gsheetStatus, "Đang đọc file Excel...", "loading");
  try {
    const buf = await file.arrayBuffer();
    const data = await parseGsheetWorkbook(buf);
    safeWriteJson(STORAGE_KEYS.gsheet, data);
    applyGsheetData(data, { updateCurrentEnglishCells: true });
    showToast(`Đã nạp bài tiếng Anh từ file: ${file.name}`, "success");
  } catch (err) {
    setStatus(els.gsheetStatus, "Lỗi đọc file Excel", "err");
    showToast(toFriendlyVietnameseError(err, "gsheet_file"), "error");
  }
}

function applyGsheetData(data, { preferredTabName = "", preferredWeekIdx = null, updateCurrentEnglishCells = false } = {}) {
  state.gsheetData = data;
  const tabs = (data && data.tabs) || [];
  els.selectEceTab.innerHTML = "";
  if (!tabs.length) {
    els.selectEceTab.innerHTML = '<option value="">Không thấy bảng tuần tiếng Anh nào</option>';
    els.selectEceTab.disabled = true;
    els.selectEceWeek.innerHTML = '<option value="">-- Chưa có bài tiếng Anh --</option>';
    els.selectEceWeek.disabled = true;
    setStatus(els.gsheetStatus, "Không có dữ liệu", "err");
    return;
  }

  tabs.forEach((tab, idx) => {
    const opt = document.createElement("option");
    opt.value = String(idx);
    opt.textContent = `${tab.name} (${tab.non_empty_weeks} tuần)`;
    els.selectEceTab.appendChild(opt);
  });

  let tabIdx = -1;
  if (preferredTabName) {
    tabIdx = tabs.findIndex((t) => t.name === preferredTabName);
  }
  if (tabIdx < 0) {
    const clsUpper = (els.inputClassName.value || "PORI").toUpperCase();
    tabIdx = tabs.findIndex((t) => t.name.toUpperCase().includes(clsUpper));
  }
  state.selectedTabIdx = tabIdx >= 0 ? tabIdx : 0;
  els.selectEceTab.value = String(state.selectedTabIdx);
  els.selectEceTab.disabled = false;

  populateEceWeeks(preferredWeekIdx);
  setStatus(els.gsheetStatus, `Đã tải tiếng Anh (${tabs.length} bảng)`, "ok");
  savePrefs();

  if (updateCurrentEnglishCells) {
    applyOnlyEnglishCellsFromSelectedWeek();
  }
}

function populateEceWeeks(preferredWeekIdx = null) {
  const tab = getSelectedEceTab();
  els.selectEceWeek.innerHTML = "";
  if (!tab || !tab.weeks.length) {
    els.selectEceWeek.innerHTML = '<option value="">-- Không có bài tiếng Anh --</option>';
    els.selectEceWeek.disabled = true;
    return;
  }

  tab.weeks.forEach((w, idx) => {
    const opt = document.createElement("option");
    opt.value = String(idx);
    opt.textContent = w.has_content ? w.label : `${w.label} (chưa có nội dung)`;
    els.selectEceWeek.appendChild(opt);
  });

  if (preferredWeekIdx !== null && preferredWeekIdx >= 0 && preferredWeekIdx < tab.weeks.length) {
    state.selectedEceWeekIdx = preferredWeekIdx;
  } else {
    const matchIdx = tab.weeks.findIndex(
      (w) => w.has_content && w.week_number === state.weekNumber
    );
    state.selectedEceWeekIdx = matchIdx >= 0 ? matchIdx : 0;
  }

  els.selectEceWeek.value = String(state.selectedEceWeekIdx);
  els.selectEceWeek.disabled = false;
}

/**
 * Update ONLY the English cells (ece_vn, ece_foreign, and ece_practice if synced)
 * while preserving all Vietnamese curriculum, playtime, and header edits.
 */
function applyOnlyEnglishCellsFromSelectedWeek() {
  const eceWeek = getSelectedEceWeek();
  if (!eceWeek) return;

  const vnDays = eceWeek.vn_teacher || {};
  const fgDays = eceWeek.foreign_teacher || {};

  for (const d of DAYS) {
    const vnTa = document.querySelector(`textarea[data-section="ece_vn"][data-day="${d}"]`);
    if (vnTa) {
      vnTa.value = vnDays[d] || "";
      autoResizeTextarea(vnTa);
    }

    const fgTa = document.querySelector(`textarea[data-section="ece_foreign"][data-day="${d}"]`);
    if (fgTa) {
      fgTa.value = fgDays[d] || "";
      autoResizeTextarea(fgTa);
    }

    if (state.syncPractice) {
      const prTa = document.querySelector(`textarea[data-section="ece_practice"][data-day="${d}"]`);
      if (prTa) {
        prTa.value = vnDays[d] || "";
        autoResizeTextarea(prTa);
      }
    }
  }

  saveCurrentDraft();
}

// ---------------------------------------------------------------------------
// Curriculum (PORI .docx / .zip / Folder) Loading — Merge, Never Wipe!
// ---------------------------------------------------------------------------

function mergeThemesByKey(existingThemes, incomingThemes) {
  const map = new Map();
  for (const t of existingThemes || []) {
    const k = getThemeKey(t);
    map.set(k, { ...t, key: k, id: k });
  }
  for (const t of incomingThemes || []) {
    const k = getThemeKey(t);
    map.set(k, { ...t, key: k, id: k });
  }
  const merged = Array.from(map.values());
  merged.sort(
    (a, b) =>
      (a.theme_number || 999) - (b.theme_number || 999) ||
      String(a.folder_name || "").localeCompare(String(b.folder_name || ""), "vi")
  );
  return merged;
}

function populateThemeDropdown(preferredThemeKey = "") {
  els.selectTheme.innerHTML = "";
  if (!state.themes.length) {
    els.selectTheme.innerHTML = '<option value="">-- Chưa nạp giáo án --</option>';
    els.selectTheme.disabled = true;
    setStatus(els.poriStatus, "Chưa nạp giáo án", "idle");
    updateCurriculumGuidanceUI();
    return;
  }

  state.themes.forEach((t, idx) => {
    const subjCount = Object.keys(t.subjects || {}).length;
    const prefix = t.theme_number < 999 ? `Chủ đề ${t.theme_number}: ` : "";
    const dates = t.raw_dates ? ` (${t.raw_dates})` : "";
    const opt = document.createElement("option");
    opt.value = String(idx);
    opt.textContent = `${prefix}${t.theme_name}${dates} - ${subjCount} môn`;
    els.selectTheme.appendChild(opt);
  });

  let idx = -1;
  if (preferredThemeKey) {
    idx = state.themes.findIndex((t) => getThemeKey(t) === preferredThemeKey);
  }
  state.selectedThemeIdx = idx >= 0 ? idx : 0;
  els.selectTheme.value = String(state.selectedThemeIdx);
  els.selectTheme.disabled = false;
  setStatus(els.poriStatus, `Đã nạp ${state.themes.length} chủ đề`, "ok");
  updateCurriculumGuidanceUI();
}

async function handleCurriculumFiles(fileList) {
  if (!fileList || !fileList.length) return;
  setStatus(els.poriStatus, "Đang đọc giáo án...", "loading");
  try {
    const incoming = await parseCurriculumFileList(fileList);
    if (!incoming.length) {
      setStatus(els.poriStatus, state.themes.length ? `Đã nạp ${state.themes.length} chủ đề` : "Chưa nạp giáo án", state.themes.length ? "ok" : "err");
      showToast("Không thấy file giáo án (.docx) hợp lệ trong các tệp vừa chọn.", "error");
      return;
    }

    const hadThemes = state.themes.length > 0;
    const currentKey = hadThemes ? getThemeKey(getSelectedTheme()) : "";
    state.themes = mergeThemesByKey(state.themes, incoming);

    const savedOk = safeWriteJson(STORAGE_KEYS.themes, state.themes);
    const targetKey = hadThemes ? currentKey : getThemeKey(incoming[0]);
    populateThemeDropdown(targetKey);
    els.detailsSources.open = false;
    savePrefs();

    loadOrBuildCurrentWeekPlan();

    const msg = hadThemes
      ? `Đã cập nhật ${incoming.length} chủ đề (hiện có tổng cộng ${state.themes.length} chủ đề).`
      : `Đã nạp xong ${state.themes.length} chủ đề giáo án và lưu vào máy!`;
    showToast(savedOk ? msg : `${msg} (Lưu ý: bộ nhớ trình duyệt gần đầy).`, "success");
  } catch (err) {
    setStatus(els.poriStatus, "Lỗi đọc giáo án", "err");
    showToast(toFriendlyVietnameseError(err, "curriculum"), "error");
  }
}

// ---------------------------------------------------------------------------
// Load Draft or Build Default Plan
// ---------------------------------------------------------------------------

function loadOrBuildCurrentWeekPlan({ forceFresh = false } = {}) {
  const key = currentDraftKey();
  const savedDraft = !forceFresh ? state.drafts[key] : null;

  if (savedDraft) {
    state.plan = JSON.parse(JSON.stringify(savedDraft));
    const tab = getSelectedEceTab();
    if (
      tab &&
      typeof savedDraft.ece_week_idx === "number" &&
      savedDraft.ece_week_idx >= 0 &&
      savedDraft.ece_week_idx < tab.weeks.length
    ) {
      state.selectedEceWeekIdx = savedDraft.ece_week_idx;
      els.selectEceWeek.value = String(savedDraft.ece_week_idx);
    }
    renderPlanToUI();
    if (els.draftStatus) {
      els.draftStatus.textContent = "Đang mở bản đã lưu của tuần này";
    }
    return;
  }

  state.plan = buildDefaultWeekPlan({
    theme: getSelectedTheme(),
    eceWeek: getSelectedEceWeek(),
    weekNumber: state.weekNumber,
    className: els.inputClassName.value.trim() || "Pori",
    teachers: els.cellTeachers.value,
    eceVnHeader: els.hdrEceVn.value.trim() || "ECE class with Ms. Quỳnh",
    eceForeignHeader: els.hdrEceForeign.value.trim() || "ECE class with Mr. Max",
    ecePracticeHeader: els.hdrEcePractice.value.trim() || "ECE Practice",
  });
  renderPlanToUI();
  if (els.draftStatus) {
    els.draftStatus.textContent = "Máy tự lưu ngay khi cô gõ";
  }
}

function renderPlanToUI() {
  const p = state.plan;
  if (!p) return;

  els.cellTitle.value = p.title || "KẾ HOẠCH GIẢNG DẠY";
  els.inputDateRange.value = p.date_range || "";
  els.inputThemeName.value = p.theme_name || "";
  els.inputClassName.value = p.class_name || "Pori";
  els.cellTeachers.value = p.teachers || "";

  els.previewWeekLabel.textContent = `Tuần ${p.week_number}:`;
  els.previewDateRange.textContent = p.date_range || "";
  els.previewThemeName.textContent = p.theme_name || "";
  els.previewClassName.textContent = p.class_name || "Pori";

  els.hdrEceVn.value = p.headers?.ece_vn || "ECE class with Ms. Quỳnh";
  els.hdrEceForeign.value = p.headers?.ece_foreign || "ECE class with Mr. Max";
  els.hdrEcePractice.value = p.headers?.ece_practice || "ECE Practice";

  document.querySelectorAll(".time-input").forEach((inp) => {
    const k = inp.dataset.time;
    if (p.time_slots && p.time_slots[k] !== undefined) {
      inp.value = p.time_slots[k];
    }
  });

  document.querySelectorAll("textarea[data-section]").forEach((ta) => {
    const sec = ta.dataset.section;
    const day = ta.dataset.day;
    ta.value = (p[sec] && p[sec][day]) || "";
    autoResizeTextarea(ta);
  });

  state.holidays = normalizeHolidays(p.holidays);
  syncHolidaysUI();

  updateSuggestedFilename();
}

function autoResizeTextarea(ta) {
  ta.style.height = "auto";
  ta.style.height = Math.max(54, ta.scrollHeight + 6) + "px";
}

function collectCurrentPlanFromUI() {
  const time_slots = {};
  document.querySelectorAll(".time-input").forEach((inp) => {
    time_slots[inp.dataset.time] = inp.value.trim();
  });

  const sections = [
    "ece_vn",
    "ece_foreign",
    "morning_activities",
    "afternoon_activities",
    "ece_practice",
    "playtime",
  ];
  const sectionData = {};
  for (const s of sections) {
    sectionData[s] = {};
    for (const d of DAYS) {
      const ta = document.querySelector(`textarea[data-section="${s}"][data-day="${d}"]`);
      sectionData[s][d] = ta ? ta.value : "";
    }
  }

  const theme = getSelectedTheme();
  const themeName = els.inputThemeName.value.trim();

  return {
    title: els.cellTitle.value.trim() || "KẾ HOẠCH GIẢNG DẠY",
    week_number: state.weekNumber,
    ece_week_idx: state.selectedEceWeekIdx,
    date_range: els.inputDateRange.value.trim(),
    theme_name: themeName,
    theme_abbrev: theme ? theme.abbrev : makeThemeAbbrev(themeName),
    class_name: els.inputClassName.value.trim() || "Pori",
    teachers: els.cellTeachers.value,
    time_slots,
    headers: {
      ece_vn: els.hdrEceVn.value.trim() || "ECE class with Ms. Quỳnh",
      ece_foreign: els.hdrEceForeign.value.trim() || "ECE class with Mr. Max",
      morning_act: "Hoạt động tập thể",
      afternoon_act_mon_thu: "Hoạt động tổng hợp",
      afternoon_act_fri: "Hoạt động tập thể",
      ece_practice: els.hdrEcePractice.value.trim() || "ECE Practice",
      playtime: "Giờ chơi",
    },
    ...sectionData,
    holidays: { ...state.holidays },
  };
}

// ---------------------------------------------------------------------------
// Lesson Picker Modal
// ---------------------------------------------------------------------------

function escapeHtml(str) {
  return String(str || "")
    .replace(/&/g, "&amp;")
    .replace(/</g, "&lt;")
    .replace(/>/g, "&gt;")
    .replace(/"/g, "&quot;");
}

function openLessonModal(target, defaultSubject = "NTST") {
  const theme = getSelectedTheme();
  if (!theme) {
    els.detailsSources.open = true;
    showToast("Cô chưa nạp bộ giáo án. Hãy chọn thư mục PORI hoặc file PORI.zip trước.", "error");
    return;
  }
  state.modalTarget = target;
  const available = Object.keys(theme.subjects || {});
  if (!available.length) {
    showToast("Chủ đề hiện tại chưa có file môn học nào.", "error");
    return;
  }

  state.modalActiveSubject = available.includes(defaultSubject) ? defaultSubject : available[0];

  if (target) {
    const slotText =
      target.slot === "N1" ? " - Nhóm 1" : target.slot === "N2" ? " - Nhóm 2" : "";
    els.modalTitle.textContent = `Chọn tiết học cho ${DAY_NAMES[target.day]}${slotText}`;
    els.modalSubtitle.textContent = `Chủ đề: ${theme.theme_name} — Bấm vào một tiết để đưa vào bảng`;
  } else {
    els.modalTitle.textContent = `Kho tiết học — ${theme.theme_name}`;
    els.modalSubtitle.textContent = "Xem mục tiêu và đồ dùng chuẩn bị của 8 tiết theo từng lĩnh vực";
  }

  renderModalTabs(theme);
  renderModalLessons(theme);
  els.lessonModal.classList.remove("hidden");
  els.btnCloseModal.focus();
}

function closeLessonModal() {
  els.lessonModal.classList.add("hidden");
  state.modalTarget = null;
}

function renderModalTabs(theme) {
  const order = ["NTST", "KH", "TCSK", "CXXH", "TOAN", "NN"];
  const keys = Object.keys(theme.subjects || {}).sort((a, b) => {
    const ia = order.indexOf(a);
    const ib = order.indexOf(b);
    return (ia === -1 ? 99 : ia) - (ib === -1 ? 99 : ib);
  });

  els.modalSubjectTabs.innerHTML = "";
  keys.forEach((code) => {
    const subj = theme.subjects[code];
    const btn = document.createElement("button");
    btn.type = "button";
    btn.className = `tab-btn ${code === state.modalActiveSubject ? "active" : ""}`;
    btn.textContent = `${subj.subject_name} (${subj.lessons.length})`;
    btn.addEventListener("click", () => {
      state.modalActiveSubject = code;
      renderModalTabs(theme);
      renderModalLessons(theme);
    });
    els.modalSubjectTabs.appendChild(btn);
  });
}

function renderModalLessons(theme) {
  const subj = theme.subjects[state.modalActiveSubject];
  els.modalLessonList.innerHTML = "";
  if (!subj || !subj.lessons.length) {
    els.modalLessonList.innerHTML = "<p>Không có tiết học nào trong file này.</p>";
    return;
  }

  subj.lessons.forEach((lesson) => {
    const weekGuess = Math.ceil(lesson.index / 2);
    const card = document.createElement("div");
    card.className = "lesson-item";
    card.tabIndex = 0;
    card.setAttribute("role", "button");
    card.innerHTML = `
      <div class="lesson-item-top">
        <div class="lesson-title">Tiết ${lesson.index}: ${escapeHtml(lesson.formatted)}</div>
        <span class="lesson-week-badge">Gợi ý Tuần ${weekGuess}</span>
      </div>
      ${lesson.goal ? `<div class="lesson-meta"><strong>Mục tiêu:</strong> ${escapeHtml(lesson.goal)}</div>` : ""}
      ${lesson.prep ? `<div class="lesson-meta"><strong>Chuẩn bị:</strong> ${escapeHtml(lesson.prep)}</div>` : ""}
    `;
    const choose = () => {
      if (!state.modalTarget) return;
      insertLessonIntoTarget(state.modalTarget, lesson.formatted);
      closeLessonModal();
    };
    card.addEventListener("click", choose);
    card.addEventListener("keydown", (e) => {
      if (e.key === "Enter" || e.key === " ") {
        e.preventDefault();
        choose();
      }
    });
    els.modalLessonList.appendChild(card);
  });
}

function insertLessonIntoTarget(target, formattedText) {
  const ta = document.querySelector(
    `textarea[data-section="${target.section}"][data-day="${target.day}"]`
  );
  if (!ta) return;

  if (target.slot === "N1" || target.slot === "N2") {
    const lines = ta.value
      .split("\n")
      .map((l) => l.trim())
      .filter(Boolean);
    let n1 = lines.find((l) => /^N1\s*:/i.test(l)) || "";
    let n2 = lines.find((l) => /^N2\s*:/i.test(l)) || "";
    if (target.slot === "N1") n1 = `N1: ${formattedText}`;
    else n2 = `N2: ${formattedText}`;
    ta.value = [n1, n2].filter(Boolean).join("\n");
  } else {
    ta.value = formattedText;
  }
  autoResizeTextarea(ta);
  saveCurrentDraft();
  showToast(`Đã đổi tiết cho ${DAY_NAMES[target.day]} và tự động lưu!`, "success");
}

// ---------------------------------------------------------------------------
// Export Handlers (uses saved edited drafts for all 4 weeks!)
// ---------------------------------------------------------------------------

function triggerDownload(blob, filename) {
  const url = URL.createObjectURL(blob);
  const a = document.createElement("a");
  a.href = url;
  a.download = filename;
  document.body.appendChild(a);
  a.click();
  a.remove();
  setTimeout(() => URL.revokeObjectURL(url), 1500);
}

async function exportSingleWeek() {
  els.btnExportSingle.disabled = true;
  if (els.btnExportSingleBottom) els.btnExportSingleBottom.disabled = true;
  try {
    const plan = collectCurrentPlanFromUI();
    const filename = safeFilename(
      els.inputFileName.value.trim() ||
        `${plan.class_name}-Tuan${plan.week_number}-${plan.theme_abbrev}.xlsx`,
      ".xlsx"
    );
    const buf = await generateSingleWeekBuffer(plan);
    const blob = new Blob([buf], {
      type: "application/vnd.openxmlformats-officedocument.spreadsheetml.sheet",
    });
    triggerDownload(blob, filename);
    showToast(`Đã tải file Excel: ${filename}`, "success");
  } catch (err) {
    showToast(toFriendlyVietnameseError(err, "export"), "error");
  } finally {
    els.btnExportSingle.disabled = false;
    if (els.btnExportSingleBottom) els.btnExportSingleBottom.disabled = false;
  }
}

function buildAllFourWeekPlans() {
  const theme = getSelectedTheme();
  const tab = getSelectedEceTab();
  const currentPlan = collectCurrentPlanFromUI();
  const plans = [];

  for (let w = 1; w <= 4; w++) {
    if (w === state.weekNumber) {
      plans.push(currentPlan);
      continue;
    }

    const saved = state.drafts[draftKeyFor(theme, w)];
    if (saved) {
      plans.push(JSON.parse(JSON.stringify(saved)));
      continue;
    }

    const eceWeek = tab
      ? tab.weeks.find((wk) => wk.has_content && wk.week_number === w) || tab.weeks[w - 1] || null
      : null;
    const built = buildDefaultWeekPlan({
      theme,
      eceWeek,
      weekNumber: w,
      className: currentPlan.class_name,
      teachers: currentPlan.teachers,
      eceVnHeader: currentPlan.headers.ece_vn,
      eceForeignHeader: currentPlan.headers.ece_foreign,
      ecePracticeHeader: currentPlan.headers.ece_practice,
    });
    built.time_slots = { ...currentPlan.time_slots };
    built.date_range = currentPlan.date_range || built.date_range;
    built.theme_name = currentPlan.theme_name || built.theme_name;
    plans.push(built);
  }
  return plans;
}

async function exportFourWeeks(mode) {
  const btn = mode === "zip" ? els.btnExportZip : els.btnExportMulti;
  btn.disabled = true;
  try {
    const plans = buildAllFourWeekPlans();
    const first = plans[0];
    if (mode === "zip") {
      const filename = safeFilename(
        `${first.class_name}-4Tuan-${first.theme_abbrev}.zip`,
        ".zip"
      );
      const blob = await generateFourWeeksZipBlob(plans);
      triggerDownload(blob, filename);
      showToast(`Đã tải bộ 4 tuần (file nén): ${filename}`, "success");
    } else {
      const filename = safeFilename(
        `${first.class_name}-4Tuan-${first.theme_abbrev}.xlsx`,
        ".xlsx"
      );
      const buf = await generateMultiWeekBuffer(plans);
      const blob = new Blob([buf], {
        type: "application/vnd.openxmlformats-officedocument.spreadsheetml.sheet",
      });
      triggerDownload(blob, filename);
      showToast(`Đã tải bộ 4 tuần (1 file Excel): ${filename}`, "success");
    }
  } catch (err) {
    showToast(toFriendlyVietnameseError(err, "export"), "error");
  } finally {
    btn.disabled = false;
  }
}

// ---------------------------------------------------------------------------
// Week Switching
// ---------------------------------------------------------------------------

function switchToWeek(newWeek) {
  const w = Math.max(1, Math.min(4, Number(newWeek) || 1));
  if (w === state.weekNumber) return;

  state.weekNumber = w;
  state.filenameManuallyEdited = false;
  syncWeekButtonsUI();

  // If no draft exists for the new week yet, auto-align English week dropdown
  const key = currentDraftKey();
  const tab = getSelectedEceTab();
  if (!state.drafts[key] && tab) {
    const idx = tab.weeks.findIndex((wk) => wk.has_content && wk.week_number === w);
    if (idx >= 0) {
      state.selectedEceWeekIdx = idx;
      els.selectEceWeek.value = String(idx);
    }
  }

  savePrefs();
  loadOrBuildCurrentWeekPlan();
}

// ---------------------------------------------------------------------------
// Events & Initialization
// ---------------------------------------------------------------------------

function bindEvents() {
  // Google Sheets fetch & file upload
  els.btnFetchGsheet.addEventListener("click", () => fetchGoogleSheet({ silent: false }));
  els.gsheetUrl.addEventListener("keydown", (e) => {
    if (e.key === "Enter") fetchGoogleSheet({ silent: false });
  });
  els.gsheetFileInput.addEventListener("change", (e) => {
    if (e.target.files[0]) loadGoogleSheetFile(e.target.files[0]);
    e.target.value = "";
  });

  // English tab & week selection -> ONLY update English cells!
  els.selectEceTab.addEventListener("change", () => {
    state.selectedTabIdx = Number(els.selectEceTab.value);
    populateEceWeeks();
    savePrefs();
    applyOnlyEnglishCellsFromSelectedWeek();
    showToast("Đã cập nhật bài tiếng Anh sang bảng lớp vừa chọn.", "success");
  });

  els.selectEceWeek.addEventListener("change", () => {
    state.selectedEceWeekIdx = Number(els.selectEceWeek.value);
    savePrefs();
    applyOnlyEnglishCellsFromSelectedWeek();
    showToast("Đã cập nhật các ô tiếng Anh theo bài vừa chọn.", "success");
  });

  // Curriculum folder / files / drag-and-drop
  els.poriFolderInput.addEventListener("change", (e) => {
    handleCurriculumFiles(e.target.files);
    e.target.value = "";
  });
  els.poriFilesInput.addEventListener("change", (e) => {
    handleCurriculumFiles(e.target.files);
    e.target.value = "";
  });

  // Keyboard support for label buttons wrapping file inputs
  document.querySelectorAll("label.btn[tabindex]").forEach((lbl) => {
    lbl.addEventListener("keydown", (e) => {
      if (e.key === "Enter" || e.key === " ") {
        e.preventDefault();
        const inp = lbl.querySelector("input[type='file']");
        if (inp) inp.click();
      }
    });
  });

  ["dragenter", "dragover"].forEach((evt) => {
    els.poriDropzone.addEventListener(evt, (e) => {
      e.preventDefault();
      els.poriDropzone.classList.add("drag-over");
    });
  });
  ["dragleave", "drop"].forEach((evt) => {
    els.poriDropzone.addEventListener(evt, (e) => {
      e.preventDefault();
      els.poriDropzone.classList.remove("drag-over");
    });
  });
  els.poriDropzone.addEventListener("drop", (e) => {
    if (e.dataTransfer && e.dataTransfer.files && e.dataTransfer.files.length) {
      handleCurriculumFiles(e.dataTransfer.files);
    }
  });

  // Theme selection
  els.selectTheme.addEventListener("change", () => {
    state.selectedThemeIdx = Number(els.selectTheme.value);
    state.filenameManuallyEdited = false;
    savePrefs();
    loadOrBuildCurrentWeekPlan();
  });

  // Week selection (4 visible buttons + hidden select)
  els.weekButtons.forEach((btn) => {
    btn.addEventListener("click", () => switchToWeek(Number(btn.dataset.week)));
  });
  els.selectWeekNum.addEventListener("change", () => {
    switchToWeek(Number(els.selectWeekNum.value));
  });

  // Holiday toggles (5 buttons Mon-Fri, non-destructive + immediate draft save)
  els.holidayButtons.forEach((btn) => {
    btn.addEventListener("click", () => {
      const d = btn.dataset.holidayDay;
      if (!DAYS.includes(d)) return;
      state.holidays[d] = !state.holidays[d];
      syncHolidaysUI();
      saveCurrentDraft();
    });
  });

  // Metadata live editing + auto-save
  els.inputClassName.addEventListener("input", () => {
    els.previewClassName.textContent = els.inputClassName.value.trim() || "Pori";
    updateSuggestedFilename();
    savePrefs();
    saveCurrentDraft();
  });
  els.inputDateRange.addEventListener("input", () => {
    els.previewDateRange.textContent = els.inputDateRange.value;
    saveCurrentDraft();
  });
  els.inputThemeName.addEventListener("input", () => {
    els.previewThemeName.textContent = els.inputThemeName.value;
    updateSuggestedFilename();
    saveCurrentDraft();
  });
  els.inputFileName.addEventListener("input", () => {
    state.filenameManuallyEdited = true;
    if (els.previewFileName) {
      els.previewFileName.textContent = els.inputFileName.value.trim() || "KeHoachGiangDay.xlsx";
    }
  });

  [els.cellTitle, els.cellTeachers, els.hdrEceVn, els.hdrEceForeign, els.hdrEcePractice].forEach(
    (el) => {
      el.addEventListener("input", () => {
        savePrefs();
        saveCurrentDraft();
      });
    }
  );

  document.querySelectorAll(".time-input").forEach((inp) => {
    inp.addEventListener("input", saveCurrentDraft);
  });

  els.chkSyncPractice.addEventListener("change", () => {
    state.syncPractice = els.chkSyncPractice.checked;
    savePrefs();
    if (state.syncPractice) {
      DAYS.forEach((d) => {
        const src = document.querySelector(`textarea[data-section="ece_vn"][data-day="${d}"]`);
        const dst = document.querySelector(`textarea[data-section="ece_practice"][data-day="${d}"]`);
        if (src && dst) {
          dst.value = src.value;
          autoResizeTextarea(dst);
        }
      });
      saveCurrentDraft();
    }
  });

  // Table cell auto-resize, sync practice, and immediate auto-save
  document.querySelectorAll("textarea[data-section]").forEach((ta) => {
    ta.addEventListener("input", () => {
      autoResizeTextarea(ta);
      if (state.syncPractice && ta.dataset.section === "ece_vn") {
        const dst = document.querySelector(
          `textarea[data-section="ece_practice"][data-day="${ta.dataset.day}"]`
        );
        if (dst) {
          dst.value = ta.value;
          autoResizeTextarea(dst);
        }
      }
      saveCurrentDraft();
    });
  });

  // "Làm lại tuần này" with confirmation dialog
  els.btnAutoFill.addEventListener("click", () => {
    const ok = window.confirm(
      "Cô có chắc muốn làm lại tuần này theo giáo án gốc không?\nCác chữ cô đã sửa trong tuần này sẽ bị thay thế."
    );
    if (!ok) return;
    delete state.drafts[currentDraftKey()];
    safeWriteJson(STORAGE_KEYS.drafts, state.drafts);
    loadOrBuildCurrentWeekPlan({ forceFresh: true });
    showToast("Đã làm lại tuần này theo giáo án gốc.", "success");
  });

  // Lesson pickers
  document.querySelectorAll(".pick-btn").forEach((btn) => {
    btn.addEventListener("click", () => {
      openLessonModal(
        {
          section: btn.dataset.pickSection,
          day: btn.dataset.pickDay,
          slot: btn.dataset.pickSlot || null,
        },
        btn.dataset.defaultSubj || "NTST"
      );
    });
  });

  els.btnOpenCatalog.addEventListener("click", () => openLessonModal(null, "NTST"));
  els.btnCloseModal.addEventListener("click", closeLessonModal);
  els.lessonModal.addEventListener("click", (e) => {
    if (e.target === els.lessonModal) closeLessonModal();
  });
  document.addEventListener("keydown", (e) => {
    if (e.key === "Escape" && !els.lessonModal.classList.contains("hidden")) {
      closeLessonModal();
    }
  });

  // Export buttons (top + bottom + 4-week exports)
  els.btnExportSingle.addEventListener("click", exportSingleWeek);
  if (els.btnExportSingleBottom) {
    els.btnExportSingleBottom.addEventListener("click", exportSingleWeek);
  }
  els.btnExportMulti.addEventListener("click", () => exportFourWeeks("multi"));
  els.btnExportZip.addEventListener("click", () => exportFourWeeks("zip"));
}

function init() {
  bindEvents();

  // Restore saved state from localStorage
  const prefs = safeReadJson(STORAGE_KEYS.prefs, {});
  const savedThemes = safeReadJson(STORAGE_KEYS.themes, []);
  const savedGsheet = safeReadJson(STORAGE_KEYS.gsheet, null);
  const savedDrafts = safeReadJson(STORAGE_KEYS.drafts, {});

  state.drafts = savedDrafts && typeof savedDrafts === "object" ? savedDrafts : {};
  state.weekNumber = Math.max(1, Math.min(4, Number(prefs.weekNumber) || 1));
  state.syncPractice = prefs.syncPractice !== undefined ? Boolean(prefs.syncPractice) : true;

  els.gsheetUrl.value = prefs.gsheetUrl || DEFAULT_GSHEET_URL;
  if (prefs.className) els.inputClassName.value = prefs.className;
  if (prefs.teachers) els.cellTeachers.value = prefs.teachers;
  if (prefs.eceVnHeader) els.hdrEceVn.value = prefs.eceVnHeader;
  if (prefs.eceForeignHeader) els.hdrEceForeign.value = prefs.eceForeignHeader;
  if (prefs.ecePracticeHeader) els.hdrEcePractice.value = prefs.ecePracticeHeader;
  els.chkSyncPractice.checked = state.syncPractice;
  syncWeekButtonsUI();

  // Restore cached themes
  if (Array.isArray(savedThemes) && savedThemes.length) {
    state.themes = savedThemes;
    populateThemeDropdown(prefs.selectedThemeKey || "");
    els.detailsSources.open = false;
  } else {
    populateThemeDropdown("");
    els.detailsSources.open = true;
  }

  // Restore cached Google Sheets data (instant offline-ready load!)
  if (savedGsheet && Array.isArray(savedGsheet.tabs) && savedGsheet.tabs.length) {
    applyGsheetData(savedGsheet, {
      preferredTabName: prefs.selectedTabName || "",
      preferredWeekIdx:
        prefs.selectedEceWeekIdx !== undefined ? Number(prefs.selectedEceWeekIdx) : null,
      updateCurrentEnglishCells: false,
    });
  }

  // Render restored draft or build fresh plan
  loadOrBuildCurrentWeekPlan();

  // If no cached English data yet, silently fetch from the default Google Sheet link
  if (!savedGsheet || !savedGsheet.tabs || !savedGsheet.tabs.length) {
    fetchGoogleSheet({ silent: true });
  }
}

init();
