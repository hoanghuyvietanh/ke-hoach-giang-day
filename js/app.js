/* 100% Client-Side Weekly Teaching Plan App (GitHub Pages Ready) */

import {
  DAYS,
  DEFAULT_GSHEET_URL,
  buildDefaultWeekPlan,
  fetchGsheetArrayBuffer,
  makeThemeAbbrev,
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

const STORAGE_KEY = "khgd_user_prefs_v1";

const state = {
  gsheetData: null,
  selectedTabIdx: 0,
  selectedEceWeekIdx: 0,
  themes: [],
  selectedThemeIdx: 0,
  weekNumber: 1,
  plan: null,
  syncPractice: true,
  filenameManuallyEdited: false,
  modalTarget: null,
  modalActiveSubject: "NTST",
};

const $ = (id) => document.getElementById(id);

const els = {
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

  inputClassName: $("inputClassName"),
  inputDateRange: $("inputDateRange"),
  inputThemeName: $("inputThemeName"),
  inputFileName: $("inputFileName"),
  chkSyncPractice: $("chkSyncPractice"),
  btnAutoFill: $("btnAutoFill"),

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

let toastTimer = null;
function showToast(msg, type = "info") {
  els.toast.textContent = msg;
  els.toast.className = `toast ${type === "success" ? "toast-success" : type === "error" ? "toast-error" : ""}`;
  clearTimeout(toastTimer);
  toastTimer = setTimeout(() => els.toast.classList.add("hidden"), 4500);
}

function setStatus(el, text, kind) {
  el.textContent = text;
  el.className = `status-pill status-${kind}`;
}

function loadSavedPrefs() {
  try {
    return JSON.parse(localStorage.getItem(STORAGE_KEY) || "{}");
  } catch {
    return {};
  }
}

function savePrefs() {
  try {
    localStorage.setItem(
      STORAGE_KEY,
      JSON.stringify({
        gsheetUrl: els.gsheetUrl.value.trim(),
        className: els.inputClassName.value.trim(),
        teachers: els.cellTeachers.value,
        eceVnHeader: els.hdrEceVn.value.trim(),
        eceForeignHeader: els.hdrEceForeign.value.trim(),
        ecePracticeHeader: els.hdrEcePractice.value.trim(),
      })
    );
  } catch {}
}

function getSelectedEceTab() {
  if (!state.gsheetData || !state.gsheetData.tabs.length) return null;
  return state.gsheetData.tabs[state.selectedTabIdx] || state.gsheetData.tabs[0];
}

function getSelectedEceWeek() {
  const tab = getSelectedEceTab();
  if (!tab || !tab.weeks.length) return null;
  return tab.weeks[state.selectedEceWeekIdx] || tab.weeks[0];
}

function getSelectedTheme() {
  if (!state.themes.length) return null;
  return state.themes[state.selectedThemeIdx] || state.themes[0];
}

function updateSuggestedFilename() {
  if (state.filenameManuallyEdited) return;
  const cls = (els.inputClassName.value || "Pori").trim();
  const w = state.weekNumber || 1;
  const theme = getSelectedTheme();
  const abbrev = theme ? theme.abbrev : makeThemeAbbrev(els.inputThemeName.value);
  els.inputFileName.value = `${cls}-Tuan${w}-${abbrev}.xlsx`;
}

// ---------------------------------------------------------------------------
// Data Loading: Google Sheets & PORI (.docx / .zip / Folder)
// ---------------------------------------------------------------------------

async function fetchGoogleSheet() {
  const url = els.gsheetUrl.value.trim();
  if (!url) {
    showToast("Vui lòng nhập link Google Sheets.", "error");
    return;
  }
  savePrefs();
  setStatus(els.gsheetStatus, "Đang tải...", "loading");
  els.btnFetchGsheet.disabled = true;
  try {
    const buf = await fetchGsheetArrayBuffer(url);
    const data = await parseGsheetWorkbook(buf);
    applyGsheetData(data);
    showToast("Đã tải dữ liệu ECE từ Google Sheets thành công!", "success");
  } catch (err) {
    setStatus(els.gsheetStatus, "Lỗi tải", "err");
    showToast(err.message || "Không thể tải Google Sheets.", "error");
  } finally {
    els.btnFetchGsheet.disabled = false;
  }
}

async function loadGoogleSheetFile(file) {
  setStatus(els.gsheetStatus, "Đang đọc...", "loading");
  try {
    const buf = await file.arrayBuffer();
    const data = await parseGsheetWorkbook(buf);
    applyGsheetData(data);
    showToast(`Đã đọc file ECE: ${file.name}`, "success");
  } catch (err) {
    setStatus(els.gsheetStatus, "Lỗi đọc file", "err");
    showToast(err.message || "Không đọc được file Excel.", "error");
  }
}

function applyGsheetData(data) {
  state.gsheetData = data;
  const tabs = data.tabs || [];
  els.selectEceTab.innerHTML = "";
  if (!tabs.length) {
    els.selectEceTab.innerHTML = '<option value="">Không tìm thấy bảng WEEK nào</option>';
    els.selectEceTab.disabled = true;
    els.selectEceWeek.disabled = true;
    setStatus(els.gsheetStatus, "0 sheet", "err");
    return;
  }

  tabs.forEach((tab, idx) => {
    const opt = document.createElement("option");
    opt.value = String(idx);
    opt.textContent = `${tab.name} (${tab.non_empty_weeks} tuần có nội dung)`;
    els.selectEceTab.appendChild(opt);
  });

  const clsUpper = (els.inputClassName.value || "PORI").toUpperCase();
  const matchIdx = tabs.findIndex((t) => t.name.toUpperCase().includes(clsUpper));
  state.selectedTabIdx = matchIdx >= 0 ? matchIdx : 0;
  els.selectEceTab.value = String(state.selectedTabIdx);
  els.selectEceTab.disabled = false;

  populateEceWeeks();
  setStatus(els.gsheetStatus, `✓ ${tabs.length} sheet`, "ok");
  rebuildPlanFromSources();
}

function populateEceWeeks() {
  const tab = getSelectedEceTab();
  els.selectEceWeek.innerHTML = "";
  if (!tab || !tab.weeks.length) {
    els.selectEceWeek.innerHTML = '<option value="">-- Không có tuần --</option>';
    els.selectEceWeek.disabled = true;
    return;
  }

  tab.weeks.forEach((w, idx) => {
    const opt = document.createElement("option");
    opt.value = String(idx);
    opt.textContent = w.has_content ? w.label : `${w.label} (trống)`;
    els.selectEceWeek.appendChild(opt);
  });

  const preferredIdx = tab.weeks.findIndex(
    (w) => w.has_content && w.week_number === state.weekNumber
  );
  state.selectedEceWeekIdx = preferredIdx >= 0 ? preferredIdx : 0;
  els.selectEceWeek.value = String(state.selectedEceWeekIdx);
  els.selectEceWeek.disabled = false;
}

async function handleCurriculumFiles(fileList) {
  if (!fileList || !fileList.length) return;
  setStatus(els.poriStatus, "Đang phân tích...", "loading");
  try {
    const themes = await parseCurriculumFileList(fileList);
    if (!themes.length) {
      setStatus(els.poriStatus, "Không có .docx", "err");
      showToast("Không tìm thấy file .docx hợp lệ trong các tệp vừa chọn.", "error");
      return;
    }
    state.themes = themes;
    els.selectTheme.innerHTML = "";
    themes.forEach((t, idx) => {
      const subjCount = Object.keys(t.subjects || {}).length;
      const prefix = t.theme_number < 999 ? `Chủ đề ${t.theme_number}: ` : "";
      const dates = t.raw_dates ? ` (${t.raw_dates})` : "";
      const opt = document.createElement("option");
      opt.value = String(idx);
      opt.textContent = `${prefix}${t.theme_name}${dates} [${subjCount} môn]`;
      els.selectTheme.appendChild(opt);
    });
    state.selectedThemeIdx = 0;
    els.selectTheme.value = "0";
    els.selectTheme.disabled = false;
    state.filenameManuallyEdited = false;
    setStatus(els.poriStatus, `✓ ${themes.length} chủ đề`, "ok");
    rebuildPlanFromSources();
    showToast(`Đã đọc xong ${themes.length} chủ đề giáo án!`, "success");
  } catch (err) {
    setStatus(els.poriStatus, "Lỗi đọc file", "err");
    showToast(err.message || "Lỗi khi phân tích file .docx/.zip.", "error");
  }
}

// ---------------------------------------------------------------------------
// Plan Assembly & Live Rendering
// ---------------------------------------------------------------------------

function rebuildPlanFromSources() {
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
}

function renderPlanToUI() {
  const p = state.plan;
  if (!p) return;

  els.cellTitle.value = p.title || "KẾ HOẠCH GIẢNG DẠY";
  if (p.date_range) els.inputDateRange.value = p.date_range;
  if (p.theme_name) els.inputThemeName.value = p.theme_name;
  els.inputClassName.value = p.class_name || "Pori";
  els.cellTeachers.value = p.teachers || "";

  els.previewWeekLabel.textContent = `Tuần ${p.week_number}:`;
  els.previewDateRange.textContent = els.inputDateRange.value;
  els.previewThemeName.textContent = els.inputThemeName.value;
  els.previewClassName.textContent = p.class_name || "Pori";

  els.hdrEceVn.value = p.headers?.ece_vn || "ECE class with Ms. Quỳnh";
  els.hdrEceForeign.value = p.headers?.ece_foreign || "ECE class with Mr. Max";
  els.hdrEcePractice.value = p.headers?.ece_practice || "ECE Practice";

  document.querySelectorAll(".time-input").forEach((inp) => {
    const key = inp.dataset.time;
    if (p.time_slots && p.time_slots[key] !== undefined) {
      inp.value = p.time_slots[key];
    }
  });

  document.querySelectorAll("textarea[data-section]").forEach((ta) => {
    const sec = ta.dataset.section;
    const day = ta.dataset.day;
    ta.value = (p[sec] && p[sec][day]) || "";
    autoResizeTextarea(ta);
  });

  updateSuggestedFilename();
}

function autoResizeTextarea(ta) {
  ta.style.height = "auto";
  ta.style.height = Math.max(46, ta.scrollHeight + 4) + "px";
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
    showToast("Hãy chọn thư mục PORI hoặc tải file .docx / .zip lên trước.", "error");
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
    const slotInfo = target.slot ? ` (${target.slot})` : "";
    els.modalTitle.textContent = `Chọn tiết cho ${DAY_NAMES[target.day]}${slotInfo}`;
    els.modalSubtitle.textContent = `Chủ đề: ${theme.theme_name} — Bấm vào bất kỳ tiết nào để chèn vào bảng`;
  } else {
    els.modalTitle.textContent = `Kho tiết học — ${theme.theme_name}`;
    els.modalSubtitle.textContent = "Xem mục tiêu & chuẩn bị của toàn bộ 8 tiết theo từng lĩnh vực";
  }

  renderModalTabs(theme);
  renderModalLessons(theme);
  els.lessonModal.classList.remove("hidden");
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
    card.innerHTML = `
      <div class="lesson-item-top">
        <div class="lesson-title">Tiết ${lesson.index}: ${escapeHtml(lesson.formatted)}</div>
        <span class="lesson-week-badge">Gợi ý Tuần ${weekGuess}</span>
      </div>
      ${lesson.goal ? `<div class="lesson-meta"><strong>Mục tiêu:</strong> ${escapeHtml(lesson.goal)}</div>` : ""}
      ${lesson.prep ? `<div class="lesson-meta"><strong>Chuẩn bị:</strong> ${escapeHtml(lesson.prep)}</div>` : ""}
    `;
    card.addEventListener("click", () => {
      if (!state.modalTarget) return;
      insertLessonIntoTarget(state.modalTarget, lesson.formatted);
      closeLessonModal();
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
  showToast(`Đã chèn vào ${DAY_NAMES[target.day]}!`, "success");
}

// ---------------------------------------------------------------------------
// Client-Side Downloads (XLSX & ZIP)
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
    showToast(`Đã xuất file ${filename}!`, "success");
  } catch (err) {
    showToast(err.message || "Lỗi xuất Excel.", "error");
  } finally {
    els.btnExportSingle.disabled = false;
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
      showToast(`Đã xuất bộ 4 tuần: ${filename}!`, "success");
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
      showToast(`Đã xuất bộ 4 tuần: ${filename}!`, "success");
    }
  } catch (err) {
    showToast(err.message || "Lỗi xuất 4 tuần.", "error");
  } finally {
    btn.disabled = false;
  }
}

// ---------------------------------------------------------------------------
// Events & Initialization
// ---------------------------------------------------------------------------

function bindEvents() {
  els.btnFetchGsheet.addEventListener("click", fetchGoogleSheet);
  els.gsheetUrl.addEventListener("keydown", (e) => {
    if (e.key === "Enter") fetchGoogleSheet();
  });
  els.gsheetFileInput.addEventListener("change", (e) => {
    if (e.target.files[0]) loadGoogleSheetFile(e.target.files[0]);
    e.target.value = "";
  });

  els.selectEceTab.addEventListener("change", () => {
    state.selectedTabIdx = Number(els.selectEceTab.value);
    populateEceWeeks();
    rebuildPlanFromSources();
  });
  els.selectEceWeek.addEventListener("change", () => {
    state.selectedEceWeekIdx = Number(els.selectEceWeek.value);
    rebuildPlanFromSources();
  });

  els.poriFolderInput.addEventListener("change", (e) => {
    handleCurriculumFiles(e.target.files);
    e.target.value = "";
  });
  els.poriFilesInput.addEventListener("change", (e) => {
    handleCurriculumFiles(e.target.files);
    e.target.value = "";
  });

  // Drag & drop support for PORI .zip / .docx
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

  els.selectTheme.addEventListener("change", () => {
    state.selectedThemeIdx = Number(els.selectTheme.value);
    state.filenameManuallyEdited = false;
    rebuildPlanFromSources();
  });

  els.selectWeekNum.addEventListener("change", () => {
    state.weekNumber = Number(els.selectWeekNum.value);
    state.filenameManuallyEdited = false;
    const tab = getSelectedEceTab();
    if (tab) {
      const idx = tab.weeks.findIndex(
        (w) => w.has_content && w.week_number === state.weekNumber
      );
      if (idx >= 0) {
        state.selectedEceWeekIdx = idx;
        els.selectEceWeek.value = String(idx);
      }
    }
    rebuildPlanFromSources();
  });

  els.inputClassName.addEventListener("input", () => {
    els.previewClassName.textContent = els.inputClassName.value.trim() || "Pori";
    updateSuggestedFilename();
    savePrefs();
  });
  els.inputDateRange.addEventListener("input", () => {
    els.previewDateRange.textContent = els.inputDateRange.value;
  });
  els.inputThemeName.addEventListener("input", () => {
    els.previewThemeName.textContent = els.inputThemeName.value;
    updateSuggestedFilename();
  });
  els.inputFileName.addEventListener("input", () => {
    state.filenameManuallyEdited = true;
  });

  [els.cellTeachers, els.hdrEceVn, els.hdrEceForeign, els.hdrEcePractice].forEach((el) => {
    el.addEventListener("input", savePrefs);
  });

  els.chkSyncPractice.addEventListener("change", () => {
    state.syncPractice = els.chkSyncPractice.checked;
    if (state.syncPractice) {
      DAYS.forEach((d) => {
        const src = document.querySelector(`textarea[data-section="ece_vn"][data-day="${d}"]`);
        const dst = document.querySelector(`textarea[data-section="ece_practice"][data-day="${d}"]`);
        if (src && dst) {
          dst.value = src.value;
          autoResizeTextarea(dst);
        }
      });
    }
  });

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
    });
  });

  els.btnAutoFill.addEventListener("click", () => {
    rebuildPlanFromSources();
    showToast("Đã tự động điền lại dữ liệu theo Tuần đã chọn.", "success");
  });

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

  els.btnExportSingle.addEventListener("click", exportSingleWeek);
  els.btnExportMulti.addEventListener("click", () => exportFourWeeks("multi"));
  els.btnExportZip.addEventListener("click", () => exportFourWeeks("zip"));
}

function init() {
  bindEvents();
  const prefs = loadSavedPrefs();
  els.gsheetUrl.value = prefs.gsheetUrl || DEFAULT_GSHEET_URL;
  if (prefs.className) els.inputClassName.value = prefs.className;
  if (prefs.teachers) els.cellTeachers.value = prefs.teachers;
  if (prefs.eceVnHeader) els.hdrEceVn.value = prefs.eceVnHeader;
  if (prefs.eceForeignHeader) els.hdrEceForeign.value = prefs.eceForeignHeader;
  if (prefs.ecePracticeHeader) els.hdrEcePractice.value = prefs.ecePracticeHeader;

  rebuildPlanFromSources();
  fetchGoogleSheet();
}

init();
