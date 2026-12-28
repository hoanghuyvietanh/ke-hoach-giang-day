/* Interactive Weekly Teaching Plan Builder */

const DAYS = ["mon", "tue", "wed", "thu", "fri"];
const DAY_NAMES = {
  mon: "Thứ 2",
  tue: "Thứ 3",
  wed: "Thứ 4",
  thu: "Thứ 5",
  fri: "Thứ 6",
};

const state = {
  gsheetData: null,        // { sheet_names, tabs, schedule_info }
  selectedTabIdx: 0,
  selectedEceWeekIdx: 0,
  themes: [],              // list of parsed theme objects
  selectedThemeIdx: 0,
  weekNumber: 1,
  subjectCatalog: {},
  plan: null,              // current editable plan object
  syncPractice: true,
  filenameManuallyEdited: false,
  modalTarget: null,       // null (catalog browse mode) or { section, day, slot }
  modalActiveSubject: "NTST",
};

// DOM references
const $ = (id) => document.getElementById(id);

const els = {
  gsheetUrl: $("gsheetUrl"),
  btnFetchGsheet: $("btnFetchGsheet"),
  gsheetFileInput: $("gsheetFileInput"),
  gsheetStatus: $("gsheetStatus"),
  selectEceTab: $("selectEceTab"),
  selectEceWeek: $("selectEceWeek"),

  poriDirPath: $("poriDirPath"),
  btnScanPori: $("btnScanPori"),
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
  toastTimer = setTimeout(() => {
    els.toast.classList.add("hidden");
  }, 4000);
}

function setStatus(el, text, kind) {
  el.textContent = text;
  el.className = `status-pill status-${kind}`;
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

function makeAbbrev(text) {
  const clean = (text || "")
    .normalize("NFD")
    .replace(/[\u0300-\u036f]/g, "")
    .replace(/đ/g, "d")
    .replace(/Đ/g, "D");
  const words = clean.match(/[A-Za-z0-9]+/g) || [];
  return words.map((w) => w[0].toUpperCase()).join("").slice(0, 8) || "KHGD";
}

function updateSuggestedFilename() {
  if (state.filenameManuallyEdited) return;
  const cls = (els.inputClassName.value || "Pori").trim();
  const w = state.weekNumber || 1;
  const theme = getSelectedTheme();
  const abbrev = theme ? theme.abbrev : makeAbbrev(els.inputThemeName.value);
  els.inputFileName.value = `${cls}-Tuan${w}-${abbrev}.xlsx`;
}

// ---------------------------------------------------------------------------
// Data Loading: Google Sheets & PORI
// ---------------------------------------------------------------------------

async function fetchGoogleSheet() {
  const url = els.gsheetUrl.value.trim();
  if (!url) {
    showToast("Vui lòng nhập link Google Sheets.", "error");
    return;
  }
  setStatus(els.gsheetStatus, "Đang tải...", "loading");
  els.btnFetchGsheet.disabled = true;
  try {
    const res = await fetch("/api/gsheet/fetch", {
      method: "POST",
      headers: { "Content-Type": "application/json" },
      body: JSON.stringify({ url }),
    });
    const json = await res.json();
    if (!res.ok || !json.ok) {
      throw new Error(json.error || "Lỗi tải Google Sheet");
    }
    applyGsheetData(json.data);
    showToast("Đã tải dữ liệu ECE từ Google Sheets thành công!", "success");
  } catch (err) {
    setStatus(els.gsheetStatus, "Lỗi tải", "err");
    showToast(err.message, "error");
  } finally {
    els.btnFetchGsheet.disabled = false;
  }
}

async function uploadGoogleSheetFile(file) {
  setStatus(els.gsheetStatus, "Đang đọc file...", "loading");
  const fd = new FormData();
  fd.append("file", file);
  try {
    const res = await fetch("/api/gsheet/upload", { method: "POST", body: fd });
    const json = await res.json();
    if (!res.ok || !json.ok) {
      throw new Error(json.error || "Không đọc được file Excel.");
    }
    applyGsheetData(json.data);
    showToast(`Đã đọc file ECE: ${file.name}`, "success");
  } catch (err) {
    setStatus(els.gsheetStatus, "Lỗi đọc file", "err");
    showToast(err.message, "error");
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

  // Prefer tab matching current class name (e.g. PORI)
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

  // Try matching current weekNumber among non-empty weeks
  const preferredIdx = tab.weeks.findIndex(
    (w) => w.has_content && w.week_number === state.weekNumber
  );
  state.selectedEceWeekIdx = preferredIdx >= 0 ? preferredIdx : 0;
  els.selectEceWeek.value = String(state.selectedEceWeekIdx);
  els.selectEceWeek.disabled = false;
}

async function scanLocalPori() {
  const dirPath = els.poriDirPath.value.trim();
  if (!dirPath) {
    showToast("Vui lòng nhập đường dẫn thư mục chứa file .docx.", "error");
    return;
  }
  setStatus(els.poriStatus, "Đang quét...", "loading");
  els.btnScanPori.disabled = true;
  try {
    const res = await fetch("/api/pori/scan", {
      method: "POST",
      headers: { "Content-Type": "application/json" },
      body: JSON.stringify({ dir_path: dirPath }),
    });
    const json = await res.json();
    if (!res.ok || !json.ok) {
      throw new Error(json.error || "Không quét được thư mục.");
    }
    applyThemesData(json.themes);
    showToast(`Đã quét ${json.themes.length} chủ đề từ thư mục!`, "success");
  } catch (err) {
    setStatus(els.poriStatus, "Lỗi quét", "err");
    showToast(err.message, "error");
  } finally {
    els.btnScanPori.disabled = false;
  }
}

async function uploadPoriFiles(fileList) {
  if (!fileList || !fileList.length) return;
  setStatus(els.poriStatus, "Đang phân tích...", "loading");
  const fd = new FormData();
  for (const file of fileList) {
    fd.append("files", file);
    fd.append("relative_paths", file.webkitRelativePath || file.name);
  }
  try {
    const res = await fetch("/api/pori/upload", { method: "POST", body: fd });
    const json = await res.json();
    if (!res.ok || !json.ok) {
      throw new Error(json.error || "Không đọc được các file .docx tải lên.");
    }
    applyThemesData(json.themes);
    showToast(`Đã tải lên ${json.themes.length} chủ đề giáo án!`, "success");
  } catch (err) {
    setStatus(els.poriStatus, "Lỗi tải lên", "err");
    showToast(err.message, "error");
  }
}

function applyThemesData(themes) {
  state.themes = themes || [];
  els.selectTheme.innerHTML = "";
  if (!state.themes.length) {
    els.selectTheme.innerHTML = '<option value="">-- Không tìm thấy chủ đề --</option>';
    els.selectTheme.disabled = true;
    setStatus(els.poriStatus, "0 chủ đề", "err");
    return;
  }
  state.themes.forEach((t, idx) => {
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
  setStatus(els.poriStatus, `✓ ${state.themes.length} chủ đề`, "ok");
  rebuildPlanFromSources();
}

// ---------------------------------------------------------------------------
// Build & Render Plan
// ---------------------------------------------------------------------------

async function rebuildPlanFromSources() {
  const theme = getSelectedTheme();
  const eceWeek = getSelectedEceWeek();
  try {
    const res = await fetch("/api/plan/build", {
      method: "POST",
      headers: { "Content-Type": "application/json" },
      body: JSON.stringify({
        theme,
        ece_week: eceWeek,
        week_number: state.weekNumber,
        class_name: els.inputClassName.value.trim() || "Pori",
        teachers: els.cellTeachers.value,
        ece_vn_header: els.hdrEceVn.value.trim() || "ECE class with Ms. Quỳnh",
        ece_foreign_header: els.hdrEceForeign.value.trim() || "ECE class with Mr. Max",
        ece_practice_header: els.hdrEcePractice.value.trim() || "ECE Practice",
      }),
    });
    const json = await res.json();
    if (!res.ok || !json.ok) {
      throw new Error(json.error || "Không tạo được kế hoạch tuần.");
    }
    state.plan = json.plan;
    renderPlanToUI();
  } catch (err) {
    showToast(err.message, "error");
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

  // Time slots
  document.querySelectorAll(".time-input").forEach((inp) => {
    const key = inp.dataset.time;
    if (p.time_slots && p.time_slots[key] !== undefined) {
      inp.value = p.time_slots[key];
    }
  });

  // Editable sections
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
    theme_abbrev: theme ? theme.abbrev : makeAbbrev(themeName),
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

function openLessonModal(target, defaultSubject = "NTST") {
  const theme = getSelectedTheme();
  if (!theme) {
    showToast("Chưa có dữ liệu chủ đề .docx. Hãy quét thư mục PORI hoặc tải file lên trước.", "error");
    return;
  }
  state.modalTarget = target;
  const availableSubjects = Object.keys(theme.subjects || {});
  if (!availableSubjects.length) {
    showToast("Chủ đề hiện tại chưa có file môn học nào.", "error");
    return;
  }

  state.modalActiveSubject = availableSubjects.includes(defaultSubject)
    ? defaultSubject
    : availableSubjects[0];

  if (target) {
    const slotInfo = target.slot ? ` (${target.slot})` : "";
    els.modalTitle.textContent = `Chọn tiết cho ${DAY_NAMES[target.day]}${slotInfo}`;
    els.modalSubtitle.textContent = `Chủ đề: ${theme.theme_name} — Bấm vào bất kỳ tiết học nào để chèn vào bảng`;
  } else {
    els.modalTitle.textContent = `Kho tiết học — ${theme.theme_name}`;
    els.modalSubtitle.textContent = "Xem chi tiết mục tiêu & chuẩn bị của toàn bộ 8 tiết theo từng lĩnh vực";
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
    if (target.slot === "N1") {
      n1 = `N1: ${formattedText}`;
    } else {
      n2 = `N2: ${formattedText}`;
    }
    ta.value = [n1, n2].filter(Boolean).join("\n");
  } else {
    ta.value = formattedText;
  }
  autoResizeTextarea(ta);
  showToast(`Đã chèn vào ${DAY_NAMES[target.day]}!`, "success");
}

function escapeHtml(str) {
  return String(str || "")
    .replace(/&/g, "&amp;")
    .replace(/</g, "&lt;")
    .replace(/>/g, "&gt;")
    .replace(/"/g, "&quot;");
}

// ---------------------------------------------------------------------------
// Export Handlers
// ---------------------------------------------------------------------------

async function downloadBlobResponse(res, fallbackName) {
  if (!res.ok) {
    let msg = "Lỗi xuất file";
    try {
      const errJson = await res.json();
      msg = errJson.error || msg;
    } catch {}
    throw new Error(msg);
  }
  const blob = await res.blob();
  const cd = res.headers.get("Content-Disposition") || "";
  let filename = fallbackName;
  const utf8Match = cd.match(/filename\*=UTF-8''([^;]+)/i);
  if (utf8Match) {
    filename = decodeURIComponent(utf8Match[1]);
  } else {
    const asciiMatch = cd.match(/filename="([^"]+)"/i);
    if (asciiMatch) filename = asciiMatch[1];
  }

  const url = URL.createObjectURL(blob);
  const a = document.createElement("a");
  a.href = url;
  a.download = filename;
  document.body.appendChild(a);
  a.click();
  a.remove();
  setTimeout(() => URL.revokeObjectURL(url), 1000);
}

async function exportSingleWeek() {
  const plan = collectCurrentPlanFromUI();
  const filename = els.inputFileName.value.trim() || `${plan.class_name}-Tuan${plan.week_number}-${plan.theme_abbrev}.xlsx`;
  els.btnExportSingle.disabled = true;
  try {
    const res = await fetch("/api/export/xlsx", {
      method: "POST",
      headers: { "Content-Type": "application/json" },
      body: JSON.stringify({ plan, filename }),
    });
    await downloadBlobResponse(res, filename);
    showToast(`Đã xuất file ${filename}!`, "success");
  } catch (err) {
    showToast(err.message, "error");
  } finally {
    els.btnExportSingle.disabled = false;
  }
}

async function buildAllFourWeekPlans() {
  const theme = getSelectedTheme();
  const tab = getSelectedEceTab();
  const currentPlan = collectCurrentPlanFromUI();
  const plans = [];

  for (let w = 1; w <= 4; w++) {
    if (w === state.weekNumber) {
      // Preserve any manual edits the user made on the currently displayed week!
      plans.push(currentPlan);
      continue;
    }
    const eceWeek = tab
      ? tab.weeks.find((wk) => wk.has_content && wk.week_number === w) || tab.weeks[w - 1] || null
      : null;
    const res = await fetch("/api/plan/build", {
      method: "POST",
      headers: { "Content-Type": "application/json" },
      body: JSON.stringify({
        theme,
        ece_week: eceWeek,
        week_number: w,
        class_name: currentPlan.class_name,
        teachers: currentPlan.teachers,
        ece_vn_header: currentPlan.headers.ece_vn,
        ece_foreign_header: currentPlan.headers.ece_foreign,
        ece_practice_header: currentPlan.headers.ece_practice,
      }),
    });
    const json = await res.json();
    if (json.ok && json.plan) {
      json.plan.time_slots = { ...currentPlan.time_slots };
      json.plan.date_range = currentPlan.date_range || json.plan.date_range;
      json.plan.theme_name = currentPlan.theme_name || json.plan.theme_name;
      plans.push(json.plan);
    }
  }
  return plans;
}

async function exportFourWeeks(mode) {
  const btn = mode === "zip" ? els.btnExportZip : els.btnExportMulti;
  btn.disabled = true;
  try {
    const plans = await buildAllFourWeekPlans();
    const first = plans[0];
    const endpoint = mode === "zip" ? "/api/export/zip" : "/api/export/multi-xlsx";
    const ext = mode === "zip" ? ".zip" : ".xlsx";
    const filename = `${first.class_name}-4Tuan-${first.theme_abbrev}${ext}`;
    const res = await fetch(endpoint, {
      method: "POST",
      headers: { "Content-Type": "application/json" },
      body: JSON.stringify({ plans, filename }),
    });
    await downloadBlobResponse(res, filename);
    showToast(`Đã xuất bộ 4 tuần: ${filename}!`, "success");
  } catch (err) {
    showToast(err.message, "error");
  } finally {
    btn.disabled = false;
  }
}

// ---------------------------------------------------------------------------
// Event Wiring & Bootstrap
// ---------------------------------------------------------------------------

function bindEvents() {
  els.btnFetchGsheet.addEventListener("click", fetchGoogleSheet);
  els.gsheetUrl.addEventListener("keydown", (e) => {
    if (e.key === "Enter") fetchGoogleSheet();
  });
  els.gsheetFileInput.addEventListener("change", (e) => {
    if (e.target.files[0]) uploadGoogleSheetFile(e.target.files[0]);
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

  els.btnScanPori.addEventListener("click", scanLocalPori);
  els.poriDirPath.addEventListener("keydown", (e) => {
    if (e.key === "Enter") scanLocalPori();
  });
  els.poriFolderInput.addEventListener("change", (e) => {
    uploadPoriFiles(e.target.files);
    e.target.value = "";
  });
  els.poriFilesInput.addEventListener("change", (e) => {
    uploadPoriFiles(e.target.files);
    e.target.value = "";
  });

  els.selectTheme.addEventListener("change", () => {
    state.selectedThemeIdx = Number(els.selectTheme.value);
    state.filenameManuallyEdited = false;
    rebuildPlanFromSources();
  });

  els.selectWeekNum.addEventListener("change", () => {
    state.weekNumber = Number(els.selectWeekNum.value);
    state.filenameManuallyEdited = false;
    // Also auto-select matching ECE week if available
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

  // Live metadata sync to preview header
  els.inputClassName.addEventListener("input", () => {
    els.previewClassName.textContent = els.inputClassName.value.trim() || "Pori";
    updateSuggestedFilename();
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

  // Live textarea resize & Ms. Quỳnh -> ECE Practice mirroring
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

  // Quick lesson picker buttons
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

async function init() {
  bindEvents();
  try {
    const res = await fetch("/api/defaults");
    const defaults = await res.json();
    state.subjectCatalog = defaults.subject_catalog || {};
    els.gsheetUrl.value = defaults.default_gsheet_url || "";
    els.poriDirPath.value = defaults.default_pori_dir || "";

    // Automatically load both default sources in parallel on startup!
    const tasks = [];
    if (els.poriDirPath.value) tasks.push(scanLocalPori());
    if (els.gsheetUrl.value) tasks.push(fetchGoogleSheet());
    await Promise.allSettled(tasks);
  } catch (err) {
    showToast("Không thể kết nối tới máy chủ.", "error");
  }
}

init();
