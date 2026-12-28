/* Browser-side parsers for Google Sheets ECE workbooks and PORI .docx/.zip files */

export const DEFAULT_GSHEET_URL =
  "https://docs.google.com/spreadsheets/d/1WqhQwhLqQiyJYDAl4bbVyw6MW8wlPQ7n/htmlview";

export const DAYS = ["mon", "tue", "wed", "thu", "fri"];

export const SUBJECT_CATALOG = {
  NTST: { code: "NTST", name: "Nghệ thuật sáng tạo", prefix: "NTST" },
  KH: { code: "KH", name: "Khoa học", prefix: "KH" },
  TCSK: { code: "TCSK", name: "Thể chất & Sức khỏe", prefix: "TCSK" },
  CXXH: { code: "CXXH", name: "Cảm xúc xã hội", prefix: "CXXH" },
  TOAN: { code: "TOAN", name: "Toán học", prefix: "Toán" },
  NN: { code: "NN", name: "Ngôn ngữ", prefix: "NN" },
};

// ---------------------------------------------------------------------------
// Text helpers
// ---------------------------------------------------------------------------

export function stripAccents(text) {
  return String(text || "")
    .normalize("NFD")
    .replace(/[\u0300-\u036f]/g, "")
    .replace(/đ/g, "d")
    .replace(/Đ/g, "D");
}

export function makeThemeAbbrev(themeName) {
  const clean = stripAccents(themeName);
  const words = clean.match(/[A-Za-z0-9]+/g) || [];
  return words.map((w) => w[0].toUpperCase()).join("").slice(0, 8) || "KHGD";
}

export function formatDateRangeVn(rawRange) {
  const cleaned = String(rawRange || "").trim();
  const m = cleaned.match(
    /(\d{1,2})\s*[-/]\s*(\d{1,2})\s*(?:đến|đên|-|–)\s*(\d{1,2})\s*[-/]\s*(\d{1,2})/i
  );
  if (m) {
    return `Từ ngày ${parseInt(m[1], 10)} tháng ${parseInt(m[2], 10)} Đến ngày ${parseInt(m[3], 10)} tháng ${parseInt(m[4], 10)}.`;
  }
  return cleaned;
}

// ---------------------------------------------------------------------------
// Google Sheets Fetch & ExcelJS Parser
// ---------------------------------------------------------------------------

export function extractGsheetId(urlOrId) {
  const text = String(urlOrId || "").trim();
  if (!text) throw new Error("Bạn chưa nhập link bảng tiếng Anh.");
  const m = text.match(/\/spreadsheets\/d\/([a-zA-Z0-9_-]+)/);
  if (m) return m[1];
  if (/^[a-zA-Z0-9_-]{20,}$/.test(text)) return text;
  throw new Error(
    "Đường dẫn chưa đúng định dạng link Google Sheets. Hãy sao chép lại toàn bộ link rồi dán vào ô."
  );
}

export async function fetchGsheetArrayBuffer(urlOrId) {
  const sheetId = extractGsheetId(urlOrId);
  const exportUrl = `https://docs.google.com/spreadsheets/d/${sheetId}/export?format=xlsx`;
  let resp;
  try {
    resp = await fetch(exportUrl, { mode: "cors", credentials: "omit" });
  } catch {
    throw new Error(
      "Không tải được link Google Sheets. Hãy kiểm tra lại kết nối mạng, đảm bảo link đã bật chia sẻ 'Bất kỳ ai có đường liên kết đều có thể xem', hoặc bấm 'Chọn file Excel từ máy'."
    );
  }
  if (!resp.ok) {
    throw new Error(
      "Không mở được link Google Sheets. Hãy kiểm tra lại quyền chia sẻ công khai của link, hoặc tải file Excel về máy rồi bấm 'Chọn file Excel từ máy'."
    );
  }
  const ct = (resp.headers.get("content-type") || "").toLowerCase();
  const buf = await resp.arrayBuffer();
  const sig = new Uint8Array(buf.slice(0, 2));
  if (ct.includes("html") && !(sig[0] === 0x50 && sig[1] === 0x4b)) {
    throw new Error(
      "Link Google Sheets chưa bật quyền xem công khai. Hãy mở chia sẻ 'Bất kỳ ai có đường liên kết đều có thể xem' hoặc bấm 'Chọn file Excel từ máy'."
    );
  }
  return buf;
}

function cellValueToString(val) {
  if (val === null || val === undefined) return "";
  if (typeof val === "string") return val;
  if (typeof val === "number" || typeof val === "boolean") return String(val);
  if (val instanceof Date) return val.toLocaleDateString("vi-VN");
  if (typeof val === "object") {
    if (Array.isArray(val.richText)) {
      return val.richText.map((r) => r.text || "").join("");
    }
    if (typeof val.text === "string") return val.text;
    if (val.text && Array.isArray(val.text.richText)) {
      return val.text.richText.map((r) => r.text || "").join("");
    }
    if (val.result !== undefined) return cellValueToString(val.result);
    if (val.hyperlink && !val.text) return String(val.hyperlink);
  }
  return String(val);
}

function normalizeCellText(raw) {
  return raw
    .replace(/\r\n/g, "\n")
    .replace(/\r/g, "\n")
    .split("\n")
    .map((line) => line.replace(/\s+$/, ""))
    .join("\n")
    .trim();
}

function colLettersToNum(letters) {
  let num = 0;
  for (let i = 0; i < letters.length; i++) {
    num = num * 26 + (letters.charCodeAt(i) - 64);
  }
  return num;
}

function parseMergeRanges(ws) {
  const merges = (ws.model && Array.isArray(ws.model.merges)) ? ws.model.merges : [];
  const ranges = [];
  for (const ref of merges) {
    const m = String(ref).match(/^([A-Z]+)(\d+):([A-Z]+)(\d+)$/i);
    if (m) {
      ranges.push({
        minCol: colLettersToNum(m[1].toUpperCase()),
        minRow: parseInt(m[2], 10),
        maxCol: colLettersToNum(m[3].toUpperCase()),
        maxRow: parseInt(m[4], 10),
      });
    }
  }
  return ranges;
}

function getMasterText(ws, r, c) {
  const cell = ws.getRow(r).getCell(c);
  if (!cell) return "";
  // Skip slave cells inside merged ranges so text is never duplicated
  if (cell.isMerged && cell.master && cell.master.address !== cell.address) {
    return "";
  }
  return normalizeCellText(cellValueToString(cell.value));
}

function collectDayText(ws, rStart, rEnd, colIdx) {
  const parts = [];
  for (let r = rStart; r <= rEnd; r++) {
    const txt = getMasterText(ws, r, colIdx);
    if (txt) parts.push(txt);
  }
  return parts.join("\n").trim();
}

function parseSingleEceSheet(ws) {
  const maxRow = ws.rowCount || 0;
  const maxCol = Math.min(ws.columnCount || 6, 10);
  const merges = parseMergeRanges(ws);

  const getColAMergeEnd = (row) => {
    for (const mr of merges) {
      if (mr.minCol === 1 && mr.minRow === row) return mr.maxRow;
    }
    return row;
  };

  const isWideBanner = (row) =>
    merges.some((mr) => mr.minRow === row && mr.minCol === 1 && mr.maxCol >= 5);

  let dayCols = [2, 3, 4, 5, 6];
  let currentPeriod = "";
  const weeks = [];
  let r = 1;

  while (r <= maxRow) {
    const aVal = getMasterText(ws, r, 1);
    const rowVals = [];
    for (let c = 1; c <= Math.min(maxCol, 7); c++) {
      rowVals.push(getMasterText(ws, r, c));
    }

    const upperVals = rowVals.map((v) => v.toUpperCase());
    if (upperVals.includes("MON") && (upperVals.includes("TUE") || upperVals.includes("WED"))) {
      const found = [];
      for (const k of ["MON", "TUE", "WED", "THU", "FRI"]) {
        const idx = upperVals.indexOf(k);
        if (idx >= 0) found.push(idx + 1);
      }
      if (found.length === 5) dayCols = found;
      r++;
      continue;
    }

    if (aVal && !/^(WEEK|TUẦN|TEACHER|MR\.?|MS\.?)/i.test(aVal)) {
      if (isWideBanner(r) && aVal.toLowerCase() !== "kế hoạch giảng dạy") {
        currentPeriod = aVal;
      }
      r++;
      continue;
    }

    if (/^(WEEK|TUẦN)\s*\d+/i.test(aVal)) {
      let rEnd = getColAMergeEnd(r);
      if (rEnd === r) {
        let probe = r + 1;
        while (probe <= maxRow && !getMasterText(ws, probe, 1)) {
          const hasAny = dayCols.some((col) => Boolean(getMasterText(ws, probe, col)));
          if (!hasAny) break;
          rEnd = probe;
          probe++;
        }
      }

      const vnTeacherDays = {};
      for (let i = 0; i < 5; i++) {
        vnTeacherDays[DAYS[i]] = collectDayText(ws, r, rEnd, dayCols[i]);
      }

      let nextR = rEnd + 1;
      while (
        nextR <= maxRow &&
        nextR <= rEnd + 2 &&
        ![1, ...dayCols].some((col) => Boolean(getMasterText(ws, nextR, col)))
      ) {
        nextR++;
      }

      let foreignLabel = "Teacher Max";
      const foreignTeacherDays = { mon: "", tue: "", wed: "", thu: "", fri: "" };
      let consumedUntil = rEnd;

      if (nextR <= maxRow) {
        const nextA = getMasterText(ws, nextR, 1);
        if (nextA && /^(TEACHER|MR\.?|MS\.?|FOREIGN|GVNN)/i.test(nextA)) {
          foreignLabel = nextA.split("\n")[0].trim();
          let fEnd = getColAMergeEnd(nextR);
          if (fEnd === nextR) {
            let probe = nextR + 1;
            while (probe <= maxRow && !getMasterText(ws, probe, 1)) {
              const hasAny = dayCols.some((col) => Boolean(getMasterText(ws, probe, col)));
              if (!hasAny) break;
              fEnd = probe;
              probe++;
            }
          }
          for (let i = 0; i < 5; i++) {
            foreignTeacherDays[DAYS[i]] = collectDayText(ws, nextR, fEnd, dayCols[i]);
          }
          consumedUntil = fEnd;
        }
      }

      const singleLineTitle = aVal.replace(/\n+/g, " ");
      const wm = singleLineTitle.match(/^(?:WEEK|TUẦN)\s*(\d+)\s*(.*)$/i);
      const weekNum = wm ? parseInt(wm[1], 10) : weeks.length + 1;
      const topic = wm ? wm[2].replace(/^[\s\-()]+|[\s\-()]+$/g, "") : "";
      const hasContent =
        Object.values(vnTeacherDays).some(Boolean) ||
        Object.values(foreignTeacherDays).some(Boolean);

      let label = `Week ${weekNum}`;
      if (topic) label += ` (${topic})`;
      if (currentPeriod) label = `[${currentPeriod}] ${label}`;

      weeks.push({
        id: `w${weeks.length + 1}`,
        week_number: weekNum,
        raw_title: singleLineTitle,
        topic,
        period: currentPeriod,
        label,
        has_content: hasContent,
        vn_teacher: vnTeacherDays,
        foreign_teacher_label: foreignLabel,
        foreign_teacher: foreignTeacherDays,
      });

      r = consumedUntil + 1;
      continue;
    }

    r++;
  }

  return {
    name: ws.name,
    weeks,
    non_empty_weeks: weeks.filter((w) => w.has_content).length,
  };
}

export async function parseGsheetWorkbook(arrayBuffer) {
  if (typeof window.ExcelJS === "undefined") {
    throw new Error("Thư viện ExcelJS chưa tải xong. Vui lòng kiểm tra kết nối mạng và tải lại trang.");
  }
  const wb = new window.ExcelJS.Workbook();
  await wb.xlsx.load(arrayBuffer);

  const tabs = [];
  wb.eachSheet((ws) => {
    const parsed = parseSingleEceSheet(ws);
    if (parsed.weeks.length > 0) {
      tabs.push(parsed);
    }
  });

  return {
    sheet_names: tabs.map((t) => t.name),
    tabs,
  };
}

// ---------------------------------------------------------------------------
// PORI .docx & .zip Client-Side Parser
// ---------------------------------------------------------------------------

function detectSubjectFromText(rawText) {
  const targetNoAcc = stripAccents(String(rawText || "").toLowerCase());
  if (
    targetNoAcc.includes("ntst") ||
    targetNoAcc.includes("nghe thuat") ||
    targetNoAcc.includes("creative arts")
  ) {
    return "NTST";
  }
  if (
    targetNoAcc.includes("tc va sk") ||
    targetNoAcc.includes("tcsk") ||
    targetNoAcc.includes("the chat") ||
    targetNoAcc.includes("physical")
  ) {
    return "TCSK";
  }
  if (
    targetNoAcc.includes("toan") ||
    targetNoAcc.includes("number") ||
    targetNoAcc.includes("math")
  ) {
    return "TOAN";
  }
  if (
    targetNoAcc.includes("ngon ngu") ||
    targetNoAcc.includes("language") ||
    /\bnn\b/.test(targetNoAcc)
  ) {
    return "NN";
  }
  if (
    /\bkh\b/.test(targetNoAcc) ||
    targetNoAcc.includes("khoa hoc") ||
    targetNoAcc.includes("science")
  ) {
    return "KH";
  }
  if (targetNoAcc.includes("cxxh") || targetNoAcc.includes("cam xuc")) {
    return "CXXH";
  }
  return "OTHER";
}

export function detectSubjectCode(filename, headerText = "") {
  const byName = detectSubjectFromText(filename);
  if (byName !== "OTHER") return byName;
  return detectSubjectFromText(headerText);
}

export function formatLessonForCell(subjectCode, subtype, title) {
  const prefix = (SUBJECT_CATALOG[subjectCode] && SUBJECT_CATALOG[subjectCode].prefix) || subjectCode;
  if (subjectCode === "NTST" && subtype) {
    return `NTST (${subtype}): ${title}`;
  }
  return `${prefix}: ${title}`;
}

export function parseThemeFolderName(folderName) {
  const m = String(folderName || "")
    .trim()
    .match(/Chủ đề\s*(\d+)\s*\(([^)]+)\)\s*[-–]\s*(.+)$/i);
  if (m) {
    const num = parseInt(m[1], 10);
    const rawDates = m[2].trim();
    let title = m[3].trim();
    if (title && title[0] === title[0].toLowerCase()) {
      title = title[0].toUpperCase() + title.slice(1);
    }
    return {
      theme_number: num,
      raw_dates: rawDates,
      formatted_dates: formatDateRangeVn(rawDates),
      theme_name: title,
      abbrev: makeThemeAbbrev(title),
    };
  }
  const cleanName = String(folderName || "Chủ đề").trim();
  return {
    theme_number: 999,
    raw_dates: "",
    formatted_dates: "",
    theme_name: cleanName,
    abbrev: makeThemeAbbrev(cleanName),
  };
}

function extractParagraphsFromDocxXml(xmlString) {
  const parser = new DOMParser();
  const xmlDoc = parser.parseFromString(xmlString, "application/xml");
  const paragraphs = [];

  const pNodes = xmlDoc.getElementsByTagNameNS("*", "p");
  for (let i = 0; i < pNodes.length; i++) {
    const pNode = pNodes[i];
    let text = "";
    const walker = xmlDoc.createTreeWalker(pNode, NodeFilter.SHOW_ELEMENT);
    let curr = walker.nextNode();
    while (curr) {
      const local = curr.localName || curr.nodeName.split(":").pop();
      if (local === "t") {
        text += curr.textContent || "";
      } else if (local === "tab") {
        text += "\t";
      } else if (local === "br" || local === "cr") {
        text += "\n";
      }
      curr = walker.nextNode();
    }
    const trimmed = text.trim();
    if (trimmed) {
      // Split paragraphs containing soft breaks if they start a new Tiết
      for (const part of trimmed.split("\n")) {
        const pt = part.trim();
        if (pt) paragraphs.push(pt);
      }
    }
  }
  return paragraphs;
}

export async function parseDocxArrayBuffer(arrayBuffer, filename) {
  if (typeof window.JSZip === "undefined") {
    throw new Error("Thư viện JSZip chưa tải xong. Vui lòng kiểm tra kết nối mạng.");
  }
  const zip = await window.JSZip.loadAsync(arrayBuffer);
  const docFile = zip.file("word/document.xml");
  if (!docFile) {
    throw new Error(`File ${filename} không phải định dạng .docx hợp lệ.`);
  }
  const xmlString = await docFile.async("string");
  const paragraphs = extractParagraphsFromDocxXml(xmlString);

  const headerSnippet = paragraphs.slice(0, 12).join(" ");
  const subjectCode = detectSubjectCode(filename, headerSnippet);

  let docThemeName = "";
  let docThemeNum = null;
  let docDateRaw = "";

  for (const p of paragraphs.slice(0, 15)) {
    const tm = p.match(/^Chủ đề\s*(\d+)\s*[:\-–]\s*(.+)$/i);
    if (tm) {
      docThemeNum = parseInt(tm[1], 10);
      docThemeName = tm[2].trim();
    } else if (/^\d{1,2}\s*[-/]\s*\d{1,2}\s*[-–đến]+\s*\d{1,2}\s*[-/]\s*\d{1,2}$/i.test(p)) {
      docDateRaw = p;
    }
  }

  const lessons = [];
  let currentLesson = null;
  const tietRe = /^Tiết\s*(\d+)\s*(?:\(([^)]+)\))?\s*[:.\-–]?\s*(.*)$/i;

  for (const p of paragraphs) {
    const m = p.match(tietRe);
    if (m) {
      if (currentLesson) lessons.push(currentLesson);
      const numLabel = parseInt(m[1], 10);
      const subtype = (m[2] || "").trim();
      const title = (m[3] || "").trim();
      const seq = lessons.length + 1;
      currentLesson = {
        index: seq,
        doc_number: numLabel,
        subtype,
        title,
        raw: p,
        formatted: formatLessonForCell(subjectCode, subtype, title),
        goal: "",
        prep: "",
      };
    } else if (currentLesson) {
      const cleanP = p.replace(/^[•\-*\s]+/, "").trim();
      if (/^Mục tiêu\s*:/i.test(cleanP) && !currentLesson.goal) {
        currentLesson.goal = cleanP.replace(/^Mục tiêu\s*:\s*/i, "");
      } else if (/^Chuẩn bị\s*:/i.test(cleanP) && !currentLesson.prep) {
        currentLesson.prep = cleanP.replace(/^Chuẩn bị\s*:\s*/i, "");
      }
    }
  }
  if (currentLesson) lessons.push(currentLesson);

  return {
    filename,
    subject_code: subjectCode,
    subject_name: (SUBJECT_CATALOG[subjectCode] && SUBJECT_CATALOG[subjectCode].name) || subjectCode,
    doc_theme_number: docThemeNum,
    doc_theme_name: docThemeName,
    doc_date_raw: docDateRaw,
    lessons,
  };
}

export function makeThemeKey(meta, folderName) {
  if (meta && meta.theme_number && meta.theme_number < 999) {
    return `cd_${meta.theme_number}`;
  }
  const slug = stripAccents(String(folderName || (meta && meta.theme_name) || "chu_de").toLowerCase())
    .replace(/[^a-z0-9]+/g, "_")
    .replace(/^_+|_+$/g, "");
  return `cd_custom_${slug || "1"}`;
}

export async function parseCurriculumFileList(fileList) {
  if (typeof window.JSZip === "undefined") {
    throw new Error("Trình duyệt chưa tải xong công cụ đọc giáo án. Hãy kiểm tra mạng và tải lại trang.");
  }
  const grouped = new Map();

  for (const file of Array.from(fileList)) {
    const rel = (file.webkitRelativePath || file.name).replace(/\\/g, "/").replace(/^\/+|\/+$/g, "");
    const base = rel.split("/").pop();
    if (!base || base.startsWith("~$") || base.startsWith(".")) continue;

    if (base.toLowerCase().endsWith(".zip")) {
      const buf = await file.arrayBuffer();
      const zip = await window.JSZip.loadAsync(buf);
      const entries = Object.values(zip.files);
      for (const entry of entries) {
        if (entry.dir) continue;
        const zname = entry.name.replace(/\\/g, "/").replace(/^\/+|\/+$/g, "");
        const zbase = zname.split("/").pop();
        if (
          !zbase ||
          !zbase.toLowerCase().endsWith(".docx") ||
          zbase.startsWith("~$") ||
          zname.includes("__MACOSX")
        ) {
          continue;
        }
        const parts = zname.split("/");
        const folder = parts.length >= 2 ? parts[parts.length - 2] : base.replace(/\.zip$/i, "");
        const docBuf = await entry.async("arraybuffer");
        if (!grouped.has(folder)) grouped.set(folder, []);
        grouped.get(folder).push({ name: zbase, buf: docBuf });
      }
    } else if (base.toLowerCase().endsWith(".docx")) {
      const parts = rel.split("/");
      const folder = parts.length >= 2 ? parts[parts.length - 2] : "Chủ đề tải lên";
      const docBuf = await file.arrayBuffer();
      if (!grouped.has(folder)) grouped.set(folder, []);
      grouped.get(folder).push({ name: base, buf: docBuf });
    }
  }

  const themes = [];
  for (const [folderName, items] of grouped.entries()) {
    const meta = parseThemeFolderName(folderName);
    const subjects = {};
    items.sort((a, b) => a.name.localeCompare(b.name, "vi"));

    for (const item of items) {
      const parsed = await parseDocxArrayBuffer(item.buf, item.name);
      subjects[parsed.subject_code] = parsed;
      if (meta.theme_number === 999 && parsed.doc_theme_number) {
        meta.theme_number = parsed.doc_theme_number;
      }
      if (folderName === "Chủ đề tải lên" && parsed.doc_theme_name) {
        meta.theme_name = parsed.doc_theme_name;
        meta.abbrev = makeThemeAbbrev(parsed.doc_theme_name);
      }
      if (!meta.raw_dates && parsed.doc_date_raw) {
        meta.raw_dates = parsed.doc_date_raw;
        meta.formatted_dates = formatDateRangeVn(parsed.doc_date_raw);
      }
    }

    if (Object.keys(subjects).length > 0) {
      const stableKey = makeThemeKey(meta, folderName);
      themes.push({
        key: stableKey,
        id: stableKey,
        folder_name: folderName,
        theme_number: meta.theme_number,
        theme_name: meta.theme_name,
        raw_dates: meta.raw_dates,
        formatted_dates: meta.formatted_dates,
        abbrev: meta.abbrev,
        subjects,
      });
    }
  }

  themes.sort((a, b) => a.theme_number - b.theme_number || a.folder_name.localeCompare(b.folder_name, "vi"));
  return themes;
}

// ---------------------------------------------------------------------------
// Weekly Plan Assembler
// ---------------------------------------------------------------------------

export function buildDefaultWeekPlan({
  theme = null,
  eceWeek = null,
  weekNumber = 1,
  className = "Pori",
  teachers = "1. Hoàng Nhật Hà\n2. Hoàng Thị Nam\n3. Lừu Thị Trà",
  eceVnHeader = "ECE class with Ms. Quỳnh",
  eceForeignHeader = "ECE class with Mr. Max",
  ecePracticeHeader = "ECE Practice",
} = {}) {
  const w = Math.max(1, Math.min(4, parseInt(weekNumber, 10) || 1));
  const idx1 = (w - 1) * 2;
  const idx2 = idx1 + 1;

  const getLesson = (subj, idx) => {
    if (!theme || !theme.subjects || !theme.subjects[subj]) return null;
    const lessons = theme.subjects[subj].lessons || [];
    if (!lessons.length) return null;
    return idx >= 0 && idx < lessons.length ? lessons[idx] : lessons[idx % lessons.length];
  };

  // Prefer Âm nhạc for Mon morning and Tạo hình for Wed afternoon
  const ntstA = getLesson("NTST", idx1);
  const ntstB = getLesson("NTST", idx2);
  let ntstMorning = ntstA;
  let ntstAfternoonArt = ntstB;
  if (ntstA && ntstB) {
    const subA = (ntstA.subtype || "").toLowerCase();
    const subB = (ntstB.subtype || "").toLowerCase();
    if (subB.includes("âm nhạc") && subA.includes("tạo hình")) {
      ntstMorning = ntstB;
      ntstAfternoonArt = ntstA;
    }
  }

  const fmt = (lesson) => (lesson ? lesson.formatted : "");

  const cxxh1 = getLesson("CXXH", idx1);
  const cxxh2 = getLesson("CXXH", idx2);
  const kh1 = getLesson("KH", idx1);
  const kh2 = getLesson("KH", idx2);
  const tcsk1 = getLesson("TCSK", idx1);
  const toan1 = getLesson("TOAN", idx1);
  const nn1 = getLesson("NN", idx1);
  const nn2 = getLesson("NN", idx2);

  const emptyDays = { mon: "", tue: "", wed: "", thu: "", fri: "" };
  const vnDays = (eceWeek && eceWeek.vn_teacher) ? { ...emptyDays, ...eceWeek.vn_teacher } : { ...emptyDays };
  const fgDays = (eceWeek && eceWeek.foreign_teacher) ? { ...emptyDays, ...eceWeek.foreign_teacher } : { ...emptyDays };

  const morningActivities = {
    mon: fmt(ntstMorning),
    tue: fmt(kh1),
    wed: fmt(tcsk1),
    thu: fmt(cxxh1),
    fri: fmt(toan1),
  };

  const joinN = (n1, n2) => [n1 ? `N1: ${n1}` : "", n2 ? `N2: ${n2}` : ""].filter(Boolean).join("\n");

  const afternoonActivities = {
    mon: joinN(fmt(cxxh2), fmt(kh2)),
    tue: joinN(fmt(kh2), fmt(cxxh2)),
    wed: joinN(fmt(ntstAfternoonArt), fmt(nn1)),
    thu: joinN(fmt(nn2), fmt(ntstMorning)),
    fri: "Phòng thư viện.",
  };

  const playtime = {
    mon: theme ? `Trò chơi theo chủ đề: ${theme.theme_name}` : "Trò chơi vận động",
    tue: "Tráo thẻ",
    wed: "Chơi tự do ở các góc",
    thu: "Tráo thẻ",
    fri: "Nêu gương cuối tuần\nTặng phiếu bé ngoan",
  };

  return {
    title: "KẾ HOẠCH GIẢNG DẠY",
    week_number: w,
    date_range: theme ? theme.formatted_dates : "",
    theme_name: theme ? theme.theme_name : "",
    theme_abbrev: theme ? theme.abbrev : "KHGD",
    class_name: className,
    teachers,
    time_slots: {
      welcome: "7h00 - 7h30",
      exercise: "7h30 - 7h45",
      breakfast: "7h45 - 8h30",
      ece_vn: "8h30 - 9h00",
      snack_am: "9h00 - 9h15",
      ece_foreign: "9h15 - 9h45",
      morning_act: "9h45 - 10h15",
      lunch_nap: "10h15 - 13h50",
      afternoon_meal: "13h50 - 14h30",
      afternoon_act: "14h30 - 15h00",
      ece_practice: "15h00 - 15h30",
      playtime: "15h30 - 16h00",
      snack_pm: "16h00 - 16h15",
      dismissal: "16h15 - 17h30",
    },
    headers: {
      ece_vn: eceVnHeader,
      ece_foreign: eceForeignHeader,
      morning_act: "Hoạt động tập thể",
      afternoon_act_mon_thu: "Hoạt động tổng hợp",
      afternoon_act_fri: "Hoạt động tập thể",
      ece_practice: ecePracticeHeader,
      playtime: "Giờ chơi",
    },
    ece_vn: { ...vnDays },
    ece_foreign: { ...fgDays },
    morning_activities: morningActivities,
    afternoon_activities: afternoonActivities,
    ece_practice: { ...vnDays },
    playtime,
    holidays: { mon: false, tue: false, wed: false, thu: false, fri: false },
  };
}
