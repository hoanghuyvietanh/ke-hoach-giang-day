/* Browser-side ExcelJS exporter reproducing exact Pori-Tuan1-MXTG.xlsx layout & styling */

import { DAYS } from "./parsers.js";

const DAY_LABELS = ["Thứ 2", "Thứ 3", "Thứ 4", "Thứ 5", "Thứ 6"];

const FILL_YELLOW = { type: "pattern", pattern: "solid", fgColor: { argb: "FFFFFF00" } };
const FILL_CREAM = { type: "pattern", pattern: "solid", fgColor: { argb: "FFFFF2CC" } };
const FILL_GREEN = { type: "pattern", pattern: "solid", fgColor: { argb: "FF92D050" } };
const FILL_PEACH = { type: "pattern", pattern: "solid", fgColor: { argb: "FFFBE5D6" } };
const FILL_WHITE = { type: "pattern", pattern: "solid", fgColor: { argb: "FFFFFFFF" } };

const THIN = { style: "thin", color: { argb: "FF000000" } };
const BORDER_ALL = { top: THIN, left: THIN, bottom: THIN, right: THIN };

const COL_WIDTHS = [11.5, 15.0, 25.0, 26.5, 27.5, 30.0, 24.5];

const FONT_TITLE = { name: "Times New Roman", size: 16, bold: true };
const FONT_11 = { name: "Times New Roman", size: 11, bold: false };
const FONT_11_B = { name: "Times New Roman", size: 11, bold: true };
const FONT_10 = { name: "Times New Roman", size: 10, bold: false };
const FONT_10_B = { name: "Times New Roman", size: 10, bold: true };

const AL_CC = { horizontal: "center", vertical: "middle", wrapText: true };
const AL_LC = { horizontal: "left", vertical: "middle", wrapText: true };
const AL_CT = { horizontal: "center", vertical: "top", wrapText: true };

function sanitizeSheetName(name) {
  return String(name || "Pori").replace(/[\[\]:*?/\\]/g, " ").trim().slice(0, 31) || "Pori";
}

export function safeFilename(name, ext = ".xlsx") {
  let cleaned = String(name || "KeHoachGiangDay")
    .trim()
    .replace(/[<>:"/\\|?*]+/g, "-")
    .replace(/\s+/g, "-")
    .replace(/^-+|-+$/g, "");
  if (!cleaned) cleaned = "KeHoachGiangDay";
  if (!cleaned.toLowerCase().endsWith(ext)) cleaned += ext;
  return cleaned;
}

function estimateRowHeight(texts, widths, fontSize = 10, minHeight = 26, factor = 1.48) {
  let maxLines = 1;
  for (let i = 0; i < texts.length; i++) {
    const txt = texts[i];
    if (!txt) continue;
    const width = widths[i] || 25;
    const charsPerLine = Math.max(12, Math.floor((width - 2.0) * (10.5 / fontSize)));
    let totalLines = 0;
    for (const line of String(txt).replace(/\r\n/g, "\n").split("\n")) {
      totalLines += line ? Math.max(1, Math.ceil(line.length / charsPerLine)) : 1;
    }
    if (totalLines > maxLines) maxLines = totalLines;
  }
  return Math.max(minHeight, Math.round((maxLines * fontSize * factor + 10) * 100) / 100);
}

function isHolidayDay(holidays, day) {
  if (!holidays) return false;
  if (Array.isArray(holidays)) return holidays.includes(day);
  return Boolean(holidays[day]);
}

function setHolidayMergedPair(ws, topRow, bottomRow, col, fill = null) {
  ws.mergeCells(topRow, col, bottomRow, col);
  const topCell = ws.getRow(topRow).getCell(col);
  topCell.value = "NGHỈ LỄ";
  topCell.font = FONT_11_B;
  topCell.alignment = AL_CC;
  if (fill) {
    topCell.fill = fill;
    ws.getRow(bottomRow).getCell(col).fill = fill;
  }
}

function writePlanToWorksheet(ws, plan) {
  ws.columns = COL_WIDTHS.map((width) => ({ width }));

  const ts = plan.time_slots || {};
  const hdr = plan.headers || {};
  const eceVn = plan.ece_vn || {};
  const eceFg = plan.ece_foreign || {};
  const morningAct = plan.morning_activities || {};
  const afternoonAct = plan.afternoon_activities || {};
  const ecePrac = plan.ece_practice || {};
  const playtime = plan.playtime || {};
  const holidays = plan.holidays || {};

  // Row 1: Title
  ws.mergeCells("A1:G1");
  const cA1 = ws.getCell("A1");
  cA1.value = plan.title || "KẾ HOẠCH GIẢNG DẠY";
  cA1.font = FONT_TITLE;
  cA1.alignment = AL_CC;
  ws.getRow(1).height = 26;

  // Row 2-3: Info & Class/Teachers
  ws.mergeCells("A2:F3");
  const weekNum = plan.week_number || 1;
  const dateRange = (plan.date_range || "").trim();
  const themeName = (plan.theme_name || "").trim();
  const line1 = dateRange ? `Tuần ${weekNum}: ${dateRange}` : `Tuần ${weekNum}`;
  const line2 = themeName ? `Chủ đề: ${themeName}` : "Chủ đề:";
  const cA2 = ws.getCell("A2");
  cA2.value = `${line1}\n${line2}`;
  cA2.font = FONT_11;
  cA2.alignment = AL_LC;

  const className = (plan.class_name || "Pori").trim();
  const cG2 = ws.getCell("G2");
  cG2.value = `Lớp: ${className}`;
  cG2.font = FONT_11_B;
  cG2.alignment = AL_CC;

  const teachersRaw = (plan.teachers || "").trim();
  const teachersText =
    teachersRaw && !/^giáo viên/i.test(teachersRaw)
      ? `Giáo viên:\n${teachersRaw}`
      : teachersRaw || "Giáo viên:";
  const cG3 = ws.getCell("G3");
  cG3.value = teachersText;
  cG3.font = FONT_11;
  cG3.alignment = AL_LC;

  ws.getRow(2).height = 20;
  ws.getRow(3).height = estimateRowHeight([teachersText], [COL_WIDTHS[6]], 11, 56);

  // Row 4: Yellow Day Header
  ws.mergeCells("A4:B4");
  ws.getCell("A4").value = "Thời gian";
  for (let c = 1; c <= 2; c++) {
    const cell = ws.getRow(4).getCell(c);
    cell.font = FONT_11_B;
    cell.fill = FILL_YELLOW;
    cell.alignment = AL_CC;
  }
  DAY_LABELS.forEach((label, idx) => {
    const cell = ws.getRow(4).getCell(3 + idx);
    cell.value = label;
    cell.font = FONT_11_B;
    cell.fill = FILL_YELLOW;
    cell.alignment = AL_CC;
  });
  ws.getRow(4).height = 22;

  // Morning label A5:A16
  ws.mergeCells("A5:A16");
  const cA5 = ws.getCell("A5");
  cA5.value = "Buổi sáng";
  cA5.font = FONT_11;
  cA5.alignment = AL_CC;

  // Routine rows in morning
  const morningRoutines = [
    [5, ts.welcome || "7h00 - 7h30", "Đón trẻ & vui chơi"],
    [6, ts.exercise || "7h30 - 7h45", "Thể dục sáng"],
    [7, ts.breakfast || "7h45 - 8h30", "Ăn sáng"],
    [10, ts.snack_am || "9h00 - 9h15", "Ăn bữa phụ"],
    [15, ts.lunch_nap || "10h15 - 13h50", "Vệ sinh - ăn trưa - ngủ trưa"],
    [16, ts.afternoon_meal || "13h50 - 14h30", "Ăn chiều"],
  ];
  for (const [rIdx, tStr, lbl] of morningRoutines) {
    ws.mergeCells(rIdx, 3, rIdx, 7);
    const cTime = ws.getRow(rIdx).getCell(2);
    cTime.value = tStr;
    cTime.font = FONT_11;
    cTime.alignment = AL_CC;
    const cLbl = ws.getRow(rIdx).getCell(3);
    cLbl.value = lbl;
    cLbl.font = FONT_11;
    cLbl.alignment = AL_CC;
    ws.getRow(rIdx).height = 20;
  }

  const dayWidths = COL_WIDTHS.slice(2, 7);

  // Rows 8-9: ECE VN (Cream)
  ws.mergeCells("B8:B9");
  ws.getCell("B8").value = ts.ece_vn || "8h30 - 9h00";
  ws.getCell("B8").font = FONT_11;
  ws.getCell("B8").alignment = AL_CC;
  ws.getCell("B8").fill = FILL_CREAM;
  ws.getCell("B9").fill = FILL_CREAM;

  const eceVnTitle = hdr.ece_vn || "ECE class with Ms. Quỳnh";
  const eceVnVals = [];
  DAYS.forEach((d, i) => {
    const col = 3 + i;
    if (isHolidayDay(holidays, d)) {
      setHolidayMergedPair(ws, 8, 9, col, FILL_CREAM);
      eceVnVals.push("NGHỈ LỄ");
      return;
    }
    const cHdr = ws.getRow(8).getCell(col);
    cHdr.value = eceVnTitle;
    cHdr.font = FONT_10_B;
    cHdr.fill = FILL_CREAM;
    cHdr.alignment = AL_CC;

    const val = (eceVn[d] || "").trim();
    eceVnVals.push(val);
    const cVal = ws.getRow(9).getCell(col);
    cVal.value = val;
    cVal.font = FONT_10;
    cVal.fill = FILL_CREAM;
    cVal.alignment = AL_CC;
  });
  ws.getRow(8).height = 22;
  ws.getRow(9).height = estimateRowHeight(eceVnVals, dayWidths, 10, 70);

  // Rows 11-12: ECE Foreign (Green)
  ws.mergeCells("B11:B12");
  ws.getCell("B11").value = ts.ece_foreign || "9h15 - 9h45";
  ws.getCell("B11").font = FONT_11;
  ws.getCell("B11").alignment = AL_CC;
  ws.getCell("B11").fill = FILL_GREEN;
  ws.getCell("B12").fill = FILL_GREEN;

  const eceFgTitle = hdr.ece_foreign || "ECE class with Mr. Max";
  const eceFgVals = [];
  DAYS.forEach((d, i) => {
    const col = 3 + i;
    if (isHolidayDay(holidays, d)) {
      setHolidayMergedPair(ws, 11, 12, col, FILL_GREEN);
      eceFgVals.push("NGHỈ LỄ");
      return;
    }
    const cHdr = ws.getRow(11).getCell(col);
    cHdr.value = eceFgTitle;
    cHdr.font = FONT_10_B;
    cHdr.fill = FILL_GREEN;
    cHdr.alignment = AL_CC;

    const val = (eceFg[d] || "").trim();
    eceFgVals.push(val);
    const cVal = ws.getRow(12).getCell(col);
    cVal.value = val;
    cVal.font = FONT_10;
    cVal.fill = FILL_GREEN;
    cVal.alignment = AL_LC;
  });
  ws.getRow(11).height = 22;
  ws.getRow(12).height = estimateRowHeight(eceFgVals, dayWidths, 10, 68);

  // Rows 13-14: Morning Activities
  ws.mergeCells("B13:B14");
  ws.getCell("B13").value = ts.morning_act || "9h45 - 10h15";
  ws.getCell("B13").font = FONT_11;
  ws.getCell("B13").alignment = AL_CC;

  const mHdr = hdr.morning_act || "Hoạt động tập thể";
  const mVals = [];
  DAYS.forEach((d, i) => {
    const col = 3 + i;
    if (isHolidayDay(holidays, d)) {
      setHolidayMergedPair(ws, 13, 14, col, null);
      mVals.push("NGHỈ LỄ");
      return;
    }
    const cHdr = ws.getRow(13).getCell(col);
    cHdr.value = mHdr;
    cHdr.font = FONT_11_B;
    cHdr.alignment = AL_CC;

    const val = (morningAct[d] || "").trim();
    mVals.push(val);
    const cVal = ws.getRow(14).getCell(col);
    cVal.value = val;
    cVal.font = FONT_11;
    cVal.alignment = AL_CC;
  });
  ws.getRow(13).height = 20;
  ws.getRow(14).height = estimateRowHeight(mVals, dayWidths, 11, 38);

  // Afternoon label A17:A24
  ws.mergeCells("A17:A24");
  const cA17 = ws.getCell("A17");
  cA17.value = "Buổi chiều";
  cA17.font = FONT_11;
  cA17.alignment = AL_CC;

  // Rows 17-18: Afternoon Activities
  ws.mergeCells("B17:B18");
  ws.getCell("B17").value = ts.afternoon_act || "14h30 - 15h00";
  ws.getCell("B17").font = FONT_11;
  ws.getCell("B17").alignment = AL_CC;

  const afHdrMt = hdr.afternoon_act_mon_thu || "Hoạt động tổng hợp";
  const afHdrFri = hdr.afternoon_act_fri || "Hoạt động tập thể";
  const afVals = [];
  DAYS.forEach((d, i) => {
    const col = 3 + i;
    if (isHolidayDay(holidays, d)) {
      setHolidayMergedPair(ws, 17, 18, col, null);
      afVals.push("NGHỈ LỄ");
      return;
    }
    const cHdr = ws.getRow(17).getCell(col);
    cHdr.value = d === "fri" ? afHdrFri : afHdrMt;
    cHdr.font = FONT_11_B;
    cHdr.alignment = AL_CC;

    const val = (afternoonAct[d] || "").trim();
    afVals.push(val);
    const cVal = ws.getRow(18).getCell(col);
    cVal.value = val;
    cVal.font = FONT_11;
    cVal.alignment = d === "fri" ? AL_CC : AL_CT;
  });
  ws.getRow(17).height = 20;
  ws.getRow(18).height = estimateRowHeight(afVals, dayWidths, 11, 76);

  // Rows 19-20: ECE Practice (Peach header + Cream body)
  ws.mergeCells("B19:B20");
  ws.getCell("B19").value = ts.ece_practice || "15h00 - 15h30";
  ws.getCell("B19").font = FONT_11;
  ws.getCell("B19").alignment = AL_CC;
  ws.getCell("B19").fill = FILL_PEACH;
  ws.getCell("B20").fill = FILL_PEACH;

  const pracHdr = hdr.ece_practice || "ECE Practice";
  const pracVals = [];
  DAYS.forEach((d, i) => {
    const col = 3 + i;
    if (isHolidayDay(holidays, d)) {
      setHolidayMergedPair(ws, 19, 20, col, FILL_CREAM);
      pracVals.push("NGHỈ LỄ");
      return;
    }
    const cHdr = ws.getRow(19).getCell(col);
    cHdr.value = pracHdr;
    cHdr.font = FONT_10_B;
    cHdr.fill = FILL_PEACH;
    cHdr.alignment = AL_CC;

    const val = (ecePrac[d] || "").trim();
    pracVals.push(val);
    const cVal = ws.getRow(20).getCell(col);
    cVal.value = val;
    cVal.font = FONT_10;
    cVal.fill = FILL_CREAM;
    cVal.alignment = AL_CC;
  });
  ws.getRow(19).height = 22;
  ws.getRow(20).height = estimateRowHeight(pracVals, dayWidths, 10, 70);

  // Rows 21-22: Playtime
  ws.mergeCells("B21:B22");
  ws.getCell("B21").value = ts.playtime || "15h30 - 16h00";
  ws.getCell("B21").font = FONT_11;
  ws.getCell("B21").alignment = AL_CC;

  const playHdr = hdr.playtime || "Giờ chơi";
  const playVals = [];
  DAYS.forEach((d, i) => {
    const col = 3 + i;
    if (isHolidayDay(holidays, d)) {
      setHolidayMergedPair(ws, 21, 22, col, FILL_WHITE);
      playVals.push("NGHỈ LỄ");
      return;
    }
    const cHdr = ws.getRow(21).getCell(col);
    cHdr.value = playHdr;
    cHdr.font = FONT_11_B;
    cHdr.alignment = AL_CC;

    const val = (playtime[d] || "").trim();
    playVals.push(val);
    const cVal = ws.getRow(22).getCell(col);
    cVal.value = val;
    cVal.font = FONT_10;
    cVal.fill = FILL_WHITE;
    cVal.alignment = AL_CC;
  });
  ws.getRow(21).height = 20;
  ws.getRow(22).height = estimateRowHeight(playVals, dayWidths, 10, 32);

  // Rows 23-24: Afternoon snack & dismissal
  const pmRoutines = [
    [23, ts.snack_pm || "16h00 - 16h15", "Ăn phụ chiều"],
    [24, ts.dismissal || "16h15 - 17h30", "Vệ sinh - Chơi tự do - Trả trẻ"],
  ];
  for (const [rIdx, tStr, lbl] of pmRoutines) {
    ws.mergeCells(rIdx, 3, rIdx, 7);
    const cTime = ws.getRow(rIdx).getCell(2);
    cTime.value = tStr;
    cTime.font = FONT_11;
    cTime.alignment = AL_CC;
    const cLbl = ws.getRow(rIdx).getCell(3);
    cLbl.value = lbl;
    cLbl.font = FONT_11;
    cLbl.alignment = AL_CC;
    ws.getRow(rIdx).height = 20;
  }

  // Borders on all cells A2:G24
  for (let r = 2; r <= 24; r++) {
    const row = ws.getRow(r);
    for (let c = 1; c <= 7; c++) {
      row.getCell(c).border = BORDER_ALL;
    }
  }

  // Landscape A4, fit to 1 page wide x 1 page tall
  ws.pageSetup = {
    orientation: "landscape",
    paperSize: 9, // A4
    fitToPage: true,
    fitToWidth: 1,
    fitToHeight: 1,
    margins: {
      left: 0.25,
      right: 0.25,
      top: 0.3,
      bottom: 0.3,
      header: 0.1,
      footer: 0.1,
    },
  };
  ws.views = [{ showGridLines: true }];
}

export async function generateSingleWeekBuffer(plan) {
  const wb = new window.ExcelJS.Workbook();
  const ws = wb.addWorksheet(sanitizeSheetName(plan.class_name || "Pori"));
  writePlanToWorksheet(ws, plan);
  return await wb.xlsx.writeBuffer();
}

export async function generateMultiWeekBuffer(plans) {
  const wb = new window.ExcelJS.Workbook();
  plans.forEach((plan, idx) => {
    const title = sanitizeSheetName(
      `${plan.class_name || "Pori"}-Tuan${plan.week_number || idx + 1}`
    );
    const ws = wb.addWorksheet(title);
    writePlanToWorksheet(ws, plan);
  });
  return await wb.xlsx.writeBuffer();
}

export async function generateFourWeeksZipBlob(plans) {
  const zip = new window.JSZip();
  for (let idx = 0; idx < plans.length; idx++) {
    const plan = plans[idx];
    const buf = await generateSingleWeekBuffer(plan);
    const fn = safeFilename(
      `${plan.class_name || "Pori"}-Tuan${plan.week_number || idx + 1}-${plan.theme_abbrev || "KHGD"}.xlsx`,
      ".xlsx"
    );
    zip.file(fn, buf);
  }
  return await zip.generateAsync({ type: "blob" });
}
