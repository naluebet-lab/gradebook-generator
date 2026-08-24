import type { Workbook, Worksheet } from 'exceljs';
import type { GeneratorConfig, RoomRoster } from './types';
import { colLetter, type RoomSheetLayout } from './columns';
import type { ConfigAddresses } from './configSheet';
import { CONFIG_SHEET_NAME } from './configSheet';
import type { GradeBandsAddresses } from './gradeBandsSheet';
import {
  sectionHeaderFormula,
  taskNameFormula,
  fullScoreRowFormula,
  summaryHeaderFormula,
  summaryFullScoreLabelFormula,
  scaleSummaryFormula,
  behaviorSummaryFormula,
  totalScoreFormula,
  gradeFormula,
  highlightExpr,
  totalHeaderFormula,
  roomTitleFormula,
  roomSubtitleFormula,
} from './formulas';
import { COLOR, blackFont, blueInputFont, greenFont, grayFont, CENTER, LEFT_MID, FONT_NAME } from './styles';

const YELLOW_FILL = { type: 'pattern', pattern: 'solid', fgColor: { argb: COLOR.yellowFill } } as const;
const GOLD_FILL = { type: 'pattern', pattern: 'solid', fgColor: { argb: COLOR.goldFill } } as const;
const FIXED_HEADER_FILL = { type: 'pattern', pattern: 'solid', fgColor: { argb: COLOR.fixedHeaderFill } } as const;
const REMARK_HEADER_FILL = { type: 'pattern', pattern: 'solid', fgColor: { argb: COLOR.remarkHeaderFill } } as const;
const THIN = { style: 'thin', color: { argb: 'FF808080' } } as const;
const ALL_BORDERS = { top: THIN, left: THIN, bottom: THIN, right: THIN };

export interface RoomSheetResult {
  sheetName: string;
  headerRows: { title: number; subtitle: number; category: number; subheader: number; fullScore: number };
  firstDataRow: number;
  lastStudentRow: number;
  statsRows: { count: number; avg: number; max: number; min: number };
}

function fillFor(hex: string) {
  return { type: 'pattern' as const, pattern: 'solid' as const, fgColor: { argb: `FF${hex}` } };
}

export function buildRoomSheet(
  wb: Workbook,
  config: GeneratorConfig,
  room: RoomRoster,
  layout: RoomSheetLayout,
  cfgAddr: ConfigAddresses,
  bandsAddr: GradeBandsAddresses,
  sheetName: string
): RoomSheetResult {
  const ws: Worksheet = wb.addWorksheet(sheetName, {
    views: [{ state: 'frozen', xSplit: layout.colName, ySplit: 7, showGridLines: false }],
    pageSetup: {
      orientation: 'landscape',
      fitToPage: true,
      fitToWidth: 1,
      fitToHeight: 1,
      margins: { left: 0.75, right: 0.75, top: 1, bottom: 1, header: 0.51, footer: 0.51 },
    },
  });

  ws.getColumn(layout.colNo).width = 7;
  ws.getColumn(layout.colStudentId).width = 14;
  ws.getColumn(layout.colName).width = 28;
  for (const sc of layout.sections) {
    for (const c of sc.rawCols) ws.getColumn(c).width = 9;
    ws.getColumn(sc.summaryCol).width = 9;
  }
  ws.getColumn(layout.colTotal).width = 11;
  ws.getColumn(layout.colGrade).width = 9;
  ws.getColumn(layout.colRemark).width = 16;

  const titleRow = 1;
  const subtitleRow = 2;
  const categoryRow = 5;
  const subheaderRow = 6;
  const fullScoreRow = 7;

  ws.mergeCells(titleRow, 1, titleRow, layout.lastCol);
  const titleCell = ws.getCell(titleRow, 1);
  titleCell.value = 'แบบบันทึกคะแนนและตัดเกรด';
  titleCell.font = { name: FONT_NAME, size: 18, bold: true };
  titleCell.alignment = LEFT_MID;
  ws.getRow(titleRow).height = 26;

  ws.mergeCells(subtitleRow, 1, subtitleRow, layout.lastCol);
  const subtitleCell = ws.getCell(subtitleRow, 1);
  subtitleCell.value = { formula: roomTitleFormula(cfgAddr) } as any;
  subtitleCell.font = { name: FONT_NAME, size: 14, bold: true };
  subtitleCell.alignment = LEFT_MID;

  ws.mergeCells(subtitleRow + 1, 1, subtitleRow + 1, layout.lastCol);
  const subtitle2Cell = ws.getCell(subtitleRow + 1, 1);
  subtitle2Cell.value = { formula: roomSubtitleFormula(cfgAddr, room.label) } as any;
  subtitle2Cell.font = { name: FONT_NAME, size: 13 };
  subtitle2Cell.alignment = LEFT_MID;

  // เลขที่ / เลขประจำตัว / ชื่อ-สกุล — merge เฉพาะแถว 5:6, แถว 7 เป็นข้อความเตือนแยกต่างหาก
  ws.mergeCells(categoryRow, layout.colNo, subheaderRow, layout.colNo);
  ws.mergeCells(categoryRow, layout.colStudentId, subheaderRow, layout.colStudentId);
  ws.mergeCells(categoryRow, layout.colName, subheaderRow, layout.colName);
  ws.mergeCells(categoryRow, layout.colTotal, fullScoreRow, layout.colTotal);
  ws.mergeCells(categoryRow, layout.colGrade, fullScoreRow, layout.colGrade);
  ws.mergeCells(categoryRow, layout.colRemark, fullScoreRow, layout.colRemark);

  const fixedHeaders: [number, string][] = [
    [layout.colNo, 'เลขที่'],
    [layout.colStudentId, 'เลขประจำตัว'],
    [layout.colName, 'ชื่อ-สกุล'],
  ];
  for (const [col, label] of fixedHeaders) {
    const c = ws.getCell(categoryRow, col);
    c.value = label;
    c.font = { name: FONT_NAME, size: 14, bold: true, color: { argb: COLOR.white } };
    c.fill = FIXED_HEADER_FILL;
    c.alignment = CENTER;
    c.border = ALL_BORDERS;
  }

  ws.mergeCells(fullScoreRow, layout.colNo, fullScoreRow, layout.colName);
  const reminder = ws.getCell(fullScoreRow, layout.colNo);
  reminder.value = `▼ คะแนนเต็มดึงจากชีต "${CONFIG_SHEET_NAME}" ▼`;
  reminder.font = { name: FONT_NAME, size: 12, bold: true, color: { argb: COLOR.red } };
  reminder.fill = YELLOW_FILL;
  reminder.alignment = { horizontal: 'right', vertical: 'middle' };

  const totalCell5 = ws.getCell(categoryRow, layout.colTotal);
  totalCell5.value = { formula: totalHeaderFormula(cfgAddr.totalFullScoreCell) } as any;
  totalCell5.font = { name: FONT_NAME, size: 14, bold: true };
  totalCell5.fill = GOLD_FILL;
  totalCell5.alignment = CENTER;
  totalCell5.border = ALL_BORDERS;

  const gradeCell5 = ws.getCell(categoryRow, layout.colGrade);
  gradeCell5.value = 'เกรด';
  gradeCell5.font = { name: FONT_NAME, size: 14, bold: true };
  gradeCell5.fill = GOLD_FILL;
  gradeCell5.alignment = CENTER;
  gradeCell5.border = ALL_BORDERS;

  const remarkCell5 = ws.getCell(categoryRow, layout.colRemark);
  remarkCell5.value = 'หมายเหตุ';
  remarkCell5.font = { name: FONT_NAME, size: 14, bold: true };
  remarkCell5.fill = REMARK_HEADER_FILL;
  remarkCell5.alignment = CENTER;
  remarkCell5.border = ALL_BORDERS;

  // หัวหมวดคะแนนแต่ละหมวด
  for (const sc of layout.sections) {
    const s = sc.section;
    const startCol = sc.rawCols[0];
    const endCol = sc.summaryCol;
    ws.mergeCells(categoryRow, startCol, categoryRow, endCol);
    const sectionIdx = config.sections.findIndex((sec) => sec.id === s.id);
    const nameRow = cfgAddr.sectionRows[sectionIdx];
    const headCell = ws.getCell(categoryRow, startCol);
    headCell.value = { formula: sectionHeaderFormula(nameRow.nameCell, nameRow.fullScoreCell) } as any;
    headCell.font = { name: FONT_NAME, size: 14, bold: true, color: { argb: COLOR.white } };
    headCell.fill = fillFor(s.colors.header);
    headCell.alignment = CENTER;

    const slotsForSection = cfgAddr.rawSlotRows.filter((r) => r.sectionId === s.id);
    sc.rawCols.forEach((col, i) => {
      const slot = slotsForSection[i];
      const hc = ws.getCell(subheaderRow, col);
      if (slot) hc.value = { formula: taskNameFormula(slot.nameCell) } as any;
      hc.font = greenFont({ size: 11, bold: true });
      hc.fill = fillFor(s.colors.light);
      hc.alignment = CENTER;
      hc.border = ALL_BORDERS;

      const fc = ws.getCell(fullScoreRow, col);
      if (s.type === 'scale') {
        if (slot) fc.value = { formula: fullScoreRowFormula(slot.fullScoreCell) } as any;
        fc.font = greenFont({ size: 12, bold: true });
      } else {
        // จิตพิสัย: บวก / ลบ / ขาด×เกณฑ์
        if (i === 0) fc.value = '+';
        else if (i === 1) fc.value = '-';
        else if (slot) fc.value = { formula: `"×"&${`'ตั้งค่ารายวิชา'!${cfgAddr.absencePenalty}`}` } as any;
        fc.font = grayFont({ size: 12, bold: true });
      }
      fc.fill = YELLOW_FILL;
      fc.alignment = CENTER;
      fc.border = ALL_BORDERS;
    });

    const sumHead = ws.getCell(subheaderRow, sc.summaryCol);
    sumHead.value = { formula: summaryHeaderFormula(nameRow.fullScoreCell) } as any;
    sumHead.font = { name: FONT_NAME, size: 12, bold: true };
    sumHead.fill = fillFor(s.colors.dark);
    sumHead.alignment = CENTER;
    sumHead.border = ALL_BORDERS;

    const sumFull = ws.getCell(fullScoreRow, sc.summaryCol);
    sumFull.value = { formula: summaryFullScoreLabelFormula(nameRow.fullScoreCell) } as any;
    sumFull.font = { name: FONT_NAME, size: 11, bold: true };
    sumFull.fill = fillFor(s.colors.dark);
    sumFull.alignment = CENTER;
    sumFull.border = ALL_BORDERS;
  }

  ws.getRow(categoryRow).height = 22;
  ws.getRow(subheaderRow).height = 32;
  ws.getRow(fullScoreRow).height = 18;

  const firstDataRow = fullScoreRow + 1;

  room.students.forEach((student, i) => {
    const row = firstDataRow + i;
    ws.getCell(row, layout.colNo).value = Number(student.no) || student.no;
    ws.getCell(row, layout.colStudentId).value = student.studentId;
    ws.getCell(row, layout.colStudentId).numFmt = '@';
    ws.getCell(row, layout.colName).value = student.fullName;

    [layout.colNo, layout.colStudentId, layout.colName].forEach((col) => {
      const c = ws.getCell(row, col);
      c.font = blueInputFont({ size: 13 });
      c.alignment = col === layout.colName ? LEFT_MID : CENTER;
      c.border = ALL_BORDERS;
    });

    for (const sc of layout.sections) {
      const s = sc.section;
      const sectionIdx = config.sections.findIndex((sec) => sec.id === s.id);
      const nameRow = cfgAddr.sectionRows[sectionIdx];
      sc.rawCols.forEach((col) => {
        const c = ws.getCell(row, col);
        c.font = blueInputFont({ size: 13 });
        c.fill = fillFor(s.colors.light);
        c.alignment = CENTER;
        c.border = ALL_BORDERS;
      });
      const summaryCell = ws.getCell(row, sc.summaryCol);
      if (s.type === 'scale') {
        summaryCell.value = {
          formula: scaleSummaryFormula(sc.rawCols[0], sc.rawCols[sc.rawCols.length - 1], nameRow.fullScoreCell, row),
        } as any;
      } else {
        summaryCell.value = {
          formula: behaviorSummaryFormula(sc.rawCols[0], sc.rawCols[1], sc.rawCols[2], nameRow.fullScoreCell, row, cfgAddr.absencePenalty),
        } as any;
      }
      summaryCell.font = blackFont({ size: 13, bold: true });
      summaryCell.fill = fillFor(s.colors.dark);
      summaryCell.alignment = CENTER;
      summaryCell.numFmt = '0';
      summaryCell.border = ALL_BORDERS;
    }

    const totalCell = ws.getCell(row, layout.colTotal);
    totalCell.value = { formula: totalScoreFormula(layout.sections.map((s) => s.summaryCol), row) } as any;
    totalCell.font = blackFont({ size: 13, bold: true });
    totalCell.fill = YELLOW_FILL;
    totalCell.alignment = CENTER;
    totalCell.numFmt = '0';
    totalCell.border = ALL_BORDERS;

    const gradeCell = ws.getCell(row, layout.colGrade);
    gradeCell.value = { formula: gradeFormula(layout, cfgAddr, bandsAddr, row) } as any;
    gradeCell.font = blackFont({ size: 14, bold: true });
    gradeCell.fill = YELLOW_FILL;
    gradeCell.alignment = CENTER;
    gradeCell.border = ALL_BORDERS;

    const remarkCell = ws.getCell(row, layout.colRemark);
    remarkCell.font = blueInputFont({ size: 13 });
    remarkCell.alignment = LEFT_MID;
    remarkCell.border = ALL_BORDERS;
  });

  const lastStudentRow = firstDataRow + room.students.length - 1;

  if (room.students.length > 0) {
    ws.addConditionalFormatting({
      ref: `${colLetter(layout.colTotal)}${firstDataRow}:${colLetter(layout.colGrade)}${lastStudentRow}`,
      rules: [
        {
          type: 'expression',
          formulae: [highlightExpr(layout, firstDataRow)],
          priority: 1,
          style: {
            fill: { type: 'pattern', pattern: 'solid', fgColor: { argb: COLOR.dangerFill } },
            font: { bold: true, size: 13, color: { argb: COLOR.dangerText }, name: FONT_NAME },
          },
        },
      ],
    });
  }

  // สถิติห้อง
  const statsStart = lastStudentRow + 2;
  const totalRange = `${colLetter(layout.colTotal)}${firstDataRow}:${colLetter(layout.colTotal)}${lastStudentRow}`;
  const nameRange = `${colLetter(layout.colName)}${firstDataRow}:${colLetter(layout.colName)}${lastStudentRow}`;
  const stats: { label: string; formula: string }[] = [
    { label: 'จำนวนนักเรียน', formula: `COUNTA(${nameRange})` },
    { label: 'คะแนนเฉลี่ย', formula: `IFERROR(ROUND(AVERAGE(${totalRange}),2),0)` },
    { label: 'คะแนนสูงสุด', formula: `IFERROR(MAX(${totalRange}),0)` },
    { label: 'คะแนนต่ำสุด', formula: `IFERROR(MIN(${totalRange}),0)` },
  ];
  const statsRows: number[] = [];
  stats.forEach((st, i) => {
    const row = statsStart + i;
    const lbl = ws.getCell(row, 3);
    lbl.value = st.label;
    lbl.font = blackFont({ bold: true });
    lbl.alignment = LEFT_MID;
    const val = ws.getCell(row, 4);
    val.value = { formula: st.formula } as any;
    val.font = blackFont();
    val.alignment = CENTER;
    statsRows.push(row);
  });

  const notesHeaderRow = statsStart + 6;
  const helpHeader = ws.getCell(notesHeaderRow, 1);
  helpHeader.value = 'วิธีใช้งาน';
  helpHeader.font = blackFont({ bold: true });

  const helpLines = [
    'ช่องตัวอักษรสีเขียว = ดึงมาจากชีต "ตั้งค่ารายวิชา" (แก้ที่ชีตนั้นที่เดียว ทุกห้องเปลี่ยนตาม)',
    'ช่องตัวอักษรสีน้ำเงิน = คะแนนดิบของนักเรียน ครูกรอกที่ชีตห้องนี้',
    'ช่องคะแนนสรุป / คะแนนรวม / เกรด เป็นสูตร ห้ามพิมพ์ทับ',
    'คะแนนทุกหมวดและคะแนนรวมปัดเป็นจำนวนเต็ม (ทศนิยมตั้งแต่ .5 ขึ้นไปปัดขึ้น ต่ำกว่า .5 ปัดลง)',
    'แถวที่คะแนนรวมต่ำกว่า 50 หรือมีสถานะ ขร. จะไฮไลต์แดงอัตโนมัติ',
  ];
  helpLines.forEach((line, i) => {
    const row = notesHeaderRow + 1 + i;
    ws.mergeCells(row, 1, row, layout.lastCol);
    const c = ws.getCell(row, 1);
    c.value = line;
    c.font = { name: FONT_NAME, size: 12, color: { argb: 'FF595959' } };
    c.alignment = LEFT_MID;
  });

  return {
    sheetName,
    headerRows: { title: titleRow, subtitle: subtitleRow, category: categoryRow, subheader: subheaderRow, fullScore: fullScoreRow },
    firstDataRow,
    lastStudentRow,
    statsRows: { count: statsRows[0], avg: statsRows[1], max: statsRows[2], min: statsRows[3] },
  };
}
