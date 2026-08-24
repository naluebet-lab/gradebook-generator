import type { Workbook, Worksheet } from 'exceljs';
import type { GeneratorConfig, RoomRoster } from './types';
import { colLetter, type RoomSheetLayout, BEHAVIOR_RAW_LABELS } from './columns';
import type { ConfigAddresses } from './configSheet';
import type { GradeBandsAddresses } from './gradeBandsSheet';
import {
  sectionHeaderFormula,
  taskNameFormula,
  fullScoreRowFormula,
  scaleSummaryFormula,
  behaviorSummaryFormula,
  totalScoreFormula,
  gradeFormula,
  highlightExpr,
  subjectHeaderFormula,
  subjectSubHeaderFormula,
} from './formulas';
import { COLOR, blackFont, blueInputFont, greenFont, CENTER, LEFT_MID, FONT_NAME } from './styles';

const YELLOW_FILL = { type: 'pattern', pattern: 'solid', fgColor: { argb: COLOR.yellowFill } } as const;
const THIN = { style: 'thin', color: { argb: 'FFD9D9D9' } } as const;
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
    views: [{ state: 'frozen', xSplit: layout.colName, ySplit: 7 }],
    pageSetup: {
      orientation: 'landscape',
      fitToPage: true,
      fitToWidth: 1,
      fitToHeight: 0,
      horizontalCentered: true,
    },
  });
  ws.pageSetup.printTitlesRow = '1:7';

  ws.getColumn(layout.colNo).width = 6;
  ws.getColumn(layout.colStudentId).width = 14;
  ws.getColumn(layout.colName).width = 26;
  for (const sc of layout.sections) {
    for (const c of sc.rawCols) ws.getColumn(c).width = 9;
    ws.getColumn(sc.summaryCol).width = 10;
  }
  ws.getColumn(layout.colTotal).width = 10;
  ws.getColumn(layout.colGrade).width = 9;
  ws.getColumn(layout.colRemark).width = 16;

  const titleRow = 1;
  const subtitleRow = 2;
  const categoryRow = 5;
  const subheaderRow = 6;
  const fullScoreRow = 7;

  ws.mergeCells(titleRow, 1, titleRow, layout.lastCol);
  const titleCell = ws.getCell(titleRow, 1);
  titleCell.value = { formula: `${subjectHeaderFormula(cfgAddr)}&"  |  ${room.label}"` } as any;
  titleCell.font = { name: FONT_NAME, size: 16, bold: true, color: { argb: 'FF1F4E78' } };
  titleCell.alignment = LEFT_MID;
  ws.getRow(titleRow).height = 24;

  ws.mergeCells(subtitleRow, 1, subtitleRow, layout.lastCol);
  const subtitleCell = ws.getCell(subtitleRow, 1);
  subtitleCell.value = { formula: subjectSubHeaderFormula(cfgAddr) } as any;
  subtitleCell.font = greenFont({ size: 13 });
  subtitleCell.alignment = LEFT_MID;

  // แถวสำหรับหัวตาราง เลขที่ / เลขประจำตัว / ชื่อ-สกุล (merge แนวตั้ง 5-7)
  ws.mergeCells(categoryRow, layout.colNo, fullScoreRow, layout.colNo);
  ws.mergeCells(categoryRow, layout.colStudentId, fullScoreRow, layout.colStudentId);
  ws.mergeCells(categoryRow, layout.colName, fullScoreRow, layout.colName);
  ws.mergeCells(categoryRow, layout.colTotal, fullScoreRow, layout.colTotal);
  ws.mergeCells(categoryRow, layout.colGrade, fullScoreRow, layout.colGrade);
  ws.mergeCells(categoryRow, layout.colRemark, fullScoreRow, layout.colRemark);

  const fixedHeaders: [number, string][] = [
    [layout.colNo, 'เลขที่'],
    [layout.colStudentId, 'เลขประจำตัว'],
    [layout.colName, 'ชื่อ-สกุล'],
    [layout.colTotal, 'คะแนนรวม'],
    [layout.colGrade, 'เกรด'],
    [layout.colRemark, 'หมายเหตุ'],
  ];
  for (const [col, label] of fixedHeaders) {
    const c = ws.getCell(categoryRow, col);
    c.value = label;
    c.font = { name: FONT_NAME, size: 14, bold: true, color: { argb: COLOR.white } };
    c.fill = fillFor('595959');
    c.alignment = CENTER;
    c.border = ALL_BORDERS;
  }

  // หัวหมวดคะแนนแต่ละหมวด
  for (const sc of layout.sections) {
    const s = sc.section;
    const startCol = sc.rawCols[0];
    const endCol = sc.summaryCol;
    ws.mergeCells(categoryRow, startCol, categoryRow, endCol);
    const sectionIdx = config.sections.findIndex((sec) => sec.id === s.id);
    const nameRow = cfgAddr.sectionRows[sectionIdx];
    const headCell = ws.getCell(categoryRow, startCol);
    if (nameRow) {
      headCell.value = { formula: sectionHeaderFormula(nameRow.nameCell, nameRow.fullScoreCell) } as any;
    } else {
      headCell.value = s.name;
    }
    headCell.font = { name: FONT_NAME, size: 14, bold: true, color: { argb: COLOR.white } };
    headCell.fill = fillFor(s.colors.header);
    headCell.alignment = CENTER;

    if (s.type === 'scale') {
      const slotsForSection = cfgAddr.rawSlotRows.filter((r) => r.sectionId === s.id);
      sc.rawCols.forEach((col, i) => {
        const slot = slotsForSection[i];
        const hc = ws.getCell(subheaderRow, col);
        if (slot) hc.value = { formula: taskNameFormula(slot.nameCell) } as any;
        hc.font = greenFont({ size: 12 });
        hc.fill = fillFor(s.colors.light);
        hc.alignment = CENTER;
        hc.border = ALL_BORDERS;

        const fc = ws.getCell(fullScoreRow, col);
        if (slot) fc.value = { formula: fullScoreRowFormula(slot.fullScoreCell) } as any;
        fc.font = greenFont({ size: 12, bold: true });
        fc.fill = YELLOW_FILL;
        fc.alignment = CENTER;
        fc.border = ALL_BORDERS;
      });
    } else {
      sc.rawCols.forEach((col, i) => {
        const hc = ws.getCell(subheaderRow, col);
        hc.value = BEHAVIOR_RAW_LABELS[i] ?? '';
        hc.font = blackFont({ size: 12 });
        hc.fill = fillFor(s.colors.light);
        hc.alignment = CENTER;
        hc.border = ALL_BORDERS;

        const fc = ws.getCell(fullScoreRow, col);
        fc.value = i === 2 ? 'ครั้ง' : '±';
        fc.font = blackFont({ size: 12 });
        fc.fill = YELLOW_FILL;
        fc.alignment = CENTER;
        fc.border = ALL_BORDERS;
      });
    }

    const sumHead = ws.getCell(subheaderRow, sc.summaryCol);
    sumHead.value = 'รวม';
    sumHead.font = blackFont({ size: 12, bold: true });
    sumHead.fill = fillFor(s.colors.dark);
    sumHead.alignment = CENTER;
    sumHead.border = ALL_BORDERS;

    const sectionConfigRow = nameRow;
    const sumFull = ws.getCell(fullScoreRow, sc.summaryCol);
    if (sectionConfigRow) {
      sumFull.value = { formula: fullScoreRowFormula(sectionConfigRow.fullScoreCell) } as any;
    }
    sumFull.font = greenFont({ size: 12, bold: true });
    sumFull.fill = YELLOW_FILL;
    sumFull.alignment = CENTER;
    sumFull.border = ALL_BORDERS;
  }

  ws.getRow(categoryRow).height = 20;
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
          formula: scaleSummaryFormula(sc.rawCols[0], sc.rawCols[sc.rawCols.length - 1], sc.summaryCol, row),
        } as any;
      } else {
        summaryCell.value = {
          formula: behaviorSummaryFormula(sc.rawCols[0], sc.rawCols[1], sc.rawCols[2], sc.summaryCol, row, cfgAddr.absencePenalty),
        } as any;
      }
      summaryCell.font = blackFont({ size: 13, bold: true });
      summaryCell.fill = fillFor(s.colors.dark);
      summaryCell.alignment = CENTER;
      summaryCell.border = ALL_BORDERS;
    }

    const totalCell = ws.getCell(row, layout.colTotal);
    totalCell.value = { formula: totalScoreFormula(layout.sections.map((s) => s.summaryCol), row) } as any;
    totalCell.font = blackFont({ size: 14, bold: true });
    totalCell.fill = YELLOW_FILL;
    totalCell.alignment = CENTER;
    totalCell.border = ALL_BORDERS;

    const gradeCell = ws.getCell(row, layout.colGrade);
    gradeCell.value = { formula: gradeFormula(layout, cfgAddr, bandsAddr, row) } as any;
    gradeCell.font = greenFont({ size: 14, bold: true });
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
      ref: `A${firstDataRow}:${colLetter(layout.lastCol)}${lastStudentRow}`,
      rules: [
        {
          type: 'expression',
          formulae: [highlightExpr(layout, firstDataRow)],
          priority: 1,
          style: { fill: { type: 'pattern', pattern: 'solid', fgColor: { argb: COLOR.dangerFill } } },
        },
      ],
    });
  }

  // สถิติห้อง
  let r = lastStudentRow + 2;
  const statTotalLetter = colLetter(layout.colTotal);
  const statRange = `${statTotalLetter}${firstDataRow}:${statTotalLetter}${lastStudentRow}`;
  const stats: { label: string; formula: string }[] = [
    { label: 'จำนวนนักเรียน', formula: `COUNTA(C${firstDataRow}:C${lastStudentRow})` },
    { label: 'คะแนนเฉลี่ย', formula: `IFERROR(ROUND(AVERAGE(${statRange}),2),0)` },
    { label: 'คะแนนสูงสุด', formula: `IFERROR(MAX(${statRange}),0)` },
    { label: 'คะแนนต่ำสุด', formula: `IFERROR(MIN(${statRange}),0)` },
  ];
  const statsRows: number[] = [];
  for (const st of stats) {
    ws.mergeCells(r, 1, r, layout.colName);
    const lbl = ws.getCell(r, 1);
    lbl.value = st.label;
    lbl.font = blackFont({ bold: true });
    lbl.alignment = LEFT_MID;
    const val = ws.getCell(r, layout.colTotal);
    val.value = { formula: st.formula } as any;
    val.font = blackFont({ bold: true });
    val.alignment = CENTER;
    statsRows.push(r);
    r++;
  }

  r += 1;
  ws.mergeCells(r, 1, r + 4, layout.lastCol);
  const help = ws.getCell(r, 1);
  help.value =
    'วิธีใช้งาน:\n' +
    '• กรอกคะแนนดิบในช่องพื้นสีอ่อนของแต่ละหมวดเท่านั้น ช่องอื่นเป็นสูตรคำนวณอัตโนมัติ ห้ามแก้ไข\n' +
    '• หมวดจิตพิสัย: กรอก "บวก" (คะแนนเสริม) "ลบ" (คะแนนหัก) และ "ขาด" (จำนวนครั้งที่ขาดเรียน) — ระบบจะคำนวณคะแนนและสถานะ ขร. ให้อัตโนมัติ\n' +
    '• ชื่องาน/ชื่อการสอบและคะแนนเต็มของแต่ละครั้ง แก้ไขได้ที่ชีต "ตั้งค่ารายวิชา" เท่านั้น\n' +
    '• แถวที่ไฮไลต์สีแดง = คะแนนรวมต่ำกว่า 50 หรือมีสถานะ ขร.';
  help.font = { name: FONT_NAME, size: 12, italic: true, color: { argb: 'FF595959' } };
  help.alignment = { horizontal: 'left', vertical: 'top', wrapText: true };

  return {
    sheetName,
    headerRows: { title: titleRow, subtitle: subtitleRow, category: categoryRow, subheader: subheaderRow, fullScore: fullScoreRow },
    firstDataRow,
    lastStudentRow,
    statsRows: { count: statsRows[0], avg: statsRows[1], max: statsRows[2], min: statsRows[3] },
  };
}
