import type { Workbook, Worksheet } from 'exceljs';
import type { GeneratorConfig, RoomRoster } from './types';
import { colLetter, buildSummaryLayout, type RoomSheetLayout } from './columns';
import type { ConfigAddresses } from './configSheet';
import { summaryTitleText, summarySubtitleFormula, summaryColumnHeaderFormula } from './formulas';
import { COLOR, blackFont, greenFont, allBorders, CENTER, LEFT_MID, FONT_NAME } from './styles';
import type { RoomSheetResult } from './roomSheet';

const YELLOW_FILL = { type: 'pattern', pattern: 'solid', fgColor: { argb: COLOR.yellowFill } } as const;
const WHITE_FILL = { type: 'pattern', pattern: 'solid', fgColor: { argb: 'FFFFFFFF' } } as const;
const FIXED_HEADER_FILL = { type: 'pattern', pattern: 'solid', fgColor: { argb: COLOR.fixedHeaderFill } } as const;
const GOLD2_FILL = { type: 'pattern', pattern: 'solid', fgColor: { argb: 'FFBF8F00' } } as const;

function fillFor(hex: string) {
  return { type: 'pattern' as const, pattern: 'solid' as const, fgColor: { argb: `FF${hex}` } };
}

export interface SummarySheetResult {
  sheetName: string;
  firstDataRow: number;
  lastStudentRow: number;
  totalCol: string; // ตัวอักษรคอลัมน์คะแนนรวม เช่น 'I'
  gradeCol: string; // ตัวอักษรคอลัมน์เกรด เช่น 'J'
}

export function buildSummarySheet(
  wb: Workbook,
  config: GeneratorConfig,
  room: RoomRoster,
  roomLayout: RoomSheetLayout,
  roomResult: RoomSheetResult,
  cfgAddr: ConfigAddresses,
  sheetName: string
): SummarySheetResult {
  const layout = buildSummaryLayout(config.sections);
  const ws: Worksheet = wb.addWorksheet(sheetName, {
    views: [{ state: 'frozen', ySplit: 4, showGridLines: false }],
    pageSetup: {
      orientation: 'portrait',
      fitToPage: true,
      fitToWidth: 1,
      fitToHeight: 1,
      margins: { left: 0.75, right: 0.75, top: 1, bottom: 1, header: 0.51, footer: 0.51 },
    },
  });

  ws.getColumn(layout.colNo).width = 7;
  ws.getColumn(layout.colStudentId).width = 15;
  ws.getColumn(layout.colName).width = 30;
  layout.sectionSummaryCols.forEach((c) => (ws.getColumn(c).width = 13));
  ws.getColumn(layout.colTotal).width = 12;
  ws.getColumn(layout.colGrade).width = 9;

  const titleRow = 1;
  ws.mergeCells(titleRow, 1, titleRow, layout.lastCol);
  const title = ws.getCell(titleRow, 1);
  title.value = summaryTitleText(config.subject.level, room.label);
  title.font = { name: FONT_NAME, size: 18, bold: true };
  title.alignment = LEFT_MID;
  ws.getRow(titleRow).height = 26;

  const subtitleRow = 2;
  ws.mergeCells(subtitleRow, 1, subtitleRow, layout.lastCol);
  const subtitle = ws.getCell(subtitleRow, 1);
  subtitle.value = { formula: summarySubtitleFormula(cfgAddr) } as any;
  subtitle.font = { name: FONT_NAME, size: 13 };
  subtitle.alignment = LEFT_MID;

  const headerRow = 4;
  const headers: [number, string][] = [
    [layout.colNo, 'เลขที่'],
    [layout.colStudentId, 'รหัสประจำตัว'],
    [layout.colName, 'ชื่อ-สกุล'],
  ];
  headers.forEach(([col, label]) => {
    const c = ws.getCell(headerRow, col);
    c.value = label;
    c.font = { name: FONT_NAME, size: 13, bold: true, color: { argb: COLOR.white } };
    c.fill = FIXED_HEADER_FILL;
    c.alignment = CENTER;
    c.border = allBorders();
  });
  layout.sectionSummaryCols.forEach((col, i) => {
    const s = config.sections[i];
    const sectionAddr = cfgAddr.sectionRows[i];
    const c = ws.getCell(headerRow, col);
    c.value = { formula: summaryColumnHeaderFormula(sectionAddr.nameCell, sectionAddr.fullScoreCell) } as any;
    c.font = { name: FONT_NAME, size: 13, bold: true, color: { argb: COLOR.white } };
    c.fill = fillFor(s.colors.header);
    c.alignment = CENTER;
    c.border = allBorders();
  });
  [
    [layout.colTotal, 'คะแนนรวม'],
    [layout.colGrade, 'เกรด'],
  ].forEach(([col, label]) => {
    const c = ws.getCell(headerRow, col as number);
    c.value = label;
    c.font = { name: FONT_NAME, size: 13, bold: true, color: { argb: COLOR.white } };
    c.fill = GOLD2_FILL;
    c.alignment = CENTER;
    c.border = allBorders();
  });
  ws.getRow(headerRow).height = 48;

  const firstDataRow = headerRow + 1;

  room.students.forEach((_, i) => {
    const row = firstDataRow + i;
    const roomRow = roomResult.firstDataRow + i;
    const ref = (col: number) => `'${roomResult.sheetName}'!${colLetter(col)}${roomRow}`;

    const noCell = ws.getCell(row, layout.colNo);
    noCell.value = { formula: ref(roomLayout.colNo) } as any;
    const idCell = ws.getCell(row, layout.colStudentId);
    idCell.value = { formula: ref(roomLayout.colStudentId) } as any;
    idCell.numFmt = '@';
    const nameCell = ws.getCell(row, layout.colName);
    nameCell.value = { formula: ref(roomLayout.colName) } as any;

    [noCell, idCell, nameCell].forEach((c) => {
      c.font = blackFont({ size: 13 });
      c.fill = WHITE_FILL;
      c.border = allBorders();
    });
    noCell.alignment = CENTER;
    idCell.alignment = CENTER;
    nameCell.alignment = LEFT_MID;

    layout.sectionSummaryCols.forEach((col, si) => {
      const c = ws.getCell(row, col);
      c.value = { formula: ref(roomLayout.sections[si].summaryCol) } as any;
      c.font = greenFont({ size: 13 });
      c.fill = fillFor(config.sections[si].colors.light);
      c.alignment = CENTER;
      c.numFmt = '0';
      c.border = allBorders();
    });

    const totalCell = ws.getCell(row, layout.colTotal);
    totalCell.value = { formula: ref(roomLayout.colTotal) } as any;
    totalCell.font = greenFont({ size: 13, bold: true });
    totalCell.fill = YELLOW_FILL;
    totalCell.alignment = CENTER;
    totalCell.numFmt = '0';
    totalCell.border = allBorders();

    const gradeCell = ws.getCell(row, layout.colGrade);
    gradeCell.value = { formula: ref(roomLayout.colGrade) } as any;
    gradeCell.font = greenFont({ size: 13, bold: true });
    gradeCell.fill = YELLOW_FILL;
    gradeCell.alignment = CENTER;
    gradeCell.border = allBorders();
  });

  const lastStudentRow = firstDataRow + room.students.length - 1;
  const totalLetter = colLetter(layout.colTotal);
  const gradeLetter = colLetter(layout.colGrade);
  const nameLetter = colLetter(layout.colName);

  if (room.students.length > 0) {
    ws.addConditionalFormatting({
      ref: `A${firstDataRow}:${colLetter(layout.lastCol)}${lastStudentRow}`,
      rules: [
        {
          type: 'expression',
          formulae: [`OR($${totalLetter}${firstDataRow}<50,$${gradeLetter}${firstDataRow}="ขร.")`],
          priority: 1,
          style: {
            fill: { type: 'pattern', pattern: 'solid', fgColor: { argb: COLOR.dangerFill } },
            font: { size: 13, color: { argb: COLOR.dangerText }, name: FONT_NAME },
          },
        },
      ],
    });
  }

  const totalRange = `${totalLetter}${firstDataRow}:${totalLetter}${lastStudentRow}`;
  const nameRange = `${nameLetter}${firstDataRow}:${nameLetter}${lastStudentRow}`;
  const gradeRange = `${gradeLetter}${firstDataRow}:${gradeLetter}${lastStudentRow}`;

  let r = lastStudentRow + 2;
  const statRow = (label: string, formula: string, bold = false) => {
    const lbl = ws.getCell(r, 3);
    lbl.value = label;
    lbl.font = blackFont({ bold: true });
    lbl.alignment = LEFT_MID;
    const val = ws.getCell(r, 4);
    val.value = { formula } as any;
    val.font = blackFont({ bold });
    val.alignment = CENTER;
    r++;
  };
  statRow('จำนวนนักเรียน', `COUNTA(${nameRange})`);
  statRow('คะแนนเฉลี่ย', `ROUND(AVERAGE(${totalRange}),2)`);
  statRow('คะแนนสูงสุด', `MAX(${totalRange})`);
  statRow('คะแนนต่ำสุด', `MIN(${totalRange})`);
  statRow('จำนวนผู้ผ่าน', `COUNTA(${nameRange})-(COUNTIF(${gradeRange},"0")+COUNTIF(${gradeRange},"ขร."))`);
  statRow('จำนวนผู้ไม่ผ่าน (เกรด 0 + ขร.)', `COUNTIF(${gradeRange},"0")+COUNTIF(${gradeRange},"ขร.")`);
  statRow('จำนวนผู้ติด ขร. (ขาดเรียนถึงเกณฑ์)', `COUNTIF(${gradeRange},"ขร.")`);

  r += 1;
  const bands = [...config.gradeBands].sort((a, b) => b.min - a.min);
  const gradeLabels = [...bands.map((b) => b.grade), 'ขร.'];

  const distTitle = ws.getCell(r, 3);
  distTitle.value = 'จำนวนนักเรียนแยกตามผลการเรียน';
  distTitle.font = blackFont({ bold: true });
  r++;
  const gHeaderRow = r;
  gradeLabels.forEach((g, i) => {
    const c = ws.getCell(gHeaderRow, 3 + i);
    c.value = g;
    c.font = blackFont({ bold: true });
    c.alignment = CENTER;
    c.fill = fillFor('D9E1F2');
    c.border = allBorders();
  });
  r++;
  const gradeCountRow = r;
  gradeLabels.forEach((g, i) => {
    const col = 3 + i;
    const c = ws.getCell(gradeCountRow, col);
    c.value = { formula: `COUNTIF(${gradeRange},"${g}")` } as any;
    c.font = blackFont({ bold: true });
    c.alignment = CENTER;
    c.border = allBorders();
  });

  r += 3;
  ws.mergeCells(r, 1, r, layout.lastCol);
  const note = ws.getCell(r, 1);
  note.value = `หมายเหตุ: หน้านี้ดึงตัวเลขจากชีต "${roomResult.sheetName}" อัตโนมัติ ไม่ต้องกรอกเอง`;
  note.font = { name: FONT_NAME, size: 11, italic: true, color: { argb: 'FF595959' } };
  note.alignment = LEFT_MID;

  r += 3;
  ws.getCell(r, 3).value = 'ลงชื่อ ................................................ ครูผู้สอน';
  ws.getCell(r, 3).font = blackFont();
  r += 1;
  ws.getCell(r, 3).value = '(................................................)';
  ws.getCell(r, 3).font = blackFont();

  return {
    sheetName,
    firstDataRow,
    lastStudentRow,
    totalCol: totalLetter,
    gradeCol: gradeLetter,
  };
}
