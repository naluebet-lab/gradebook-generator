import type { Workbook, Worksheet } from 'exceljs';
import type { GeneratorConfig, RoomRoster } from './types';
import { colLetter, buildSummaryLayout, findAbsenceColumn, type RoomSheetLayout } from './columns';
import type { ConfigAddresses } from './configSheet';
import { CONFIG_SHEET_NAME } from './configSheet';
import { COLOR, blackFont, greenFont, CENTER, LEFT_MID, FONT_NAME } from './styles';
import type { RoomSheetResult } from './roomSheet';

const YELLOW_FILL = { type: 'pattern', pattern: 'solid', fgColor: { argb: COLOR.yellowFill } } as const;
const THIN = { style: 'thin', color: { argb: 'FFD9D9D9' } } as const;
const ALL_BORDERS = { top: THIN, left: THIN, bottom: THIN, right: THIN };
const CFG = `'${CONFIG_SHEET_NAME}'`;

function fillFor(hex: string) {
  return { type: 'pattern' as const, pattern: 'solid' as const, fgColor: { argb: `FF${hex}` } };
}

export interface SummarySheetResult {
  sheetName: string;
  firstDataRow: number;
  lastStudentRow: number;
  countCell: string;
  avgCell: string;
  passCell: string;
  failCell: string;
  gradeCountCells: { grade: string; cell: string }[];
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
    views: [{ state: 'frozen', ySplit: 4 }],
    pageSetup: {
      orientation: 'portrait',
      fitToPage: true,
      fitToWidth: 1,
      fitToHeight: 0,
      horizontalCentered: true,
    },
  });
  ws.pageSetup.printTitlesRow = '4:4';

  ws.getColumn(layout.colNo).width = 6;
  ws.getColumn(layout.colStudentId).width = 14;
  ws.getColumn(layout.colName).width = 26;
  layout.sectionSummaryCols.forEach((c) => (ws.getColumn(c).width = 11));
  ws.getColumn(layout.colTotal).width = 11;
  ws.getColumn(layout.colGrade).width = 9;
  ws.getColumn(layout.colAbsent).width = 8;

  const titleRow = 1;
  ws.mergeCells(titleRow, 1, titleRow, layout.lastCol);
  const title = ws.getCell(titleRow, 1);
  title.value = {
    formula: `"หน้าสรุปผลการเรียน  "&${CFG}!${cfgAddr.subjectCode}&"  "&${CFG}!${cfgAddr.subjectName}&"  |  ${room.label}"`,
  } as any;
  title.font = { name: FONT_NAME, size: 16, bold: true, color: { argb: 'FF1F4E78' } };
  title.alignment = LEFT_MID;
  ws.getRow(titleRow).height = 24;

  const subtitleRow = 2;
  ws.mergeCells(subtitleRow, 1, subtitleRow, layout.lastCol);
  const subtitle = ws.getCell(subtitleRow, 1);
  subtitle.value = {
    formula: `${CFG}!${cfgAddr.level}&"   ภาคเรียนที่ "&${CFG}!${cfgAddr.semester}&"   ปีการศึกษา "&${CFG}!${cfgAddr.academicYear}`,
  } as any;
  subtitle.font = greenFont({ size: 13 });
  subtitle.alignment = LEFT_MID;

  const headerRow = 4;
  const headers: [number, string][] = [
    [layout.colNo, 'เลขที่'],
    [layout.colStudentId, 'เลขประจำตัว'],
    [layout.colName, 'ชื่อ-สกุล'],
  ];
  headers.forEach(([col, label]) => {
    const c = ws.getCell(headerRow, col);
    c.value = label;
    c.font = { name: FONT_NAME, size: 13, bold: true, color: { argb: COLOR.white } };
    c.fill = fillFor('595959');
    c.alignment = CENTER;
    c.border = ALL_BORDERS;
  });
  layout.sectionSummaryCols.forEach((col, i) => {
    const s = config.sections[i];
    const sectionAddr = cfgAddr.sectionRows[i];
    const c = ws.getCell(headerRow, col);
    c.value = sectionAddr ? ({ formula: `${CFG}!${sectionAddr.nameCell}` } as any) : s.name;
    c.font = { name: FONT_NAME, size: 13, bold: true, color: { argb: COLOR.white } };
    c.fill = fillFor(s.colors.header);
    c.alignment = CENTER;
    c.border = ALL_BORDERS;
  });
  [
    [layout.colTotal, 'คะแนนรวม'],
    [layout.colGrade, 'เกรด'],
    [layout.colAbsent, 'ขร.'],
  ].forEach(([col, label]) => {
    const c = ws.getCell(headerRow, col as number);
    c.value = label;
    c.font = { name: FONT_NAME, size: 13, bold: true, color: { argb: COLOR.white } };
    c.fill = fillFor('BF8F00');
    c.alignment = CENTER;
    c.border = ALL_BORDERS;
  });
  ws.getRow(headerRow).height = 22;

  const firstDataRow = headerRow + 1;
  const absence = findAbsenceColumn(roomLayout);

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
      c.font = greenFont({ size: 13 });
      c.border = ALL_BORDERS;
    });
    noCell.alignment = CENTER;
    idCell.alignment = CENTER;
    nameCell.alignment = LEFT_MID;

    layout.sectionSummaryCols.forEach((col, si) => {
      const c = ws.getCell(row, col);
      c.value = { formula: ref(roomLayout.sections[si].summaryCol) } as any;
      c.font = greenFont({ size: 13 });
      c.fill = fillFor(config.sections[si].colors.dark);
      c.alignment = CENTER;
      c.border = ALL_BORDERS;
    });

    const totalCell = ws.getCell(row, layout.colTotal);
    totalCell.value = { formula: ref(roomLayout.colTotal) } as any;
    totalCell.font = greenFont({ size: 13, bold: true });
    totalCell.fill = YELLOW_FILL;
    totalCell.alignment = CENTER;
    totalCell.border = ALL_BORDERS;

    const gradeCell = ws.getCell(row, layout.colGrade);
    gradeCell.value = { formula: ref(roomLayout.colGrade) } as any;
    gradeCell.font = greenFont({ size: 13, bold: true });
    gradeCell.fill = YELLOW_FILL;
    gradeCell.alignment = CENTER;
    gradeCell.border = ALL_BORDERS;

    const absCell = ws.getCell(row, layout.colAbsent);
    absCell.value = absence ? ({ formula: `N(${ref(absence.col)})` } as any) : 0;
    absCell.font = greenFont({ size: 13 });
    absCell.alignment = CENTER;
    absCell.border = ALL_BORDERS;
  });

  const lastStudentRow = firstDataRow + room.students.length - 1;

  if (room.students.length > 0) {
    const totalLetter = colLetter(layout.colTotal);
    const gradeLetter = colLetter(layout.colGrade);
    ws.addConditionalFormatting({
      ref: `A${firstDataRow}:${colLetter(layout.lastCol)}${lastStudentRow}`,
      rules: [
        {
          type: 'expression',
          formulae: [`OR($${totalLetter}${firstDataRow}<50,$${gradeLetter}${firstDataRow}="ขร.")`],
          priority: 1,
          style: { fill: { type: 'pattern', pattern: 'solid', fgColor: { argb: COLOR.dangerFill } } },
        },
      ],
    });
  }

  let r = lastStudentRow + 2;
  const totalLetter = colLetter(layout.colTotal);
  const gradeLetter = colLetter(layout.colGrade);
  const nameLetter = colLetter(layout.colName);
  const statRange = `${totalLetter}${firstDataRow}:${totalLetter}${lastStudentRow}`;
  const nameRange = `${nameLetter}${firstDataRow}:${nameLetter}${lastStudentRow}`;
  const gradeRange = `${gradeLetter}${firstDataRow}:${gradeLetter}${lastStudentRow}`;

  const statRow = (label: string, formula: string) => {
    ws.mergeCells(r, 1, r, layout.colName);
    const lbl = ws.getCell(r, 1);
    lbl.value = label;
    lbl.font = blackFont({ bold: true });
    lbl.alignment = LEFT_MID;
    const val = ws.getCell(r, layout.colTotal);
    val.value = { formula } as any;
    val.font = blackFont({ bold: true });
    val.alignment = CENTER;
    r++;
    return val;
  };
  statRow('จำนวนนักเรียน', `COUNTA(${nameRange})`);
  const countCell = `${colLetter(layout.colTotal)}${r - 1}`;
  statRow('คะแนนเฉลี่ย', `IFERROR(ROUND(AVERAGE(${statRange}),2),0)`);
  const avgCell = `${colLetter(layout.colTotal)}${r - 1}`;
  statRow('คะแนนสูงสุด', `IFERROR(MAX(${statRange}),0)`);
  statRow('คะแนนต่ำสุด', `IFERROR(MIN(${statRange}),0)`);

  r += 1;
  const bands = [...config.gradeBands].sort((a, b) => b.min - a.min);
  const gradeLabels = [...bands.map((b) => b.grade), 'ขร.'];

  ws.mergeCells(r, 1, r, layout.colName);
  const gTitle = ws.getCell(r, 1);
  gTitle.value = 'ตารางนับผลการเรียน';
  gTitle.font = blackFont({ bold: true });
  gTitle.alignment = LEFT_MID;
  r++;
  const gHeaderRow = r;
  gradeLabels.forEach((g, i) => {
    const c = ws.getCell(gHeaderRow, 1 + i);
    c.value = g;
    c.font = blackFont({ bold: true });
    c.alignment = CENTER;
    c.border = ALL_BORDERS;
    c.fill = g === 'ขร.' ? { type: 'pattern', pattern: 'solid', fgColor: { argb: COLOR.dangerFill } } : fillFor('F2F2F2');
  });
  r++;
  const gradeCountRow = r;
  const gradeCountCells: { grade: string; cell: string }[] = [];
  gradeLabels.forEach((g, i) => {
    const col = 1 + i;
    const c = ws.getCell(gradeCountRow, col);
    c.value = { formula: `COUNTIF(${gradeRange},"${g}")` } as any;
    c.font = blackFont({ bold: true });
    c.alignment = CENTER;
    c.border = ALL_BORDERS;
    gradeCountCells.push({ grade: g, cell: `${colLetter(col)}${gradeCountRow}` });
  });
  r += 2;

  const failFormula = `COUNTIF(${gradeRange},"0")+COUNTIF(${gradeRange},"ขร.")`;
  const failVal = statRow('ไม่ผ่าน', failFormula);
  failVal.font = { name: FONT_NAME, size: 14, bold: true, color: { argb: COLOR.dangerText } };
  const failCell = `${colLetter(layout.colTotal)}${r - 1}`;
  statRow('ผ่าน', `${countCell}-${failCell}`);
  const passCell = `${colLetter(layout.colTotal)}${r - 1}`;

  r += 2;
  ws.mergeCells(r, 1, r, 3);
  ws.getCell(r, 1).value = 'ลงชื่อ ...................................................... ครูผู้สอน';
  ws.getCell(r, 1).font = blackFont();
  ws.getCell(r, 1).alignment = LEFT_MID;
  r++;
  ws.mergeCells(r, 1, r, 3);
  const teacherLine = ws.getCell(r, 1);
  teacherLine.value = { formula: `"( "&${CFG}!${cfgAddr.teacherName}&" )"` } as any;
  teacherLine.font = greenFont();
  teacherLine.alignment = CENTER;
  r++;
  ws.mergeCells(r, 1, r, 3);
  ws.getCell(r, 1).value = 'วันที่ ........./........../...........';
  ws.getCell(r, 1).font = blackFont();
  ws.getCell(r, 1).alignment = LEFT_MID;

  return {
    sheetName,
    firstDataRow,
    lastStudentRow,
    countCell: `'${sheetName}'!${countCell}`,
    avgCell: `'${sheetName}'!${avgCell}`,
    passCell: `'${sheetName}'!${passCell}`,
    failCell: `'${sheetName}'!${failCell}`,
    gradeCountCells: gradeCountCells.map((g) => ({ grade: g.grade, cell: `'${sheetName}'!${g.cell}` })),
  };
}
