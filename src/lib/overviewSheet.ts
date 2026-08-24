import type { Workbook, Worksheet } from 'exceljs';
import type { GeneratorConfig } from './types';
import { colLetter } from './columns';
import type { ConfigAddresses } from './configSheet';
import { CONFIG_SHEET_NAME } from './configSheet';
import { COLOR, blackFont, greenFont, CENTER, LEFT_MID, FONT_NAME } from './styles';
import type { SummarySheetResult } from './summarySheet';
import type { RoomRoster } from './types';

const CFG = `'${CONFIG_SHEET_NAME}'`;

export const OVERVIEW_SHEET_NAME = 'สรุปผลทุกห้อง';

function fillFor(hex: string) {
  return { type: 'pattern' as const, pattern: 'solid' as const, fgColor: { argb: `FF${hex}` } };
}

export function buildOverviewSheet(
  wb: Workbook,
  config: GeneratorConfig,
  rooms: RoomRoster[],
  summaries: SummarySheetResult[],
  cfgAddr: ConfigAddresses
): Worksheet {
  const ws = wb.addWorksheet(OVERVIEW_SHEET_NAME, {
    views: [{ state: 'frozen', ySplit: 4 }],
    pageSetup: { orientation: 'landscape', fitToPage: true, fitToWidth: 1, fitToHeight: 0, horizontalCentered: true },
  });
  ws.pageSetup.printTitlesRow = '4:4';

  const bands = [...config.gradeBands].sort((a, b) => b.min - a.min);
  const gradeLabels = [...bands.map((b) => b.grade), 'ขร.'];

  const colRoom = 1;
  const colCount = 2;
  const colAvg = 3;
  const colPass = 4;
  const colFail = 5;
  const gradeStartCol = 6;
  const lastCol = gradeStartCol + gradeLabels.length - 1;

  ws.getColumn(colRoom).width = 18;
  ws.getColumn(colCount).width = 14;
  ws.getColumn(colAvg).width = 12;
  ws.getColumn(colPass).width = 10;
  ws.getColumn(colFail).width = 10;
  for (let c = gradeStartCol; c <= lastCol; c++) ws.getColumn(c).width = 8;

  ws.mergeCells(1, 1, 1, lastCol);
  const title = ws.getCell(1, 1);
  title.value = { formula: `"สรุปผลทุกห้อง  "&${CFG}!${cfgAddr.subjectCode}&"  "&${CFG}!${cfgAddr.subjectName}` } as any;
  title.font = { name: FONT_NAME, size: 16, bold: true, color: { argb: 'FF1F4E78' } };
  title.alignment = LEFT_MID;
  ws.getRow(1).height = 24;

  ws.mergeCells(2, 1, 2, lastCol);
  const subtitle = ws.getCell(2, 1);
  subtitle.value = {
    formula: `${CFG}!${cfgAddr.level}&"   ภาคเรียนที่ "&${CFG}!${cfgAddr.semester}&"   ปีการศึกษา "&${CFG}!${cfgAddr.academicYear}&"   ครูผู้สอน "&${CFG}!${cfgAddr.teacherName}`,
  } as any;
  subtitle.font = greenFont({ size: 13 });
  subtitle.alignment = LEFT_MID;

  const headerRow = 4;
  const headerLabels: [number, string][] = [
    [colRoom, 'ห้อง'],
    [colCount, 'จำนวนนักเรียน'],
    [colAvg, 'คะแนนเฉลี่ย'],
    [colPass, 'ผ่าน'],
    [colFail, 'ไม่ผ่าน'],
  ];
  headerLabels.forEach(([col, label]) => {
    const c = ws.getCell(headerRow, col);
    c.value = label;
    c.font = { name: FONT_NAME, size: 13, bold: true, color: { argb: COLOR.white } };
    c.fill = fillFor('1F4E78');
    c.alignment = CENTER;
  });
  gradeLabels.forEach((g, i) => {
    const c = ws.getCell(headerRow, gradeStartCol + i);
    c.value = `เกรด ${g}`;
    c.font = { name: FONT_NAME, size: 12, bold: true, color: { argb: COLOR.white } };
    c.fill = fillFor(g === 'ขร.' ? '9C0006' : '1F4E78');
    c.alignment = CENTER;
  });
  ws.getRow(headerRow).height = 24;

  const firstDataRow = headerRow + 1;
  rooms.forEach((room, i) => {
    const row = firstDataRow + i;
    const summary = summaries[i];
    ws.getCell(row, colRoom).value = room.label;
    ws.getCell(row, colRoom).font = blackFont({ bold: true });
    ws.getCell(row, colRoom).alignment = LEFT_MID;

    ws.getCell(row, colCount).value = { formula: summary.countCell } as any;
    ws.getCell(row, colAvg).value = { formula: summary.avgCell } as any;
    ws.getCell(row, colPass).value = { formula: summary.passCell } as any;
    ws.getCell(row, colFail).value = { formula: summary.failCell } as any;
    [colCount, colAvg, colPass, colFail].forEach((c) => {
      ws.getCell(row, c).font = greenFont();
      ws.getCell(row, c).alignment = CENTER;
    });

    gradeLabels.forEach((g, gi) => {
      const gc = summary.gradeCountCells.find((x) => x.grade === g);
      const cell = ws.getCell(row, gradeStartCol + gi);
      if (gc) cell.value = { formula: gc.cell } as any;
      cell.font = greenFont({ size: 12 });
      cell.alignment = CENTER;
    });
  });

  const lastRoomRow = firstDataRow + rooms.length - 1;

  if (rooms.length > 0) {
    const totalRow = lastRoomRow + 2;
    ws.getCell(totalRow, colRoom).value = 'รวมทุกห้อง';
    ws.getCell(totalRow, colRoom).font = blackFont({ bold: true });
    ws.getCell(totalRow, colRoom).alignment = LEFT_MID;

    const countLetter = colLetter(colCount);
    const avgLetter = colLetter(colAvg);
    const passLetter = colLetter(colPass);
    const failLetter = colLetter(colFail);
    const countRange = `${countLetter}${firstDataRow}:${countLetter}${lastRoomRow}`;
    const avgRange = `${avgLetter}${firstDataRow}:${avgLetter}${lastRoomRow}`;

    ws.getCell(totalRow, colCount).value = { formula: `SUM(${countRange})` } as any;
    ws.getCell(totalRow, colAvg).value = {
      formula: `IFERROR(ROUND(SUMPRODUCT(${countRange},${avgRange})/SUM(${countRange}),2),0)`,
    } as any;
    ws.getCell(totalRow, colPass).value = { formula: `SUM(${passLetter}${firstDataRow}:${passLetter}${lastRoomRow})` } as any;
    ws.getCell(totalRow, colFail).value = { formula: `SUM(${failLetter}${firstDataRow}:${failLetter}${lastRoomRow})` } as any;
    [colCount, colAvg, colPass, colFail].forEach((c) => {
      ws.getCell(totalRow, c).font = blackFont({ bold: true });
      ws.getCell(totalRow, c).alignment = CENTER;
      ws.getCell(totalRow, c).fill = { type: 'pattern', pattern: 'solid', fgColor: { argb: COLOR.yellowFill } };
    });
    ws.getCell(totalRow, colRoom).fill = { type: 'pattern', pattern: 'solid', fgColor: { argb: COLOR.yellowFill } };

    gradeLabels.forEach((_, gi) => {
      const col = gradeStartCol + gi;
      const letter = colLetter(col);
      const cell = ws.getCell(totalRow, col);
      cell.value = { formula: `SUM(${letter}${firstDataRow}:${letter}${lastRoomRow})` } as any;
      cell.font = blackFont({ bold: true });
      cell.alignment = CENTER;
      cell.fill = { type: 'pattern', pattern: 'solid', fgColor: { argb: COLOR.yellowFill } };
    });
  }

  return ws;
}
