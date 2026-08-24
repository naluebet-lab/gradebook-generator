import type { Workbook, Worksheet } from 'exceljs';
import type { GeneratorConfig, RoomRoster } from './types';
import { colLetter, type RoomSheetLayout } from './columns';
import type { ConfigAddresses } from './configSheet';
import { overviewSubtitleFormula } from './formulas';
import { COLOR, blackFont, allBorders, CENTER, LEFT_MID, FONT_NAME } from './styles';
import type { RoomSheetResult } from './roomSheet';

export const OVERVIEW_SHEET_NAME = 'สรุปผลทุกห้อง';

function fillFor(argb: string) {
  return { type: 'pattern' as const, pattern: 'solid' as const, fgColor: { argb } };
}

export function buildOverviewSheet(
  wb: Workbook,
  config: GeneratorConfig,
  rooms: RoomRoster[],
  roomLayouts: RoomSheetLayout[],
  roomResults: RoomSheetResult[],
  cfgAddr: ConfigAddresses
): Worksheet {
  const ws = wb.addWorksheet(OVERVIEW_SHEET_NAME, {
    views: [{ state: 'frozen', ySplit: 4, showGridLines: false }],
    pageSetup: {
      orientation: 'portrait',
      fitToPage: true,
      fitToWidth: 1,
      fitToHeight: 1,
      margins: { left: 0.75, right: 0.75, top: 1, bottom: 1, header: 0.51, footer: 0.51 },
    },
  });

  const bands = [...config.gradeBands].sort((a, b) => b.min - a.min);
  const gradeLabels = bands.map((b) => b.grade); // ไม่รวม ขร. (แยกคอลัมน์ต่างหาก)

  const colRoom = 1;
  const colCount = 2;
  const colAvg = 3;
  const gradeStartCol = 4;
  const colAbsent = gradeStartCol + gradeLabels.length;
  const colPass = colAbsent + 1;
  const colFail = colPass + 1;
  const lastCol = colFail;

  ws.getColumn(colRoom).width = 16;
  ws.getColumn(colCount).width = 10;
  ws.getColumn(colAvg).width = 11;
  for (let c = gradeStartCol; c <= colAbsent; c++) ws.getColumn(c).width = 8;
  ws.getColumn(colPass).width = 8;
  ws.getColumn(colFail).width = 8;

  ws.mergeCells(1, 1, 1, lastCol);
  const title = ws.getCell(1, 1);
  title.value = `สรุปผลการเรียน ${config.subject.level} ทุกกลุ่ม`;
  title.font = { name: FONT_NAME, size: 18, bold: true };
  title.alignment = LEFT_MID;
  ws.getRow(1).height = 26;

  ws.mergeCells(2, 1, 2, lastCol);
  const subtitle = ws.getCell(2, 1);
  subtitle.value = { formula: overviewSubtitleFormula(cfgAddr) } as any;
  subtitle.font = { name: FONT_NAME, size: 13 };
  subtitle.alignment = LEFT_MID;

  const headerRow = 4;
  const headerLabels: [number, string][] = [
    [colRoom, 'กลุ่ม'],
    [colCount, 'จำนวน นร.'],
    [colAvg, 'คะแนนเฉลี่ย'],
  ];
  headerLabels.forEach(([col, label]) => {
    const c = ws.getCell(headerRow, col);
    c.value = label;
    c.font = { name: FONT_NAME, size: 13, bold: true, color: { argb: COLOR.white } };
    c.fill = fillFor(COLOR.bannerFill);
    c.alignment = CENTER;
    c.border = allBorders();
  });
  gradeLabels.forEach((g, i) => {
    const c = ws.getCell(headerRow, gradeStartCol + i);
    c.value = `เกรด ${g}`;
    c.font = { name: FONT_NAME, size: 12, bold: true, color: { argb: COLOR.white } };
    c.fill = fillFor(COLOR.bannerFill);
    c.alignment = CENTER;
    c.border = allBorders();
  });
  [
    [colAbsent, 'ขร.'],
    [colPass, 'ผ่าน'],
    [colFail, 'ไม่ผ่าน'],
  ].forEach(([col, label]) => {
    const c = ws.getCell(headerRow, col as number);
    c.value = label;
    c.font = { name: FONT_NAME, size: 12, bold: true, color: { argb: COLOR.white } };
    c.fill = fillFor(COLOR.bannerFill);
    c.alignment = CENTER;
    c.border = allBorders();
  });
  ws.getRow(headerRow).height = 24;

  const firstDataRow = headerRow + 1;
  rooms.forEach((room, i) => {
    const row = firstDataRow + i;
    const rl = roomLayouts[i];
    const rr = roomResults[i];
    const sheetRef = `'${rr.sheetName}'!`;
    const nameLetter = colLetter(rl.colName);
    const totalLetter = colLetter(rl.colTotal);
    const gradeLetter = colLetter(rl.colGrade);
    const nameRange = `${sheetRef}$${nameLetter}$${rr.firstDataRow}:$${nameLetter}$${rr.lastStudentRow}`;
    const totalRange = `${sheetRef}$${totalLetter}$${rr.firstDataRow}:$${totalLetter}$${rr.lastStudentRow}`;
    const gradeRange = `${sheetRef}$${gradeLetter}$${rr.firstDataRow}:$${gradeLetter}$${rr.lastStudentRow}`;

    ws.getCell(row, colRoom).value = `${config.subject.level} ${room.label}`.trim();
    ws.getCell(row, colRoom).font = blackFont();
    ws.getCell(row, colRoom).alignment = LEFT_MID;
    ws.getCell(row, colRoom).border = allBorders();

    ws.getCell(row, colCount).value = { formula: `COUNTA(${nameRange})` } as any;
    ws.getCell(row, colAvg).value = { formula: `ROUND(AVERAGE(${totalRange}),2)` } as any;
    [colCount, colAvg].forEach((c) => {
      ws.getCell(row, c).font = blackFont();
      ws.getCell(row, c).alignment = CENTER;
      ws.getCell(row, c).border = allBorders();
    });

    gradeLabels.forEach((g, gi) => {
      const cell = ws.getCell(row, gradeStartCol + gi);
      cell.value = { formula: `COUNTIF(${gradeRange},"${g}")` } as any;
      cell.font = blackFont();
      cell.alignment = CENTER;
      cell.border = allBorders();
    });

    ws.getCell(row, colAbsent).value = { formula: `COUNTIF(${gradeRange},"ขร.")` } as any;
    ws.getCell(row, colPass).value = {
      formula: `COUNTA(${nameRange})-(COUNTIF(${gradeRange},"0")+COUNTIF(${gradeRange},"ขร."))`,
    } as any;
    ws.getCell(row, colFail).value = {
      formula: `COUNTIF(${gradeRange},"0")+COUNTIF(${gradeRange},"ขร.")`,
    } as any;
    [colAbsent, colPass, colFail].forEach((c) => {
      ws.getCell(row, c).font = blackFont();
      ws.getCell(row, c).alignment = CENTER;
      ws.getCell(row, c).border = allBorders();
    });
  });

  const lastRoomRow = firstDataRow + rooms.length - 1;

  if (rooms.length > 0) {
    const totalRow = lastRoomRow + 1;
    ws.getCell(totalRow, colRoom).value = 'รวมทั้งหมด';
    ws.getCell(totalRow, colRoom).font = blackFont({ bold: true });
    ws.getCell(totalRow, colRoom).alignment = LEFT_MID;
    ws.getCell(totalRow, colRoom).border = allBorders();

    const countLetter = colLetter(colCount);
    const avgLetter = colLetter(colAvg);
    const countRange = `${countLetter}${firstDataRow}:${countLetter}${lastRoomRow}`;
    const avgRange = `${avgLetter}${firstDataRow}:${avgLetter}${lastRoomRow}`;

    ws.getCell(totalRow, colCount).value = { formula: `SUM(${countRange})` } as any;
    ws.getCell(totalRow, colAvg).value = { formula: `ROUND(AVERAGE(${avgRange}),2)` } as any;

    const allDataCols = [colCount, colAvg, ...gradeLabels.map((_, i) => gradeStartCol + i), colAbsent, colPass, colFail];
    for (const col of allDataCols) {
      if (col === colCount || col === colAvg) continue;
      const letter = colLetter(col);
      const cell = ws.getCell(totalRow, col);
      cell.value = { formula: `SUM(${letter}${firstDataRow}:${letter}${lastRoomRow})` } as any;
      cell.font = blackFont({ bold: true });
      cell.alignment = CENTER;
      cell.fill = fillFor(COLOR.yellowFill);
      cell.border = allBorders();
    }
    ws.getCell(totalRow, colCount).font = blackFont({ bold: true });
    ws.getCell(totalRow, colCount).alignment = CENTER;
    ws.getCell(totalRow, colCount).fill = fillFor(COLOR.yellowFill);
    ws.getCell(totalRow, colCount).border = allBorders();
    ws.getCell(totalRow, colAvg).font = blackFont({ bold: true });
    ws.getCell(totalRow, colAvg).alignment = CENTER;
    ws.getCell(totalRow, colAvg).fill = fillFor(COLOR.yellowFill);
    ws.getCell(totalRow, colAvg).border = allBorders();
    ws.getCell(totalRow, colRoom).fill = fillFor(COLOR.yellowFill);
  }

  return ws;
}
