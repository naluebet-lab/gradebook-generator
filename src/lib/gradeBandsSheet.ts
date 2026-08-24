import type { Workbook } from 'exceljs';
import type { GradeBand } from './types';
import { COLOR, blackFont, blueInputFont, CENTER, LEFT_MID, FONT_NAME } from './styles';

export const GRADE_BANDS_SHEET_NAME = 'เกณฑ์ตัดเกรด';
export const GRADE_BANDS_FIRST_ROW = 4;

export interface GradeBandsAddresses {
  minCol: string; // 'A'
  gradeCol: string; // 'C'
  firstRow: number;
  lastRow: number;
}

function fillFor(argb: string) {
  return { type: 'pattern' as const, pattern: 'solid' as const, fgColor: { argb } };
}

export function buildGradeBandsSheet(wb: Workbook, bands: GradeBand[]): GradeBandsAddresses {
  const ws = wb.addWorksheet(GRADE_BANDS_SHEET_NAME, {
    views: [{ showGridLines: false }],
    properties: { tabColor: { argb: COLOR.bannerFill } },
  });
  ws.columns = [{ width: 16 }, { width: 16 }, { width: 12 }];

  ws.mergeCells(1, 1, 1, 3);
  const title = ws.getCell(1, 1);
  title.value = 'เกณฑ์การตัดเกรด — แก้ที่นี่ที่เดียว ทุกห้องเปลี่ยนตาม';
  title.font = { name: FONT_NAME, size: 18, bold: true, color: { argb: 'FF000000' } };
  title.alignment = LEFT_MID;
  ws.getRow(1).height = 26;

  const headerRow = 3;
  ['คะแนนต่ำสุด', 'คะแนนสูงสุด', 'เกรด'].forEach((h, i) => {
    const c = ws.getCell(headerRow, i + 1);
    c.value = h;
    c.font = { name: FONT_NAME, size: 14, bold: true, color: { argb: COLOR.white } };
    c.fill = fillFor(COLOR.bannerFill);
    c.alignment = CENTER;
  });

  const sorted = [...bands].sort((a, b) => a.min - b.min);
  const firstRow = GRADE_BANDS_FIRST_ROW;
  sorted.forEach((band, i) => {
    const row = firstRow + i;
    const max = i + 1 < sorted.length ? sorted[i + 1].min - 1 : 100;
    ws.getCell(row, 1).value = band.min;
    ws.getCell(row, 1).font = blueInputFont();
    ws.getCell(row, 1).alignment = CENTER;
    ws.getCell(row, 2).value = max;
    ws.getCell(row, 2).font = blackFont();
    ws.getCell(row, 2).alignment = CENTER;
    ws.getCell(row, 3).value = band.grade;
    ws.getCell(row, 3).font = blackFont();
    ws.getCell(row, 3).alignment = CENTER;
  });
  const lastRow = firstRow + sorted.length - 1;

  ws.mergeCells(lastRow + 2, 1, lastRow + 2, 3);
  const footnote = ws.getCell(lastRow + 2, 1);
  footnote.value = 'หมายเหตุ: ตัวเลขสีน้ำเงินแก้ไขได้ | ต้องเรียงจากน้อยไปมากเสมอ';
  footnote.font = { name: FONT_NAME, size: 12, italic: true, color: { argb: 'FF595959' } };
  footnote.alignment = LEFT_MID;

  return { minCol: 'A', gradeCol: 'C', firstRow, lastRow };
}
