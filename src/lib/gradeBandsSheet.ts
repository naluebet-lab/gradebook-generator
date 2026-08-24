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

export function buildGradeBandsSheet(wb: Workbook, bands: GradeBand[]): GradeBandsAddresses {
  const ws = wb.addWorksheet(GRADE_BANDS_SHEET_NAME, {
    properties: { tabColor: { argb: 'FF808080' } },
  });
  ws.columns = [{ width: 16 }, { width: 16 }, { width: 12 }, { width: 40 }];

  ws.mergeCells(1, 1, 1, 4);
  const title = ws.getCell(1, 1);
  title.value = 'เกณฑ์ตัดเกรด (แก้ที่นี่ที่เดียว ทุกห้องเปลี่ยนตาม)';
  title.font = { name: FONT_NAME, size: 18, bold: true, color: { argb: 'FF1F4E78' } };
  title.alignment = LEFT_MID;
  ws.getRow(1).height = 28;

  ws.getCell(2, 1).value = 'เรียงคะแนนต่ำสุดจากน้อยไปมาก ห้ามเว้นช่วง (สูตรอ้างอิงแบบ MATCH ต้องเรียงจากน้อยไปมาก)';
  ws.getCell(2, 1).font = { name: FONT_NAME, size: 12, italic: true, color: { argb: 'FF595959' } };
  ws.mergeCells(2, 1, 2, 4);

  const headerRow = 3;
  ['คะแนนต่ำสุด', 'คะแนนสูงสุด', 'เกรด', 'หมายเหตุ'].forEach((h, i) => {
    const c = ws.getCell(headerRow, i + 1);
    c.value = h;
    c.font = { name: FONT_NAME, size: 14, bold: true, color: { argb: COLOR.white } };
    c.fill = { type: 'pattern', pattern: 'solid', fgColor: { argb: 'FF808080' } };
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
    ws.getCell(row, 3).font = blueInputFont({ bold: true });
    ws.getCell(row, 3).alignment = CENTER;
    [1, 2, 3].forEach((c) => (ws.getCell(row, c).border = { bottom: { style: 'thin', color: { argb: 'FFBFBFBF' } } }));
  });
  const lastRow = firstRow + sorted.length - 1;

  ws.getCell(lastRow + 2, 1).value = 'ผลการเรียน "ขร." (ขาดเรียนเกินกำหนด) จะแทนที่เกรดตัวเลขโดยอัตโนมัติ ไม่ต้องเพิ่มแถวที่นี่';
  ws.getCell(lastRow + 2, 1).font = { name: FONT_NAME, size: 12, italic: true, color: { argb: 'FF595959' } };
  ws.mergeCells(lastRow + 2, 1, lastRow + 2, 4);

  return { minCol: 'A', gradeCol: 'C', firstRow, lastRow };
}
