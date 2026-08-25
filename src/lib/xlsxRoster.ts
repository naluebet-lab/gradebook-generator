import ExcelJS from 'exceljs';
import { studentsFromRows, buildRosterResult, type ParsedRosterResult } from './rosterRows';

function cellText(value: ExcelJS.CellValue): string {
  if (value === null || value === undefined) return '';
  if (typeof value === 'object') {
    const v = value as { richText?: { text: string }[]; text?: string; result?: unknown };
    if (Array.isArray(v.richText)) return v.richText.map((r) => r.text).join('');
    if (typeof v.text === 'string') return v.text;
    if (v.result !== undefined) return cellText(v.result as ExcelJS.CellValue);
    return '';
  }
  return String(value);
}

/**
 * อ่านไฟล์รายชื่อจาก .xlsx/.xls (ใช้ชีตแรก คอลัมน์ A/B/C = เลขที่/เลขประจำตัว/ชื่อ-สกุล
 * — ถ้าไฟล์แยกชื่อกับนามสกุลเป็นคอลัมน์ C/D สองคอลัมน์ ระบบจะรวมให้อัตโนมัติ)
 * ข้ามแถวหัวตาราง/แถวว่างอัตโนมัติเหมือนไฟล์ CSV
 */
export async function parseRosterXlsx(file: File, roomLabel?: string): Promise<ParsedRosterResult> {
  const buf = await file.arrayBuffer();
  const wb = new ExcelJS.Workbook();
  await wb.xlsx.load(buf);
  const ws = wb.worksheets[0];

  const rows: string[][] = [];
  if (ws) {
    ws.eachRow((row) => {
      const cells: string[] = [];
      for (let c = 1; c <= 4; c++) {
        cells.push(cellText(row.getCell(c).value).trim());
      }
      rows.push(cells);
    });
  }

  const students = studentsFromRows(rows);
  return buildRosterResult(students, file.name, roomLabel);
}
