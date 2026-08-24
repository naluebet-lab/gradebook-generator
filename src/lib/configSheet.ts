import type { Workbook } from 'exceljs';
import type { GeneratorConfig, SectionConfig } from './types';
import { COLOR, blackFont, blueInputFont, CENTER, LEFT_MID, FONT_NAME } from './styles';

export const CONFIG_SHEET_NAME = 'ตั้งค่ารายวิชา';

export interface ConfigAddresses {
  subjectCode: string;
  subjectName: string;
  teacherName: string;
  semester: string;
  academicYear: string;
  level: string;
  absencePenalty: string;
  absenceThreshold: string;
  totalFullScoreCell: string;
  sectionRows: { row: number; nameCell: string; fullScoreCell: string }[];
  rawSlotRows: {
    sectionId: string;
    rawIndex: number; // index ภายในหมวด (0-based)
    row: number;
    nameCell: string; // ชื่องาน
    fullScoreCell: string; // คะแนนเต็มครั้งนี้
  }[];
}

function sectionHeaderRow(ws: import('exceljs').Worksheet, row: number, text: string) {
  const cell = ws.getCell(row, 1);
  ws.mergeCells(row, 1, row, 4);
  cell.value = text;
  cell.font = { name: FONT_NAME, size: 14, bold: true, color: { argb: COLOR.white } };
  cell.fill = { type: 'pattern', pattern: 'solid', fgColor: { argb: 'FF1F4E78' } };
  cell.alignment = LEFT_MID;
}

export function buildConfigSheet(wb: Workbook, config: GeneratorConfig): ConfigAddresses {
  const ws = wb.addWorksheet(CONFIG_SHEET_NAME, {
    properties: { tabColor: { argb: 'FF1F4E78' } },
  });
  ws.columns = [{ width: 26 }, { width: 22 }, { width: 30 }, { width: 16 }, { width: 30 }];

  // Row 1: Title
  ws.mergeCells(1, 1, 1, 5);
  const title = ws.getCell(1, 1);
  title.value = 'ตั้งค่ารายวิชา (แหล่งข้อมูลกลาง - แก้ที่นี่ที่เดียว ทุกห้องเปลี่ยนตาม)';
  title.font = { name: FONT_NAME, size: 18, bold: true, color: { argb: 'FF1F4E78' } };
  title.alignment = LEFT_MID;
  ws.getRow(1).height = 28;

  let r = 3;
  sectionHeaderRow(ws, r, 'ข้อมูลรายวิชา');
  r++;

  const infoRows: { label: string; value: string }[] = [
    { label: 'รหัสวิชา', value: config.subject.subjectCode },
    { label: 'ชื่อวิชา', value: config.subject.subjectName },
    { label: 'ครูผู้สอน', value: config.subject.teacherName },
    { label: 'ภาคเรียนที่', value: config.subject.semester },
    { label: 'ปีการศึกษา', value: config.subject.academicYear },
    { label: 'ระดับชั้น', value: config.subject.level },
  ];
  const infoAddr: Record<string, string> = {};
  const infoKeys = ['subjectCode', 'subjectName', 'teacherName', 'semester', 'academicYear', 'level'];
  infoRows.forEach((info, i) => {
    const labelCell = ws.getCell(r, 1);
    labelCell.value = info.label;
    labelCell.font = blackFont({ bold: true });
    labelCell.alignment = LEFT_MID;
    const valueCell = ws.getCell(r, 2);
    valueCell.value = info.value || '';
    valueCell.font = blueInputFont();
    valueCell.alignment = LEFT_MID;
    valueCell.border = { bottom: { style: 'thin', color: { argb: 'FFBFBFBF' } } };
    infoAddr[infoKeys[i]] = `$B$${r}`;
    r++;
  });

  r++;
  sectionHeaderRow(ws, r, 'การขาดเรียน / ขร.');
  r++;
  ws.getCell(r, 1).value = 'คะแนนหักต่อการขาดเรียน (ครั้งละ)';
  ws.getCell(r, 1).font = blackFont();
  ws.getCell(r, 1).alignment = LEFT_MID;
  ws.getCell(r, 2).value = config.absencePenalty;
  ws.getCell(r, 2).font = blueInputFont();
  ws.getCell(r, 2).alignment = CENTER;
  ws.getCell(r, 2).border = { bottom: { style: 'thin', color: { argb: 'FFBFBFBF' } } };
  const absencePenaltyAddr = `$B$${r}`;
  r++;
  ws.getCell(r, 1).value = 'ขาดเรียนตั้งแต่กี่ครั้งขึ้นไปติด ขร.';
  ws.getCell(r, 1).font = blackFont();
  ws.getCell(r, 1).alignment = LEFT_MID;
  ws.getCell(r, 2).value = config.absenceThreshold;
  ws.getCell(r, 2).font = blueInputFont();
  ws.getCell(r, 2).alignment = CENTER;
  ws.getCell(r, 2).border = { bottom: { style: 'thin', color: { argb: 'FFBFBFBF' } } };
  const absenceThresholdAddr = `$B$${r}`;
  r++;

  r++;
  sectionHeaderRow(ws, r, 'หมวดคะแนน (ผลรวมคะแนนเต็มทุกหมวดต้องเท่ากับ 100)');
  r++;
  ['ลำดับ', 'ชื่อหมวด', 'คะแนนเต็ม'].forEach((h, i) => {
    const c = ws.getCell(r, i + 1);
    c.value = h;
    c.font = { name: FONT_NAME, size: 14, bold: true, color: { argb: COLOR.white } };
    c.fill = { type: 'pattern', pattern: 'solid', fgColor: { argb: 'FF808080' } };
    c.alignment = CENTER;
  });
  r++;

  const sectionRows: ConfigAddresses['sectionRows'] = [];
  const sectionStartRow = r;
  config.sections.forEach((s, i) => {
    ws.getCell(r, 1).value = i + 1;
    ws.getCell(r, 1).font = blackFont();
    ws.getCell(r, 1).alignment = CENTER;
    ws.getCell(r, 2).value = s.name;
    ws.getCell(r, 2).font = blueInputFont();
    ws.getCell(r, 2).alignment = LEFT_MID;
    ws.getCell(r, 3).value = s.fullScore;
    ws.getCell(r, 3).font = blueInputFont();
    ws.getCell(r, 3).alignment = CENTER;
    [1, 2, 3].forEach((c) => (ws.getCell(r, c).border = { bottom: { style: 'thin', color: { argb: 'FFBFBFBF' } } }));
    sectionRows.push({ row: r, nameCell: `$B$${r}`, fullScoreCell: `$C$${r}` });
    r++;
  });
  const sumRow = r;
  ws.getCell(r, 2).value = 'รวม';
  ws.getCell(r, 2).font = blackFont({ bold: true });
  ws.getCell(r, 2).alignment = { horizontal: 'right', vertical: 'middle' };
  ws.getCell(r, 3).value = { formula: `SUM(C${sectionStartRow}:C${sectionStartRow + config.sections.length - 1})` };
  ws.getCell(r, 3).font = blackFont({ bold: true });
  ws.getCell(r, 3).alignment = CENTER;
  const sumCell = `C${sumRow}`;
  ws.getCell(r, 4).value = { formula: `IF(${sumCell}=100,"ครบ 100 ✓","⚠ ไม่ครบ 100")` };
  ws.getCell(r, 4).font = blackFont({ bold: true });
  ws.getCell(r, 4).alignment = LEFT_MID;
  r += 2;

  sectionHeaderRow(ws, r, 'ชื่องาน / ชื่อการสอบ ของแต่ละช่องคะแนนดิบ (กรอกภายหลังได้ที่นี่ ไม่ต้องแก้ที่ชีตห้อง)');
  r++;
  ['หมวด', 'ลำดับช่อง', 'ชื่องาน / ชื่อการสอบ', 'คะแนนเต็มครั้งนี้'].forEach((h, i) => {
    const c = ws.getCell(r, i + 1);
    c.value = h;
    c.font = { name: FONT_NAME, size: 14, bold: true, color: { argb: COLOR.white } };
    c.fill = { type: 'pattern', pattern: 'solid', fgColor: { argb: 'FF808080' } };
    c.alignment = CENTER;
  });
  r++;

  const rawSlotRows: ConfigAddresses['rawSlotRows'] = [];
  const scaleSections = config.sections.filter((s) => s.type === 'scale');
  scaleSections.forEach((s: SectionConfig) => {
    for (let i = 0; i < s.rawCount; i++) {
      ws.getCell(r, 1).value = s.name;
      ws.getCell(r, 1).font = blackFont();
      ws.getCell(r, 1).alignment = LEFT_MID;
      ws.getCell(r, 2).value = i + 1;
      ws.getCell(r, 2).font = blackFont();
      ws.getCell(r, 2).alignment = CENTER;
      ws.getCell(r, 3).value = '';
      ws.getCell(r, 3).font = blueInputFont();
      ws.getCell(r, 3).alignment = LEFT_MID;
      ws.getCell(r, 4).value = '';
      ws.getCell(r, 4).font = blueInputFont();
      ws.getCell(r, 4).alignment = CENTER;
      [1, 2, 3, 4].forEach((c) => (ws.getCell(r, c).border = { bottom: { style: 'thin', color: { argb: 'FFEEEEEE' } } }));
      rawSlotRows.push({ sectionId: s.id, rawIndex: i, row: r, nameCell: `$C$${r}`, fullScoreCell: `$D$${r}` });
      r++;
    }
  });

  r += 1;
  ws.mergeCells(r, 1, r + 6, 5);
  const note = ws.getCell(r, 1);
  note.value =
    'คำอธิบาย:\n' +
    '• กรอกข้อมูลรายวิชาและ "ชื่องาน/ชื่อการสอบ" ที่ชีตนี้ที่เดียว ทุกชีตห้องจะดึงไปแสดงเองด้วยสูตร ไม่ต้องกรอกซ้ำที่ชีตห้อง\n' +
    '• ตัวอักษรสีน้ำเงิน = ช่องที่กรอกเอง / สีดำ = สูตรในชีตเดียวกัน / สีเขียว = ค่าที่ดึงจากชีตอื่น\n' +
    '• ครั้งคะแนนดิบที่ไม่ได้ใช้จริง ให้เว้น "คะแนนเต็มครั้งนี้" ว่างไว้ ระบบจะไม่นำไปรวมเป็นตัวหาร\n' +
    '• Excel ไม่รองรับสูตรสองทาง จึงต้องกรอกที่ชีตนี้แล้วให้ทุกห้องดึงไปแสดง หากต้องการกรอกจากชีตห้องได้โดยตรง ต้องแปลงเป็นไฟล์ .xlsm ที่มีมาโคร';
  note.font = { name: FONT_NAME, size: 13, italic: true, color: { argb: 'FF595959' } };
  note.alignment = { horizontal: 'left', vertical: 'top', wrapText: true };

  ws.getColumn(1).width = 22;
  ws.getColumn(2).width = 22;
  ws.getColumn(3).width = 34;
  ws.getColumn(4).width = 18;

  return {
    subjectCode: infoAddr.subjectCode,
    subjectName: infoAddr.subjectName,
    teacherName: infoAddr.teacherName,
    semester: infoAddr.semester,
    academicYear: infoAddr.academicYear,
    level: infoAddr.level,
    absencePenalty: absencePenaltyAddr,
    absenceThreshold: absenceThresholdAddr,
    totalFullScoreCell: `$C$${sumRow}`,
    sectionRows,
    rawSlotRows,
  };
}
