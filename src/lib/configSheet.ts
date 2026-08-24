import type { Workbook } from 'exceljs';
import type { GeneratorConfig, SectionConfig } from './types';
import { BEHAVIOR_RAW_LABELS } from './columns';
import { COLOR, blackFont, blueInputFont, redFont, allBorders, CENTER, LEFT_MID, FONT_NAME } from './styles';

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

function fillFor(argb: string) {
  return { type: 'pattern' as const, pattern: 'solid' as const, fgColor: { argb } };
}

function headerCell(ws: import('exceljs').Worksheet, row: number, col: number, text: string, size = 14) {
  const cell = ws.getCell(row, col);
  cell.value = text;
  cell.font = { name: FONT_NAME, size, bold: true, color: { argb: COLOR.white } };
  cell.fill = fillFor(COLOR.bannerFill);
  cell.alignment = CENTER;
  cell.border = allBorders();
}

export function buildConfigSheet(wb: Workbook, config: GeneratorConfig): ConfigAddresses {
  const ws = wb.addWorksheet(CONFIG_SHEET_NAME, {
    views: [{ showGridLines: false }],
    properties: { tabColor: { argb: COLOR.bannerFill } },
  });
  ws.columns = [{ width: 30 }, { width: 22 }, { width: 30 }, { width: 14 }];

  ws.mergeCells(1, 1, 1, 4);
  const title = ws.getCell(1, 1);
  title.value = 'ตั้งค่ารายวิชา — กรอกที่นี่ที่เดียว ทุกห้องเปลี่ยนตามทันที';
  title.font = { name: FONT_NAME, size: 18, bold: true, color: { argb: COLOR.red } };
  title.alignment = LEFT_MID;
  ws.getRow(1).height = 26;

  ws.mergeCells(2, 1, 2, 4);
  const note = ws.getCell(2, 1);
  note.value = 'ช่องพื้นเหลือง/ตัวอักษรสีน้ำเงิน = ช่องที่ครูกรอกเอง';
  note.font = { name: FONT_NAME, size: 12, italic: true, color: { argb: 'FF595959' } };
  note.alignment = LEFT_MID;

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
  let r = 4;
  infoRows.forEach((info, i) => {
    const labelCell = ws.getCell(r, 1);
    labelCell.value = info.label;
    labelCell.font = blackFont({ bold: true });
    labelCell.alignment = LEFT_MID;
    const valueCell = ws.getCell(r, 2);
    valueCell.value = info.value || '';
    valueCell.font = blueInputFont();
    valueCell.fill = fillFor(COLOR.yellowFill);
    valueCell.alignment = LEFT_MID;
    valueCell.border = allBorders();
    infoAddr[infoKeys[i]] = `$B$${r}`;
    r++;
  });

  r += 1;
  headerCell(ws, r, 1, 'ชื่อหมวดคะแนน');
  headerCell(ws, r, 2, 'คะแนนเต็ม');
  r++;

  const sectionRows: ConfigAddresses['sectionRows'] = [];
  const sectionStartRow = r;
  config.sections.forEach((s, i) => {
    ws.getCell(r, 1).value = `${i + 1}. ${s.name}`;
    ws.getCell(r, 1).font = blueInputFont();
    ws.getCell(r, 1).fill = fillFor(`FF${s.colors.light}`);
    ws.getCell(r, 1).alignment = LEFT_MID;
    ws.getCell(r, 1).border = allBorders();
    ws.getCell(r, 2).value = s.fullScore;
    ws.getCell(r, 2).font = blueInputFont();
    ws.getCell(r, 2).fill = fillFor(COLOR.yellowFill);
    ws.getCell(r, 2).alignment = CENTER;
    ws.getCell(r, 2).border = allBorders();
    sectionRows.push({ row: r, nameCell: `$A$${r}`, fullScoreCell: `$B$${r}` });
    r++;
  });
  const sumRow = r;
  ws.getCell(r, 1).value = 'รวมคะแนนเต็ม';
  ws.getCell(r, 1).font = blackFont({ bold: true });
  ws.getCell(r, 1).alignment = LEFT_MID;
  ws.getCell(r, 1).border = allBorders();
  ws.getCell(r, 2).value = { formula: `SUM(B${sectionStartRow}:B${sectionStartRow + config.sections.length - 1})` };
  ws.getCell(r, 2).font = blackFont({ bold: true });
  ws.getCell(r, 2).fill = fillFor(COLOR.goldFill);
  ws.getCell(r, 2).alignment = CENTER;
  ws.getCell(r, 2).border = allBorders();
  ws.getCell(r, 3).value = { formula: `IF(B${r}=100,"ถูกต้อง","⚠ ผลรวมต้องเท่ากับ 100")` };
  ws.getCell(r, 3).font = redFont({ bold: true, size: 13 });
  ws.getCell(r, 3).alignment = LEFT_MID;
  r += 2;

  ['หมวด', 'ลำดับ', 'ชื่องาน / ชื่อการสอบ', 'คะแนนเต็ม'].forEach((h, i) => headerCell(ws, r, i + 1, h, 12));
  r++;

  const rawSlotRows: ConfigAddresses['rawSlotRows'] = [];
  config.sections.forEach((s: SectionConfig, si: number) => {
    const sectionAddr = sectionRows[si];
    const isBehavior = s.type === 'behavior';
    const count = isBehavior ? 3 : s.rawCount;
    for (let i = 0; i < count; i++) {
      ws.getCell(r, 1).value = { formula: sectionAddr.nameCell.replace(/\$/g, '') };
      ws.getCell(r, 1).font = blackFont();
      ws.getCell(r, 1).fill = fillFor(`FF${s.colors.light}`);
      ws.getCell(r, 1).alignment = LEFT_MID;
      ws.getCell(r, 1).border = allBorders();
      ws.getCell(r, 2).value = i + 1;
      ws.getCell(r, 2).font = blackFont();
      ws.getCell(r, 2).fill = fillFor(`FF${s.colors.light}`);
      ws.getCell(r, 2).alignment = CENTER;
      ws.getCell(r, 2).border = allBorders();
      const nameCell = ws.getCell(r, 3);
      nameCell.value = isBehavior ? BEHAVIOR_RAW_LABELS[i] : '';
      nameCell.font = blueInputFont({ size: 13 });
      nameCell.fill = fillFor(COLOR.yellowFill);
      nameCell.alignment = LEFT_MID;
      nameCell.border = allBorders();
      const scoreCell = ws.getCell(r, 4);
      scoreCell.value = isBehavior ? '-' : '';
      scoreCell.font = blueInputFont({ size: 13 });
      scoreCell.fill = fillFor(COLOR.yellowFill);
      scoreCell.alignment = CENTER;
      scoreCell.border = allBorders();
      rawSlotRows.push({ sectionId: s.id, rawIndex: i, row: r, nameCell: `$C$${r}`, fullScoreCell: `$D$${r}` });
      r++;
    }
  });

  r += 1;
  ws.getCell(r, 1).value = 'คะแนนหักต่อการขาดเรียน 1 ครั้ง';
  ws.getCell(r, 1).font = blackFont();
  ws.getCell(r, 1).alignment = LEFT_MID;
  ws.getCell(r, 4).value = config.absencePenalty;
  ws.getCell(r, 4).font = blueInputFont();
  ws.getCell(r, 4).fill = fillFor(COLOR.yellowFill);
  ws.getCell(r, 4).alignment = CENTER;
  ws.getCell(r, 4).border = allBorders();
  const absencePenaltyAddr = `$D$${r}`;
  r++;
  ws.getCell(r, 1).value = 'ขาดเรียนกี่ครั้งขึ้นไปจึงติด ขร. (ไม่ผ่าน)';
  ws.getCell(r, 1).font = blackFont();
  ws.getCell(r, 1).alignment = LEFT_MID;
  ws.getCell(r, 4).value = config.absenceThreshold;
  ws.getCell(r, 4).font = blueInputFont();
  ws.getCell(r, 4).fill = fillFor(COLOR.yellowFill);
  ws.getCell(r, 4).alignment = CENTER;
  ws.getCell(r, 4).border = allBorders();
  const absenceThresholdAddr = `$D$${r}`;
  r += 2;

  ws.getCell(r, 1).value = 'คำแนะนำ';
  ws.getCell(r, 1).font = blackFont({ bold: true });
  r++;
  const notes = [
    'ชื่องาน/ชื่อการสอบ และคะแนนเต็ม ที่กรอกในตารางนี้ จะไปแสดงบนหัวคอลัมน์ของทุกชีตห้องอัตโนมัติ',
    'ครั้งที่ยังไม่ได้ใช้ ให้เว้นคะแนนเต็มว่างไว้ ระบบจะไม่นำมาคิดเป็นตัวหาร',
    'คะแนนดิบของนักเรียนยังกรอกที่ชีตของแต่ละห้องตามเดิม',
    'แก้ช่วงคะแนนตัดเกรดได้ที่ชีต "เกณฑ์ตัดเกรด"',
    'นักเรียนที่ขาดเรียนถึงจำนวนครั้งที่กำหนดข้างต้นหรือมากกว่า จะได้ผลการเรียนเป็น ขร. (ไม่ผ่าน) โดยอัตโนมัติ',
  ];
  for (const line of notes) {
    ws.mergeCells(r, 1, r, 4);
    const c = ws.getCell(r, 1);
    c.value = `• ${line}`;
    c.font = { name: FONT_NAME, size: 12, color: { argb: 'FF595959' } };
    c.alignment = LEFT_MID;
    r++;
  }

  return {
    subjectCode: infoAddr.subjectCode,
    subjectName: infoAddr.subjectName,
    teacherName: infoAddr.teacherName,
    semester: infoAddr.semester,
    academicYear: infoAddr.academicYear,
    level: infoAddr.level,
    absencePenalty: absencePenaltyAddr,
    absenceThreshold: absenceThresholdAddr,
    totalFullScoreCell: `$B$${sumRow}`,
    sectionRows,
    rawSlotRows,
  };
}
