import type { RoomRoster, Student } from './types';

/** เดาเลขกลุ่ม/ห้องจากท้ายชื่อไฟล์ เช่น ...-682010403.csv → กลุ่ม 3 (หลักสุดท้ายก่อนนามสกุลไฟล์) */
export function guessRoomLabel(fileName: string): string {
  const base = fileName.replace(/\.[^.]+$/, '');
  const match = base.match(/(\d+)$/);
  if (match) {
    const digits = match[1];
    const lastDigit = digits[digits.length - 1];
    const groupNum = parseInt(lastDigit, 10);
    if (!Number.isNaN(groupNum) && groupNum > 0) {
      return `กลุ่ม ${groupNum}`;
    }
  }
  return base;
}

export interface ParsedRosterResult {
  roster: RoomRoster;
  warnings: string[];
}

/**
 * แปลงตาราง (แถว x คอลัมน์) เป็นรายชื่อนักเรียน
 * สมมติคอลัมน์: 0 = เลขที่, 1 = เลขประจำตัว, 2 = ชื่อ-สกุล — ข้ามแถวหัวตาราง/แถวว่างอัตโนมัติ
 * ถ้าไฟล์แยกชื่อ (คอลัมน์ 2) กับนามสกุล (คอลัมน์ 3) ออกจากกัน จะรวมเป็นชื่อ-สกุลเดียวให้อัตโนมัติ
 */
export function studentsFromRows(rows: (string | number)[][]): Student[] {
  const dataRows = rows.filter((row) => /^\d+$/.test(String(row[0] ?? '').trim()));

  // ตรวจว่าคอลัมน์ที่ 3 (index 3) เป็น "นามสกุล" แยกต่างหากหรือไม่: ต้องมีข้อความ (ไม่ใช่ตัวเลขล้วน)
  // อยู่ในเกือบทุกแถวข้อมูล ถ้าใช่ให้ต่อท้ายคอลัมน์ชื่อด้วยเว้นวรรค
  const rowsWithCol3 = dataRows.filter((row) => String(row[3] ?? '').trim() !== '');
  const hasSurnameColumn =
    dataRows.length > 0 &&
    rowsWithCol3.length >= dataRows.length * 0.8 &&
    rowsWithCol3.every((row) => !/^\d+$/.test(String(row[3]).trim()));

  const students: Student[] = [];
  for (const row of dataRows) {
    const no = String(row[0] ?? '').trim();
    const studentId = String(row[1] ?? '').trim();
    const namePart = String(row[2] ?? '').trim();
    const surnamePart = hasSurnameColumn ? String(row[3] ?? '').trim() : '';
    const fullName = surnamePart ? `${namePart} ${surnamePart}`.trim() : namePart;
    if (!fullName) continue;
    students.push({ no, studentId, fullName });
  }
  return students;
}

export function buildRosterResult(students: Student[], fileName: string, roomLabel?: string): ParsedRosterResult {
  const warnings: string[] = [];
  if (students.length === 0) {
    warnings.push(`ไม่พบข้อมูลนักเรียนในไฟล์ "${fileName}" — ตรวจสอบรูปแบบไฟล์หรือคัดลอก/แปลงไฟล์เป็น CSV แทน`);
  }
  return {
    roster: {
      id: crypto.randomUUID(),
      label: roomLabel || guessRoomLabel(fileName),
      sourceFileName: fileName,
      students,
    },
    warnings,
  };
}
