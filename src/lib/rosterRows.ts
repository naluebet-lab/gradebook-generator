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
 */
export function studentsFromRows(rows: (string | number)[][]): Student[] {
  const students: Student[] = [];
  for (const row of rows) {
    const no = String(row[0] ?? '').trim();
    const studentId = String(row[1] ?? '').trim();
    const fullName = String(row[2] ?? '').trim();
    if (!/^\d+$/.test(no)) continue; // ข้ามหัวตาราง/แถวที่ไม่ใช่ข้อมูลนักเรียน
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
