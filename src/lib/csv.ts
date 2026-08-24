import type { RoomRoster, Student } from './types';

/** แยกบรรทัด CSV แบบง่าย รองรับเครื่องหมาย " ครอบข้อความและ , ภายในเครื่องหมายคำพูด */
function parseCsvLine(line: string): string[] {
  const cells: string[] = [];
  let cur = '';
  let inQuotes = false;
  for (let i = 0; i < line.length; i++) {
    const ch = line[i];
    if (inQuotes) {
      if (ch === '"') {
        if (line[i + 1] === '"') {
          cur += '"';
          i++;
        } else {
          inQuotes = false;
        }
      } else {
        cur += ch;
      }
    } else if (ch === '"') {
      inQuotes = true;
    } else if (ch === ',') {
      cells.push(cur);
      cur = '';
    } else {
      cur += ch;
    }
  }
  cells.push(cur);
  return cells.map((c) => c.trim());
}

export type RosterEncoding = 'tis-620' | 'utf-8';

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

function looksMojibake(text: string): boolean {
  // TIS-620/Windows-874 ที่ถูกอ่านเป็น UTF-8 ผิด มักโผล่ตัวอักษรแปลก เช่น Ã, ¹, ¤ เยอะผิดปกติ
  const suspicious = text.match(/[À-ÿ�]/g);
  return !!suspicious && suspicious.length > text.length * 0.05;
}

export async function decodeRosterFile(file: File, encoding?: RosterEncoding): Promise<string> {
  const buf = await file.arrayBuffer();
  if (encoding) {
    const label = encoding === 'tis-620' ? 'windows-874' : 'utf-8';
    return new TextDecoder(label).decode(buf);
  }
  // ไม่ระบุ encoding: ลอง UTF-8 ก่อน ถ้าดูเพี้ยนให้ลอง TIS-620/Windows-874 แทน
  const asUtf8 = new TextDecoder('utf-8').decode(buf);
  if (!looksMojibake(asUtf8)) return asUtf8;
  return new TextDecoder('windows-874').decode(buf);
}

export interface ParsedRosterResult {
  roster: RoomRoster;
  warnings: string[];
}

/**
 * แปลงข้อความ CSV รายชื่อ (คอลัมน์: เลขที่, เลขประจำตัว, ชื่อ-สกุล ...) เป็น RoomRoster
 * ข้ามแถวหัวตารางที่ตรวจพบอัตโนมัติ (แถวที่คอลัมน์แรกไม่ใช่ตัวเลข)
 */
export function parseRosterCsv(text: string, fileName: string, roomLabel?: string): ParsedRosterResult {
  const warnings: string[] = [];
  const lines = text.split(/\r\n|\r|\n/).filter((l) => l.trim().length > 0);
  const students: Student[] = [];

  for (const line of lines) {
    const cells = parseCsvLine(line);
    if (cells.length < 3) continue;
    const [no, studentId, fullName] = cells;
    if (!/^\d+$/.test(no.trim())) continue; // ข้ามหัวตาราง/แถวที่ไม่ใช่ข้อมูลนักเรียน
    if (!fullName || fullName.trim() === '') continue;
    students.push({
      no: no.trim(),
      studentId: studentId.trim(),
      fullName: fullName.trim(),
    });
  }

  if (students.length === 0) {
    warnings.push(`ไม่พบข้อมูลนักเรียนในไฟล์ "${fileName}" — ตรวจสอบ encoding หรือรูปแบบคอลัมน์`);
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
