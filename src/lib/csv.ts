import { studentsFromRows, buildRosterResult, guessRoomLabel, type ParsedRosterResult } from './rosterRows';

export { guessRoomLabel };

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

export type { ParsedRosterResult };

/**
 * แปลงข้อความ CSV รายชื่อ (คอลัมน์: เลขที่, เลขประจำตัว, ชื่อ-สกุล ...) เป็น RoomRoster
 * ข้ามแถวหัวตารางที่ตรวจพบอัตโนมัติ (แถวที่คอลัมน์แรกไม่ใช่ตัวเลข)
 */
export function parseRosterCsv(text: string, fileName: string, roomLabel?: string): ParsedRosterResult {
  const lines = text.split(/\r\n|\r|\n/).filter((l) => l.trim().length > 0);
  const rows = lines.map((line) => parseCsvLine(line));
  const students = studentsFromRows(rows);
  return buildRosterResult(students, fileName, roomLabel);
}
