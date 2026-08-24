import * as pdfjsLib from 'pdfjs-dist';
import type { TextItem } from 'pdfjs-dist/types/src/display/api';
import { studentsFromRows, buildRosterResult, type ParsedRosterResult } from './rosterRows';
import type { Student } from './types';

pdfjsLib.GlobalWorkerOptions.workerSrc = new URL('pdfjs-dist/build/pdf.worker.mjs', import.meta.url).toString();

interface PositionedItem {
  text: string;
  x: number;
  y: number;
  width: number;
  height: number;
}

const GAP_THRESHOLD = 1.5; // px ห่างกันเกินนี้ถือว่ามีช่องว่างคั่น

/**
 * จัดกลุ่มชิ้นข้อความในหน้าเป็น "บรรทัด" ตามตำแหน่ง Y แล้วเรียงซ้าย→ขวาในแต่ละบรรทัด
 * ใช้ค่าความสูงตัวอักษรเฉลี่ยของหน้าคำนวณ tolerance แทนค่าคงที่ เพราะสระ/วรรณยุกต์ไทยมักมี
 * baseline สูง/ต่ำกว่าตัวพยัญชนะในบรรทัดเดียวกันมาก (เช่น ่ ้ ๊ ๋ อยู่สูงกว่าฐานมาก)
 * เทียบ y กับ "ค่าเฉลี่ยของบรรทัดปัจจุบัน" ไม่ใช่แค่ตัวแรก เพื่อกันการไล่เพี้ยนสะสม (drift)
 */
function groupIntoLines(items: PositionedItem[]): string[] {
  const heights = items.map((it) => it.height).filter((h) => h > 0);
  const avgHeight = heights.length ? heights.reduce((a, b) => a + b, 0) / heights.length : 10;
  const yTolerance = Math.max(avgHeight * 0.9, 4);

  const sorted = [...items].sort((a, b) => b.y - a.y || a.x - b.x);
  const lines: PositionedItem[][] = [];
  for (const item of sorted) {
    const last = lines[lines.length - 1];
    if (last) {
      const avgY = last.reduce((sum, it) => sum + it.y, 0) / last.length;
      if (Math.abs(avgY - item.y) <= yTolerance) {
        last.push(item);
        continue;
      }
    }
    lines.push([item]);
  }
  return lines.map((line) => {
    line.sort((a, b) => a.x - b.x);
    let text = '';
    let prevEnd: number | null = null;
    for (const it of line) {
      if (prevEnd !== null && it.x - prevEnd > GAP_THRESHOLD) text += ' ';
      text += it.text;
      prevEnd = Math.max(prevEnd ?? -Infinity, it.x + it.width);
    }
    return text.replace(/\s+/g, ' ').trim();
  });
}

/**
 * แยกแถวข้อมูลจากบรรทัดข้อความ 1 บรรทัด รูปแบบ: เลขที่ ... เลขประจำตัว(ตัวเลขยาว) ... ชื่อ-สกุล ... (คอลัมน์อื่นถ้ามี)
 */
function parseLine(line: string): string[] | null {
  // \D+? (แยกก่อนเลขประจำตัว/ชื่อ) ต้องเป็น lazy ไม่งั้นจะแย่งจับข้อความกับ ([^\d]+) ที่ตามมา
  // (กลุ่มกรีดี้สองตัวติดกันจับ non-digit เหมือนกัน ตัวแรกจะกินหมดจนเหลือให้ชื่อแค่ 1 ตัวอักษร)
  const m = line.match(/^(\d{1,3})\D+?(\d{5,15})\D+?([^\d]+)/);
  if (!m) return null;
  const [, no, studentId, namePart] = m;
  const fullName = namePart.trim();
  if (!fullName) return null;
  return [no, studentId, fullName];
}

export async function parseRosterPdf(file: File, roomLabel?: string): Promise<ParsedRosterResult> {
  const buf = await file.arrayBuffer();
  const doc = await pdfjsLib.getDocument({ data: buf }).promise;

  const rows: string[][] = [];
  for (let pageNum = 1; pageNum <= doc.numPages; pageNum++) {
    const page = await doc.getPage(pageNum);
    const content = await page.getTextContent();
    const items: PositionedItem[] = (content.items as TextItem[])
      .filter((it) => typeof it.str === 'string' && it.str.trim() !== '')
      .map((it) => ({
        text: it.str,
        x: it.transform[4],
        y: it.transform[5],
        width: it.width,
        height: it.height,
      }));
    const lines = groupIntoLines(items);
    for (const line of lines) {
      const row = parseLine(line);
      if (row) rows.push(row);
    }
  }

  const students: Student[] = studentsFromRows(rows);
  const result = buildRosterResult(students, file.name, roomLabel);
  if (students.length > 0) {
    result.warnings.push(
      `อ่านจาก PDF ได้ ${students.length} รายการ — เป็นการอ่านแบบประมาณตำแหน่งข้อความ กรุณาตรวจสอบชื่อ-นามสกุลและเลขประจำตัวให้ตรงกับต้นฉบับก่อนใช้งานจริง`
    );
  }
  return result;
}
