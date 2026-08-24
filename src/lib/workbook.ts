import ExcelJS from 'exceljs';
import type { GeneratorConfig } from './types';
import { buildRoomLayout, sanitizeSheetName, type RoomSheetLayout } from './columns';
import { buildConfigSheet, CONFIG_SHEET_NAME } from './configSheet';
import { buildGradeBandsSheet, GRADE_BANDS_SHEET_NAME } from './gradeBandsSheet';
import { buildRoomSheet } from './roomSheet';
import { buildSummarySheet } from './summarySheet';
import { buildOverviewSheet, OVERVIEW_SHEET_NAME } from './overviewSheet';

export interface BuildResult {
  buffer: ArrayBuffer;
  warnings: string[];
  fileName: string;
}

function uniqueName(base: string, used: Set<string>): string {
  let name = sanitizeSheetName(base);
  let i = 2;
  while (used.has(name)) {
    const suffix = ` (${i})`;
    name = sanitizeSheetName(base).slice(0, 31 - suffix.length) + suffix;
    i++;
  }
  used.add(name);
  return name;
}

export async function buildWorkbook(config: GeneratorConfig): Promise<BuildResult> {
  const warnings: string[] = [];

  const fullScoreSum = config.sections.reduce((sum, s) => sum + (Number(s.fullScore) || 0), 0);
  if (fullScoreSum !== 100) {
    warnings.push(`ผลรวมคะแนนเต็มของทุกหมวดเท่ากับ ${fullScoreSum} ไม่ใช่ 100 — ไฟล์จะยังถูกสร้าง แต่ควรแก้ไขก่อนใช้งานจริง`);
  }
  if (config.rooms.length === 0) {
    warnings.push('ยังไม่มีห้อง/รายชื่อนักเรียน — ไฟล์ที่สร้างจะมีเฉพาะชีตตั้งค่าและเกณฑ์ตัดเกรดเท่านั้น');
  }
  for (const room of config.rooms) {
    if (room.students.length === 0) {
      warnings.push(`ห้อง "${room.label}" ไม่มีรายชื่อนักเรียน`);
    }
  }

  const wb = new ExcelJS.Workbook();
  wb.creator = 'เว็บสร้างไฟล์รวมคะแนนตัดเกรด';
  wb.created = new Date();

  const usedNames = new Set<string>([CONFIG_SHEET_NAME, OVERVIEW_SHEET_NAME, GRADE_BANDS_SHEET_NAME]);

  const cfgAddr = buildConfigSheet(wb, config);
  const bandsAddr = buildGradeBandsSheet(wb, config.gradeBands);

  const roomSummarySheetNames: string[] = [];
  const roomLayouts: RoomSheetLayout[] = [];
  const roomResults: Awaited<ReturnType<typeof buildRoomSheet>>[] = [];

  for (const room of config.rooms) {
    const roomLayout = buildRoomLayout(config.sections);
    const baseRoomName = `${config.subject.level} ${room.label}`.trim() || room.label;
    const roomSheetName = uniqueName(baseRoomName, usedNames);
    const roomResult = buildRoomSheet(wb, config, room, roomLayout, cfgAddr, bandsAddr, roomSheetName);
    roomSummarySheetNames.push(roomSheetName);
    roomLayouts.push(roomLayout);
    roomResults.push(roomResult);

    const baseSummaryName = `สรุป${room.label}`;
    const summarySheetName = uniqueName(baseSummaryName, usedNames);
    buildSummarySheet(wb, config, room, roomLayout, roomResult, cfgAddr, summarySheetName);
    roomSummarySheetNames.push(summarySheetName);
  }

  buildOverviewSheet(wb, config, config.rooms, roomLayouts, roomResults, cfgAddr);

  // จัดลำดับชีตตามสเปก: ตั้งค่ารายวิชา, สรุปผลทุกห้อง, (ห้อง+สรุปห้อง) ต่อกันทีละคู่, เกณฑ์ตัดเกรด
  const finalOrder = [CONFIG_SHEET_NAME, OVERVIEW_SHEET_NAME, ...roomSummarySheetNames, GRADE_BANDS_SHEET_NAME];
  finalOrder.forEach((name, idx) => {
    const ws = wb.getWorksheet(name);
    if (ws) (ws as unknown as { orderNo: number }).orderNo = idx;
  });

  const buffer = await wb.xlsx.writeBuffer();

  const parts = [config.subject.level, config.subject.subjectName, 'รวมคะแนนตัดเกรด'].filter(Boolean);
  const fileName = `${parts.join('_') || 'รวมคะแนนตัดเกรด'}.xlsx`;

  return { buffer, warnings, fileName };
}
