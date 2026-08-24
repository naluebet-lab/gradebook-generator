import type { Cell, Fill, Font, Border, Alignment } from 'exceljs';

export const FONT_NAME = 'TH Sarabun New';

export const COLOR = {
  blueInput: 'FF1F4E78', // ครูกรอกเอง
  black: 'FF000000', // สูตรในชีตเดียวกัน
  green: 'FF375623', // ดึงจากชีตอื่น
  white: 'FFFFFFFF',
  yellowFill: 'FFFFF2CC', // แถวคะแนนเต็ม / คะแนนรวม-เกรด
  dangerFill: 'FFFFC7CE', // ขร. / ไม่ผ่าน
  dangerText: 'FF9C0006',
  headerGrayFill: 'FFF2F2F2',
  configHeaderFill: 'FF1F4E78',
};

export function font(opts: Partial<Font> = {}): Partial<Font> {
  return { name: FONT_NAME, size: 14, ...opts };
}

export function blueInputFont(opts: Partial<Font> = {}): Partial<Font> {
  return font({ color: { argb: COLOR.blueInput }, ...opts });
}

export function blackFont(opts: Partial<Font> = {}): Partial<Font> {
  return font({ color: { argb: COLOR.black }, ...opts });
}

export function greenFont(opts: Partial<Font> = {}): Partial<Font> {
  return font({ color: { argb: COLOR.green }, ...opts });
}

export function solidFill(argbNoAlpha: string): Fill {
  return { type: 'pattern', pattern: 'solid', fgColor: { argb: `FF${argbNoAlpha}` } };
}

export const THIN_BORDER: Partial<Border> = { style: 'thin', color: { argb: 'FFBFBFBF' } };

export function allBorders(): Partial<Record<'top' | 'left' | 'bottom' | 'right', Partial<Border>>> {
  return { top: THIN_BORDER, left: THIN_BORDER, bottom: THIN_BORDER, right: THIN_BORDER };
}

export const CENTER: Partial<Alignment> = { horizontal: 'center', vertical: 'middle', wrapText: true };
export const LEFT_MID: Partial<Alignment> = { horizontal: 'left', vertical: 'middle', wrapText: true };
export const RIGHT_MID: Partial<Alignment> = { horizontal: 'right', vertical: 'middle' };

export function styleCell(
  cell: Cell,
  opts: {
    font?: Partial<Font>;
    fill?: Fill;
    align?: Partial<Alignment>;
    border?: boolean;
    numFmt?: string;
  }
) {
  if (opts.font) cell.font = opts.font;
  if (opts.fill) cell.fill = opts.fill;
  if (opts.align) cell.alignment = opts.align;
  if (opts.border) cell.border = allBorders();
  if (opts.numFmt) cell.numFmt = opts.numFmt;
}
