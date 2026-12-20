import type { Matrix } from '@office/draw'

export interface Box { readonly left: number; readonly bottom: number; readonly right: number; readonly top: number }
export interface PageSpace extends Box { readonly unit: number; readonly angle: number }

export function dimensions(sheet: PageSpace) {
  const width = (sheet.right - sheet.left) * sheet.unit, height = (sheet.top - sheet.bottom) * sheet.unit
  return sheet.angle % 180 === 0 ? { width, height } : { width: height, height: width }
}
export function transform({ angle, left, bottom, right, top, unit }: PageSpace, scale: number, x: number, y: number): Matrix {
  const s = scale * unit
  switch (angle) {
    case 90: return [0, s, s, 0, (-bottom * unit - x) * scale, (-left * unit - y) * scale]
    case 180: return [-s, 0, 0, s, (right * unit - x) * scale, (-bottom * unit - y) * scale]
    case 270: return [0, -s, -s, 0, (top * unit - x) * scale, (right * unit - y) * scale]
    default: return [s, 0, 0, -s, (-left * unit - x) * scale, (top * unit - y) * scale]
  }
}
