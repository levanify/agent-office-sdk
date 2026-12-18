import { linesOf } from './runs.ts'
import { plainSize, type Lines } from './line-sizes.ts'
import type { LineSize } from '../model/sheet-parts.ts'
import type { Recording } from './recording.ts'

const marked = (size: LineSize | undefined, folded: boolean): LineSize | undefined => {
  const next: LineSize = { ...(size ?? plainSize()), folded }
  return next.size === undefined && !next.hidden && next.level === 0 && !folded && next.style === undefined ? undefined : next
}
export function closeGroup(to: Recording, { sheet: id, rows = [], columns = [] }: Lines, closed: boolean): void {
  const sheet = to.sheet(id)
  if (rows.length > 0) to.rowSizes(id, new Map(linesOf(sheet.rows, rows).flatMap(([, last]) => { const key = sheet.rows.keyAt(last + 1); return key === undefined ? [] : [[key, marked(sheet.rowSizes.get(key), closed)] as const] })))
  if (columns.length > 0) to.columnSizes(id, new Map(linesOf(sheet.columns, columns).flatMap(([, last]) => { const key = sheet.columns.keyAt(last + 1); return key === undefined ? [] : [[key, marked(sheet.columnSizes.get(key), closed)] as const] })))
}
