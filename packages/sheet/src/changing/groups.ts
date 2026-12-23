import type { NonEmpty, Touch } from '@office/core'
import type { LineSize } from '../model/sheet-parts.ts'
import type { SheetReader, WorkbookReader } from '../model/workbook.ts'
import { levelBit, visibility } from '../model/line-visibility.ts'
import { placeOfColumns, placeOfRows } from '../model/place.ts'
import { columnBoxes, rowBoxes } from './said-lines.ts'
import { keptSize, plainSize } from './kept-size.ts'
import { linesTouches, type Lines } from './line-sizes.ts'
import { amount } from './lasting.ts'
import { keepDrawings } from './geometry.ts'
import type { Recording } from './recording.ts'

interface Group extends Lines {
  readonly closed?: boolean | undefined
  readonly level?: LineSize['level'] | undefined
}
interface Span {
  readonly start: number
  readonly end: number
  readonly marker: number
  readonly edge: number
}

function spans(sheet: SheetReader, { rows, columns }: Lines): readonly Span[] {
  const { summaryAbove, summaryLeft } = sheet.parts.view
  const group = (start: number, end: number, before: boolean): Span => ({
    start,
    end,
    marker: before ? start - 1 : end + 1,
    edge: before ? start : end,
  })
  if (rows !== undefined)
    return (rowBoxes(sheet, rows) ?? []).map((box) => group(box.fromRow, box.toRow, summaryAbove === true))
  return (columnBoxes(sheet, columns ?? []) ?? []).map((box) =>
    group(box.fromColumn, box.toColumn, summaryLeft === true),
  )
}

const editsMarker = (closed: boolean | undefined, size: LineSize | undefined): boolean =>
  closed !== undefined || size?.folded === true

export function groupTouches(book: WorkbookReader, group: Group): NonEmpty<Touch> {
  const sheet = book.sheet(group.sheet),
    [first, ...rest] = linesTouches(group)
  if (sheet === undefined) return [first, ...rest]
  for (const { marker } of spans(sheet, group)) {
    if (group.rows !== undefined) {
      const row = sheet.rows.keyAt(marker)
      if (row !== undefined && editsMarker(group.closed, sheet.rowSizes.get(row)))
        rest.push({ writes: placeOfRows(sheet.id, row), what: 'format' })
    } else {
      const column = sheet.columns.keyAt(marker)
      if (column !== undefined && editsMarker(group.closed, sheet.columnSizes.get(column)))
        rest.push({ writes: placeOfColumns(sheet.id, column), what: 'format' })
    }
  }
  return [first, ...rest]
}

function changed<Key>(
  ranges: readonly Span[],
  keyAt: (n: number) => Key | undefined,
  sizes: ReadonlyMap<Key, LineSize>,
  { level, closed }: Group,
): ReadonlyMap<Key, LineSize | undefined> {
  const result = new Map<Key, LineSize | undefined>()
  for (const { start, end, marker, edge } of ranges) {
    let depth: number = level ?? 7
    if (level === undefined)
      for (let at = start; at <= end; at++) {
        const key = keyAt(at)
        if (key !== undefined) depth = Math.min(depth, sizes.get(key)?.level ?? 0)
      }
    const bit = levelBit(depth === 0 && level === undefined && closed === true ? 1 : depth)
    for (let at = start; at <= end; at++) {
      const key = keyAt(at)
      if (key === undefined) continue
      const size = sizes.get(key) ?? plainSize(),
        next = level ?? (size.level === 0 && closed === true ? amount(1) : size.level)
      let groups = (size.closedLevels ?? 0) & ((1 << Math.min(next, 7)) - 1)
      if (closed !== undefined) groups = closed ? groups | bit : groups & ~bit
      result.set(key, keptSize(visibility({ ...size, level: next }, { closedLevels: groups })))
    }
    const summary = keyAt(marker),
      detail = keyAt(edge)
    if (summary === undefined || detail === undefined || !editsMarker(closed, sizes.get(summary))) continue
    const size = sizes.get(summary) ?? plainSize(),
      remaining = result.get(detail)?.closedLevels ?? 0
    const folded = remaining >> Math.min(size.level, 7) !== 0
    if (size.folded !== folded) result.set(summary, keptSize({ ...size, folded }))
  }
  return result
}

export function changeGroups(to: Recording, group: Group): void {
  const sheet = to.sheet(group.sheet),
    ranges = spans(sheet, group)
  keepDrawings(to, sheet.id, () => {
    if (group.rows !== undefined) to.rowSizes(sheet.id, changed(ranges, sheet.rows.keyAt, sheet.rowSizes, group))
    else to.columnSizes(sheet.id, changed(ranges, sheet.columns.keyAt, sheet.columnSizes, group))
  })
}
