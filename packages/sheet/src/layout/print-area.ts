import type { Box } from '../model/address.ts'
import { boxIn } from '../model/boxes.ts'
import { shownValue } from '../model/cell.ts'
import { frameOfDrawing } from './drawings.ts'
import { isFilled } from './fills.ts'
import type { SheetMetrics } from './sheet-metrics.ts'

const longestSpill = 3000
export function printAreas(metrics: SheetMetrics): readonly Box[] {
  const { sheet } = metrics, own = sheet.parts.page.printAreas.flatMap((area) => boxIn(sheet, area) ?? [])
  if (own.length > 0) return own.map((box) => within(box, metrics))
  const used = usedBox(metrics)
  return used === undefined ? [] : [used]
}
const within = (box: Box, metrics: SheetMetrics): Box => {
  const whole = box.toRow >= metrics.rows.length || box.toColumn >= metrics.columns.length, used = whole ? usedBox(metrics) : undefined
  return used === undefined ? box : { ...box, toRow: Math.max(box.fromRow, Math.min(box.toRow, used.toRow)), toColumn: Math.max(box.fromColumn, Math.min(box.toColumn, used.toColumn)) }
}
function usedBox(metrics: SheetMetrics): Box | undefined {
  const { sheet, book, looks, columns, rows } = metrics, shows = new Map<number, boolean>()
  let toRow = 0, toColumn = 0
  const visible = (style: number): boolean => {
    const known = shows.get(style)
    if (known !== undefined) return known
    const { fill, borders } = book.style(style), seen = isFilled(fill) || [borders.left, borders.right, borders.top, borders.bottom, borders.diagonal].some((line) => line !== undefined && line.kind !== 'none')
    shows.set(style, seen)
    return seen
  }
  for (const [row, cells] of sheet.filledRows) {
    const at = rows.hidden(sheet.rows.positionOf(row) ?? 0) ? undefined : sheet.rows.positionOf(row)
    if (at === undefined) continue
    let last = 0, reach = 0
    for (const [column, cell] of cells) {
      const place = sheet.columns.positionOf(column)
      if (place === undefined || columns.hidden(place)) continue
      const value = shownValue(cell), says = value !== null && value !== ''
      if (!says && cell.result?.state !== 'missing' && !visible(cell.style)) continue
      if (place > last) { last = place; reach = 0 }
      if (place !== last || typeof value !== 'string') continue
      const look = looks.look(book.style(cell.style)), { wrap, turn, across } = look.style.alignment
      if (!wrap && turn === 0 && (across === 'general' || across === 'left')) reach = Math.min(longestSpill, looks.fonts.width(value.slice(0, 500), look.font) * look.size + 3)
    }
    if (last === 0) continue
    toRow = Math.max(toRow, at)
    toColumn = Math.max(toColumn, reach > columns.size(last) ? columns.at(columns.start(last) + reach - 0.5) : last)
  }
  for (const box of metrics.merges.all) if (box.fromRow <= toRow && box.fromColumn <= toColumn) { toRow = Math.max(toRow, box.toRow); toColumn = Math.max(toColumn, box.toColumn) }
  for (const drawing of sheet.parts.drawings) {
    const frame = frameOfDrawing(drawing, metrics)
    if (frame === undefined || frame.width <= 0 || frame.height <= 0) continue
    toRow = Math.max(toRow, rows.at(frame.y + frame.height - 0.01))
    toColumn = Math.max(toColumn, columns.at(frame.x + frame.width - 0.01))
  }
  return toRow === 0 || toColumn === 0 ? undefined : { fromRow: 1, fromColumn: 1, toRow, toColumn }
}
