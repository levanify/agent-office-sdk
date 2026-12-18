import type { Frame } from '@office/draw'
import type { Box } from '../model/address.ts'
import type { SheetMetrics } from '../layout/sheet-metrics.ts'
import type { Spot } from './states/choosing.ts'

export const mostScrolled = 30_000_000
const digitWidth = 6.6, headHeight = 22, groupStep = 14
export interface Levels { readonly rows: number; readonly columns: number }
export interface Looking { readonly metrics: SheetMetrics; readonly width: number; readonly height: number; readonly sharpness: number; readonly zoom: number; readonly x: number; readonly y: number; readonly headings: boolean; readonly levels: Levels }
export interface Pane { readonly frame: Frame; readonly x: number; readonly y: number; readonly stillRows: boolean; readonly stillColumns: boolean; readonly seen: Box }
export interface Panes {
  readonly metrics: SheetMetrics
  readonly scale: number
  readonly zoom: number
  readonly sharpness: number
  readonly width: number
  readonly height: number
  readonly heads: { readonly x: number; readonly y: number; readonly groupsX: number; readonly groupsY: number }
  readonly still: { readonly x: number; readonly y: number; readonly rows: number; readonly columns: number }
  readonly x: number
  readonly y: number
  readonly list: readonly Pane[]
}
export type Hit =
  | { readonly kind: 'cell'; readonly spot: Spot }
  | { readonly kind: 'row' | 'column'; readonly line: number; readonly edge: number | undefined }
  | { readonly kind: 'corner' }
  | { readonly kind: 'groups'; readonly of: 'rows' | 'columns'; readonly line: number; readonly level: number }

const gutter = (levels: number): number => (levels === 0 ? 0 : levels * groupStep + 8)
export function panesOf({ metrics, width, height, sharpness, zoom, x, y, headings, levels }: Looking): Panes {
  const scale = zoom / 0.75, { rows, columns, frozen } = metrics, sharp = (n: number): number => Math.round(n * sharpness) / sharpness
  const groupsX = gutter(levels.rows), groupsY = gutter(levels.columns), headsY = (headings ? headHeight : 0) + groupsY
  const stillY = sharp(frozen.height * scale), last = rows.at((y + height) / scale), headsX = (headings ? Math.max(34, Math.ceil(String(last).length * digitWidth + 14)) : 0) + groupsX, stillX = sharp(frozen.width * scale)
  const left = headsX + stillX, top = headsY + stillY, atX = sharp(x), atY = sharp(y), list: Pane[] = []
  const add = (stillRows: boolean, stillColumns: boolean, frame: Frame): void => {
    if (frame.width <= 0 || frame.height <= 0) return
    const fromX = stillColumns ? 0 : atX + stillX, fromY = stillRows ? 0 : atY + stillY
    const fromColumn = Math.max(stillColumns ? 1 : frozen.columns + 1, columns.at(fromX / scale)), fromRow = Math.max(stillRows ? 1 : frozen.rows + 1, rows.at(fromY / scale))
    const toColumn = stillColumns ? frozen.columns : columns.at((fromX + frame.width) / scale), toRow = stillRows ? frozen.rows : rows.at((fromY + frame.height) / scale)
    list.push({ frame, x: frame.x - fromX, y: frame.y - fromY, stillRows, stillColumns, seen: { fromRow, fromColumn, toRow: Math.max(fromRow, toRow), toColumn: Math.max(fromColumn, toColumn) } })
  }
  add(false, false, { x: left, y: top, width: width - left, height: height - top })
  if (frozen.columns > 0) add(false, true, { x: headsX, y: top, width: Math.min(stillX, width - headsX), height: height - top })
  if (frozen.rows > 0) add(true, false, { x: left, y: headsY, width: width - left, height: Math.min(stillY, height - headsY) })
  if (frozen.columns > 0 && frozen.rows > 0) add(true, true, { x: headsX, y: headsY, width: Math.min(stillX, width - headsX), height: Math.min(stillY, height - headsY) })
  return { metrics, scale, zoom, sharpness, width, height, heads: { x: headsX, y: headsY, groupsX, groupsY }, still: { x: stillX, y: stillY, rows: frozen.rows, columns: frozen.columns }, x: atX, y: atY, list }
}
export function columnEdge(panes: Panes, column: number, end = false): number {
  const { columns } = panes.metrics, at = (end ? columns.end(column) : columns.start(column)) * panes.scale
  return panes.heads.x + at - (column > panes.still.columns ? panes.x : 0)
}
export function rowEdge(panes: Panes, row: number, end = false): number {
  const { rows } = panes.metrics, at = (end ? rows.end(row) : rows.start(row)) * panes.scale
  return panes.heads.y + at - (row > panes.still.rows ? panes.y : 0)
}
export function frameOnScreen(panes: Panes, box: Box): Frame {
  const x = columnEdge(panes, box.fromColumn), y = rowEdge(panes, box.fromRow)
  return { x, y, width: columnEdge(panes, box.toColumn, true) - x, height: rowEdge(panes, box.toRow, true) - y }
}
export function frameInPane({ scale, metrics }: Panes, pane: Pane, box: Box): Frame {
  const f = metrics.frameOf(box)
  return { x: pane.x + f.x * scale, y: pane.y + f.y * scale, width: f.width * scale, height: f.height * scale }
}
const along = (panes: Panes, x: number): number => (x - panes.heads.x + (x >= panes.heads.x + panes.still.x ? panes.x : 0)) / panes.scale
const down = (panes: Panes, y: number): number => (y - panes.heads.y + (y >= panes.heads.y + panes.still.y ? panes.y : 0)) / panes.scale
export const spotNear = (panes: Panes, x: number, y: number): Spot => ({ row: panes.metrics.rows.at(Math.max(0, down(panes, Math.min(y, panes.height)))), column: panes.metrics.columns.at(Math.max(0, along(panes, Math.min(x, panes.width)))) })

export function hitAt(panes: Panes, x: number, y: number): Hit {
  const { heads, metrics } = panes, spot = spotNear(panes, x, y)
  if (x >= heads.x && y >= heads.y) return { kind: 'cell', spot }
  if (x < heads.x && y < heads.y) return { kind: 'corner' }
  if (x < heads.groupsX) return { kind: 'groups', of: 'rows', line: spot.row, level: Math.floor((x - 2) / groupStep) + 1 }
  if (y < heads.groupsY) return { kind: 'groups', of: 'columns', line: spot.column, level: Math.floor((y - 2) / groupStep) + 1 }
  const isRow = x < heads.x, lines = isRow ? metrics.rows : metrics.columns, line = isRow ? spot.row : spot.column, at = isRow ? y : x
  const from = isRow ? rowEdge(panes, line) : columnEdge(panes, line), to = isRow ? rowEdge(panes, line, true) : columnEdge(panes, line, true), near = Math.min(5, Math.max(2, (to - from) / 3))
  const before = line > 1 && lines.hidden(line - 1) ? line - 1 : line - 1, edge = to - at <= near ? (line < lines.length && lines.hidden(line + 1) && to - at <= 1 ? line + 1 : line) : at - from < near && before >= 1 ? before : undefined
  return { kind: isRow ? 'row' : 'column', line, edge }
}
export function extentOf(panes: Panes, far: Spot): { readonly width: number; readonly height: number } {
  const { metrics: { rows, columns }, scale, heads, width, height, x, y } = panes
  const wide = Math.min(columns.total * scale, Math.max(columns.end(Math.min(columns.length, Math.max(far.column + 4, 26))) * scale, x + width * 1.5 - heads.x)), high = Math.min(rows.total * scale, Math.max(rows.end(Math.min(rows.length, Math.max(far.row + 20, 100))) * scale, y + height * 2 - heads.y))
  return { width: Math.min(mostScrolled, Math.ceil(wide + heads.x)), height: Math.min(mostScrolled, Math.ceil(high + heads.y)) }
}
export function beyondReach(metrics: SheetMetrics, zoom: number, row: number): { readonly lastRow: number; readonly zoom: number } | undefined {
  const { rows } = metrics, room = mostScrolled - 2 * headHeight, high = rows.end(Math.min(row, rows.length))
  return high * zoom / 0.75 <= room ? undefined : { lastRow: rows.at(room * 0.75 / zoom) - 1, zoom: Math.floor(room * 75 / high) / 100 }
}
export function scrollToShow(panes: Panes, box: Box): { readonly x: number; readonly y: number } {
  const { metrics: { rows, columns }, scale, still, heads, width, height } = panes
  const one = (from: number, to: number, now: number, room: number): number => (from < now ? from : to > now + room ? Math.min(from, to - room) : now)
  const x = box.fromColumn <= still.columns ? panes.x : one(columns.start(box.fromColumn) * scale - still.x, columns.end(box.toColumn) * scale - still.x, panes.x, width - heads.x - still.x)
  const y = box.fromRow <= still.rows ? panes.y : one(rows.start(box.fromRow) * scale - still.y, rows.end(box.toRow) * scale - still.y, panes.y, height - heads.y - still.y)
  return { x: Math.max(0, Math.ceil(x * panes.sharpness) / panes.sharpness), y: Math.max(0, Math.ceil(y * panes.sharpness) / panes.sharpness) }
}
