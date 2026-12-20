import { rectangle, type Frame, type Instruction } from '@office/draw'
import { boxIn } from '../model/boxes.ts'
import type { SheetReader, WorkbookReader } from '../model/workbook.ts'
import { drawCells, type Shown } from './draw-cells.ts'
import { drawDrawings } from './drawings.ts'
import type { SheetMetrics } from './sheet-metrics.ts'
import { drawSparklines } from './sparklines.ts'

export interface SheetWindow { readonly left: number; readonly top: number; readonly width: number; readonly height: number }
export interface Pane extends Shown { readonly frame: Frame; readonly across: number; readonly down: number }
export const gridColour = '#D9D9D9', frozenColour = '#8C8C8C'

export function panesOf({ left, top, width, height }: SheetWindow, metrics: SheetMetrics): readonly Pane[] {
  const { frozen, rows, columns } = metrics, wide = Math.min(width, frozen.width), high = Math.min(height, frozen.height)
  const across = [{ at: 0, size: wide, from: 0 }, { at: wide, size: width - wide, from: frozen.width + left }], down = [{ at: 0, size: high, from: 0 }, { at: high, size: height - high, from: frozen.height + top }]
  return down.flatMap((d) => across.flatMap((a): readonly Pane[] => (a.size <= 0 || d.size <= 0 ? [] : [{
    frame: { x: a.at, y: d.at, width: a.size, height: d.size }, across: a.at - a.from, down: d.at - d.from, rows: rows.between(d.from, d.from + d.size), columns: columns.between(a.from, a.from + a.size),
  }])))
}
function seenBy({ rows, columns }: SheetMetrics, shown: Shown): Frame | undefined {
  const first = shown.rows[0], last = shown.rows.at(-1), from = shown.columns[0], to = shown.columns.at(-1)
  return first === undefined || last === undefined || from === undefined || to === undefined ? undefined : { x: columns.start(from), y: rows.start(first), width: columns.end(to) - columns.start(from), height: rows.end(last) - rows.start(first) }
}
export function paneNotes(metrics: SheetMetrics, shown: Shown): readonly string[] {
  const seen = seenBy(metrics, shown)
  return seen === undefined ? [] : [...metrics.notExact, ...drawDrawings(metrics, seen).notExact]
}
export function paneInstructions(metrics: SheetMetrics, shown: Shown, { gridLines }: { readonly gridLines: string | undefined }): readonly Instruction[] {
  const { book, sheet, looks } = metrics, { grid, fills, borders, texts } = drawCells(metrics, shown), seen = seenBy(metrics, shown), first = shown.rows[0], last = shown.rows.at(-1), from = shown.columns[0], to = shown.columns.at(-1)
  if (seen === undefined || first === undefined || last === undefined || from === undefined || to === undefined) return []
  const drawSparkline = drawSparklines(book, sheet, looks)
  const lines = sheet.parts.sparklines.flatMap((line) => {
    const box = boxIn(sheet, line.at)
    return box === undefined || box.fromRow > last || box.toRow < first || box.fromColumn > to || box.toColumn < from ? [] : drawSparkline(line, metrics.frameOf(metrics.merges.at(box.fromRow, box.fromColumn) ?? box))
  })
  const grey: readonly Instruction[] = gridLines === undefined || grid === '' ? [] : [{ kind: 'path', path: grid, fill: { kind: 'solid', colour: gridLines } }]
  return [...grey, ...fills, ...borders, ...lines, ...texts, ...drawDrawings(metrics, seen).instructions]
}
export function viewInstructions(_book: WorkbookReader, sheet: SheetReader, seen: SheetWindow, metrics: SheetMetrics): readonly Instruction[] {
  const { view } = sheet.parts, { frozen } = metrics, out = panesOf(seen, metrics).map(({ frame, across, down, ...shown }): Instruction => ({
    kind: 'clip', path: rectangle(frame.x, frame.y, frame.width, frame.height), inside: [{ kind: 'group', matrix: [1, 0, 0, 1, across, down], inside: paneInstructions(metrics, shown, { gridLines: view.gridLines ? gridColour : undefined }) }],
  }))
  if (frozen.columns > 0 && frozen.width < seen.width) out.push({ kind: 'path', path: rectangle(frozen.width - 0.75, 0, 0.75, seen.height), fill: { kind: 'solid', colour: frozenColour } })
  if (frozen.rows > 0 && frozen.height < seen.height) out.push({ kind: 'path', path: rectangle(0, frozen.height - 0.75, seen.width, 0.75), fill: { kind: 'solid', colour: frozenColour } })
  return out
}
