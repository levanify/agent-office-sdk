import type { Recorded } from '@office/core'
import { chartReplies, chartReply } from '@office/draw'
import { boxesOf, chartNow, heldChart, referencesIn } from '../calculator/chart-cells.ts'
import { crosses } from '../model/boxes.ts'
import { drawingWithId } from '../model/drawing-place.ts'
import type { WorkbookReader } from '../model/workbook.ts'
import type { Spotted } from './places.ts'

const hasLimits = /<c:(min|max)\b/
export function chartsMoved(book: WorkbookReader, { undo }: Recorded, changed: readonly Spotted[]): readonly string[] {
  const find = (at: string): ReturnType<Parameters<typeof chartReplies>[1]> => {
    const drawing = drawingWithId(book, at)?.drawing, whole = drawing === undefined ? undefined : chartNow(book, drawing, 'whole')?.files, shown = drawing === undefined ? undefined : chartNow(book, drawing)?.files
    return drawing === undefined || whole === undefined || shown === undefined ? undefined : { whole, shown, name: drawing.name }
  }
  const follow = book.sheets.flatMap((sheet) => sheet.parts.drawings).flatMap((drawing) => {
    const held = drawing.chart === undefined || !hasLimits.test(drawing.chart) ? undefined : heldChart(drawing)
    const isFed = held !== undefined && referencesIn(held.xml).some((from) => boxesOf(book, from)?.some((source) => changed.some((c) => c.sheet === source.sheet && crosses(c.box, source.box))))
    const now = isFed ? chartNow(book, drawing) : undefined
    return held === undefined || now === undefined ? [] : chartReply(held, now.files, drawing.name)
  })
  return [...new Set([...chartReplies(undo, find), ...follow])]
}
