import {
  drawText,
  layoutText,
  plainParagraph,
  rectangle,
  type FontBook,
  type Instruction,
  type PageDrawing,
} from '@office/draw'
import { columnLetters } from '../model/address.ts'
import type { Shown } from './draw-cells.ts'
import type { SheetMetrics } from './sheet-metrics.ts'

const examples = 3
export class PrintWarnings {
  readonly #cells = new Set<string>()
  inspect({ sheet, merges }: SheetMetrics, part: Shown): void {
    if (this.#cells.size > examples) return
    const columns = part.columns.map((column) => sheet.columns.keyAt(column))
    for (const row of part.rows) {
      const key = sheet.rows.keyAt(row),
        cells = key === undefined ? undefined : sheet.cellsIn(key)
      if (cells === undefined) continue
      for (const [index, column] of part.columns.entries()) {
        const at = columns[index],
          state = at === undefined ? undefined : cells.get(at)?.result?.state
        if (state === undefined || state === 'calculated' || state === 'saved') continue
        const merge = merges.at(row, column)
        if (merge !== undefined && (merge.fromRow !== row || merge.fromColumn !== column)) continue
        this.#cells.add(columnLetters(column) + row)
        if (this.#cells.size > examples) return
      }
    }
  }
  page(original: PageDrawing, fonts: FontBook, spaceBelow: number): PageDrawing {
    if (this.#cells.size === 0) return original
    const { width, height } = original
    const names = [...this.#cells].slice(0, examples).join(', ') + (this.#cells.size > examples ? ' and others' : '')
    const message = 'Check results in ' + names + ' — values may be missing or out of date'
    const text = plainParagraph(
      [{ text: message, font: { family: 'Arial', bold: true, italic: false }, size: 9, colour: '#653300' }],
      { align: 'center' },
    )
    const frame = { x: 8, y: 0, width: width - 16, height: height - 4 }
    const laid = layoutText([text], { frame, wrap: true, anchor: 'bottom' }, fonts)
    const band = Math.ceil(laid.height) + 8
    const scale = spaceBelow >= band ? 1 : (height - band) / height
    const body: readonly Instruction[] =
      scale === 1
        ? original.instructions
        : [{ kind: 'group', matrix: [scale, 0, 0, scale, (width * (1 - scale)) / 2, 0], inside: original.instructions }]
    return {
      ...original,
      instructions: [
        ...body,
        { kind: 'path', path: rectangle(0, height - band, width, band), fill: { kind: 'solid', colour: '#FFF1CE' } },
        ...drawText(laid),
      ],
      notExact: [...original.notExact, original.title + ' · ' + message],
    }
  }
}
