import type { Lifetime, Stop } from '@office/draw/editor'
import { countedValue } from '../calculator/shown-digits.ts'
import type { SheetReader } from '../model/workbook.ts'
import { slowly, type Slow } from './slowly.ts'
import type { SheetView } from './sheet-view.ts'
import { boxOfPick, isInside, type Choice } from './states/choosing.ts'

export interface Totals { readonly sum: number; readonly numbers: number; readonly filled: number; readonly least: number; readonly most: number; readonly format: string }
export function* totalsOf(view: SheetView, sheet: SheetReader, choice: Choice): Slow<Totals> {
  const boxes = choice.picks.map(boxOfPick), seen = { sum: 0, numbers: 0, filled: 0, least: Infinity, most: -Infinity, format: 'General' }, { ground } = view.measured(sheet)
  let steps = 0
  for (const [key, cells] of sheet.filledRows) {
    const row = sheet.rows.positionOf(key)
    if (++steps % 200 === 0) yield undefined
    if (row === undefined || !boxes.some((b) => row >= b.fromRow && row <= b.toRow) || !ground.shownRow(row)) continue
    for (const [id, cell] of cells) {
      const column = sheet.columns.positionOf(id), value = countedValue(view.book, cell)
      if (column === undefined || value === null || value === '' || !boxes.some((b) => isInside(b, { row, column }))) continue
      seen.filled++
      if (typeof value !== 'number') continue
      if (seen.numbers++ === 0) seen.format = view.book.style(cell.style).numberFormat
      seen.sum += value
      seen.least = Math.min(seen.least, value)
      seen.most = Math.max(seen.most, value)
    }
  }
  return seen
}
export class ChoiceTotals {
  readonly #view: SheetView
  #now: Totals | undefined
  #choice: Choice | undefined
  #version = -1
  #stop: Stop | undefined
  constructor(view: SheetView) { this.#view = view }
  get now(): Totals | undefined { return this.#now }
  readonly begin = (lifetime: Lifetime): void => {
    const again = (): void => {
      const view = this.#view, { state: { choice }, sheet } = view, { version } = view.host.view()
      if (choice === this.#choice && version === this.#version || view.state.doing.kind !== 'looking') return
      this.#choice = choice
      this.#version = version
      this.#stop?.()
      this.#stop = slowly(lifetime, totalsOf(view, sheet, choice), (now) => { this.#now = now.filled > 1 ? now : undefined; view.followers.tell('totals') })
    }
    lifetime.follow((go) => this.#view.followers.follow('state', go), again)
    again()
  }
}
