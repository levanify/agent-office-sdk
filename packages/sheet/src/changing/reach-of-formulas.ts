import { BoxIndex } from '../model/box-index.ts'
import type { Box } from '../model/address.ts'
import { boxIn, contains, crosses } from '../model/boxes.ts'
import type { Formula } from '../model/cell.ts'
import type { SheetId } from '../model/ids.ts'
import type { CellAt, Home, KeptReach, Reached } from '../model/kept-reach.ts'
import type { SheetReader, WorkbookReader } from '../model/workbook.ts'
import { Reach, type RestsOn } from './totals.ts'

interface Total { readonly cell: CellAt; readonly formula: Formula; readonly reached: readonly Reached[]; readonly restsOn: RestsOn }
const nameOf = ({ sheet, row, column }: CellAt): string => `${sheet} ${row} ${column}`
class ReachOfFormulas implements KeptReach {
  readonly #book: WorkbookReader
  #reach: Reach
  readonly #totals = new Map<string, Total>()
  readonly #everyTime = new Set<Total>()
  readonly #places = new Map<SheetId, BoxIndex<Total>>()
  readonly #changed = new Map<string, CellAt>()
  #isRead = false
  #linesMoved = false
  constructor(book: WorkbookReader) { this.#book = book; this.#reach = new Reach(book) }
  readonly all = (formula: Formula, home: Home): readonly Reached[] => this.#now().all(formula, home)
  readonly added = (formula: Formula, home: Home): readonly Reached[] => this.#now().added(formula, home).reached
  readonly mentioned: KeptReach['mentioned'] = (formula) => this.#now().mentioned(formula)
  readonly changed = (cell: CellAt): void => { if (this.#isRead) this.#changed.set(nameOf(cell), cell) }
  readonly linesMoved = (): void => { this.#linesMoved = true }
  readonly totalsOver: KeptReach['totalsOver'] = (on, boxes, way = 'touch') => {
    const sheet = this.#book.sheet(on)
    if (sheet === undefined || boxes.length === 0) return []
    this.#read()
    const isOver = (box: Box): boolean => boxes.some((b) => (way === 'touch' ? crosses(b, box) : contains(box, b))), found = new Set<CellAt>()
    for (const [box, totals] of this.#places.get(on)?.crossing(boxes) ?? []) if (way === 'touch' || isOver(box)) for (const { cell } of totals) found.add(cell)
    for (const { cell, formula } of this.#everyTime) if (this.#reach.added(formula, cell).reached.some((r) => { const box = r.on === on ? boxIn(sheet, r.area) : undefined; return box !== undefined && isOver(box) })) found.add(cell)
    const order = new Map(this.#book.sheets.map((s, i) => [s.id, i]))
    return [...found].sort((a, b) => [(order.get(a.sheet) ?? 0) - (order.get(b.sheet) ?? 0), a.row - b.row, a.column - b.column].find((apart) => apart !== 0) ?? 0)
  }
  #now(): Reach {
    if (this.#linesMoved) {
      this.#linesMoved = false
      this.#reach = new Reach(this.#book)
      this.#places.clear()
      for (const [name, total] of this.#totals) if (total.restsOn === 'lines') this.#totals.set(name, { ...total, reached: this.#reach.added(total.formula, total.cell).reached })
      for (const total of this.#totals.values()) this.#place(total, 'add')
    }
    return this.#reach
  }
  #read(): void {
    this.#now()
    if (!this.#isRead) {
      this.#isRead = true
      for (const sheet of this.#book.sheets) for (const [row, line] of sheet.filledRows) for (const [column, { formula }] of line) if (formula !== undefined) this.#add({ sheet: sheet.id, row, column }, formula)
    }
    for (const [name, cell] of this.#changed) {
      const before = this.#totals.get(name), formula = this.#book.sheet(cell.sheet)?.cell(cell.row, cell.column)?.formula
      if (before !== undefined) { this.#totals.delete(name); this.#everyTime.delete(before); this.#place(before, 'remove') }
      if (formula !== undefined) this.#add(cell, formula)
    }
    this.#changed.clear()
  }
  #add(cell: CellAt, formula: Formula): void {
    const { reached, restsOn } = this.#reach.added(formula, cell), total = { cell, formula, reached, restsOn }
    if (restsOn === 'results') { this.#everyTime.add(total); this.#totals.set(nameOf(cell), total); return }
    if (reached.length === 0 && restsOn === 'nothing') return
    this.#totals.set(nameOf(cell), total)
    this.#place(total, 'add')
  }
  #place(total: Total, how: 'add' | 'remove'): void {
    if (total.restsOn === 'results') return
    for (const { on, area } of total.reached) {
      const box = boxFor(this.#book.sheet(on), area), known = this.#places.get(on), index = known ?? new BoxIndex<Total>()
      if (known === undefined) this.#places.set(on, index)
      if (box !== undefined) index[how](box, total)
    }
  }
}
const boxFor = (sheet: SheetReader | undefined, area: Reached['area']): Box | undefined => (sheet === undefined ? undefined : boxIn(sheet, area))
export const reachOf = (book: WorkbookReader): KeptReach => book.reachWith?.(() => new ReachOfFormulas(book)) ?? new ReachOfFormulas(book)
