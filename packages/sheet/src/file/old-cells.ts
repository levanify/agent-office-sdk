import { SheetRows } from '@office/ooxml'
import { readFormulaTag } from './read-formulas.ts'

export interface OldRow { readonly from: number; readonly tagTo: number; readonly first: number; readonly last: number; readonly to: number; readonly extra: string }
export class OldCells {
  readonly text: string
  readonly start: number
  readonly end: number
  readonly #rows = new Map<number, OldRow>()
  readonly #columns: number[] = []
  readonly #from: number[] = []
  readonly #to: number[] = []
  readonly #groups = new Map<number, string>()
  readonly #masters = new Map<string, number>()
  constructor(text: string) {
    const rows = new SheetRows(text)
    this.text = text
    this.start = rows.start
    this.end = rows.end
    let first = 0
    for (let kind = rows.next(); kind !== 'end'; kind = rows.next()) {
      if (kind === 'row') { first = this.#columns.length; continue }
      if (kind === 'row end') { this.#rows.set(rows.row, { from: rows.rowFrom, tagTo: rows.rowFrom + rows.rowTag.length, first, last: this.#columns.length, to: rows.rowEnd, extra: rows.rowExtra }); continue }
      const at = this.#columns.push(rows.column) - 1
      this.#from.push(rows.from)
      this.#to.push(rows.to)
      if (!rows.hasFormula || rows.plainFormula) continue
      const { group } = readFormulaTag(rows.formulaTag ?? '')
      if (group === undefined) continue
      this.#groups.set(at, group)
      if (rows.formula !== '' && !this.#masters.has(group)) this.#masters.set(group, at)
    }
  }
  get rows(): ReadonlyMap<number, OldRow> { return this.#rows }
  column(index: number): number { return this.#columns[index] ?? 0 }
  from(index: number): number { return this.#from[index] ?? 0 }
  to(index: number): number { return this.#to[index] ?? 0 }
  shared(index: number): boolean { return this.#groups.has(index) }
  master(index: number): number | undefined { const group = this.#groups.get(index); return group === undefined ? undefined : this.#masters.get(group) }
  find(row: OldRow, column: number): number {
    let low = row.first, high = row.last - 1
    while (low <= high) {
      const middle = (low + high) >> 1, c = this.column(middle)
      if (c === column) return middle
      if (c < column) low = middle + 1; else high = middle - 1
    }
    return -1
  }
}
