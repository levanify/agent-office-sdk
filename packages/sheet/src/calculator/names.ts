import type { DefinedName, SheetReader, WorkbookReader } from '../model/workbook.ts'
import type { Table } from '../model/sheet-parts.ts'
import type { CellNode } from './cell-node.ts'
import type { Cells } from './cells.ts'
import { boxOfReference } from './formula-reference.ts'
import type { NamedFormula, Programs } from './programs.ts'

export interface PlacedTable { readonly table: Table; readonly on: SheetReader; readonly sheet: number }
export class Names {
  readonly #programs: Programs
  readonly #means = new Map<string, DefinedName>()
  readonly #read = new Map<DefinedName, NamedFormula>()
  readonly #tables = new Map<string, PlacedTable>()
  constructor(book: WorkbookReader, cells: Cells, programs: Programs) {
    this.#programs = programs
    for (const name of book.names) this.#means.set(`${name.sheet === undefined ? '' : cells.numberOf(name.sheet)}|${name.name.toLowerCase()}`, name)
    for (const [sheet, on] of book.sheets.entries()) for (const table of on.parts.tables) this.#tables.set(table.name.toLowerCase(), { table, on, sheet })
  }
  readonly find = (name: string, sheet: number | undefined): NamedFormula | undefined => {
    const lower = name.toLowerCase(), found = this.#means.get(`${sheet}|${lower}`) ?? this.#means.get(`|${lower}`)
    if (found === undefined) return undefined
    const known = this.#read.get(found) ?? this.#programs.named(found)
    this.#read.set(found, known)
    return known
  }
  readonly table = (name: string, at: CellNode['at']): PlacedTable | undefined => {
    if (name !== '') return this.#tables.get(name.toLowerCase())
    return [...this.#tables.values()].find(({ sheet, on, table }) => {
      const box = boxOfReference(on, { shape: 'range', area: table.area })
      return sheet === at.sheet && box !== undefined && at.row >= box.fromRow && at.row <= box.toRow && at.column >= box.fromColumn && at.column <= box.toColumn
    })
  }
}
