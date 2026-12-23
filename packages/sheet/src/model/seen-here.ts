import { Axis } from './axis.ts'
import { columnKey, rowKey, type SheetId } from './ids.ts'
import type { Sheet, Made, Seen } from './workbook.ts'
export class SeenHere implements Seen {
  readonly sheets: Seen['sheets']
  readonly tables: Seen['tables']
  readonly #rows = new Map<SheetId, Axis<'RowKey'>>()
  readonly #columns = new Map<SheetId, Axis<'ColumnKey'>>()
  #made: readonly Made[] = []
  constructor(sheets: Seen['sheets'], tables: Seen['tables']) {
    this.sheets = sheets
    this.tables = tables
  }
  get made(): readonly Made[] {
    return this.#made
  }
  readonly rows = (sheet: SheetId): Axis<'RowKey'> | undefined => this.#rows.get(sheet)
  readonly columns = (sheet: SheetId): Axis<'ColumnKey'> | undefined => this.#columns.get(sheet)
  readonly name = (made: Made): void => {
    this.#made = [...this.#made, made]
  }
  readonly keep = (sheet: Sheet): void => {
    if (this.#rows.has(sheet.id)) return
    this.#rows.set(sheet.id, new Axis(rowKey, sheet.rows.runs))
    this.#columns.set(sheet.id, new Axis(columnKey, sheet.columns.runs))
  }
}
