import type { Box } from '../model/address.ts'
import { cellsIn, contains } from '../model/boxes.ts'
import type { SheetReader, WorkbookReader } from '../model/workbook.ts'
import { spotIn } from './places.ts'

export class CitedCells<Said> {
  readonly #cells = new Map<string, readonly Said[]>()
  readonly #ranges = new Map<string, readonly { readonly box: Box; readonly said: Said }[]>()
  constructor(book: WorkbookReader, all: Iterable<readonly [string, Said]>) {
    for (const [place, said] of all) {
      const spot = spotIn(book, place)
      if (spot === undefined) continue
      const { sheet, box } = spot, key = `${sheet.id}/${box.fromRow}/${box.fromColumn}`
      if (cellsIn(box) === 1) this.#cells.set(key, [...this.#cells.get(key) ?? [], said])
      else this.#ranges.set(sheet.id, [...this.#ranges.get(sheet.id) ?? [], { box, said }])
    }
  }
  readonly at = (sheet: SheetReader, row: number, column: number): readonly Said[] => {
    const own = this.#cells.get(`${sheet.id}/${row}/${column}`) ?? [], cell = { fromRow: row, toRow: row, fromColumn: column, toColumn: column }
    return [...own, ...(this.#ranges.get(sheet.id) ?? []).filter(({ box }) => contains(box, cell)).map(({ said }) => said)]
  }
}
