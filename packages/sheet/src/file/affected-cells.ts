import { boxOfReference } from '../calculator/formula-reference.ts'
import type { Cell } from '../model/cell.ts'
import type { SheetId } from '../model/ids.ts'
import type { WorkbookReader } from '../model/workbook.ts'
import { FormulaReads, type Reads, type SheetBox } from './formula-reads.ts'

export const notCurrent = (cell: Cell): boolean =>
  cell.result !== undefined && cell.result.state !== 'calculated' && cell.result.state !== 'saved'
export interface FormulaCell {
  readonly sheet: SheetId
  readonly row: number
  readonly column: number
  readonly cell: Cell
  readonly reads: Reads
}
export interface Affected {
  readonly formulas: ReadonlyMap<string, FormulaCell>
  readonly affected: ReadonlySet<string>
  readonly affectedBy: (cells: readonly string[]) => ReadonlySet<string>
}
export const cellAt = (sheet: SheetId, row: number, column: number): string => `${sheet}:${row}:${column}`
const block = 64,
  widest = 4096

class Readers {
  readonly #single = new Lists<string>()
  readonly #blocks = new Lists<{ readonly box: SheetBox; readonly key: string }>()
  readonly #wide = new Lists<{ readonly box: SheetBox; readonly key: string }>()
  add(box: SheetBox, key: string): void {
    if (box.fromRow === box.toRow && box.fromColumn === box.toColumn) {
      this.#single.add(cellAt(box.sheet, box.fromRow, box.fromColumn), key)
      return
    }
    if (box.toRow - box.fromRow > widest) {
      this.#wide.add(box.sheet, { box, key })
      return
    }
    for (let b = Math.floor(box.fromRow / block); b <= Math.floor(box.toRow / block); b++)
      this.#blocks.add(`${box.sheet}:${b}`, { box, key })
  }
  of(sheet: SheetId, row: number, column: number): readonly string[] {
    const inside = [...this.#blocks.of(`${sheet}:${Math.floor(row / block)}`), ...this.#wide.of(sheet)].filter(
      ({ box }) => row >= box.fromRow && row <= box.toRow && column >= box.fromColumn && column <= box.toColumn,
    )
    return [...this.#single.of(cellAt(sheet, row, column)), ...inside.map((r) => r.key)]
  }
}
class Lists<Item> {
  readonly #lists = new Map<string, Item[]>()
  readonly add = (key: string, item: Item): void => {
    const list = this.#lists.get(key)
    if (list === undefined) this.#lists.set(key, [item])
    else list.push(item)
  }
  readonly of = (key: string): readonly Item[] => this.#lists.get(key) ?? []
}

export function affectedCells(book: WorkbookReader, ownFunctions?: ReadonlySet<string>): Affected | undefined {
  const start: string[] = [],
    formulas = new Map<string, FormulaCell>(),
    places = new Map<string, { readonly sheet: SheetId; readonly row: number; readonly column: number }>(),
    units = new Lists<string>()
  if (
    !book.sheets.some((sheet) => [...sheet.filledRows.values()].some((cells) => [...cells.values()].some(notCurrent)))
  )
    return undefined
  const reads = new FormulaReads(book, undefined, ownFunctions),
    readers = new Readers(),
    anywhere: string[] = []
  for (const sheet of book.sheets)
    for (const [rowKey, cells] of sheet.filledRows)
      for (const [columnKey, cell] of cells) {
        const row = sheet.rows.positionOf(rowKey),
          column = sheet.columns.positionOf(columnKey)
        if (row === undefined || column === undefined || (cell.formula === undefined && cell.spilledFrom === undefined))
          continue
        const key = cellAt(sheet.id, row, column)
        places.set(key, { sheet: sheet.id, row, column })
        if (notCurrent(cell)) start.push(key)
        if (cell.spilledFrom !== undefined) {
          const at = boxOfReference(sheet, {
            shape: 'cell',
            area: {
              fromRow: cell.spilledFrom.row,
              toRow: cell.spilledFrom.row,
              fromColumn: cell.spilledFrom.column,
              toColumn: cell.spilledFrom.column,
            },
          })
          if (at !== undefined) {
            const anchor = cellAt(sheet.id, at.fromRow, at.fromColumn)
            units.add(anchor, key)
            units.add(key, anchor)
          }
        }
        if (cell.formula === undefined) continue
        const facts = reads.of(cell.formula, sheet),
          area =
            cell.formula.kind === 'data_table' && cell.formula.area !== undefined
              ? boxOfReference(sheet, { shape: 'range', area: cell.formula.area })
              : undefined
        formulas.set(key, { sheet: sheet.id, row, column, cell, reads: facts })
        if (facts.anywhere) anywhere.push(key)
        for (const box of facts.boxes) readers.add(box, key)
        if (area !== undefined) {
          readers.add(
            {
              ...area,
              sheet: sheet.id,
              fromRow: Math.max(1, area.fromRow - 1),
              toRow: Math.max(1, area.fromRow - 1),
              fromColumn: Math.max(1, area.fromColumn - 1),
            },
            key,
          )
          readers.add(
            {
              ...area,
              sheet: sheet.id,
              fromColumn: Math.max(1, area.fromColumn - 1),
              toColumn: Math.max(1, area.fromColumn - 1),
            },
            key,
          )
        }
      }
  const affectedBy = (cells: readonly string[]): ReadonlySet<string> => {
    const affected = new Set<string>(),
      waiting = cells.length === 0 ? [] : [...cells, ...anywhere]
    for (let key = waiting.pop(); key !== undefined; key = waiting.pop()) {
      if (affected.has(key)) continue
      affected.add(key)
      const at = places.get(key)
      if (at !== undefined)
        for (const next of [...readers.of(at.sheet, at.row, at.column), ...units.of(key)]) waiting.push(next)
    }
    return affected
  }
  return { formulas, affected: affectedBy(start), affectedBy }
}
