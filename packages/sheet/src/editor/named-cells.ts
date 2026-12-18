import { columnLetters, quotedSheet, type Box } from '../model/address.ts'
import type { SheetId } from '../model/ids.ts'
import type { DefinedName, SheetReader, WorkbookReader } from '../model/workbook.ts'
import { boxOfReference } from '../calculator/formula-reference.ts'
import { loadFormula } from '../calculator/formula-text.ts'
import { boxOfPick, type Pick } from './states/choosing.ts'

export interface NamedBox { readonly name: string; readonly sheet: SheetId; readonly box: Box }
const keyOf = (sheet: string, box: Box): string => `${sheet} ${box.fromRow} ${box.fromColumn} ${box.toRow} ${box.toColumn}`
export class NamedCells {
  #version = -1
  #named: ReadonlyMap<string, NamedBox> = new Map()
  #boxes: ReadonlyMap<string, string> = new Map()
  readonly read = (book: WorkbookReader, version: number): this => {
    if (version === this.#version) return this
    const named = book.names.flatMap((n): readonly NamedBox[] => {
      const { parts } = loadFormula(n.means), [only, more] = parts.filter((p) => typeof p !== 'string' || p.trim() !== ''), sheet = only === undefined || typeof only === 'string' || only.sheet === undefined ? undefined : book.sheet(only.sheet)
      const box = sheet === undefined || only === undefined || typeof only === 'string' || more !== undefined ? undefined : boxOfReference(sheet, only)
      return sheet === undefined || box === undefined ? [] : [{ name: n.name, sheet: sheet.id, box }]
    })
    this.#version = version
    this.#named = new Map(named.map((n) => [n.name.toLowerCase(), n]))
    this.#boxes = new Map(named.map((n) => [keyOf(n.sheet, n.box), n.name]))
    return this
  }
  readonly boxOf = (name: string): NamedBox | undefined => this.#named.get(name.toLowerCase())
  readonly nameOf = (sheet: SheetId, box: Box): string | undefined => this.#boxes.get(keyOf(sheet, box))
}
export function fixedAddressOf(sheet: SheetReader, pick: Pick): string {
  const { fromRow, toRow, fromColumn, toColumn } = boxOfPick(pick), from = `$${columnLetters(fromColumn)}$${fromRow}`, to = `$${columnLetters(toColumn)}$${toRow}`
  return `${quotedSheet(sheet.name)}!${pick.whole === 'rows' || pick.whole === 'sheet' ? `$${fromRow}:$${toRow}` : pick.whole === 'columns' ? `$${columnLetters(fromColumn)}:$${columnLetters(toColumn)}` : from === to ? from : `${from}:${to}`}`
}
export const scopeOf = (view: { readonly sheetOf: (id: string) => SheetReader }, name: DefinedName): { readonly sheet?: string } => (name.sheet === undefined ? {} : { sheet: view.sheetOf(name.sheet).name })
export const namesToType = (book: WorkbookReader): readonly string[] => [
  ...book.names.filter((n) => !n.hidden).map((n) => n.name),
  ...book.sheets.flatMap((sheet) => sheet.parts.tables.flatMap((t) => [t.name, ...t.columns.map((c) => `${t.name}[${c.name.replaceAll(/['#[\]]/g, "'$&")}]`)])),
]
