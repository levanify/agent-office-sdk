import { columnLetters, quotedSheet, type Box } from '../model/address.ts'
import type { SheetId } from '../model/ids.ts'
import type { DefinedName, SheetReader, WorkbookReader } from '../model/workbook.ts'
import { boxOfReference } from '../calculator/formula-reference.ts'
import { loadFormula } from '../calculator/formula-text.ts'
import { boxOfPick, type Pick } from './states/choosing.ts'

export interface NamedBox {
  readonly name: string
  readonly sheet: SheetId
  readonly box: Box
}
const keyOf = (sheet: string, box: Box): string =>
  `${sheet} ${box.fromRow} ${box.fromColumn} ${box.toRow} ${box.toColumn}`
const keyOfName = (name: string, scope: SheetId | undefined): string => (scope ?? '') + '|' + name.toLowerCase()
export class NamedCells {
  #version = -1
  #named: ReadonlyMap<string, NamedBox> = new Map()
  #boxes: ReadonlyMap<string, string> = new Map()
  readonly read = (book: WorkbookReader, version: number): this => {
    if (version === this.#version) return this
    const named = new Map<string, NamedBox>()
    const boxes = new Map<string, string>()
    const local = new Set(book.names.filter((n) => n.sheet !== undefined).map((n) => keyOfName(n.name, n.sheet)))
    for (const n of book.names) {
      if (n.hidden) continue
      const { parts } = loadFormula(n.means),
        [only, more] = parts.filter((p) => typeof p !== 'string' || p.trim() !== ''),
        sheet =
          only === undefined || typeof only === 'string' || only.sheet === undefined
            ? undefined
            : book.sheet(only.sheet)
      const box =
        sheet === undefined || only === undefined || typeof only === 'string' || more !== undefined
          ? undefined
          : boxOfReference(sheet, only)
      if (sheet === undefined || box === undefined) continue
      named.set(keyOfName(n.name, n.sheet), { name: n.name, sheet: sheet.id, box })
      if (n.sheet === sheet.id || (n.sheet === undefined && !local.has(keyOfName(n.name, sheet.id))))
        boxes.set(keyOf(sheet.id, box), n.name)
    }
    this.#version = version
    this.#named = named
    this.#boxes = boxes
    return this
  }
  readonly boxOf = ({ name, sheet }: DefinedName): NamedBox | undefined => this.#named.get(keyOfName(name, sheet))
  readonly nameOf = (sheet: SheetId, box: Box): string | undefined => this.#boxes.get(keyOf(sheet, box))
}
export function fixedAddressOf(sheet: SheetReader, pick: Pick): string {
  const { fromRow, toRow, fromColumn, toColumn } = boxOfPick(pick),
    from = `$${columnLetters(fromColumn)}$${fromRow}`,
    to = `$${columnLetters(toColumn)}$${toRow}`
  return `${quotedSheet(sheet.name)}!${pick.whole === 'rows' || pick.whole === 'sheet' ? `$${fromRow}:$${toRow}` : pick.whole === 'columns' ? `$${columnLetters(fromColumn)}:$${columnLetters(toColumn)}` : from === to ? from : `${from}:${to}`}`
}
export const scopeOf = (
  view: { readonly sheetOf: (id: string) => SheetReader },
  name: DefinedName,
): { readonly sheet?: string } => (name.sheet === undefined ? {} : { sheet: view.sheetOf(name.sheet).name })
export function visibleNames(book: WorkbookReader, on: SheetId): readonly DefinedName[] {
  const visible = new Map<string, DefinedName>()
  for (const name of book.names) {
    const key = name.name.toLowerCase()
    if (name.sheet === on || (name.sheet === undefined && !visible.has(key))) visible.set(key, name)
  }
  return [...visible.values()].filter((n) => !n.hidden)
}

export function namesToType(book: WorkbookReader, on: SheetId): readonly string[] {
  return [
    ...visibleNames(book, on).map((n) => n.name),
    ...book.sheets.flatMap((sheet) =>
      sheet.parts.tables.flatMap((t) => [
        t.name,
        ...t.columns.map((c) => `${t.name}[${c.name.replaceAll(/['#[\]]/g, "'$&")}]`),
      ]),
    ),
  ]
}
