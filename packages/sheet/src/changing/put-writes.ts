import { loadFormula, moveFormula } from '../calculator/formula-text.ts'
import type { Box } from '../model/address.ts'
import { boxIn, span } from '../model/boxes.ts'
import { shownValue, type Cell, type Scalar } from '../model/cell.ts'
import type { ColumnKey, RowKey, SheetId } from '../model/ids.ts'
import type { Table } from '../model/sheet-parts.ts'
import type { CellStyle } from '../model/style.ts'
import { freeHeading, tableBox, tableBoxes, uniqueName } from '../model/table-area.ts'
import type { SheetReader } from '../model/workbook.ts'
import { generalText } from '../values/reading.ts'
import { words } from './lasting.ts'
import { inheritedStyle } from '../model/inherited-style.ts'
import type { Recording } from './recording.ts'
import { growthOf, type Arriving } from './table-growth.ts'
import { renameHeadings } from './table-words.ts'
import { lookFormats } from './values.ts'
import type { Write } from './writes.ts'
import type { Spot } from './writing.ts'
import { linksGo } from './links-go.ts'

const asText = (value: Scalar): string => (value === null ? '' : typeof value === 'number' ? generalText(value) : typeof value === 'boolean' ? (value ? 'TRUE' : 'FALSE') : typeof value === 'object' ? value.error : value)
function styleFor(to: Recording, id: SheetId, { row, column, look, content }: Write): number | undefined {
  const sheet = to.sheet(id), number = sheet.cell(row, column)?.style ?? inheritedStyle(sheet, row, column), style = to.book.style(number)
  const next: CellStyle = look === 'text' ? { ...style, quoted: true }
    : look !== undefined && style.numberFormat === 'General' ? { ...style, numberFormat: words(lookFormats[look]) }
    : style.quoted === true && (content.typed !== undefined || content.formula !== undefined) ? plain(style) : style
  return next === style ? undefined : to.book.numberOfStyle(next)
}
const plain = ({ quoted: _quoted, ...style }: CellStyle): CellStyle => style
export function putWrites(to: Recording, id: SheetId, writes: readonly Write[], linksStay = false): void {
  if (!linksStay) linksGo(to, id, boxesOf(to.sheet(id), writes))
  const heads = headingsIn(to.sheet(id)), headings: Write[] = []
  for (const write of writes) {
    const { row, column, content } = write
    if (heads.has(`${row}/${column}`)) { headings.push(write); continue }
    const { formula } = content, typed = content.typed ?? null
    to.content(id, row, column, content.spilledFrom !== undefined ? { typed: null, result: content.result, spilledFrom: content.spilledFrom } : formula === undefined ? { typed, rich: content.rich } : { typed: null, formula: loadFormula(formula), result: content.result ?? { state: 'missing' } }, styleFor(to, id, write))
  }
  putHeadings(to, id, headings)
}
const boxesOf = (sheet: SheetReader, spots: readonly Spot[]): readonly Box[] => spots.flatMap(({ row, column }) => boxIn(sheet, { fromRow: row, toRow: row, fromColumn: column, toColumn: column }) ?? [])
const headingsIn = (sheet: SheetReader): ReadonlySet<string> => new Set(sheet.parts.tables.flatMap((t) => (t.headings ? t.columns.map((c) => `${t.area.fromRow}/${c.column}`) : [])))
function putHeadings(to: Recording, id: SheetId, writes: readonly Write[]): void {
  for (const table of to.sheet(id).parts.tables) {
    const own = new Map(table.headings ? writes.flatMap((w) => (w.row === table.area.fromRow && table.columns.some((c) => c.column === w.column) ? [[w.column, w.content] as const] : [])) : [])
    if (own.size === 0) continue
    const taken: string[] = table.columns.filter((c) => !own.has(c.column)).map((c) => c.name), renamed = new Map<string, string>()
    const columns = table.columns.map((c) => {
      const content = own.get(c.column)
      if (content === undefined) return c
      const wanted = content.formula === undefined ? asText(content.typed ?? null).trim() : '', name = wanted === '' ? freeHeading(taken) : uniqueName(wanted, taken)
      taken.push(name)
      to.content(id, table.area.fromRow, c.column, { typed: name })
      if (name === c.name) return c
      renamed.set(c.name, name)
      return { ...c, name: words(name) }
    })
    if (renamed.size === 0) continue
    to.part(id, 'tables', to.sheet(id).parts.tables.map((t) => (t.id === table.id ? { ...t, columns } : t)))
    renameHeadings(to, table.name, renamed)
  }
}
export const headingText = (cell: Cell | undefined): string => asText(shownValue(cell)).trim()

const changeTable = (to: Recording, id: SheetId, next: Table): void => { to.part(id, 'tables', to.sheet(id).parts.tables.map((t) => (t.id === next.id ? next : t))) }
export function growTables(to: Recording, id: SheetId, arriving: Arriving): void {
  const sheet = to.sheet(id)
  for (const { id: tableId } of sheet.parts.tables) for (;;) {
    const table = sheet.parts.tables.find((t) => t.id === tableId), here = table === undefined ? undefined : tableBox(sheet, table), next = table === undefined || here === undefined ? undefined : growthOf(sheet, table, here.box, arriving).next
    if (table === undefined || next === undefined) break
    if (next.way === 'down') growDown(to, id, table, next.line.fromRow); else growRight(to, id, table, next.line.fromColumn)
  }
}
function growDown(to: Recording, id: SheetId, table: Table, row: number): void {
  const key = to.sheet(id).rows.keyAt(row)
  if (key === undefined) return
  changeTable(to, id, { ...table, area: { ...table.area, toRow: key }, ...(table.filter === undefined ? {} : { filter: { ...table.filter, area: { ...table.filter.area, toRow: key } } }) })
  fillColumns(to, id, table, [key])
}
function growRight(to: Recording, id: SheetId, table: Table, column: number): void {
  const sheet = to.sheet(id), key = sheet.columns.keyAt(column), names = table.columns.map((c) => c.name)
  if (key === undefined) return
  const said = table.headings ? headingText(sheet.cell(table.area.fromRow, key)) : '', name = said === '' ? freeHeading(names) : uniqueName(said, names)
  changeTable(to, id, { ...table, area: { ...table.area, toColumn: key }, columns: [...table.columns, { column: key, name: words(name) }], ...(table.filter === undefined ? {} : { filter: { ...table.filter, area: { ...table.filter.area, toColumn: key } } }) })
  if (table.headings) to.content(id, table.area.fromRow, key, { typed: name })
}
export function fillColumns(to: Recording, id: SheetId, table: Table, rows: readonly RowKey[]): void {
  const sheet = to.sheet(id), now = sheet.parts.tables.find((t) => t.id === table.id), here = now === undefined ? undefined : tableBox(sheet, now), fresh = new Set(rows)
  if (now === undefined || here === undefined || now.columns.every((c) => c.formula === undefined)) return
  const example = span(here.firstData, here.lastData).find((at) => { const key = sheet.rows.keyAt(at); return key !== undefined && !fresh.has(key) }), from = example === undefined ? undefined : sheet.rows.keyAt(example)
  if (from === undefined || example === undefined) return
  for (const { column, formula } of now.columns) {
    if (formula === undefined) continue
    const model = sheet.cell(from, column)
    for (const row of rows) {
      const cell = sheet.cell(row, column), at = sheet.rows.positionOf(row)
      if (model?.formula === undefined || at === undefined || cell !== undefined && (cell.typed !== null || cell.formula !== undefined)) continue
      to.content(id, row, column, { typed: null, formula: moveFormula(model.formula, { rows: at - example, columns: 0 }, { book: to.book, from: sheet, to: sheet }), result: { state: 'missing' } }, model.style)
    }
  }
}
export function headColumns(to: Recording, id: SheetId, columns: readonly ColumnKey[]): void {
  const sheet = to.sheet(id)
  for (const { table, box } of tableBoxes(sheet)) {
    const own = columns.filter((c) => { const at = sheet.columns.positionOf(c) ?? 0; return at > box.fromColumn && at < box.toColumn })
    if (own.length === 0) continue
    const names = table.columns.map((c) => c.name.toString()), added = own.map((column) => {
      const said = table.headings ? headingText(sheet.cell(table.area.fromRow, column)) : '', name = said === '' ? freeHeading(names) : uniqueName(said, names)
      names.push(name)
      if (table.headings) to.content(id, table.area.fromRow, column, { typed: name })
      return { column, name: words(name) }
    })
    const at = (key: ColumnKey): number => sheet.columns.positionOf(key) ?? 0
    changeTable(to, id, { ...table, columns: [...table.columns, ...added].sort((a, b) => at(a.column) - at(b.column)) })
  }
}
