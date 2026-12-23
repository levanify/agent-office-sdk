import { columnFormula, rowsNear, type ColumnFormula } from '../calculator/column-formula.ts'
import { loadFormula, moveFormula } from '../calculator/formula-text.ts'
import type { Box } from '../model/address.ts'
import { boxIn } from '../model/boxes.ts'
import { largest, smallest } from '../model/extremes.ts'
import type { ColumnKey, RowKey, SheetId } from '../model/ids.ts'
import type { Table } from '../model/sheet-parts.ts'
import type { CellStyle } from '../model/style.ts'
import { tableBox, tableBoxes } from '../model/table-area.ts'
import type { SheetReader } from '../model/workbook.ts'
import { headingText, namesAdded, namesWritten, wantedHeading } from './heading-names.ts'
import { words } from './lasting.ts'
import { inheritedStyle } from '../model/inherited-style.ts'
import type { Recording } from './recording.ts'
import { formatsAfterGrowth } from './table-rules.ts'
import { growthOf, type Arriving } from './table-growth.ts'
import { renameHeadings } from './table-words.ts'
import { lookFormats } from './values.ts'
import type { Write } from './writes.ts'
import type { Spot } from './writing.ts'
import { linksGo } from './links-go.ts'

function styleFor(to: Recording, id: SheetId, { row, column, look, content }: Write): number | undefined {
  const sheet = to.sheet(id),
    number = sheet.cell(row, column)?.style ?? inheritedStyle(sheet, row, column),
    style = to.book.style(number)
  const next: CellStyle =
    look === 'text'
      ? { ...style, quoted: true }
      : look !== undefined && style.numberFormat === 'General'
        ? { ...style, numberFormat: words(lookFormats[look]) }
        : style.quoted === true && (content.typed !== undefined || content.formula !== undefined)
          ? plain(style)
          : style
  return next === style ? undefined : to.book.numberOfStyle(next)
}
const plain = ({ quoted: _quoted, ...style }: CellStyle): CellStyle => style
export function putWrites(to: Recording, id: SheetId, writes: readonly Write[], linksStay = false): void {
  if (!linksStay) linksGo(to, id, boxesOf(to.sheet(id), writes))
  const heads = headingsIn(to.sheet(id)),
    headings: Write[] = []
  for (const write of writes) {
    const { row, column, content } = write
    if (heads.has(`${row}/${column}`)) {
      headings.push(write)
      continue
    }
    const { formula } = content,
      typed = content.typed ?? null
    to.content(
      id,
      row,
      column,
      content.spilledFrom !== undefined
        ? { typed: null, result: content.result, spilledFrom: content.spilledFrom }
        : formula === undefined
          ? { typed, rich: content.rich }
          : { typed: null, formula: loadFormula(formula), result: content.result ?? { state: 'missing' } },
      styleFor(to, id, write),
    )
  }
  putHeadings(to, id, headings)
}
const boxesOf = (sheet: SheetReader, spots: readonly Spot[]): readonly Box[] =>
  spots.flatMap(
    ({ row, column }) => boxIn(sheet, { fromRow: row, toRow: row, fromColumn: column, toColumn: column }) ?? [],
  )
const headingsIn = (sheet: SheetReader): ReadonlySet<string> =>
  new Set(sheet.parts.tables.flatMap((t) => (t.headings ? t.columns.map((c) => `${t.area.fromRow}/${c.column}`) : [])))
function putHeadings(to: Recording, id: SheetId, writes: readonly Write[]): void {
  for (const table of to.sheet(id).parts.tables) {
    const own = new Map(
        table.headings
          ? writes.flatMap((w) =>
              w.row === table.area.fromRow && table.columns.some((c) => c.column === w.column)
                ? [[w.column, wantedHeading(w.content)] as const]
                : [],
            )
          : [],
      ),
      renamed = new Map<string, string>()
    if (own.size === 0) continue
    const given = namesWritten(table, own),
      columns = table.columns.map((c) => {
        const name = given.get(c.column)?.name
        if (name !== undefined) to.content(id, table.area.fromRow, c.column, { typed: name })
        if (name === undefined || name === c.name) return c
        renamed.set(c.name, name)
        return { ...c, name: words(name) }
      })
    if (renamed.size === 0) continue
    to.part(
      id,
      'tables',
      to.sheet(id).parts.tables.map((t) => (t.id === table.id ? { ...t, columns } : t)),
    )
    renameHeadings(to, table.name, renamed)
  }
}
const changeTable = (to: Recording, id: SheetId, next: Table): void => {
  to.part(
    id,
    'tables',
    to.sheet(id).parts.tables.map((t) => (t.id === next.id ? next : t)),
  )
}
export function growTables(to: Recording, id: SheetId, arriving: Arriving): void {
  const sheet = to.sheet(id)
  for (const original of sheet.parts.tables) {
    const tableId = original.id,
      taken: Box[] = []
    for (;;) {
      const table = sheet.parts.tables.find((t) => t.id === tableId),
        here = table === undefined ? undefined : tableBox(sheet, table),
        next = table === undefined || here === undefined ? undefined : growthOf(sheet, table, here.box, arriving).next
      if (table === undefined || next === undefined) break
      taken.push(next.line)
      if (next.way === 'down') growDown(to, id, table, next.line.fromRow)
      else growRight(to, id, table, next.line.fromColumn)
    }
    const { rules, affected } = formatsAfterGrowth(sheet, original, taken)
    if (affected.length > 0) to.part(id, 'formatRules', rules)
  }
}
function growDown(to: Recording, id: SheetId, table: Table, row: number): void {
  const key = to.sheet(id).rows.keyAt(row)
  if (key === undefined) return
  changeTable(to, id, {
    ...table,
    area: { ...table.area, toRow: key },
    ...(table.filter === undefined ? {} : { filter: { ...table.filter, area: { ...table.filter.area, toRow: key } } }),
  })
  fillColumns(to, id, table, [key])
}
function growRight(to: Recording, id: SheetId, table: Table, column: number): void {
  const sheet = to.sheet(id),
    key = sheet.columns.keyAt(column)
  if (key === undefined) return
  const [given] = namesAdded(table, [table.headings ? headingText(sheet.cell(table.area.fromRow, key)) : '']),
    name = given?.name ?? ''
  changeTable(to, id, {
    ...table,
    area: { ...table.area, toColumn: key },
    columns: [...table.columns, { column: key, name: words(name) }],
    ...(table.filter === undefined
      ? {}
      : { filter: { ...table.filter, area: { ...table.filter.area, toColumn: key } } }),
  })
  if (table.headings) to.content(id, table.area.fromRow, key, { typed: name })
}
export function fillColumns(to: Recording, id: SheetId, table: Table, rows: readonly RowKey[]): void {
  const sheet = to.sheet(id),
    now = sheet.parts.tables.find((t) => t.id === table.id),
    here = now === undefined ? undefined : tableBox(sheet, now),
    fresh = rows.flatMap((row) => sheet.rows.positionOf(row) ?? []),
    first = smallest(fresh, Infinity),
    last = largest(fresh, 0)
  if (now === undefined || here === undefined || fresh.length === 0) return
  const near = rowsNear(here, first, last),
    top = here.firstData < first ? here.firstData : last + 1
  for (const { column, formula: declared } of now.columns) {
    const model =
      columnFormula(to.book, sheet, column, near) ??
      (declared === undefined ? undefined : formulaAt(sheet, column, top))
    if (model === undefined) continue
    for (const row of rows) {
      const cell = sheet.cell(row, column),
        at = sheet.rows.positionOf(row)
      if (at === undefined || (cell !== undefined && (cell.typed !== null || cell.formula !== undefined))) continue
      to.content(
        id,
        row,
        column,
        {
          typed: null,
          formula: moveFormula(
            model.formula,
            { rows: at - model.at, columns: 0 },
            { book: to.book, from: sheet, to: sheet },
          ),
          result: { state: 'missing' },
        },
        model.style,
      )
    }
  }
}
function formulaAt(sheet: SheetReader, column: ColumnKey, at: number): ColumnFormula | undefined {
  const row = sheet.rows.keyAt(at),
    cell = row === undefined ? undefined : sheet.cell(row, column)
  return cell?.formula === undefined ? undefined : { at, formula: cell.formula, style: cell.style }
}
export function headColumns(to: Recording, id: SheetId, columns: readonly ColumnKey[]): void {
  const sheet = to.sheet(id)
  for (const { table, box } of tableBoxes(sheet)) {
    const own = columns.filter((c) => {
      const at = sheet.columns.positionOf(c) ?? 0
      return at > box.fromColumn && at < box.toColumn
    })
    if (own.length === 0) continue
    const given = namesAdded(
        table,
        own.map((column) => (table.headings ? headingText(sheet.cell(table.area.fromRow, column)) : '')),
      ),
      added = own.map((column, i) => ({ column, name: words(given[i]?.name ?? '') }))
    if (table.headings)
      for (const { column, name } of added) to.content(id, table.area.fromRow, column, { typed: name })
    const at = (key: ColumnKey): number => sheet.columns.positionOf(key) ?? 0
    changeTable(to, id, { ...table, columns: [...table.columns, ...added].sort((a, b) => at(a.column) - at(b.column)) })
  }
}
