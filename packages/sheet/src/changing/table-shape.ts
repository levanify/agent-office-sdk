import { growing, putGrown, withTables } from './names-that-grow.ts'
import { isRefusal, record, refuse, UserText, type Refusal, ownData } from '@office/core'
import { Schema } from 'effect'
import { readFormula } from '../calculator/formula-text.ts'
import type { Box } from '../model/address.ts'
import { boxIn, minus, sizeOf } from '../model/boxes.ts'
import type { Area } from '../model/cell.ts'
import type { ColumnKey, SheetId, TableId } from '../model/ids.ts'
import { Table } from '../model/sheet-parts.ts'
import { freeHeading, tableBox, uniqueName, type TableBox } from '../model/table-area.ts'
import type { SheetReader, WorkbookReader } from '../model/workbook.ts'
import { filledIn, type Here } from './edit-parts.ts'
import { words } from './lasting.ts'
import { allNames, whyBadName } from './name-rules.ts'
import { headingText } from './heading-names.ts'
import { besideTable, whyTogether } from './kept-apart.ts'
import type { Recording } from './recording.ts'
import { releaseRows } from './released-rows.ts'
import { same } from './same.ts'
import { renameHeadings, renameTable } from './table-words.ts'
import { nameOf, spotName, whyProtected, type WhyNot } from './writing.ts'
const readTable = ownData(Table)

export const tableReasons = [
  'deleted',
  'not_allowed',
  'in_the_way',
  'heading',
  'bad_name',
  'name_taken',
  'part_of_array',
  'part_of_sensitivity',
  'covered',
  'pivot',
  'linked',
  'unsupported',
  'unconfirmed',
  'missing_number',
] as const
export type TableReason = (typeof tableReasons)[number]
export const totalKinds = ['sum', 'average', 'count', 'countNums', 'min', 'max', 'stdDev', 'var', 'none'] as const
const codes: Readonly<Record<Exclude<(typeof totalKinds)[number], 'none'>, number>> = {
  sum: 109,
  average: 101,
  count: 103,
  countNums: 102,
  min: 105,
  max: 104,
  stdDev: 107,
  var: 110,
}
export const TableLook = record({
  look: Schema.optional(UserText),
  firstColumn: Schema.optional(Schema.Boolean),
  lastColumn: Schema.optional(Schema.Boolean),
  rowStripes: Schema.optional(Schema.Boolean),
  columnStripes: Schema.optional(Schema.Boolean),
})
export interface TableHere {
  readonly sheet: SheetReader
  readonly table: Table
}
export function tableNamed(book: WorkbookReader, name: string): TableHere | undefined {
  const wanted = name.toLowerCase()
  for (const sheet of book.sheets) {
    const table = sheet.parts.tables.find((t) => t.name.toLowerCase() === wanted || t.id === name)
    if (table !== undefined) return { sheet, table }
  }
  const before = book.seen?.tables.find((t) => t.name.toLowerCase() === wanted)?.id
  return before === undefined
    ? undefined
    : book.sheets.flatMap((sheet) =>
        sheet.parts.tables.flatMap((table) => (table.id === before ? [{ sheet, table }] : [])),
      )[0]
}
export const tableById = (book: WorkbookReader, sheet: SheetId, id: TableId): TableHere | undefined => {
  const on = book.sheet(sheet),
    table = on?.parts.tables.find((t) => t.id === id)
  return on === undefined || table === undefined ? undefined : { sheet: on, table }
}
export const nextTableName = (book: WorkbookReader): string => {
  const taken = new Set(allNames(book).map((n) => n.toLowerCase()))
  for (let n = 1; ; n++) if (!taken.has(`table${n}`)) return `Table${n}`
}

export interface TablePlan {
  readonly whole: Box
  readonly headings: boolean
  readonly name: string
  readonly headingsMayBecomeText?: boolean | undefined
  readonly own?: TableId | undefined
}
export function whyNotTable(
  book: WorkbookReader,
  { sheet, box }: Here,
  { whole, headings, name, headingsMayBecomeText = false, own }: TablePlan,
): WhyNot<TableReason> | undefined {
  const mine = sheet.parts.tables.find((t) => t.id === own)?.name.toLowerCase()
  const taken = allNames(book).find((n) => n.toLowerCase() === name.toLowerCase() && mine !== n.toLowerCase())
  const bad =
    whyBadName(name) ??
    (sheet.parts.protection === null
      ? undefined
      : whyProtected(
          { ...sheet, parts: { ...sheet.parts, protection: { allowed: [] } } },
          'formatCells',
          'making a table',
        ))
  if (bad !== undefined) return bad
  if (taken !== undefined) return { reason: 'name_taken', message: `The name ${taken} is taken. Choose another one` }
  if (sizeOf(box).rows < (headings ? 2 : 1))
    return { reason: 'in_the_way', message: 'A table needs one row of headings and at least one row under it' }
  const apart = whyTogether(sheet, [{ kind: 'table', box: whole }], besideTable(sheet, mine ?? ''))
  if (apart !== undefined) return apart
  for (const { row, column, at } of filledIn(sheet, box)) {
    const cell = sheet.cell(row, column)
    if (headings && at.row === box.fromRow && cell?.formula !== undefined && !headingsMayBecomeText)
      return {
        reason: 'heading',
        message: `The heading in ${nameOf(sheet, { fromRow: at.row, toRow: at.row, fromColumn: at.column, toColumn: at.column })} is a formula, and a heading is text. Ask a person, and then add "headingsMayBecomeText": true`,
      }
  }
  return undefined
}
interface TableAsk {
  readonly box: Box | undefined
  readonly headings: boolean
  readonly totals: 'new' | 'gone' | 'as they are'
}
export interface TableShape {
  readonly data: Box
  readonly whole: Box
  readonly total: Box | undefined
  readonly gained: readonly Box[]
  readonly cleared: readonly Box[]
  readonly headed: readonly Box[]
}
export function shapeOf(
  sheet: SheetReader,
  known: TableBox | undefined,
  { box, headings, totals }: TableAsk,
): TableShape | undefined {
  const data = box ?? (known === undefined ? undefined : { ...known.box, toRow: known.lastData })
  if (data === undefined) return undefined
  const before = known?.table.totals === true ? { ...known.box, fromRow: known.box.toRow } : undefined,
    row = before?.toRow ?? data.toRow + 1,
    total =
      totals === 'new' || (before !== undefined && totals === 'as they are')
        ? { ...data, fromRow: row, toRow: row }
        : undefined
  return {
    data,
    total,
    whole: total === undefined ? data : { ...data, toRow: row },
    gained: total === undefined ? [] : before === undefined ? [total] : minus(total, before),
    cleared: before === undefined ? [] : total === undefined ? [before] : minus(before, total),
    headed: headings
      ? namedColumns(sheet, data, true, known?.table)
          .filter((c) => c.changes)
          .map((c) => ({ fromRow: data.fromRow, toRow: data.fromRow, fromColumn: c.at, toColumn: c.at }))
      : [],
  }
}
export function whyNoTotals(sheet: SheetReader, { total, gained }: TableShape): WhyNot<TableReason> | undefined {
  if (total !== undefined && total.toRow > sheet.rows.length)
    return { reason: 'in_the_way', message: 'There is no row under the table for the totals' }
  for (const box of gained)
    for (const { row, column, at } of filledIn(sheet, box)) {
      const cell = sheet.cell(row, column)
      if (cell !== undefined && (cell.typed !== null || cell.formula !== undefined || cell.spilledFrom !== undefined))
        return {
          reason: 'in_the_way',
          message: `The total row goes to row ${at.row}, where ${spotName(sheet, { row, column })} is not empty. Move that first, or insert a row`,
        }
    }
  return undefined
}
function namedColumns(
  sheet: SheetReader,
  box: Box,
  headings: boolean,
  old: Table | undefined,
): readonly {
  readonly at: number
  readonly column: ColumnKey
  readonly name: string
  readonly was: Table['columns'][number] | undefined
  readonly changes: boolean
}[] {
  const row = sheet.rows.keyAt(box.fromRow),
    taken: string[] = []
  return Array.from({ length: box.toColumn - box.fromColumn + 1 }, (_, i) => box.fromColumn + i).flatMap((at) => {
    const column = sheet.columns.keyAt(at),
      was = old?.columns.find((x) => x.column === column),
      cell = column === undefined || row === undefined ? undefined : sheet.cell(row, column)
    if (column === undefined) return []
    const shown = headings ? headingText(cell) : (was?.name ?? ''),
      name =
        shown === ''
          ? was !== undefined && !taken.includes(was.name)
            ? was.name
            : freeHeading(taken)
          : uniqueName(shown, taken)
    taken.push(name)
    return [{ at, column, name, was, changes: cell?.typed !== name || cell.formula !== undefined }]
  })
}

export interface NextTable {
  readonly id: TableId
  readonly name: string
  readonly area: Area
  readonly headings: boolean
  readonly filter: boolean
  readonly look: typeof TableLook.Type
}
export function putTable(to: Recording, sheetId: SheetId, { id, name, area, headings, filter, look }: NextTable): void {
  const sheet = to.sheet(sheetId),
    box = boxIn(sheet, area),
    old = sheet.parts.tables.find((t) => t.id === id)
  if (box === undefined) return
  if (old !== undefined && old.name !== name) renameTable(to, old.name, name)
  const named = namedColumns(sheet, box, headings, old),
    renamed = new Map(
      named.flatMap(({ was, name: next }) =>
        was === undefined || was.name === next ? [] : [[was.name.toString(), next] as const],
      ),
    )
  const columns = named.map(({ was, column, name: next }) => ({ ...was, column, name: next }))
  if (headings)
    for (const { column, name: next, changes } of named)
      if (changes) to.content(sheetId, area.fromRow, column, { typed: next })
  const made = readTable({
    firstColumn: false,
    lastColumn: false,
    rowStripes: true,
    columnStripes: false,
    look: 'TableStyleMedium2',
    ...old,
    ...look,
    id,
    name: words(name),
    area,
    headings,
    totals: old?.totals ?? false,
    columns,
    filter:
      filter && headings
        ? {
            ...old?.filter,
            columns: (old?.filter?.columns ?? []).filter((c) => columns.some((x) => x.column === c.column)),
            area: { ...area, ...(old?.totals === true ? { toRow: sheet.rows.keyAt(box.toRow - 1) } : {}) },
          }
        : undefined,
  })
  const { tables } = to.sheet(sheetId).parts
  const next = old === undefined ? [...tables, made] : tables.map((t) => (t.id === id ? made : t)),
    grown = old?.name === name ? [] : growing(to.book, name, withTables(to.book, sheetId, next))
  to.part(sheetId, 'tables', next)
  putGrown(to, grown)
  if (renamed.size > 0) renameHeadings(to, name, renamed)
  const filtered = old?.filter === undefined ? undefined : boxIn(sheet, old.filter.area)
  if (
    filtered !== undefined &&
    !(same(made.filter?.area, old?.filter?.area) && made.filter?.columns.length === old?.filter?.columns.length)
  )
    releaseRows(to, sheetId, filtered)
}
export type Totals = ReadonlyMap<ColumnKey, (typeof totalKinds)[number]>
export function putTotals(to: Recording, sheetId: SheetId, id: TableId, totals: Totals | undefined): void {
  const sheet = to.sheet(sheetId),
    table = sheet.parts.tables.find((t) => t.id === id),
    here = table === undefined ? undefined : tableBox(sheet, table)
  if (table === undefined || here === undefined) return
  const { box } = here,
    dataEnd = sheet.rows.keyAt(here.lastData),
    totalRow = sheet.rows.keyAt(table.totals ? box.toRow : box.toRow + 1)
  if (dataEnd === undefined || totalRow === undefined) return
  if (totals === undefined) {
    for (const { column } of table.columns) to.content(sheetId, totalRow, column, undefined)
    to.part(
      sheetId,
      'tables',
      sheet.parts.tables.map((t) =>
        t.id === id
          ? {
              ...t,
              totals: false,
              area: { ...t.area, toRow: dataEnd },
              columns: t.columns.map(({ total: _total, totalFormula: _formula, ...c }) => c),
            }
          : t,
      ),
    )
    return
  }
  const columns = table.columns.map(({ totalFormula: _old, ...c }, i) => {
    const kind = totals.get(c.column),
      total = kind === undefined || kind === 'none' ? (i === 0 ? 'Total' : undefined) : kind
    return { ...c, total: total === undefined ? undefined : words(total) }
  })
  to.part(
    sheetId,
    'tables',
    sheet.parts.tables.map((t) =>
      t.id === id ? { ...t, totals: true, area: { ...t.area, toRow: totalRow }, columns } : t,
    ),
  )
  for (const [i, { column, name }] of table.columns.entries()) {
    const kind = totals.get(column)
    if (kind === undefined || kind === 'none') {
      to.content(sheetId, totalRow, column, i === 0 ? { typed: 'Total' } : undefined)
      continue
    }
    const formula = readFormula(`=SUBTOTAL(${codes[kind]},${table.name}[${name.replace(/['[\]#@]/g, "'$&")}])`, {
      book: to.book,
      sheet: to.sheet(sheetId),
    })
    if (!isRefusal(formula))
      to.content(sheetId, totalRow, column, { typed: null, formula, result: { state: 'missing' } })
  }
}
export const shownHeading = (sheet: SheetReader, table: Table, said: string): ColumnKey | Refusal<'invalid'> =>
  table.columns.find((c) => c.name.trim().toLowerCase() === said.trim().toLowerCase())?.column ??
  refuse(
    'invalid',
    `The table ${table.name} on ${sheet.name} has no column "${said}". Its columns are: ${table.columns.map((c) => c.name).join(', ')}`,
  )
export function columnHeaded(sheet: SheetReader, box: Box | undefined, said: string): ColumnKey | Refusal<'invalid'> {
  const row = box === undefined ? undefined : sheet.rows.keyAt(box.fromRow)
  if (box !== undefined && row !== undefined)
    for (let c = box.fromColumn; c <= box.toColumn; c++) {
      const column = sheet.columns.keyAt(c)
      if (
        column !== undefined &&
        headingText(sheet.cell(row, column)).trim().toLowerCase() === said.trim().toLowerCase()
      )
        return column
    }
  return refuse('invalid', `The first row of the range has no heading "${said}"`)
}
