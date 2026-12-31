import { Schema } from 'effect'
import { NotAnOfficeFile } from '@office/ooxml'
import { RepeatedFormulas, type Where } from '../calculator/formula-text.ts'
import { RichText, type Cell, type Formula, type Scalar } from '../model/cell.ts'
import { inheritedStyle } from '../model/inherited-style.ts'
import type { Sheet, WorkbookReader } from '../model/workbook.ts'
import { columnLetters } from '../model/address.ts'
import { isRefusal } from '@office/core'
import { mostCellsRead } from './most-read.data.ts'
import { areaOf } from './places.ts'
import { markSpilled, mostFollowers, type Master } from './read-cells.ts'
import { goneInput, tableText } from './read-formulas.ts'
import { badXls } from './xls-container.ts'
import { xlsFormula, type Tables } from './xls-expression.ts'
import { xlsErrors } from './xls-formulas.data.ts'
import { isAnchor, worksheetLayout, type Shared, type StyleAt } from './xls-layout.ts'
import type { BuiltIns } from './xls-links.ts'
import { LegacyPage } from './xls-page.ts'
import { compact, formulaRecords, records, strings, type Biff, type Texts } from './xls-records.ts'
import { LegacyRemarks } from './xls-remarks.ts'
import { LegacyRules } from './xls-rules.ts'
import type { LegacyStyles } from './xls-styles.ts'

export interface SheetSource {
  readonly data: Biff
  readonly book: WorkbookReader
  readonly text: Texts
  readonly styles: LegacyStyles
  readonly styleAt: StyleAt
  readonly tables: Omit<Tables, 'shared' | 'isName'>
  readonly spend: (cells: number, characters: number) => void
  readonly note: (text: string) => void
}
interface Pending {
  readonly row: number
  readonly column: number
  readonly style: number
  readonly formula: Formula | undefined
}
function special(kind: number, code: number): Scalar {
  if (kind === 1 && code <= 1) return code === 1
  if (kind === 2) return { error: xlsErrors.get(code) ?? badXls('Unknown error code.') }
  if (kind === 3) return ''
  return badXls('Unsupported cached value.')
}
const readable: ReadonlySet<number> = new Set([0x203, 0x204, 0x205, 0x27e, 0xbd, 0xfd, 0x201, 0xbe]),
  viewStarts = 0x1aa,
  viewEnds = 0x1ab,
  afterText: ReadonlySet<number> = new Set([0x221, 0x4bc, 0x236])
function optionally(note: (text: string) => void, read: () => void): void {
  try {
    read()
  } catch (problem) {
    if (!(problem instanceof NotAnOfficeFile)) throw problem
    note('Some page settings, comments, links or rules of a sheet could not be read and were left out.')
  }
}
export function readLegacySheet(
  {
    sheet,
    start,
    limit,
    number,
  }: { readonly sheet: Sheet; readonly start: number; readonly limit: number | undefined; readonly number: number },
  names: BuiltIns | undefined,
  { data, book, text, styles, styleAt, tables, spend, note }: SheetSource,
): LegacyRemarks {
  const groupAt = worksheetLayout(data, start, limit, sheet, { note, styleAt }),
    page = new LegacyPage(sheet, styles.colour),
    remarks = new LegacyRemarks(sheet),
    rules = new LegacyRules({ number, book, sheet, styles, tables }),
    blocks: Master[] = [],
    blanks = new Map<number, Cell>()
  let isOtherView = false,
    pending: Pending | undefined,
    emptyLeft = mostCellsRead
  function put(row: number, column: number, style: number, typed: Scalar, formula?: Formula, rich?: RichText) {
    spend(1, typeof typed === 'string' ? typed.length : 0)
    if (column > 255) badXls('A cell is outside the legacy grid.')
    const r = sheet.rows.keyAt(row + 1) ?? badXls('Invalid row.'),
      c = sheet.columns.keyAt(column + 1) ?? badXls('Invalid column.')
    const before = sheet.cell(r, c)
    if (before !== undefined && (before.typed !== null || before.formula !== undefined)) badXls('Duplicate cell.')
    sheet.putCell(r, c, {
      style: styleAt(style),
      typed: formula === undefined ? typed : null,
      formula,
      result: formula === undefined ? undefined : { state: 'saved', value: typed },
      rich: formula === undefined ? rich : undefined,
      spilledFrom: undefined,
    })
    if (formula !== undefined && formula.kind !== 'plain') blocks.push({ formula, row: row + 1, column: column + 1 })
  }
  function putBlank(row: number, column: number, index: number) {
    const style = styleAt(index),
      r = sheet.rows.keyAt(row + 1),
      c = sheet.columns.keyAt(column + 1)
    if (r === undefined || c === undefined || column > 255) return
    const before = sheet.cell(r, c)
    if (before !== undefined && (before.typed !== null || before.formula !== undefined)) return
    if ((before === undefined && inheritedStyle(sheet, r, c) === style) || --emptyLeft < 0) return
    const cell = blanks.get(style) ?? {
      typed: null,
      rich: undefined,
      formula: undefined,
      result: undefined,
      spilledFrom: undefined,
      style,
    }
    blanks.set(style, cell)
    sheet.putCell(r, c, cell)
  }
  function richAt(index: number, style: number): RichText | undefined {
    const runs = text.runs.get(index),
      whole = text.values[index] ?? ''
    if (runs === undefined || styles.at(style).quoted === true) return undefined
    const marks = runs.filter((run, i) => run.from < whole.length && (i === 0 || run.from > (runs[i - 1]?.from ?? 0))),
      [first] = marks
    if (first === undefined) return undefined
    return Schema.decodeUnknownSync(RichText)([
      ...(first.from === 0 ? [] : [{ text: whole.slice(0, first.from) }]),
      ...marks.map(({ from, font }, i) => {
        const change = styles.change(font)
        return { text: whole.slice(from, marks[i + 1]?.from), ...(change === undefined ? {} : { font: change }) }
      }),
    ])
  }
  function grouped(group: Shared, body: Biff, where: Where): Formula | undefined {
    if (group.kind === 'shared') return xlsFormula(group.tokens, where, { ...tables, shared: true })
    if (!isAnchor(body, body.word(0), body.word(2))) return undefined
    const area = areaOf({
      fromRow: group.firstRow + 1,
      toRow: group.lastRow + 1,
      fromColumn: group.firstColumn + 1,
      toColumn: group.lastColumn + 1,
    })
    if (group.kind === 'table') return tableIn(group.body, where, area)
    const formula = xlsFormula(group.tokens, where, { ...tables, shared: false, tail: group.tail })
    return formula === undefined ? undefined : { ...formula, kind: 'array', area }
  }
  for (const { type, body, chunks } of records(data, start, 16, limit)) {
    if (pending !== undefined) {
      if (type !== 0x207) {
        if (afterText.has(type)) continue
        badXls('Missing formula text answer.')
      }
      const { row, column, style, formula } = pending
      put(row, column, style, strings(chunks, false)[0] ?? badXls('Missing cached answer.'), formula)
      pending = undefined
      continue
    }
    if (type === viewStarts || type === viewEnds) isOtherView = type === viewStarts
    if (isOtherView) continue
    if (!readable.has(type) && !formulaRecords.has(type)) {
      optionally(note, () => {
        page.take(type, body)
        remarks.take(type, body, chunks)
        rules.take(type, body)
      })
      continue
    }
    const row = body.word(0),
      column = body.word(2),
      style = type === 0xbd || type === 0xbe ? 0 : body.word(4)
    if (type === 0x203) put(row, column, style, body.answer(6))
    else if (type === 0x27e) put(row, column, style, compact(body.long(6)))
    else if (type === 0x201) putBlank(row, column, style)
    else if (type === 0xbe) {
      const last = Math.min(body.word(body.bytes.length - 2), column + (body.bytes.length - 6) / 2 - 1)
      for (let c = column; c <= last; c++) putBlank(row, c, body.word(4 + 2 * (c - column)))
    } else if (type === 0xbd) {
      const last = body.word(body.bytes.length - 2)
      if (last < column || body.bytes.length !== 6 + 6 * (last - column + 1)) badXls('Invalid compact number run.')
      for (let c = column; c <= last; c++) {
        const at = 4 + 6 * (c - column)
        put(row, c, body.word(at), compact(body.long(at + 2)))
      }
    } else if (type === 0xfd) {
      const index = body.long(6)
      put(row, column, style, text.values[index] ?? badXls('Missing shared string.'), undefined, richAt(index, style))
    } else if (type === 0x204) put(row, column, style, body.text(9, body.word(6), (body.byte(8) & 1) !== 0))
    else if (type === 0x205) {
      if (body.byte(7) > 1) badXls('Invalid boolean or error record.')
      put(row, column, style, special(1 + body.byte(7), body.byte(6)))
    } else {
      const length = body.word(20),
        where = { book, sheet, row: row + 1, column: column + 1 }
      if (length === 0 || length + 22 > body.bytes.length) badXls('Truncated cell formula.')
      const group = groupAt(body, row, column),
        tokens = body.bytes.subarray(22, 22 + length)
      spend(0, group?.kind === 'shared' ? group.tokens.length : length)
      const formula =
        group === undefined
          ? xlsFormula(tokens, where, { ...tables, shared: false, tail: body.bytes.subarray(22 + length) })
          : grouped(group, body, where)
      if (body.word(12) !== 65535) put(row, column, style, body.answer(6), formula)
      else if (body.byte(6) === 0) pending = { row, column, style, formula }
      else put(row, column, style, special(body.byte(6), body.byte(8)), formula)
    }
  }
  if (pending !== undefined) badXls('Missing final cached value.')
  let room = mostFollowers
  for (const block of blocks) room = markSpilled(sheet, block, room)
  optionally(note, () => {
    page.finish(names, note)
  })
  optionally(note, () => {
    remarks.finish()
  })
  optionally(note, () => {
    rules.finish(note)
  })
  return remarks
}
function tableIn(body: Biff, where: Where, area: Formula['area']): Formula | undefined {
  const flags = body.word(6),
    input = (at: number): string => {
      const row = body.word(at),
        column = body.word(at + 2)
      return row > 65535 || column > 255 ? goneInput : `${columnLetters(column + 1)}${row + 1}`
    },
    both = (flags & 8) !== 0,
    parts = new RepeatedFormulas().parts(
      tableText({
        both,
        row: (flags & 4) !== 0,
        first: (flags & 16) === 0 ? input(8) : goneInput,
        second: both && (flags & 32) === 0 ? input(12) : goneInput,
      }),
      where,
    )
  return isRefusal(parts) ? undefined : { kind: 'data_table', parts, area }
}
