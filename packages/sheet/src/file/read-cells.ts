import { Schema } from 'effect'
import { attribute, at, BrokenXml, childrenOf, numberAt, readXml, SheetRows, type Element } from '@office/ooxml'
import { shownValue, type Area, type Cell, type Formula, type Result, type Typed } from '../model/cell.ts'
import { columnKey, mostColumns, mostRows, rowKey } from '../model/ids.ts'
import { inheritedStyle } from '../model/inherited-style.ts'
import { LineSize } from '../model/sheet-parts.ts'
import type { Sheet, Theme, WorkbookReader } from '../model/workbook.ts'
import { errorIn, numberInDate } from './cell-values.ts'
import { readEscaped } from './escaped-text.ts'
import { areaOf, boxIn, sizeOf } from './places.ts'
import { readFormulaTag, tableText, type FormulaReader } from './read-formulas.ts'
import { RepeatedFormulas } from './repeated-formulas.ts'
import { readText, type FileText } from './rich-text.ts'
import { TwinRows } from './twin-rows.ts'

export interface CellSource {
  readonly texts: readonly FileText[]
  readonly theme: Theme
  readonly spilling: ReadonlySet<number>
  readonly errors: ReadonlyMap<number, Typed>
  readonly date1904: boolean
  readonly formulas: FormulaReader
  readonly known?: WorkbookReader | undefined
}
export function spillingMarks(metadata: Element | undefined): ReadonlySet<number> {
  const kinds = childrenOf(at(metadata, 'metadataTypes'), 'metadataType').map((t) => attribute(t, 'name'))
  return new Set(
    childrenOf(at(metadata, 'cellMetadata'), 'bk').flatMap((bk, i) =>
      childrenOf(bk, 'rc').some((rc) => kinds[(numberAt(rc, 't') ?? 0) - 1] === 'XLDAPR') ? [i + 1] : [],
    ),
  )
}

const tagNumber = (tag: string, name: string): number | undefined => {
  const text = new RegExp(`\\s${name}="([^"]*)"`).exec(tag)?.[1],
    n = Number(text)
  return text === undefined || !Number.isFinite(n) ? undefined : n
}
const tagFlag = (tag: string, name: string): boolean => new RegExp(`\\s${name}="(1|true)"`).test(tag)
export function readRowSize(tag: string): LineSize | undefined {
  const size = tagNumber(tag, 'ht'),
    hidden = tagFlag(tag, 'hidden'),
    level = tagNumber(tag, 'outlineLevel') ?? 0,
    folded = tagFlag(tag, 'collapsed'),
    style = tagFlag(tag, 'customFormat') ? tagNumber(tag, 's') : undefined
  if (size === undefined && !hidden && level === 0 && !folded && style === undefined) return undefined
  return Schema.decodeUnknownSync(LineSize)({
    hidden,
    level,
    folded,
    ...(size === undefined ? {} : { size, ...(tagFlag(tag, 'customHeight') ? {} : { measured: true }) }),
    ...(style === undefined ? {} : { style }),
  })
}

interface Seen {
  readonly value: Typed
  readonly rich: FileText['rich']
}
function valueOf(rows: SheetRows, source: CellSource): Seen | undefined {
  const inline = rows.type === 'inlineStr' ? rows.inline : undefined
  if (inline !== undefined) {
    const t = readText(readXml(`<is>${inline}</is>`), source.theme)
    return { value: t.text, rich: t.rich }
  }
  const text = rows.value
  if (text === undefined) return undefined
  switch (rows.type) {
    case 's': {
      const t = source.texts[Number(text)]
      return { value: t?.text ?? '', rich: t?.rich }
    }
    case 'str':
    case 'inlineStr':
      return { value: readEscaped(text), rich: undefined }
    case 'b':
      return { value: text.trim() === '1' || text.trim() === 'true', rich: undefined }
    case 'e': {
      const mark = source.errors.size === 0 ? undefined : tagNumber(rows.text.slice(rows.from, rows.tagEnd), 'vm')
      return { value: source.errors.get(mark ?? 0) ?? errorIn(text.trim()), rich: undefined }
    }
    case 'd':
      return { value: numberInDate(text.trim(), source.date1904) ?? readEscaped(text), rich: undefined }
    default: {
      const n = text.trim() === '' ? Number.NaN : Number(text)
      return Number.isFinite(n) ? { value: n, rich: undefined } : undefined
    }
  }
}
export interface Master {
  readonly formula: Formula
  readonly row: number
  readonly column: number
}
interface Waiting {
  readonly group: string
  readonly row: number
  readonly column: number
  readonly result: Result
  readonly style: number
}

export function readCells(text: string, sheet: Sheet, source: CellSource): void {
  const rows = new SheetRows(text),
    masters = new Map<string, Master>(),
    blanks: Cell[] = [],
    waiting: Waiting[] = [],
    blocks: Master[] = [],
    repeated = new RepeatedFormulas(sheet),
    twins = new TwinRows(sheet, source.known?.sheet(sheet.id))
  const put = (row: number, column: number, cell: Cell): void => {
    twins.putBack()
    sheet.putCell(rowKey(row), columnKey(column), cell)
  }
  const withFormula = (result: Result, style: number): void => {
    const { row, column } = rows,
      words = rows.formula ?? ''
    const write = (written: string, kind: Formula['kind'], area?: Area): Formula => {
      twins.putBack()
      return repeated.put(written, { row, column, result, style, kind, ...(area === undefined ? {} : { area }) }, () =>
        source.formulas.read(written, sheet, row, column, kind, area),
      )
    }
    const keep = (formula: Formula): void => {
      put(row, column, { typed: null, rich: undefined, formula, result, spilledFrom: undefined, style })
    }
    if (rows.plainFormula) {
      write(words, 'plain')
      return
    }
    const tag = readFormulaTag(rows.formulaTag ?? '')
    if (tag.table !== undefined || tag.kind === 'array') {
      const kind = tag.table !== undefined ? 'data_table' : source.spilling.has(rows.meta) ? 'dynamic' : 'array'
      const formula = write(
        tag.table === undefined ? words : tableText(tag.table),
        kind,
        tag.area ?? areaOf({ fromRow: row, toRow: row, fromColumn: column, toColumn: column }),
      )
      blocks.push({ formula, row, column })
      return
    }
    const master = tag.group === undefined ? undefined : masters.get(tag.group)
    if (tag.group === undefined || words !== '') {
      const formula = write(words, 'plain')
      if (tag.group !== undefined && master === undefined) masters.set(tag.group, { formula, row, column })
    } else if (master === undefined) waiting.push({ group: tag.group, row, column, result, style })
    else keep(source.formulas.moved(master.formula, sheet, row - master.row, column - master.column))
  }
  let lastRow = 0,
    lastColumn = 0,
    there = 0
  for (let kind = rows.next(); kind !== 'end'; kind = rows.next()) {
    if (kind === 'row end') {
      twins.end()
      continue
    }
    if (kind === 'row') {
      twins.begin()
      const size = readRowSize(rows.rowTag)
      if (size !== undefined) sheet.putRowSize(rowKey(rows.row), size)
      continue
    }
    const { style, row, column } = rows,
      seen = valueOf(rows, source)
    there++
    if ((row < 1 || row > mostRows || column < 1 || column > mostColumns) && (seen !== undefined || rows.hasFormula))
      throw new BrokenXml(`A cell stands outside the sheet, in row ${row} and column ${column}`)
    if (row < lastRow || (row === lastRow && column <= lastColumn)) {
      twins.putBack()
      if (sheet.cell(rowKey(row), columnKey(column)) !== undefined)
        throw new BrokenXml(`A cell stands twice, in row ${row} and column ${column}`)
    } else {
      lastRow = row
      lastColumn = column
    }
    const saysNothing =
      seen !== undefined && rows.formula?.trim() === '' && readFormulaTag(rows.formulaTag ?? '').kind === 'normal'
    if (rows.hasFormula && !saysNothing)
      withFormula(
        seen === undefined
          ? { state: 'missing' }
          : { state: 'saved', value: shownValue({ typed: seen.value, result: undefined }) },
        style,
      )
    else if (seen === undefined)
      put(
        row,
        column,
        (blanks[style] ??= {
          typed: null,
          rich: undefined,
          formula: undefined,
          result: undefined,
          spilledFrom: undefined,
          style,
        }),
      )
    else if (!twins.takes(row, column, seen, style))
      put(row, column, {
        typed: seen.value,
        rich: seen.rich,
        formula: undefined,
        result: undefined,
        spilledFrom: undefined,
        style,
      })
  }
  twins.putBack()
  for (const { group, row, column, result, style } of waiting) {
    const master = masters.get(group)
    if (master !== undefined)
      put(row, column, {
        typed: null,
        rich: undefined,
        formula: source.formulas.moved(master.formula, sheet, row - master.row, column - master.column),
        result,
        spilledFrom: undefined,
        style,
      })
  }
  let room = mostFollowers + there
  for (const block of blocks) room = markSpilled(sheet, block, room)
}
export const mostFollowers = 2_000_000
const saysNothing = ({ kind, parts }: Formula): boolean => kind === 'plain' && parts.every((part) => part === '')
export function markSpilled(sheet: Sheet, { formula, row, column }: Master, room: number): number {
  const box = formula.area === undefined ? undefined : boxIn(sheet, formula.area),
    size = box === undefined ? 0 : sizeOf(box),
    spilledFrom = { row: rowKey(row), column: columnKey(column) }
  if (box === undefined || size > room) return room
  for (let r = box.fromRow; r <= box.toRow; r++)
    for (let c = box.fromColumn; c <= box.toColumn; c++) {
      const cell = sheet.cell(rowKey(r), columnKey(c))
      if (cell?.formula !== undefined && !saysNothing(cell.formula)) continue
      if (cell !== undefined)
        sheet.putCell(rowKey(r), columnKey(c), {
          ...cell,
          formula: undefined,
          typed: null,
          result: { state: 'saved', value: shownValue(cell) },
          spilledFrom,
        })
      else if (formula.kind !== 'dynamic')
        sheet.putCell(rowKey(r), columnKey(c), {
          typed: null,
          rich: undefined,
          formula: undefined,
          result: { state: 'missing' },
          spilledFrom,
          style: inheritedStyle(sheet, rowKey(r), columnKey(c)),
        })
    }
  return room - size
}
