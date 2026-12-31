import { Schema } from 'effect'
import { mostCellsRead, mostCharactersRead } from './most-read.data.ts'
import { childrenOf, elementsOf, type Element, type Node } from '@office/ooxml'
import { moveFormula } from '../calculator/formula-text.ts'
import { errorCodes, type Cell, type Scalar } from '../model/cell.ts'
import { mostRows, mostColumns, SheetId } from '../model/ids.ts'
import type { Workbook } from '../model/open-workbook.ts'
import { sheetNameProblem } from '../model/sheet-name.ts'
import { emptyParts } from '../model/sheet-parts.ts'
import { CellStyle, plainStyle } from '../model/style.ts'
import { Sheet } from '../model/workbook.ts'
import { dateIn } from './csv-values.ts'
import { emptyWorkbook } from './empty-workbook.ts'
import { readOdsCalculation } from './ods-calculation.ts'
import { signedNumber } from './ods-words.ts'
import { fromOpenError, fromOpenFormula, readOdsNames } from './ods-formulas.ts'
import { badOds, odsDocument } from './ods-package.ts'
import { hiddenKept, ReadLines } from './ods-lines.ts'
import { OdsLayout, OdsRoom, type SizedRun } from './read-ods-layout.ts'
import { ReadFormats } from './read-ods-formats.ts'
const readSheetId = Schema.decodeUnknownSync(SheetId)

function count(value: string | undefined, limit: number): number {
  const amount = Number(value ?? 1)
  if (!Number.isInteger(amount) || amount < 1 || amount > limit || (value !== undefined && !/^\d+$/.test(value)))
    badOds('An invalid repetition exceeds spreadsheet limits')
  return amount
}
function paragraphs(parts: readonly Element[]): string {
  const pieces: string[] = []
  let remaining = 32767
  function add(text: string) {
    remaining -= text.length
    if (remaining < 0) badOds('Cell text is too long')
    pieces.push(text)
  }
  function append(node: Node) {
    if (typeof node === 'string') add(node)
    else if (node.name === 'text:s') add(' '.repeat(count(node.attributes['text:c'], remaining)))
    else if (node.name === 'text:line-break') add('\n')
    else if (node.name === 'text:tab') add('\t')
    else for (const part of node.children) append(part)
  }
  for (const [index, part] of parts.entries()) {
    if (index > 0) add('\n')
    append(part)
  }
  return pieces.join('')
}
function matrixOf(cell: Element): 'one' | 'many' | undefined {
  const across = cell.attributes['table:number-matrix-columns-spanned'],
    down = cell.attributes['table:number-matrix-rows-spanned']
  if (across === undefined && down === undefined) return undefined
  return (across ?? '1') === '1' && (down ?? '1') === '1' ? 'one' : 'many'
}
function timeIn(text: string): number {
  const [found, minus, days, hours, minutes, seconds] =
    /^(-)?P(?:(\d{1,7})D)?(?:T(?:(\d{1,8})H)?(?:(\d{1,9})M)?(?:(\d{1,11}(?:[.,]\d+)?)S)?)?$/.exec(text) ?? []
  if (found === undefined || [days, hours, minutes, seconds].every((part) => part === undefined))
    badOds('Invalid time of day')
  const total =
    Number(days ?? 0) * 86_400 +
    Number(hours ?? 0) * 3600 +
    Number(minutes ?? 0) * 60 +
    Number((seconds ?? '0').replace(',', '.'))
  return ((minus === undefined ? 1 : -1) * total) / 86_400
}
const isHidden = ({ attributes }: Element): boolean =>
  ['collapse', 'filter'].includes(attributes['table:visibility'] ?? '') ||
  ['false', '0'].includes(attributes['table:display'] ?? '')
interface ColumnRun extends SizedRun {
  readonly style: string | undefined
}
function columnRunsIn(table: Element): readonly ColumnRun[] {
  const runs: ColumnRun[] = []
  let from = 1
  const walk = (parent: Element, isInside: boolean): void => {
    for (const entry of elementsOf(parent)) {
      const { name, attributes } = entry,
        hidden = isInside || isHidden(entry)
      if (name === 'table:table-column') {
        const to = from + count(attributes['table:number-columns-repeated'], mostColumns) - 1,
          style = attributes['table:default-cell-style-name']
        if (runs.length < mostColumns) runs.push({ from, to, style, line: attributes['table:style-name'], hidden })
        from = to + 1
      } else if (/^table:table-(?:header-columns|columns|column-group)$/.test(name)) walk(entry, hidden)
    }
  }
  walk(table, false)
  return runs
}
function runAt(runs: readonly ColumnRun[], column: number): ColumnRun | undefined {
  let low = 0,
    high = runs.length
  while (low < high) {
    const middle = (low + high) >> 1
    if ((runs[middle]?.to ?? 0) < column) low = middle + 1
    else high = middle
  }
  return runs[low]
}
function scalar(item: Element): { readonly value: Scalar; readonly format?: string } {
  const a = item.attributes,
    type = a['office:value-type']
  if (type === 'date') return dateIn(a['office:date-value'] ?? '') ?? badOds('Invalid calendar date')
  if (type === 'boolean') {
    const value = a['office:boolean-value']
    if (value === 'true' || value === '1') return { value: true }
    if (value === 'false' || value === '0') return { value: false }
    badOds('Invalid boolean')
  }
  if (type === 'float' || type === 'currency' || type === 'percentage') {
    const text = a['office:value'] ?? '',
      value = Number(text)
    if (!Number.isFinite(value) || !signedNumber.test(text)) badOds('Invalid number')
    return type === 'percentage' ? { value, format: '0.00%' } : { value }
  }
  if (type === 'time') return { value: timeIn(a['office:time-value'] ?? ''), format: '[h]:mm:ss' }
  const lines = childrenOf(item, 'text:p')
  if (type === 'string' || (type === undefined && lines.length > 0)) {
    const written = a['office:string-value'],
      value = written === undefined || written === '' ? paragraphs(lines) : written
    if (value.length > 32767) badOds('Cell text is too long')
    const error = written === '' ? errorCodes.find((code) => code === value) : undefined
    return { value: error === undefined ? value : { error } }
  }
  if (type === undefined || type === 'void') return { value: null }
  return badOds('This cell data type cannot be imported')
}
function* rows(table: Element, isInside = false): Generator<{ readonly line: Element; readonly hidden: boolean }> {
  for (const entry of elementsOf(table)) {
    const hidden = isInside || isHidden(entry)
    if (entry.name === 'table:table-row') yield { line: entry, hidden }
    else if (['table:table-header-rows', 'table:table-rows', 'table:table-row-group'].includes(entry.name))
      yield* rows(entry, hidden)
  }
}
export function readOds(
  bytes: Uint8Array,
  title: string,
): { readonly book: Workbook; readonly notes: readonly string[] } {
  const { body, styles: written } = odsDocument(bytes),
    formats = new ReadFormats(written),
    lines = new ReadLines(written),
    tables = childrenOf(body, 'table:table'),
    book = emptyWorkbook(title)
  if (tables.length === 0 || tables.length > 256) badOds('Expected between 1 and 256 worksheets')
  const used = new Set<string>()
  const sheets = tables.map(({ attributes }, index) => {
    const name = attributes['table:name'] ?? ''
    if (sheetNameProblem(name) !== undefined || used.has(name.toLowerCase()))
      badOds('An invalid or repeated worksheet name prevents import')
    used.add(name.toLowerCase())
    return new Sheet(readSheetId('w_' + (index + 1)), name, emptyParts())
  })
  const isShown = (index: number) => lines.isShown(tables[index]?.attributes['table:style-name'])
  for (const [index, sheet] of sheets.entries())
    if (!isShown(index) && sheets.some((_, i) => isShown(i))) sheet.show('hidden')
  book.putSheets(sheets)
  book.putCalculation(readOdsCalculation(body, book.calculation))
  const first = sheets[0] ?? badOds('Missing first worksheet')
  const notes = new Set([
    'ODS conversion keeps cell data, supported formulas, the look of numbers, merged cells, hidden rows, columns and sheets, column widths and row heights. Other formatting, objects and scripts are omitted.',
  ])
  book.putNames(readOdsNames(body, { book, sheet: first }, (message) => notes.add(message)))
  const names = new Set(book.names.map((n) => n.name.toLowerCase()))
  const styles = new Map<string, number>()
  function styleFor(format: string | undefined): number {
    if (format === undefined) return 0
    const found = styles.get(format)
    if (found !== undefined) return found
    const made = book.numberOfStyle(Schema.decodeUnknownSync(CellStyle)({ ...plainStyle(), numberFormat: format }))
    styles.set(format, made)
    return made
  }
  const room = new OdsRoom()
  let left = mostCellsRead,
    characters = mostCharactersRead
  for (const [index, table] of tables.entries()) {
    const sheet = sheets[index] ?? badOds('Missing worksheet')
    const columns = columnRunsIn(table),
      layout = new OdsLayout(sheet, lines, room)
    layout.columns(columns)
    let row = 1
    const own = childrenOf(table, 'table:named-expressions').flatMap(elementsOf),
      reachable = names.difference(new Set(own.map((name) => name.attributes['table:name']?.toLowerCase())))
    if (own.length > 0) notes.add('Sheet-local names were omitted.')
    for (const { line, hidden } of rows(table)) {
      const height = count(line.attributes['table:number-rows-repeated'], mostRows - row + 1)
      const run = { from: row, to: row + height - 1, line: line.attributes['table:style-name'], hidden }
      if (layout.row(run) === 'shown') notes.add('More than 100,000 hidden rows in a row are shown.')
      let column = 1
      for (const cell of elementsOf(line)) {
        if (cell.name !== 'table:table-cell' && cell.name !== 'table:covered-table-cell') continue
        const width = count(cell.attributes['table:number-columns-repeated'], mostColumns - column + 1)
        const { value, format: usual } = scalar(cell),
          style =
            cell.attributes['table:style-name'] ??
            line.attributes['table:default-cell-style-name'] ??
            runAt(columns, column)?.style,
          format = formats.codeOf(style) ?? usual,
          written = cell.attributes['table:formula'],
          literal = written === undefined ? undefined : fromOpenError(written),
          expression = literal === undefined ? written : undefined,
          spans = matrixOf(cell)
        if (value !== null || expression !== undefined) {
          const area = height * width
          left -= area
          characters -= area * ((expression?.length ?? 0) + (typeof value === 'string' ? value.length : 0))
          if (left < 0 || characters < 0) badOds('The repeated data is too large to import')
          const formula =
            expression === undefined || spans === 'many'
              ? undefined
              : fromOpenFormula(expression, { book, sheet, row, column }, reachable, spans === 'one')
          if (expression !== undefined && formula === undefined) {
            if (value === null) badOds('An unsupported formula has no cached value')
            notes.add('Unsupported formulas were converted to cached values and will not update.')
          }
          const base: Cell = {
            typed: literal === undefined ? (formula === undefined ? value : null) : { error: literal },
            formula,
            rich: undefined,
            spilledFrom: undefined,
            style: styleFor(format),
            result:
              formula === undefined ? undefined : value === null ? { state: 'missing' } : { state: 'saved', value },
          }
          for (let r = 0; r < height; r++) {
            const key = sheet.rows.keyAt(row + r) ?? badOds('Invalid row')
            for (let c = 0; c < width; c++) {
              const at = sheet.columns.keyAt(column + c) ?? badOds('Invalid column')
              const next =
                formula === undefined || r + c === 0
                  ? base
                  : {
                      ...base,
                      formula: moveFormula(formula, { rows: r, columns: c }, { book, from: sheet, to: sheet }),
                      result: { state: 'missing' } as const,
                    }
              sheet.putCell(key, at, next)
            }
          }
        }
        layout.merge(cell, row, column)
        column += width
      }
      row += height
    }
    layout.finish()
    if (sheet.visibility !== 'visible' || layout.hides) notes.add(hiddenKept)
  }
  if (formats.missed) notes.add('Some number formats have no equal here and were left out.')
  return { book, notes: [...notes] }
}
