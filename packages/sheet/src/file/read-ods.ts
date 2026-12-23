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
import { fromOpenFormula, readOdsNames } from './ods-formulas.ts'
import { badOds, odsBody } from './ods-package.ts'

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
    if (!Number.isFinite(value) || !/^[-+]?(?:\d+\.?\d*|\.\d+)(?:[eE][+-]?\d+)?$/.test(text)) badOds('Invalid number')
    return type === 'percentage' ? { value, format: '0.00%' } : { value }
  }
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
function* rows(table: Element): Generator<Element> {
  for (const entry of elementsOf(table)) {
    if (entry.name === 'table:table-row') yield entry
    else if (['table:table-header-rows', 'table:table-rows', 'table:table-row-group'].includes(entry.name))
      yield* rows(entry)
  }
}
export function readOds(
  bytes: Uint8Array,
  title: string,
): { readonly book: Workbook; readonly notes: readonly string[] } {
  const body = odsBody(bytes),
    tables = childrenOf(body, 'table:table'),
    book = emptyWorkbook(title)
  if (tables.length === 0 || tables.length > 256) badOds('Expected between 1 and 256 worksheets')
  const used = new Set<string>()
  const sheets = tables.map(({ attributes }, index) => {
    const name = attributes['table:name'] ?? ''
    if (sheetNameProblem(name) !== undefined || used.has(name.toLowerCase()))
      badOds('An invalid or repeated worksheet name prevents import')
    used.add(name.toLowerCase())
    return new Sheet(SheetId.parse('w_' + (index + 1)), name, emptyParts())
  })
  book.putSheets(sheets)
  const first = sheets[0] ?? badOds('Missing first worksheet')
  const notes = new Set([
    'ODS conversion keeps cell data and supported formulas. Presentation, objects, scripts and advanced formatting are omitted.',
  ])
  book.putNames(readOdsNames(body, { book, sheet: first }, (message) => notes.add(message)))
  const names = new Set(book.names.map((n) => n.name.toLowerCase()))
  const styles = new Map<string, number>()
  function styleFor(format: string | undefined): number {
    if (format === undefined) return 0
    const found = styles.get(format)
    if (found !== undefined) return found
    const made = book.numberOfStyle(CellStyle.parse({ ...plainStyle(), numberFormat: format }))
    styles.set(format, made)
    return made
  }
  let left = 200_000,
    characters = 16_000_000
  for (const [index, table] of tables.entries()) {
    const sheet = sheets[index] ?? badOds('Missing worksheet')
    let row = 1
    if (childrenOf(table, 'table:named-expressions').length > 0) notes.add('Sheet-local names were omitted.')
    for (const line of rows(table)) {
      const height = count(line.attributes['table:number-rows-repeated'], mostRows - row + 1)
      let column = 1
      for (const cell of elementsOf(line)) {
        if (cell.name !== 'table:table-cell' && cell.name !== 'table:covered-table-cell') continue
        const width = count(cell.attributes['table:number-columns-repeated'], mostColumns - column + 1)
        const { value, format } = scalar(cell),
          expression = cell.attributes['table:formula']
        if (value !== null || expression !== undefined) {
          const area = height * width
          left -= area
          characters -= area * ((expression?.length ?? 0) + (typeof value === 'string' ? value.length : 0))
          if (left < 0 || characters < 0) badOds('The repeated data is too large to import')
          const formula =
            expression === undefined ? undefined : fromOpenFormula(expression, { book, sheet, row, column }, names)
          if (expression !== undefined && formula === undefined) {
            if (value === null) badOds('An unsupported formula has no cached value')
            notes.add('Unsupported formulas were converted to cached values and will not update.')
          }
          const base: Cell = {
            typed: formula === undefined ? value : null,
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
        column += width
      }
      row += height
    }
  }
  return { book, notes: [...notes] }
}
