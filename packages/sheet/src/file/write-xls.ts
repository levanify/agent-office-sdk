import { isRefusal, refuse, type Refusal } from '@office/core'
import type { Where } from '../calculator/formula-text.ts'
import { shownValue, type Cell, type Scalar } from '../model/cell.ts'
import { pivotsOn } from '../model/pivot-status.ts'
import type { SheetReader, WorkbookReader } from '../model/workbook.ts'
import { builtInFormats } from './number-formats.data.ts'
import type { Left } from './office-file.ts'
import { whatLeaves, type Copy } from './what-leaves.ts'
import { compoundFile, joinXls, long, numberBytes, record, stringRecords, unicode, words } from './xls-binary.ts'
import { xlsNameTable, nameRecord } from './xls-names.ts'
import { errorByte, formulaBytes } from './xls-tokens.ts'

interface Positioned {
  readonly row: number
  readonly column: number
  readonly cell: Cell
}
function preflight(book: WorkbookReader, sheets: readonly SheetReader[]) {
  if (sheets.length === 0 || sheets.length > 256)
    return refuse('too_large', 'An XLS file takes between 1 and 256 worksheets')
  if (
    book.structure !== undefined ||
    book.sheets.some(
      (sheet) =>
        sheet.parts.protection !== null ||
        (sheet.parts.rangePolicies?.length ?? 0) > 0 ||
        sheet.visibility !== 'visible' ||
        [...sheet.rowSizes.values(), ...sheet.columnSizes.values()].some((size) => size.hidden),
    )
  )
    return refuse('unsupported', 'XLS conversion cannot preserve hidden data or access protections')
  const styles = new Set<number>()
  const tabs: Positioned[][] = []
  let left = 200000,
    characters = 12000000
  for (const sheet of sheets) {
    const cells: Positioned[] = []
    for (const [rk, rowCells] of sheet.filledRows) {
      const row = sheet.rows.positionOf(rk)
      if (row === undefined) continue
      if (row > 65536) return refuse('too_large', 'XLS supports at most 65,536 rows')
      for (const [ck, cell] of rowCells) {
        const column = sheet.columns.positionOf(ck)
        if (column === undefined) continue
        if (column > 256) return refuse('too_large', 'XLS supports at most 256 columns')
        styles.add(cell.style)
        if (styles.size > 4000) return refuse('too_large', 'XLS supports at most 4,000 used cell styles')
        const value = shownValue(cell)
        if (typeof value === 'string') {
          if (value.length > 32767) return refuse('too_large', 'XLS supports at most 32,767 characters per cell')
          characters -= value.length
        }
        if (--left < 0 || characters < 0) return refuse('too_large', 'The workbook exceeds the XLS conversion limit')
        cells.push({ row, column, cell })
      }
    }
    tabs.push(cells.sort((a, b) => (a.row === b.row ? a.column - b.column : a.row - b.row)))
  }
  return { tabs }
}
const opening = (kind: number) => record(0x809, words(0x600, kind, 0xdbb, 1997, 0x41, 0, 6, 0))
const sheetLabel = (offset: number, name: string) =>
  record(0x85, long(offset), words(0), Uint8Array.of(name.length, 1), unicode(name))
const shortText = (s: string) => joinXls([Uint8Array.of(s.length, 1), unicode(s)])
function styleRecords(formats: readonly string[]) {
  const custom: Uint8Array[] = [],
    xfs: Uint8Array[] = []
  const codes = new Map([...builtInFormats].map(([id, format]) => [format, id]))
  for (let i = 0; i < 15; i++) xfs.push(record(0xe0, words(0, 0, 0xfff5, 0x20, 0, 0, 0, 0, 0, 0x20c0)))
  for (const format of formats) {
    let index = codes.get(format)
    if (index === undefined) {
      index = 164 + custom.length
      custom.push(record(0x41e, words(index, format.length), Uint8Array.of(1), unicode(format)))
    }
    xfs.push(record(0xe0, words(0, index, 1, 0x20, 0xfc00, 0, 0, 0, 0, 0x20c0)))
  }
  return [...custom, ...xfs, record(0x293, words(0x8000, 0xff00))]
}
function valueRecord(at: Uint8Array, value: Scalar, formula: Uint8Array | undefined, shared: (text: string) => number) {
  if (value === null) return record(0x201, at)
  const error = typeof value === 'object' ? errorByte(value.error) : undefined
  if (formula === undefined) {
    if (typeof value === 'string') return record(0xfd, at, long(shared(value)))
    if (typeof value === 'number') return record(0x203, at, numberBytes(value))
    return record(0x205, at, Uint8Array.of(error ?? Number(value), Number(error !== undefined)))
  }
  const result =
    typeof value === 'number'
      ? numberBytes(value)
      : typeof value === 'string'
        ? words(0, 0, 0, 65535)
        : words(error === undefined ? 1 : 2, error ?? Number(value), 0, 65535)
  const body = record(6, at, result, words(0, 0, 0, formula.length), formula)
  return typeof value === 'string' ? joinXls([body, stringRecords([value])]) : body
}
function globalRecords(
  sheets: readonly SheetReader[],
  formats: readonly string[],
  settings: WorkbookReader['calculation'],
) {
  return [
    opening(5),
    record(0x42, words(1200)),
    record(0x3d, words(0, 0, 16000, 10000, 0x38, 0, 0, 1, 600)),
    record(0x22, words(Number(settings.date1904))),
    ...(settings.legacyCalcId === undefined ? [] : [record(0x1c1, words(0x1c1, 0), long(settings.legacyCalcId))]),
    record(0xe, words(1)),
    record(0x31, words(200, 0, 0x7fff, 400, 0, 0, 0), shortText('Arial')),
    ...styleRecords(formats),
    record(0x1ae, words(sheets.length, 0x401)),
    record(0x17, words(sheets.length), ...sheets.map((_, index) => words(0, index, index))),
  ]
}
export function leaveAsXls(book: WorkbookReader, copy: Copy, place?: string): Left | Refusal {
  if (copy === 'refresh') return refuse('invalid', 'An XLS file cannot be a copy to refresh')
  const selected = place === undefined ? undefined : book.sheetNamed(place)
  if (place !== undefined && selected === undefined)
    return refuse('invalid', 'Choose a worksheet by name or omit place for the whole XLS file')
  const sheets = selected === undefined ? book.sheets : [selected]
  const checked = preflight(book, sheets)
  if (isRefusal(checked)) return checked
  const leaving = whatLeaves(book, copy)
  if (
    leaving.notCurrent.length > 0 ||
    book.sheets.some((sheet) => pivotsOn(book, sheet).some((p) => p.state !== 'current'))
  )
    return refuse('unconfirmed', 'Refresh out-of-date values before exporting XLS')
  const notes = new Set([
    'XLS conversion keeps values, number formats and supported formulas. Other formatting, layout and objects are omitted.',
  ])
  const formats = new Map([['General', 15]]),
    strings = new Map<string, number>()
  let count = 0,
    budget = 30000000
  function shared(text: string) {
    count++
    const index = strings.get(text) ?? strings.size
    strings.set(text, index)
    return index
  }
  const defined = new Set(book.names.map((n) => n.name.toLowerCase()))
  const { fields, names } = xlsNameTable(copy === 'full' ? book.names : [], sheets)
  if (copy !== 'numbers' && names.length < book.names.length)
    notes.add('Only visible workbook names for included absolute cell ranges were converted.')
  function encoded(formula: NonNullable<Cell['formula']>, where: Where) {
    const extra = new Map<string, string>()
    const tokens = formulaBytes(formula, where, sheets, (name) => {
      const key = name.toLowerCase()
      const existing = fields.get(key)
      if (existing !== undefined) return existing
      if (defined.has(key)) return undefined
      if (!extra.has(key)) extra.set(key, name)
      if (fields.size + extra.size > 4096) return undefined
      return fields.size + [...extra.keys()].indexOf(key) + 1
    })
    if (tokens === undefined) return undefined
    for (const [key, name] of extra) {
      fields.set(key, fields.size + 1)
      names.push(nameRecord(name))
    }
    return tokens
  }
  const pages: Uint8Array[] = []
  for (const [index, sheet] of sheets.entries()) {
    const records: Uint8Array[] = []
    let height = 0,
      width = 0
    for (const { row, column, cell: source } of checked.tabs[index] ?? []) {
      const cell = leaving.cell(sheet.id, row, column, source)
      let value = shownValue(cell)
      if (value === null && cell.formula !== undefined)
        return refuse('unconfirmed', 'Calculate formulas before exporting XLS')
      let tokens = cell.formula === undefined ? undefined : encoded(cell.formula, { book, sheet, row, column })
      if (value !== null && typeof value === 'object' && errorByte(value.error) === undefined) {
        value = value.error
        tokens = undefined
        notes.add('Modern errors were converted to their error text.')
      }
      if (copy !== 'numbers' && source.formula !== undefined && tokens === undefined)
        notes.add(
          'Unsupported formulas and links outside the selection were converted to cached values and will not update.',
        )
      const format = book.style(cell.style).numberFormat
      if (format.length > 255) return refuse('too_large', 'An XLS number format must fit in 255 characters')
      const style = formats.get(format) ?? 15 + formats.size
      formats.set(format, style)
      const bytes = valueRecord(words(row - 1, column - 1, style), value, tokens, shared)
      budget -= bytes.length
      if (budget < 0) return refuse('too_large', 'XLS cell records exceed the conversion limit')
      records.push(bytes)
      height = Math.max(height, row)
      width = Math.max(width, column)
    }
    pages.push(
      joinXls([
        opening(16),
        record(0x200, long(0), long(height), words(0, width, 0)),
        ...records,
        record(0x23e, words(index === 0 ? 0x6b6 : 0xb6, 0, 0, 0x40, 0, 0, 0, 0, 0)),
        record(10),
      ]),
    )
  }
  const labels = sheets.map((sheet) => sheetLabel(0, sheet.name))
  const head = joinXls(globalRecords(sheets, [...formats.keys()], book.calculation))
  const country = book.calculation.currencyRegion === 'GB' ? 44 : 1
  const tail = joinXls([
    record(0x8c, words(1, country)),
    ...names,
    stringRecords([...strings.keys()], count),
    record(10),
  ])
  let offset = head.length + tail.length + labels.reduce((size, item) => size + item.length, 0)
  for (const [i, label] of labels.entries()) {
    label.set(long(offset), 4)
    offset += pages[i]?.length ?? 0
  }
  if (offset > 32000000) return refuse('too_large', 'XLS output exceeds the conversion limit')
  const bytes = compoundFile(joinXls([head, ...labels, tail, ...pages]))
  return { notes: [...notes], bytes, ending: 'xls', type: 'application/vnd.ms-excel', notCurrent: [] }
}
