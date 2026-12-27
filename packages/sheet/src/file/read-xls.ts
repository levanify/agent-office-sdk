import type { Formula, Scalar } from '../model/cell.ts'
import { whyBadName } from '../model/defined-name.ts'
import { SheetId } from '../model/ids.ts'
import { sheetNameProblem } from '../model/sheet-name.ts'
import { emptyParts } from '../model/sheet-parts.ts'
import { CellStyle, plainStyle } from '../model/style.ts'
import { Calculation, legacyGeneration, Sheet, visibilities } from '../model/workbook.ts'
import { emptyWorkbook } from './empty-workbook.ts'
import { builtInFormats } from './number-formats.data.ts'
import { LegacyProtection, putBinaryStructure } from './binary-protection.ts'
import { mostCellsRead, mostCharactersRead } from './most-read.data.ts'
import { badXls, workbookStream } from './xls-container.ts'
import { resolveXlsNames, type LegacyName } from './xls-names.ts'
import { worksheetLayout } from './xls-layout.ts'
import { xlsCalculation } from './xls-calculation.ts'
import { xlsFormula } from './xls-expression.ts'
import { xlsErrors } from './xls-formulas.data.ts'
import { Biff, compact, formulaRecords, records, strings } from './xls-records.ts'

function special(kind: number, code: number): Scalar {
  if (kind === 1 && code <= 1) return code === 1
  if (kind === 2) return { error: xlsErrors.get(code) ?? badXls('Unknown error code.') }
  if (kind === 3) return ''
  return badXls('Unsupported cached value.')
}
const mostLetters = 31
function shortName(name: string, used: ReadonlySet<string>): string {
  for (let i = 1; ; i++) {
    const end = i === 1 ? '' : `~${i}`,
      short = name.slice(0, mostLetters - end.length) + end
    if (!used.has(short.toLowerCase())) return short
  }
}
function directory(data: Biff) {
  const tabs: { readonly sheet: Sheet | undefined; readonly start: number }[] = []
  const used = new Set<string>(),
    entries: (LegacyName | undefined)[] = [],
    seen = new Set<string>(),
    duplicates = new Set<string>()
  const internal: boolean[] = [],
    links: { readonly source: number; readonly first: number; readonly last: number }[] = []
  const formats = new Map(builtInFormats),
    styles: { readonly format: number; readonly isLocked: boolean; readonly isHidden: boolean }[] = [],
    said = new Set<string>(),
    protection = new LegacyProtection()
  let text: readonly string[] = [],
    country: number | undefined,
    engine: number | undefined,
    date1904 = false,
    precisionAsShown = false,
    after = 0
  for (const { type, body, chunks, end } of records(data, 0, 5)) {
    after = end
    protection.take(type, body)
    if (type === 0x85) {
      if (tabs.length >= 256) badXls('Too many worksheets.')
      if (![0, 1, 2, 6].includes(body.byte(5))) badXls('Unknown kind of worksheet.')
      if (body.byte(5) !== 0) {
        tabs.push({ sheet: undefined, start: body.long(0) })
        continue
      }
      const full = body.text(8, body.byte(6), (body.byte(7) & 1) !== 0),
        name = full.length > mostLetters ? shortName(full, used) : full
      if (name !== full) said.add('Sheet names over 31 characters were shortened.')
      if (!name.isWellFormed() || sheetNameProblem(name) !== undefined || used.has(name.toLowerCase()))
        badXls('Invalid or duplicate sheet name.')
      used.add(name.toLowerCase())
      const sheet = new Sheet(SheetId.parse('w_' + (tabs.length + 1)), name, emptyParts())
      sheet.show(visibilities[body.byte(4)] ?? badXls('Invalid visibility.'))
      tabs.push({ sheet, start: body.long(0) })
    } else if (type === 0x22) date1904 = body.word(0) !== 0
    else if (type === 0xe) precisionAsShown = body.word(0) === 0
    else if (type === 0x8c) country = body.word(2)
    else if (type === 0x1c1 && body.word(0) === 0x1c1) engine = body.long(4)
    else if (type === 0xfc) text = strings(chunks, true)
    else if (type === 0x41e) {
      const wide = (body.byte(4) & 1) !== 0,
        length = body.word(2)
      if (5 + length * (wide ? 2 : 1) > body.bytes.length) continue
      const format = body.text(5, length, wide)
      if (!format.isWellFormed() || format.length > 255) badXls('Invalid number format.')
      formats.set(body.word(0), format)
    } else if (type === 0xe0) {
      if (styles.length >= 4096) badXls('Too many cell styles.')
      styles.push({ format: body.word(2), isLocked: (body.word(4) & 1) !== 0, isHidden: (body.word(4) & 2) !== 0 })
    } else if (type === 0x1ae) internal.push(body.bytes.length === 4 && body.word(2) === 0x401)
    else if (type === 0x17) {
      for (let i = 0; i < body.word(0); i++) {
        const at = 2 + i * 6
        if (links.length >= 65536) badXls('Too many sheet references.')
        links.push({ source: body.word(at), first: body.word(at + 2), last: body.word(at + 4) })
      }
    } else if (type === 0x18) {
      if (entries.length >= 65536) badXls('Too many defined names.')
      const name = body.text(15, body.byte(3), (body.byte(14) & 1) !== 0),
        key = name.toLowerCase()
      if (seen.has(key)) duplicates.add(key)
      seen.add(key)
      const start = 15 + name.length * ((body.byte(14) & 1) !== 0 ? 2 : 1)
      const endOfName = start + body.word(4)
      if (endOfName > body.bytes.length) badXls('Incomplete defined name.')
      if (body.word(0) === 0 && body.word(8) === 0 && whyBadName(name) === undefined)
        entries.push({ name, tokens: body.bytes.subarray(start, endOfName) })
      else entries.push(undefined)
    }
  }
  if (!tabs.some((tab) => tab.sheet?.visibility === 'visible')) badXls('Missing visible worksheet.')
  const offsets = tabs.map((tab) => tab.start).toSorted((a, b) => a - b)
  const limits = new Map(offsets.map((at, i) => [at, offsets[i + 1] ?? data.bytes.length]))
  if (limits.size !== tabs.length || offsets.some((at) => at < after + 4)) badXls('Worksheet offsets overlap.')
  const sheets = links.map(({ source, first, last }) =>
    internal[source] === true && first === last ? tabs[first]?.sheet?.name : undefined,
  )
  return {
    tabs: tabs.flatMap(({ sheet, start }) => (sheet === undefined ? [] : [{ sheet, start }])),
    omitted: tabs.filter((tab) => tab.sheet === undefined).length,
    precisionAsShown,
    entries: entries.map((n) => (n !== undefined && !duplicates.has(n.name.toLowerCase()) ? n : undefined)),
    styles,
    formats,
    text,
    date1904,
    country,
    engine,
    limits,
    sheets,
    structure: protection.structure,
    said,
  }
}
export function readXls(bytes: Uint8Array, title: string) {
  const data = new Biff(workbookStream(bytes)),
    book = emptyWorkbook(title)
  const notes = new Set([
    'XLS conversion keeps values, number formats, row heights, column widths, groups and supported formulas. Other formatting, objects and scripts are omitted.',
  ])
  const {
    tabs,
    omitted,
    entries,
    sheets,
    styles,
    formats,
    text,
    date1904,
    precisionAsShown,
    country,
    engine,
    limits,
    structure,
    said,
  } = directory(data)
  for (const one of said) notes.add(one)
  if (omitted > 0)
    notes.add(omitted + (omitted === 1 ? ' chart or macro tab was omitted.' : ' chart or macro tabs were omitted.'))
  book.putSheets(tabs.map((t) => t.sheet))
  putBinaryStructure(book, structure, (text) => notes.add(text))
  const first = book.sheets[0] ?? badXls('Missing worksheet.')
  const { names, definitions } = resolveXlsNames(entries, sheets, { book, sheet: first })
  if (names.includes(undefined)) notes.add('Unsupported, hidden or ambiguous defined names were omitted.')
  book.putNames(definitions)
  const currencyRegion = country === 44 ? 'GB' : country === 1 ? 'US' : undefined
  if (country !== undefined && currencyRegion === undefined)
    notes.add('DOLLAR uses US formatting because this workbook has an unsupported currency region.')
  book.putCalculation(
    Calculation.parse({
      ...book.calculation,
      date1904,
      precisionAsShown,
      ...xlsCalculation(data, tabs[0]?.start ?? 0),
      ...(currencyRegion === undefined ? {} : { currencyRegion }),
      ...(legacyGeneration(engine) === undefined ? {} : { legacyCalcId: engine }),
    }),
  )
  const byStyle = new Map<number, number>()
  function styleAt(index: number) {
    const previous = byStyle.get(index)
    if (previous !== undefined) return previous
    const { format: id, isLocked, isHidden } = styles[index] ?? badXls('Unknown cell style.'),
      format = formats.get(id)
    if (format === undefined) notes.add('Unrecognized number formats were replaced by General.')
    const style = book.numberOfStyle(
      CellStyle.parse({
        ...plainStyle(),
        numberFormat: format === undefined || format === '' ? 'General' : format,
        locked: isLocked,
        hidden: isHidden,
      }),
    )
    byStyle.set(index, style)
    return style
  }
  function lost(reason: string): undefined {
    if (notes.size >= 16) notes.add('Other unsupported formulas were also converted to cached values.')
    else notes.add('Unsupported XLS ' + reason + ' was converted to a cached value and will not update.')
  }
  let left = mostCellsRead,
    characters = mostCharactersRead
  for (const { sheet, start } of tabs) {
    const sharedAt = worksheetLayout(data, start, limits.get(start), sheet, (text) => notes.add(text))
    let pending:
      | { readonly row: number; readonly column: number; readonly style: number; readonly formula: Formula | undefined }
      | undefined
    function put(row: number, column: number, style: number, typed: Scalar, formula?: Formula) {
      characters -= typeof typed === 'string' ? typed.length : 0
      if (--left < 0 || characters < 0) badXls('The workbook data exceeds conversion limits.')
      if (column > 255) badXls('A cell is outside the legacy grid.')
      const r = sheet.rows.keyAt(row + 1) ?? badXls('Invalid row.'),
        c = sheet.columns.keyAt(column + 1) ?? badXls('Invalid column.')
      if (sheet.cell(r, c) !== undefined) badXls('Duplicate cell.')
      sheet.putCell(r, c, {
        style: styleAt(style),
        typed: formula === undefined ? typed : null,
        formula,
        result: formula === undefined ? undefined : { state: 'saved', value: typed },
        rich: undefined,
        spilledFrom: undefined,
      })
    }
    for (const { type, body, chunks } of records(data, start, 16, limits.get(start))) {
      if (pending !== undefined) {
        if (type !== 0x207) {
          if ([0x221, 0x4bc, 0x236].includes(type)) continue
          badXls('Missing formula text answer.')
        }
        put(
          pending.row,
          pending.column,
          pending.style,
          strings(chunks, false)[0] ?? badXls('Missing cached answer.'),
          pending.formula,
        )
        pending = undefined
        continue
      }
      if (![0x203, 0x204, 0x205, 0x27e, 0xbd, 0xfd].includes(type) && !formulaRecords.has(type)) continue
      const row = body.word(0),
        column = body.word(2),
        style = body.word(4)
      if (type === 0x203) put(row, column, style, body.answer(6))
      else if (type === 0x27e) put(row, column, style, compact(body.long(6)))
      else if (type === 0xbd) {
        const last = body.word(body.bytes.length - 2)
        if (last < column || body.bytes.length !== 6 + 6 * (last - column + 1)) badXls('Invalid compact number run.')
        for (let c = column; c <= last; c++) {
          const at = 4 + 6 * (c - column)
          put(row, c, body.word(at), compact(body.long(at + 2)))
        }
      } else if (type === 0xfd) put(row, column, style, text[body.long(6)] ?? badXls('Missing shared string.'))
      else if (type === 0x204) put(row, column, style, body.text(9, body.word(6), (body.byte(8) & 1) !== 0))
      else if (type === 0x205) {
        if (body.byte(7) > 1) badXls('Invalid boolean or error record.')
        put(row, column, style, special(1 + body.byte(7), body.byte(6)))
      } else {
        const length = body.word(20)
        if (length === 0 || length + 22 > body.bytes.length) badXls('Truncated cell formula.')
        const shared = sharedAt(body, row, column)
        const tokens = shared ?? body.bytes.subarray(22, 22 + length)
        characters -= tokens.length
        const formula = xlsFormula(
          tokens,
          { book, sheet, row: row + 1, column: column + 1 },
          { names, sheets, lost, shared: shared !== undefined },
        )
        if (body.word(12) !== 65535) put(row, column, style, body.answer(6), formula)
        else if (body.byte(6) === 0) pending = { row, column, style, formula }
        else put(row, column, style, special(body.byte(6), body.byte(8)), formula)
      }
    }
    if (pending !== undefined) badXls('Missing final cached value.')
  }
  return { book, notes: [...notes] }
}
