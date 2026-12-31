import { Schema } from 'effect'
import { SheetId } from '../model/ids.ts'
import { sheetNameProblem } from '../model/sheet-name.ts'
import { emptyParts } from '../model/sheet-parts.ts'
import { Calculation, legacyGeneration, Sheet, visibilities } from '../model/workbook.ts'
import { emptyWorkbook } from './empty-workbook.ts'
import { LegacyProtection, putBinaryStructure } from './binary-protection.ts'
import { LostFormulas } from './lost-formulas.ts'
import { mostCellsRead, mostCharactersRead } from './most-read.data.ts'
import { badXls, workbookStream } from './xls-container.ts'
import { LegacyLinks } from './xls-links.ts'
import { xlsCalculation } from './xls-calculation.ts'
import { Biff, records, texts, type Texts } from './xls-records.ts'
import { readLegacySheet } from './xls-sheet.ts'
import { LegacyStyles } from './xls-styles.ts'
const readSheetId = Schema.decodeUnknownSync(SheetId)

const mostLetters = 31,
  mostListed = 20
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
    styles = new LegacyStyles(),
    linked = new LegacyLinks(),
    said = new Set<string>(),
    protection = new LegacyProtection()
  let text: Texts = { values: [], runs: new Map() },
    country: number | undefined,
    engine: number | undefined,
    date1904 = false,
    precisionAsShown = false,
    after = 0
  for (const { type, body, chunks, end } of records(data, 0, 5)) {
    after = end
    protection.take(type, body)
    styles.take(type, body)
    linked.take(type, body)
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
      const sheet = new Sheet(readSheetId('w_' + (tabs.length + 1)), name, emptyParts())
      sheet.show(visibilities[body.byte(4)] ?? badXls('Invalid visibility.'))
      tabs.push({ sheet, start: body.long(0) })
    } else if (type === 0x22) date1904 = body.word(0) !== 0
    else if (type === 0xe) precisionAsShown = body.word(0) === 0
    else if (type === 0x8c) country = body.word(2)
    else if (type === 0x1c1 && body.word(0) === 0x1c1) engine = body.long(4)
    else if (type === 0xfc) text = texts(chunks, true)
  }
  if (!tabs.some((tab) => tab.sheet?.visibility === 'visible')) badXls('Missing visible worksheet.')
  const offsets = tabs.map((tab) => tab.start).toSorted((a, b) => a - b)
  const limits = new Map(offsets.map((at, i) => [at, offsets[i + 1] ?? data.bytes.length]))
  if (limits.size !== tabs.length || offsets.some((at) => at < after + 4)) badXls('Worksheet offsets overlap.')
  return { tabs, styles, linked, text, date1904, precisionAsShown, country, engine, limits, said, protection }
}
export function readXls(bytes: Uint8Array, title: string) {
  const data = new Biff(workbookStream(bytes)),
    { tabs, styles, linked, text, date1904, precisionAsShown, country, engine, limits, said, protection } =
      directory(data),
    book = emptyWorkbook(title, styles.normal, styles.theme.xml),
    lost = new LostFormulas(),
    notes = new Set([
      'An old Excel file (XLS) was converted. Its macros were not taken over and did not run.',
      ...said,
    ]),
    note = (one: string) => {
      notes.add(one)
    }
  const sheets = tabs.flatMap(({ sheet, start }, i) => (sheet === undefined ? [] : [{ sheet, start, number: i + 1 }])),
    others = tabs.length - sheets.length
  if (others > 0) note(others + (others === 1 ? ' chart or macro tab was' : ' chart or macro tabs were') + ' left out.')
  book.putSheets(sheets.map((t) => t.sheet))
  putBinaryStructure(book, protection.structure, note)
  const { definitions, builtIns, tables, omitted } = linked.names(book, tabs, lost.take)
  const listed = (names: readonly string[]): string =>
    names.slice(0, mostListed).join(', ') + (names.length > mostListed ? ` and ${names.length - mostListed} more` : '')
  for (const isOutside of [true, false]) {
    const names = omitted.filter((one) => one.isOutside === isOutside).map((one) => one.name)
    if (names.length > 0)
      note(
        (isOutside
          ? 'Names for cells of other workbooks were left out: '
          : 'Names whose meaning we cannot read were left out: ') +
          listed(names) +
          '.',
      )
  }
  book.putNames(definitions)
  const currencyRegion = country === 44 ? 'GB' : country === 1 ? 'US' : undefined
  if (country !== undefined && currencyRegion === undefined)
    note('DOLLAR uses US formatting because this workbook has an unsupported currency region.')
  book.putCalculation(
    Schema.decodeUnknownSync(Calculation)({
      ...book.calculation,
      date1904,
      precisionAsShown,
      ...xlsCalculation(data, sheets[0]?.start ?? 0),
      ...(currencyRegion === undefined ? {} : { currencyRegion }),
      ...(legacyGeneration(engine) === undefined ? {} : { legacyCalcId: engine }),
    }),
  )
  const byStyle = new Map<number, number>()
  function styleAt(index: number, isForLines = false) {
    const known = byStyle.get(index)
    if (known !== undefined) return known
    if (!styles.has(index) && isForLines) return 0
    if (!styles.hasFormatOf(index)) note('Unrecognized number formats were replaced by General.')
    const number = styles.isUsual(index) ? 0 : book.numberOfStyle(styles.at(index))
    byStyle.set(index, number)
    return number
  }
  let left = mostCellsRead,
    characters = mostCharactersRead
  const spend = (cells: number, letters: number) => {
    left -= cells
    characters -= letters
    if (left < 0 || characters < 0) badXls('The workbook data exceeds conversion limits.')
  }
  const omittedObjects = new Map<string, number>()
  for (const { sheet, start, number } of sheets) {
    const remarks = readLegacySheet({ sheet, start, limit: limits.get(start), number }, builtIns.get(sheet), {
      data,
      book,
      text,
      styles,
      styleAt,
      tables,
      spend,
      note,
    })
    for (const [[one, several], count] of remarks.omitted)
      omittedObjects.set(`${one}/${several}`, (omittedObjects.get(`${one}/${several}`) ?? 0) + count)
  }
  if (omittedObjects.size > 0)
    note(
      `Left out: ${[...omittedObjects].map(([name, count]) => `${count} ${name.split('/')[count === 1 ? 0 : 1] ?? ''}`).join(', ')}.`,
    )
  return { book, notes: [...notes, ...lost.notes()] }
}
