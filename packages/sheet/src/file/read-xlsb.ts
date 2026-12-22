import { readBinaryNames } from './xlsb-names.ts'
import type { Biff } from './xls-records.ts'
import { OfficePackage, type Relation } from '@office/ooxml'
import { SheetId } from '../model/ids.ts'
import { sheetNameProblem } from '../model/sheet-name.ts'
import { emptyParts } from '../model/sheet-parts.ts'
import { CellStyle, plainStyle } from '../model/style.ts'
import { Calculation, legacyGeneration, Sheet, visibilities } from '../model/workbook.ts'
import { emptyWorkbook } from './empty-workbook.ts'
import { builtInFormats } from './number-formats.data.ts'
import { relationKinds } from './part-kinds.data.ts'
import { binaryRecords, binaryText, binaryType, invalidBinary } from './xlsb-records.ts'
import { readBinarySheet } from './xlsb-sheets.ts'

function contents(parts: OfficePackage, rel: Relation, kind: string) {
  if (rel.external || parts.contentType(rel.target) !== binaryType + kind)
    invalidBinary('Invalid ' + kind + ' relationship.')
  return parts.bytes(rel.target) ?? invalidBinary('Missing ' + kind + ' stream.')
}
function shared(data: Uint8Array | undefined) {
  const values: string[] = []
  if (data === undefined) return values
  let expected: number | undefined,
    remaining = 16000000
  for (const { type, body } of binaryRecords(data, 0x9f, 0xa0)) {
    if (type === 0x9f && expected === undefined) {
      expected = body.long(4)
      continue
    }
    if (type !== 0x13 || values.length >= 200000) invalidBinary('Invalid shared string record.')
    const text = binaryText(body, 1)
    remaining -= text.length
    if (remaining < 0) invalidBinary('Too much text.')
    values.push(text)
  }
  if (values.length !== expected) invalidBinary('Incomplete shared text.')
  return values
}
function styles(data: Uint8Array | undefined) {
  const formats = new Map(builtInFormats),
    styleIds: number[] = []
  let count: number | undefined
  if (data !== undefined)
    for (const { type, body } of binaryRecords(data, 0x116, 0x117)) {
      if (type === 0x2c) {
        const code = binaryText(body, 2)
        if (code.length > 255 || formats.size > 65535) invalidBinary('Invalid number format.')
        formats.set(body.word(0), code)
      } else if (type === 0x269) {
        if (count !== undefined || styleIds.length > 0) invalidBinary('Duplicate style table.')
        count = body.long(0)
        if (count > 65536) invalidBinary('Too many styles.')
      } else if (type === 0x2f && count !== undefined) {
        if (styleIds.length >= count) invalidBinary('Invalid style count.')
        styleIds.push(body.word(2))
      } else if (type === 0x26a) {
        if (styleIds.length !== count) invalidBinary('Incomplete style table.')
        count = undefined
      }
    }
  if (count !== undefined) invalidBinary('Missing style table end.')
  if (styleIds.length === 0) styleIds.push(0)
  return { formats, styleIds }
}
const extras: ReadonlySet<number> = new Set([
  0x25, 0x26, 0x80, 0x87, 0x88, 0x9a, 0x9b, 0x9e, 0x161, 0x162, 0x229, 0x817, 0xc00, 0xc01, 0x13e7, 0x13e8, 0x13e9,
])
function directory(data: Uint8Array, relations: readonly Relation[]) {
  const entries: Biff[] = []
  const tabs: { readonly sheet: Sheet; readonly relation: Relation }[] = []
  const used = new Set<string>(),
    targets = new Set<string>(),
    numbers = new Set<number>(),
    byId = new Map(relations.map((r) => [r.id, r]))
  if (byId.size !== relations.length) invalidBinary('Duplicate relationship.')
  let date1904 = false,
    engine: number | undefined,
    state: 'before' | 'sheets' | 'after' = 'before'
  const local: boolean[] = [],
    links: { readonly source: number; readonly first: number; readonly last: number }[] = []
  for (const { type, body } of binaryRecords(data, 0x83, 0x84)) {
    if (type === 0x8f && state === 'before') state = 'sheets'
    else if (type === 0x90 && state === 'sheets') state = 'after'
    else if (type === 0x9c && state === 'sheets') {
      const offset = body.long(4) === 0 ? 12 : 8
      const number = body.long(offset - 4)
      if (number === 0 || numbers.has(number)) invalidBinary('Invalid worksheet identifier.')
      numbers.add(number)
      const id = binaryText(body, offset),
        name = binaryText(body, offset + 4 + 2 * id.length)
      if (offset + 8 + 2 * (id.length + name.length) !== body.bytes.length)
        invalidBinary('Invalid worksheet declaration.')
      if (sheetNameProblem(name) !== undefined || used.has(name.toLowerCase()))
        invalidBinary('Invalid or duplicate worksheet name.')
      used.add(name.toLowerCase())
      if (tabs.length >= 256) invalidBinary('Too many worksheets.')
      const relation = byId.get(id)
      if (relation === undefined || relation.type !== relationKinds.worksheet || targets.has(relation.target))
        return invalidBinary('Invalid worksheet relationship.')
      targets.add(relation.target)
      const sheet = new Sheet(SheetId.parse('w_' + (tabs.length + 1)), name, emptyParts())
      sheet.show(visibilities[body.long(0)] ?? invalidBinary('Invalid sheet visibility.'))
      tabs.push({ sheet, relation })
    } else if (type === 0x99) date1904 = (body.long(0) & 1) !== 0
    else if (type === 0x9d) engine = body.long(0)
    else if (type === 0x27) {
      if (entries.length >= 65536) invalidBinary('Too many names.')
      entries.push(body)
    } else if (type === 0x216) {
      if (body.bytes.length !== 6 || body.long(2) !== 0) invalidBinary('Protected workbooks cannot be converted.')
    } else if ([0x163, 0x165, 0x166].includes(type)) local.push(type === 0x165)
    else if (type === 0x16a) {
      const n = body.long(0)
      if (n + links.length > 65536 || body.bytes.length !== 4 + 12 * n) invalidBinary('Invalid sheet links.')
      for (let i = 0; i < n; i++)
        links.push({ source: body.long(4 + i * 12), first: body.long(8 + i * 12), last: body.long(12 + i * 12) })
    } else if (!extras.has(type)) invalidBinary('Unsupported workbook record 0x' + type.toString(16) + '.')
  }
  if (state !== 'after' || !tabs.some((tab) => tab.sheet.visibility === 'visible'))
    invalidBinary('Incomplete workbook.')
  const sheets = links.map((link) =>
    local[link.source] && link.first === link.last ? tabs[link.first]?.sheet.name : undefined,
  )
  return { tabs, sheets, date1904, engine, entries }
}
export function readXlsb(bytes: Uint8Array, title: string) {
  const parts = OfficePackage.open(bytes)
  const root = parts.relations('').filter((r) => r.type === relationKinds.workbook)
  if (root.length !== 1 || root[0] === undefined) return invalidBinary('Missing workbook relationship.')
  const data = contents(parts, root[0], 'sheet.binary.macroEnabled.main')
  const relations = parts.relations(root[0].target)
  function optional(name: 'sharedStrings' | 'styles') {
    const found = relations.filter((r) => r.type === relationKinds[name])
    if (found.length > 1) invalidBinary('Duplicate ' + name + '.')
    return found[0] === undefined ? undefined : contents(parts, found[0], name)
  }
  const notes = new Set([
    'XLSB conversion keeps values, number formats and supported formulas. Other formatting, layout, objects and scripts are omitted.',
  ])
  const { tabs, sheets, date1904, engine, entries } = directory(data, relations)
  const strings = shared(optional('sharedStrings'))
  const { formats, styleIds } = styles(optional('styles'))
  const book = emptyWorkbook(title)
  book.putSheets(tabs.map((tab) => tab.sheet))
  const { names, definitions } = readBinaryNames(entries, sheets, {
    book,
    sheet: book.sheets[0] ?? invalidBinary('Missing worksheet.'),
  })
  if (names.includes(undefined)) notes.add('Unsupported, hidden or ambiguous names were omitted.')
  book.putNames(definitions)
  book.putCalculation(
    Calculation.parse({
      ...book.calculation,
      date1904,
      ...(legacyGeneration(engine) === undefined ? {} : { legacyCalcId: engine }),
    }),
  )
  const ids = new Map<number, number>()
  function styleAt(index: number) {
    const id = styleIds[index] ?? invalidBinary('Unknown cell style.')
    const previous = ids.get(id)
    if (previous !== undefined) return previous
    const format = formats.get(id)
    if (format === undefined) notes.add('Unknown number formats were replaced by General.')
    const result =
      format === undefined || format === 'General'
        ? 0
        : book.numberOfStyle(CellStyle.parse({ ...plainStyle(), numberFormat: format }))
    ids.set(id, result)
    return result
  }
  function lost(reason: string): undefined {
    notes.add(
      notes.size >= 16
        ? 'Other unsupported formulas were also converted to cached values.'
        : 'Unsupported XLSB ' + reason + ' was converted to a cached value and will not update.',
    )
  }
  let left = 200000,
    characters = 16000000
  function spend(length: number) {
    characters -= length
    if (--left < 0 || characters < 0) invalidBinary('The workbook data exceeds conversion limits.')
  }
  for (const { sheet, relation } of tabs)
    readBinarySheet(contents(parts, relation, 'worksheet'), sheet, {
      book,
      strings,
      sheets,
      names,
      styleAt,
      lost,
      spend,
    })
  return { book, notes: [...notes] }
}
