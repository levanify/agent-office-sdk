import { isRefusal, UserText } from '@office/core'
import { loadFormula, readFormula, storeFormula, type Where } from '../calculator/formula-text.ts'
import { columnLetters, quotedSheet } from '../model/address.ts'
import type { DefinedName, SheetReader, WorkbookReader } from '../model/workbook.ts'
import { record, words, unicode } from './xls-binary.ts'
import { Biff } from './xls-records.ts'
import { xlsFormula } from './xls-expression.ts'
import { formulaBytes, xlsPoint } from './xls-tokens.ts'

export interface LegacyName {
  readonly name: string
  readonly tokens: Uint8Array
}
function absolute(row: number, column: number) {
  return '$' + columnLetters(column + 1) + '$' + (row + 1)
}
function constant(tokens: Uint8Array, version: 8 | 12) {
  const data = new Biff(tokens)
  let depth = 0
  for (let i = 0; i < tokens.length;) {
    const token = data.byte(i++)
    if (token >= 3 && token <= 14) {
      if (depth < 2) return false
      depth--
    } else if (token >= 18 && token <= 21) {
      if (depth === 0) return false
    } else {
      depth++
      if (token === 0x17) {
        if (i + 2 > tokens.length) return false
        if (version === 8 && data.byte(i + 1) > 1) return false
        i += 2 + (version === 12 ? 2 * data.word(i) : data.byte(i) * (1 + data.byte(i + 1)))
      } else if (token === 0x1d && (tokens[i] ?? 2) <= 1) i++
      else if (token === 0x1e) i += 2
      else if (token === 0x1f) i += 8
      else return false
      if (i > tokens.length) return false
    }
  }
  return depth === 1
}
export function nameDefinition(
  tokens: Uint8Array,
  sheets: readonly (string | undefined)[],
  where: Where,
  version: 8 | 12,
) {
  if (!constant(tokens, version)) return namedArea(tokens, sheets, where, version)
  const formula = xlsFormula(tokens, where, {
    ...(version === 12 ? { version } : {}),
    names: [],
    sheets: [],
    shared: false,
    lost: () => undefined,
  })
  return formula === undefined ? undefined : storeFormula(formula)
}
function namedArea(tokens: Uint8Array, sheets: readonly (string | undefined)[], where: Where, version: 8 | 12) {
  const data = new Biff(tokens)
  const width = version === 12 ? 4 : 2
  const one = tokens.length === 5 + width && tokens[0] === 0x3a
  if (!one && !(tokens.length === 7 + width * 2 && tokens[0] === 0x3b)) return undefined
  const sheet = sheets[data.word(1)]
  if (sheet === undefined) return undefined
  const columnStart = 3 + width * (one ? 1 : 2)
  const first = data.word(columnStart),
    last = one ? first : data.word(columnStart + 2)
  const limit = version === 12 ? 16383 : 255
  const start = version === 12 ? data.long(3) : data.word(3)
  const end = one ? start : version === 12 ? data.long(7) : data.word(5)
  if (first > limit || last > limit || start > 1048575 || end > 1048575) return undefined
  const text = quotedSheet(sheet) + '!' + absolute(start, first) + (one ? '' : ':' + absolute(end, last))
  const formula = readFormula(text, where)
  if (isRefusal(formula)) return undefined
  return storeFormula({ ...formula, kind: 'plain' })
}
export function resolveXlsNames(
  records: readonly (LegacyName | undefined)[],
  sheets: readonly (string | undefined)[],
  where: Where,
) {
  const definitions: DefinedName[] = []
  const names = records.map((entry) => {
    if (entry === undefined || entry.tokens.length === 0) return entry?.name
    const means = nameDefinition(entry.tokens, sheets, where, 8)
    if (means === undefined) return undefined
    definitions.push({ name: UserText.parse(entry.name), hidden: false, means })
    return entry.name
  })
  return { names, definitions }
}
export function nameRecord(name: string, tokens: Uint8Array = new Uint8Array()) {
  return record(0x18, words(0, 256 * name.length, tokens.length, 0, 0, 0, 0), Uint8Array.of(1), unicode(name), tokens)
}
export function* eligibleNames(entries: readonly DefinedName[]) {
  const unique = new Set<string>(),
    duplicates = new Set<string>()
  for (const { name } of entries) {
    const key = name.toLowerCase()
    if (unique.has(key)) duplicates.add(key)
    unique.add(key)
  }
  for (const entry of entries) {
    const key = entry.name.toLowerCase()
    if (entry.hidden || entry.sheet !== undefined || duplicates.has(key) || entry.name.length > 255) continue
    yield entry
  }
}
function absoluteName(entry: DefinedName, sheets: readonly SheetReader[], version: 8 | 12) {
  const [ref, ...rest] = loadFormula(entry.means).parts
  if (ref === undefined || typeof ref === 'string' || ref.sheet === undefined || rest.length > 0) return undefined
  const fixed = ref.fixed
  if (!fixed.fromRow || !fixed.fromColumn || (ref.shape === 'range' && (!fixed.toRow || !fixed.toColumn)))
    return undefined
  const target = sheets.find((sheet) => sheet.id === ref.sheet)
  if (target === undefined) return undefined
  return xlsPoint(ref, target, sheets, 'reference', version === 12)
}
export function binaryNameTokens(
  entry: DefinedName,
  sheets: readonly SheetReader[],
  whole: boolean,
  book: WorkbookReader,
) {
  const ref = absoluteName(entry, sheets, 12),
    sheet = sheets[0]
  if (ref !== undefined || !whole || sheet === undefined) return ref
  const tokens = formulaBytes(loadFormula(entry.means), { book, sheet }, sheets, () => undefined, 12)
  return tokens !== undefined && constant(tokens, 12) ? tokens : undefined
}
export function xlsNameTable(entries: readonly DefinedName[], sheets: readonly SheetReader[]) {
  const names: Uint8Array[] = [],
    fields = new Map<string, number>()
  for (const entry of eligibleNames(entries)) {
    if (fields.size >= 4096) break
    const key = entry.name.toLowerCase()
    const bytes = absoluteName(entry, sheets, 8)
    if (bytes === undefined) continue
    fields.set(key, fields.size + 1)
    names.push(nameRecord(entry.name, bytes))
  }
  return { names, fields }
}
