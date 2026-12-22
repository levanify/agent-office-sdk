import { isRefusal, UserText } from '@office/core'
import { loadFormula, readFormula, storeFormula, type Where } from '../calculator/formula-text.ts'
import { columnLetters, quotedSheet } from '../model/address.ts'
import type { DefinedName, SheetReader } from '../model/workbook.ts'
import { record, words, unicode } from './xls-binary.ts'
import { Biff } from './xls-records.ts'
import { xlsPoint } from './xls-tokens.ts'

export interface LegacyName {
  readonly name: string
  readonly tokens: Uint8Array
}
function absolute(row: number, column: number) {
  return '$' + columnLetters(column + 1) + '$' + (row + 1)
}
function namedArea(tokens: Uint8Array, sheets: readonly (string | undefined)[], where: Where) {
  const data = new Biff(tokens)
  const one = tokens.length === 7 && tokens[0] === 0x3a
  if (!one && !(tokens.length === 11 && tokens[0] === 0x3b)) return undefined
  const sheet = sheets[data.word(1)]
  if (sheet === undefined) return undefined
  const first = data.word(one ? 5 : 7),
    last = one ? first : data.word(9)
  if (first > 255 || last > 255) return undefined
  const text =
    quotedSheet(sheet) + '!' + absolute(data.word(3), first) + (one ? '' : ':' + absolute(data.word(5), last))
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
    const means = namedArea(entry.tokens, sheets, where)
    if (means === undefined) return undefined
    definitions.push({ name: UserText.parse(entry.name), hidden: false, means })
    return entry.name
  })
  return { names, definitions }
}
export function nameRecord(name: string, tokens: Uint8Array = new Uint8Array()) {
  return record(0x18, words(0, 256 * name.length, tokens.length, 0, 0, 0, 0), Uint8Array.of(1), unicode(name), tokens)
}
export function xlsNameTable(entries: readonly DefinedName[], sheets: readonly SheetReader[]) {
  const names: Uint8Array[] = [],
    fields = new Map<string, number>()
  const unique = new Set<string>(),
    duplicates = new Set<string>()
  for (const { name } of entries) {
    const key = name.toLowerCase()
    if (unique.has(key)) duplicates.add(key)
    unique.add(key)
  }
  for (const entry of entries) {
    if (fields.size >= 4096) break
    const key = entry.name.toLowerCase()
    if (entry.hidden || entry.sheet !== undefined || duplicates.has(key) || entry.name.length > 255) continue
    const [ref, ...rest] = loadFormula(entry.means).parts
    if (ref === undefined || typeof ref === 'string' || ref.sheet === undefined || rest.length > 0) continue
    const fixed = ref.fixed
    if (!fixed.fromRow || !fixed.fromColumn || (ref.shape === 'range' && (!fixed.toRow || !fixed.toColumn))) continue
    const target = sheets.find((sheet) => sheet.id === ref.sheet)
    if (target === undefined) continue
    const bytes = xlsPoint(ref, target, sheets, true)
    if (bytes === undefined) continue
    fields.set(key, fields.size + 1)
    names.push(nameRecord(entry.name, bytes))
  }
  return { names, fields }
}
