import { UserText } from '@office/core'
import { loadFormula, storeFormula, type Where } from '../calculator/formula-text.ts'
import { whyBadName } from '../model/defined-name.ts'
import type { DefinedName, SheetReader, WorkbookReader } from '../model/workbook.ts'
import { long } from './xls-binary.ts'
import { xlsFormula } from './xls-expression.ts'
import { absoluteName, eligibleNames, namedArea } from './xls-names.ts'
import { Biff } from './xls-records.ts'
import { formulaBytes } from './xls-tokens.ts'
import { binaryRecord, binaryString } from './xlsb-output.ts'
import { binaryText, invalidBinary } from './xlsb-records.ts'

function scalar(bytes: Uint8Array) {
  switch (bytes[0]) {
    case 0x17:
      return bytes.length >= 3 && bytes.length === 3 + 2 * new Biff(bytes).word(1)
    case 0x1d:
      return bytes.length === 2
    case 0x1e:
      return bytes.length === 3
    case 0x1f:
      return bytes.length === 9
    case undefined:
    default:
      return false
  }
}
function definition(tokens: Uint8Array, sheets: readonly (string | undefined)[], where: Where) {
  if (!scalar(tokens)) return namedArea(tokens, sheets, where, 12)
  const formula = xlsFormula(tokens, where, { version: 12, names: [], sheets, shared: false, lost: () => undefined })
  return formula === undefined ? undefined : storeFormula(formula)
}
export function readBinaryNames(entries: readonly Biff[], sheets: readonly (string | undefined)[], where: Where) {
  const seen = new Set<string>(),
    duplicates = new Set<string>()
  const values = entries.map((body) => {
    const name = binaryText(body, 9),
      key = name.toLowerCase()
    if (seen.has(key)) duplicates.add(key)
    seen.add(key)
    const start = 17 + name.length * 2,
      end = start + body.long(start - 4)
    if (end + 8 > body.bytes.length || end + 8 + body.long(end) > body.bytes.length)
      invalidBinary('Invalid name formula.')
    if (
      body.long(0) !== 0 ||
      body.long(5) !== 0xffffffff ||
      whyBadName(name) !== undefined ||
      end === start ||
      body.long(end) !== 0
    )
      return undefined
    return { name, key, tokens: body.bytes.subarray(start, end) }
  })
  const definitions: DefinedName[] = []
  const names = values.map((item) => {
    if (item === undefined || duplicates.has(item.key)) return undefined
    const means = definition(item.tokens, sheets, where)
    if (means === undefined) return undefined
    definitions.push({ name: UserText.parse(item.name), means, hidden: false })
    return item.name
  })
  return { names, definitions }
}
export function writeBinaryNames(
  names: readonly DefinedName[],
  sheets: readonly SheetReader[],
  whole: boolean,
  book: WorkbookReader,
) {
  const fields = new Map<string, number>(),
    entries: Uint8Array[] = []
  const sheet = sheets[0]
  for (const name of eligibleNames(names)) {
    if (fields.size >= 4096) break
    let tokens = absoluteName(name, sheets, 12)
    if (tokens === undefined && whole && sheet !== undefined) {
      const maybe = formulaBytes(loadFormula(name.means), { book, sheet }, sheets, () => undefined, 12)
      if (maybe !== undefined && scalar(maybe)) tokens = maybe
    }
    if (tokens === undefined) continue
    fields.set(name.name.toLowerCase(), entries.length + 1)
    entries.push(
      binaryRecord(
        0x27,
        long(0),
        Uint8Array.of(0),
        long(0xffffffff),
        binaryString(name.name),
        long(tokens.length),
        tokens,
        long(0),
        long(0xffffffff),
      ),
    )
  }
  return { entries, fields }
}
