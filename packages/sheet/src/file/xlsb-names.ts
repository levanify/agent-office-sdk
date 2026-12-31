import { Schema } from 'effect'
import { UserText } from '@office/core'
import type { Where } from '../calculator/formula-text.ts'
import { whyBadName } from '../model/defined-name.ts'
import type { DefinedName, SheetReader, WorkbookReader } from '../model/workbook.ts'
import { long } from './xls-binary.ts'
import { eligibleNames, nameDefinition, binaryNameTokens } from './xls-names.ts'
import type { SheetsMeant } from './xls-expression.ts'
import { Biff } from './xls-records.ts'
import { binaryRecord, binaryString } from './xlsb-output.ts'
import { binaryText, invalidBinary } from './xlsb-records.ts'
const readUserText = Schema.decodeUnknownSync(UserText)

export function readBinaryNames(entries: readonly Biff[], sheets: readonly (SheetsMeant | undefined)[], where: Where) {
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
    const means = nameDefinition(item.tokens, where, {
      version: 12,
      sheets,
      names: [],
      lost: () => undefined,
    })
    if (means === undefined) return undefined
    definitions.push({ name: readUserText(item.name), means, hidden: false })
    return { text: item.name }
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
  for (const name of eligibleNames(names)) {
    if (fields.size >= 4096) break
    const tokens = binaryNameTokens(name, sheets, whole, book)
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
