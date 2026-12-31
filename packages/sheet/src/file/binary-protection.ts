import { Schema } from 'effect'
import { KeptXml } from '@office/core'
import { element, writeXml } from '@office/ooxml'
import { Protection, protections } from '../model/sheet-parts.ts'
import type { Workbook } from '../model/open-workbook.ts'
import type { Structure } from '../model/workbook.ts'
import type { Biff } from './xls-records.ts'

type Action = (typeof protections)[number]
const inBits: readonly Action[] = [
  'objects',
  'scenarios',
  'formatCells',
  'formatColumns',
  'formatRows',
  'insertColumns',
  'insertRows',
  'insertHyperlinks',
  'deleteColumns',
  'deleteRows',
  'selectLockedCells',
  'sort',
  'autoFilter',
  'pivotTables',
  'selectUnlockedCells',
]
const selecting: readonly Action[] = ['selectLockedCells', 'selectUnlockedCells']
const protection = (allowed: readonly Action[], password: number): Protection =>
  Schema.decodeUnknownSync(Protection)({
    allowed: protections.filter((one) => allowed.includes(one)),
    ...(password === 0
      ? {}
      : {
          kept: Schema.decodeUnknownSync(KeptXml)(
            writeXml(
              element('sheetProtection', { password: password.toString(16).toUpperCase().padStart(4, '0') }),
              false,
            ),
          ),
        }),
  })
export class LegacyProtection {
  #isOn = false
  #password = 0
  #bits: number | undefined
  readonly #locked = new Set<Action>()
  take(type: number, body: Biff): void {
    if (type === 0x12) this.#isOn = body.word(0) !== 0
    else if (type === 0x13) this.#password = body.word(0)
    else if (type === 0x63 && body.word(0) !== 0) this.#locked.add('objects')
    else if (type === 0xdd && body.word(0) !== 0) this.#locked.add('scenarios')
    else if (type === 0x867 && body.word(12) === 2 && body.bytes.length >= 23) this.#bits = body.long(19)
  }
  get structure(): Structure | undefined {
    return this.#isOn ? { allowed: [], ...(this.#password === 0 ? {} : { managed: true }) } : undefined
  }
  get sheet(): Protection | null {
    if (!this.#isOn) return null
    const bits = this.#bits,
      told = bits === undefined ? selecting : inBits.filter((_, i) => ((bits >> i) & 1) === 1),
      own: readonly Action[] = ['objects', 'scenarios']
    return protection(
      [...told.filter((one) => !own.includes(one)), ...own.filter((one) => !this.#locked.has(one))],
      this.#password,
    )
  }
}
export const binaryProtection = (body: Biff): Protection | null =>
  body.long(2) === 0
    ? null
    : protection(
        inBits.filter((_, i) => body.long(6 + i * 4) === 0),
        body.word(0),
      )
export function putBinaryStructure(
  book: Workbook,
  structure: Structure | undefined,
  note: (text: string) => void,
): void {
  if (structure === undefined) return
  book.putStructure(structure)
  if (structure.managed === true)
    note('The password that locks the sheet tabs is not kept in a copy. The tabs stay locked here.')
}
