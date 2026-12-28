import { badXls } from './xls-container.ts'
import { xlsErrors } from './xls-formulas.data.ts'
import { Biff } from './xls-records.ts'

const mostItems = 65536
export class BiffTail {
  readonly #data: Biff
  #at = 0
  constructor(bytes: Uint8Array) {
    this.#data = new Biff(bytes)
  }
  skipAreas(): void {
    if (this.#at + 2 > this.#data.bytes.length) return
    this.#at += 2 + 8 * this.#data.word(this.#at)
  }
  array(): string | undefined {
    if (this.#at + 3 > this.#data.bytes.length) return undefined
    const columns = this.#data.byte(this.#at) + 1,
      rows = this.#data.word(this.#at + 1) + 1
    this.#at += 3
    if (columns * rows > mostItems) badXls('Too many constants in a formula.')
    const lines = Array.from({ length: rows }, () => Array.from({ length: columns }, () => this.#item()).join(','))
    return `{${lines.join(';')}}`
  }
  #item(): string {
    const data = this.#data,
      kind = data.byte(this.#at),
      from = this.#at + 1
    if (kind === 2) {
      const length = data.word(from),
        wide = (data.byte(from + 2) & 1) !== 0,
        text = data.text(from + 3, length, wide)
      this.#at = from + 3 + length * (wide ? 2 : 1)
      return `"${text.replaceAll('"', '""')}"`
    }
    this.#at = from + 8
    if (kind === 1) return String(data.number(from))
    if (kind === 4) return data.byte(from) === 0 ? 'FALSE' : 'TRUE'
    if (kind === 16) return xlsErrors.get(data.byte(from)) ?? badXls('Unknown error in a formula.')
    return kind === 0 ? '""' : badXls('Unknown constant in a formula.')
  }
}
