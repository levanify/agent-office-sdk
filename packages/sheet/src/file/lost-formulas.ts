import type { Where } from '../calculator/formula-text.ts'
import { columnLetters, quotedSheet } from '../model/address.ts'

const mostReasons = 24,
  mostNamed = 12
export type Lost = (reason: string, where: Where) => undefined
export class LostFormulas {
  readonly #places = new Map<string, readonly string[]>()
  readonly #counts = new Map<string, number>()
  readonly take: Lost = (reason, { sheet, row, column }) => {
    const why = this.#places.has(reason) || this.#places.size < mostReasons ? reason : 'something else we cannot read',
      named = this.#places.get(why) ?? []
    if (row === undefined || column === undefined) return undefined
    this.#counts.set(why, (this.#counts.get(why) ?? 0) + 1)
    if (named.length < mostNamed)
      this.#places.set(why, [...named, `${quotedSheet(sheet.name)}!${columnLetters(column)}${row}`])
    return undefined
  }
  notes(): readonly string[] {
    return [...this.#places].map(([why, named]) => {
      const count = this.#counts.get(why) ?? 0,
        more = count - named.length
      return `${named.join(', ')}${more === 0 ? '' : ` and ${more} more`} ${count === 1 ? 'was a formula' : 'were formulas'} with ${why}. Only the last value was kept, and it will not update.`
    })
  }
}
