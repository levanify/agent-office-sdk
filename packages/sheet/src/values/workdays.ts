import type { ErrorValue, Scalar } from '../model/cell.ts'
import { dayGiven } from './calendar.ts'
import { lastSerial } from './dates.ts'
import type { Desk } from './desk.ts'
import { eachValue } from './totals.ts'
import { toNumber } from './reading.ts'
import { failures, type Value } from './value.ts'
import { daysSince } from './weeks.ts'

export type RestDays = readonly boolean[]
const monday = 2
const resting = (...days: readonly number[]): RestDays => Array.from({ length: 7 }, (_, i) => days.includes(i))
export const weekend = (): RestDays => resting(5, 6)
export function restDaysFrom(said: Scalar | undefined): RestDays | ErrorValue {
  if (said === undefined || said === null) return weekend()
  if (typeof said === 'string') return /^[01]{7}$/.test(said) ? Array.from(said, (c) => c === '1') : failures.value
  if (typeof said !== 'number') return typeof said === 'boolean' ? failures.value : said
  const number = Math.trunc(said)
  if (number >= 1 && number <= 7) return resting((number + 4) % 7, (number + 5) % 7)
  return number >= 11 && number <= 17 ? resting((number - 5) % 7) : failures.number
}
export function holidaysIn(desk: Desk, given: Value | undefined): ReadonlySet<number> | ErrorValue {
  const found = new Set<number>()
  const problem =
    given === undefined
      ? undefined
      : eachValue(desk, given, (value) => {
          if (value === null) return undefined
          const serial = typeof value === 'boolean' ? failures.value : toNumber(value, desk.date1904),
            day = typeof serial === 'number' ? dayGiven(desk, serial) : serial
          if ('error' in day) return day
          found.add(day.serial)
          return undefined
        })
  desk.spend(found.size)
  return problem ?? found
}
export class WorkWeek {
  readonly #rest: RestDays
  readonly #holidays: readonly number[]
  readonly #each: number
  constructor(rest: RestDays, holidays: ReadonlySet<number>) {
    this.#rest = rest
    this.#holidays = [...holidays].filter((h) => !this.#rests(h)).sort((a, b) => a - b)
    this.#each = rest.filter((r) => !r).length
  }
  #rests(serial: number): boolean {
    return this.#rest[daysSince(serial, monday)] === true
  }
  #holidaysFrom(from: number, to: number): number {
    return this.#holidays.filter((h) => h >= from && h <= to).length
  }
  count(from: number, to: number): number {
    if (from > to) return -this.count(to, from)
    const weeks = Math.floor((to - from + 1) / 7)
    let days = weeks * this.#each
    for (let serial = from + weeks * 7; serial <= to; serial++) if (!this.#rests(serial)) days++
    return days - this.#holidaysFrom(from, to)
  }
  after(start: number, days: number): number | undefined {
    const way = Math.sign(days)
    let at = start,
      left = Math.abs(days)
    while (left > 0) {
      const weeks = Math.floor((left - 1) / this.#each),
        to = at + way * 7 * weeks
      if (to < 0 || to > lastSerial) return undefined
      if (weeks > 0) {
        left -= weeks * this.#each - this.#holidaysFrom(Math.min(at + way, to), Math.max(at + way, to))
        at = to
        continue
      }
      at += way
      if (at < 0 || at > lastSerial) return undefined
      if (!this.#rests(at) && this.#holidaysFrom(at, at) === 0) left--
    }
    return at
  }
}
