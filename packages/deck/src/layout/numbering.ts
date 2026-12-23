import { child, numberAt, type Element } from '@office/ooxml'
import { columnLetters } from '../model/address.ts'

const roman: readonly (readonly [number, string])[] = [
  [1000, 'm'],
  [900, 'cm'],
  [500, 'd'],
  [400, 'cd'],
  [100, 'c'],
  [90, 'xc'],
  [50, 'l'],
  [40, 'xl'],
  [10, 'x'],
  [9, 'ix'],
  [5, 'v'],
  [4, 'iv'],
  [1, 'i'],
]
const longestRoman = 5_000
function inRoman(number: number): string {
  if (number > longestRoman) return String(number)
  let left = number,
    text = ''
  for (const [value, letters] of roman)
    while (left >= value) {
      text += letters
      left -= value
    }
  return text
}
const inLetters = (number: number): string => columnLetters(number).toLowerCase()
const circled = (number: number): string => (number <= 20 ? String.fromCharCode(0x245f + number) : String(number))
const bodies: readonly (readonly [string, (number: number) => string])[] = [
  ['arabic', String],
  ['alphaLc', inLetters],
  ['alphaUc', (n) => inLetters(n).toUpperCase()],
  ['romanLc', inRoman],
  ['romanUc', (n) => inRoman(n).toUpperCase()],
  ['circleNum', circled],
]
const ends: ReadonlyMap<string, (text: string) => string> = new Map([
  ['Period', (t: string) => `${t}.`],
  ['ParenR', (t: string) => `${t})`],
  ['ParenBoth', (t: string) => `(${t})`],
  ['Plain', (t: string) => t],
])
export function numberText(scheme: string, number: number): { readonly text: string; readonly exact: boolean } {
  const body = bodies.find(([name]) => scheme.startsWith(name)),
    written = (body?.[1] ?? String)(Math.max(1, number)),
    rest = body === undefined ? '' : scheme.slice(body[0].length),
    end = ends.get(rest)
  return {
    text: end === undefined ? (body?.[0] === 'circleNum' ? written : `${written}.`) : end(written),
    exact: body !== undefined && (end !== undefined || body[0] === 'circleNum'),
  }
}

interface Count {
  readonly scheme: string
  readonly start: number
  readonly last: number
}
export class Numbering {
  readonly #levels = new Map<number, Count>()
  readonly next = (
    level: number,
    settings: Element,
    empty: boolean,
  ): { readonly scheme: string; readonly number: number } | undefined => {
    const auto = child(settings, 'a:buAutoNum')
    for (const deeper of this.#levels.keys()) if (deeper > level) this.#levels.delete(deeper)
    if (empty) return undefined
    if (auto === undefined) {
      this.#levels.delete(level)
      return undefined
    }
    const scheme = auto.attributes['type'] ?? 'arabicPeriod',
      given = numberAt(auto, 'startAt'),
      before = this.#levels.get(level),
      goesOn = before?.scheme === scheme && (given === undefined || given === before.start),
      start = given ?? (goesOn ? before.start : 1),
      number = goesOn ? before.last + 1 : start
    this.#levels.set(level, { scheme, start, last: number })
    return { scheme, number }
  }
}
