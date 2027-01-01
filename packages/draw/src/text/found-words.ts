import { isInsideSign } from './signs.ts'

export interface FoundWords {
  readonly from: number
  readonly to: number
}
export interface WordsSought {
  readonly find: string
  readonly matchCase: boolean
  readonly wholeWords: boolean
}

const endsInWord = /(?<=[\p{L}\p{N}_])$/u,
  startsInWord = /^[\p{L}\p{N}_]/u
const folded = (character: string): string => (character === 'ς' ? 'σ' : character.toLowerCase())
const asIs = (character: string): string => character

export function foundWords(text: string, { find, matchCase, wholeWords }: WordsSought): readonly FoundWords[] {
  const change = matchCase ? asIs : folded,
    wanted = Array.from(find, change).join(''),
    places = new Map<number, number>(),
    out: FoundWords[] = []
  let has = '',
    at = 0
  for (const character of text) {
    places.set(has.length, at)
    has += change(character)
    at += character.length
  }
  places.set(has.length, at)
  const isWhole = (from: number, to: number): boolean =>
    !endsInWord.test(text.slice(Math.max(0, from - 2), from)) && !startsInWord.test(text.slice(to, to + 2))
  for (let start = wanted === '' ? -1 : has.indexOf(wanted); start >= 0;) {
    const from = places.get(start),
      to = places.get(start + wanted.length),
      fits =
        from !== undefined &&
        to !== undefined &&
        !isInsideSign(text, from) &&
        !isInsideSign(text, to) &&
        (!wholeWords || isWhole(from, to))
    if (fits) out.push({ from, to })
    start = has.indexOf(wanted, start + (fits ? wanted.length : 1))
  }
  return out
}
