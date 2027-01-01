import { attempt } from '@office/ooxml'
import { Result } from 'effect'
import type { ErrorValue } from '../model/cell.ts'
import type { Desk } from './desk.ts'
import { BadPattern, badPattern } from './regex-parts.ts'
import { Matcher, type Found } from './regex-matcher.ts'
import { readPattern } from './regex-reader.ts'
import { failures } from './value.ts'

export interface Searched {
  readonly matcher: Matcher
  readonly names: ReadonlyMap<string, number>
}
const caseChoice = (said: number): boolean | undefined => {
  const whole = Math.trunc(said)
  return whole === 0 ? false : whole === 1 ? true : undefined
}
export function searched<T>(
  desk: Desk,
  text: string,
  pattern: string,
  sensitivity: number,
  look: (at: Searched) => T,
): T | ErrorValue {
  const anyCase = caseChoice(sensitivity)
  if (anyCase === undefined) return failures.value
  const given = attempt(() => {
    const read = readPattern(pattern, anyCase)
    return look({ matcher: new Matcher(read, text, (work) => desk.spend(work / 8)), names: read.names })
  }, BadPattern)
  return Result.getOrElse(given, () => failures.value)
}
const groupText = (matcher: Matcher, found: Found, at: number): string => {
  if (at === 0) return matcher.text(found.from, found.to)
  const group = found.groups[at]
  return group === undefined ? '' : matcher.text(...group)
}
export const groupsOf = (matcher: Matcher, found: Found): readonly string[] =>
  found.groups.slice(1).map((_, i) => groupText(matcher, found, i + 1))
export function replacementOf({ matcher, names }: Searched, wanted: string): (found: Found) => string {
  const pieces: ((found: Found) => string)[] = []
  let at = 0
  for (const m of wanted.matchAll(/\$(?:\$|(\d+)|\{(\w+)\}|([A-Za-z_]\w*))|\\(\d)/g)) {
    const before = wanted.slice(at, m.index)
    pieces.push(() => before)
    at = m.index + m[0].length
    if (m[0] === '$$') {
      pieces.push(() => '$')
      continue
    }
    const said = m[1] ?? m[2] ?? m[3] ?? m[4] ?? '',
      group = /^\d+$/.test(said) ? Number(said) : names.get(said)
    if (group === undefined) badPattern(`There is no group ${said}`)
    pieces.push((found) => {
      if (group >= found.groups.length) badPattern(`There is no group ${group}`)
      return groupText(matcher, found, group)
    })
  }
  const last = wanted.slice(at)
  return (found) => pieces.map((piece) => piece(found)).join('') + last
}
