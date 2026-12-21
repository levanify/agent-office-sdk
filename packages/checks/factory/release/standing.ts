import { coverageGap } from './original-review.ts'
import type { OfficeSaid, OwnerSaid } from './judged.data.ts'
import type { Line, Unit } from './plan.ts'

export interface Ran {
  readonly file: string
  readonly title: string
  readonly state: 'passed' | 'failed' | 'did not run'
}
export type State = 'proven' | 'open' | 'waits for real Office' | 'waits for the owner'
export interface Standing {
  readonly line: Line
  readonly state: State
  readonly why: string
}
export const numbersOf = (title: string): readonly string[] =>
  /^(?:[A-Z]\d{2} )+/.exec(title)?.[0].trim().split(' ') ?? []

export interface Evidence {
  readonly named: ReadonlySet<string>
  readonly ran: readonly Ran[] | undefined
  readonly officeSaid: readonly OfficeSaid[]
  readonly ownerSaid: readonly OwnerSaid[]
  readonly units: readonly Unit[]
}
export function standingOf(line: Line, { named, ran, officeSaid, ownerSaid, units }: Evidence): Standing {
  const its = ran?.filter((test) => numbersOf(test.title).includes(line.id)) ?? [],
    bad = its.filter((test) => test.state !== 'passed'),
    is = (state: State, why: string): Standing => ({ line, state, why })
  if (!named.has(line.id)) return is('open', 'No test names it')
  if (ran === undefined) return is('open', 'A test names it, and nobody has run all tests on this commit')
  if (its.length === 0) return is('open', 'A test names it, and did not run')
  if (bad[0] !== undefined)
    return is(
      'open',
      `${bad.length} of its ${its.length} tests ${bad.some((test) => test.state === 'failed') ? 'failed' : 'did not run'}, such as "${bad[0].title}" in ${bad[0].file}`,
    )
  const gap = coverageGap(line.id, its)
  if (gap !== undefined) return is('open', gap)
  if (line.judge === 'Office' && !officeSaid.some((said) => said.line === line.id))
    return is('waits for real Office', `${its.length} tests pass, and nobody has compared it with real Office`)
  if (
    units.some((unit) => unit.name === line.unit && unit.needsOwner) &&
    !ownerSaid.some((said) => said.unit === line.unit)
  )
    return is('waits for the owner', `${its.length} tests pass, and the owner has not looked at unit ${line.unit}`)
  return is('proven', `${its.length} tests pass`)
}
export const unknownNumbers = (
  known: ReadonlySet<string>,
  titles: readonly { readonly file: string; readonly title: string }[],
): readonly string[] =>
  [
    ...new Set(
      titles.flatMap(({ file, title }) =>
        numbersOf(title)
          .filter((id) => !known.has(id))
          .map((id) => `${id} in ${file}`),
      ),
    ),
  ].sort()
export type Ready = 'ready' | 'waits for a person' | 'not ready'
export const readiness = (standings: readonly Standing[], unknown: readonly string[]): Ready =>
  standings.length === 0 || unknown.length > 0 || standings.some(({ state }) => state === 'open')
    ? 'not ready'
    : standings.some(({ state }) => state !== 'proven')
      ? 'waits for a person'
      : 'ready'
