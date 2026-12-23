import { readFile } from 'node:fs/promises'
import { join } from 'node:path'
import { readBeta } from '../release/beta.ts'
import type { Ran } from '../release/standing.ts'
import { placeOf, type firstReleaseAt } from './v1.ts'

const sharing: ReadonlySet<string> = new Set([
  'SH-46-EXT',
  'SH-47-EXT',
  'SH-60-EXT',
  'DO-09-EXT',
  'DO-33-EXT',
  'DO-40-EXT',
  'DO-51-EXT',
  'DO-53-EXT',
  'SL-05-EXT',
  'SL-06-EXT',
  'SL-36-EXT',
  'SL-48-EXT',
  'SL-64-EXT',
  'SL-66-EXT',
])
const notBuilt = 'SH-81'
type Case = Pick<Ran, 'file' | 'title'>
export type Shared = ReadonlyMap<string, readonly Case[]>
const isSame = (one: Case, other: Case): boolean => one.file === other.file && one.title === other.title

export async function sharedTests(repository: string): Promise<Shared> {
  const { basic } = readBeta(await readFile(join(repository, 'docs/coverage/beta-proof.json'), 'utf8'))
  const testsOf = (id: string): readonly Case[] => {
    const cases = basic
      .filter(({ ids }) => ids.includes(id))
      .flatMap(({ works = [], keepsData = [] }) => [...works, ...keepsData])
    return cases.filter((one, at) => cases.findIndex((other) => isSame(one, other)) === at)
  }
  return new Map([...sharing].map((id) => [id, testsOf(id)]))
}

interface Seen {
  readonly rows: readonly { readonly id: string; readonly family: string; readonly implementation: string }[]
  readonly shared: Shared
  readonly titles: readonly Case[]
}
export function missingRows(
  release: Awaited<ReturnType<typeof firstReleaseAt>>,
  active: Readonly<Record<string, readonly string[]>>,
  { rows, shared, titles }: Seen,
) {
  const errors: string[] = []
  const asked = (id: string): boolean => release.products.some((start) => id.startsWith(start))
  for (const { id, implementation } of rows)
    if (sharing.has(id) && implementation !== 'unassessed') errors.push(id + ' has a row now and needs no exception')
  const missing = rows
    .filter(({ implementation }) => implementation === 'unassessed')
    .filter(({ id }) => active[id]?.length === 0 || asked(id))
    .map((row) => ({
      id: row.id,
      place: placeOf(release, row),
      why: release.leftOut.find(({ ids }) => ids.includes(row.id))?.why,
      tests: sharing.has(row.id) ? (shared.get(row.id) ?? []) : [],
    }))
  for (const { id, place, tests } of missing) {
    if (!asked(id) || (id === notBuilt && place === 'left out')) continue
    if (!sharing.has(id))
      errors.push(id + ' has no row and is not one of the 14 features that share the row of another')
    else if (tests.length === 0) errors.push(id + ' has no row and names no test')
    for (const one of tests)
      if (!titles.some((other) => isSame(one, other)))
        errors.push(id + ' has no row and names a missing test: ' + one.title)
  }
  return { errors, missing }
}
