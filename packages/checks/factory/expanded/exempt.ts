import { join } from 'node:path'
import { Schema } from 'effect'
import { taking, calendarDate } from '@office/core'
import { readIfThere } from '../closed/if-there.ts'
import type { Claim } from './assess.ts'
import { fingerprint } from './catalog.ts'

const words = Schema.Trim.check(Schema.isMinLength(1)),
  digest = Schema.String.check(Schema.isPattern(/^[a-f0-9]{64}$/))
const list = taking({
  decided: calendarDate,
  reasons: Schema.Record(words, words),
  firstFailure: Schema.Array(taking({ id: words, reason: words, sources: Schema.optional(digest) })).check(
    Schema.isMaxLength(67),
  ),
  sameTests: Schema.Array(words).check(Schema.isMaxLength(14)),
  files: Schema.Array(taking({ path: words, digest, reason: words })).check(Schema.isMaxLength(747)),
  moved: Schema.Array(taking({ path: words, digest, now: words, nowDigest: digest, reason: words })),
})
export type Exempt = typeof list.Type
export const readExempt = (text: string): Exempt => Schema.decodeUnknownSync(list)(JSON.parse(text))

export async function movedAway(
  repository: string,
  before: ReadonlyMap<string, string>,
  moved: Exempt['moved'],
  path: string,
): Promise<boolean> {
  const move = moved.find((one) => one.path === path)
  if (move === undefined || (await readIfThere(join(repository, path))) !== undefined) return false
  const now = await readIfThere(join(repository, move.now))
  if (before.get(path) !== move.digest || now === undefined || fingerprint(now) !== move.nowDigest)
    throw new Error(path + ' unproven move to ' + move.now, { cause: 'unproven move' })
  return true
}

interface Seen {
  readonly known: ReadonlySet<string>
  readonly claims: readonly Claim[]
  readonly files: ReadonlyMap<string, string>
  readonly before: ReadonlyMap<string, string>
  readonly changed: readonly string[]
}
export interface Spared {
  readonly firstFailure: ReadonlyMap<string, string>
  readonly sameTests: ReadonlySet<string>
}
const endsWithAChange = (reason: string): boolean => reason.startsWith('effect-')
export const printOfSources = ({ sources }: Pick<Claim, 'sources'>): string =>
  fingerprint(
    sources
      .map(({ path, digest: now }) => path + ' ' + now)
      .sort()
      .join('\n'),
  )
export const changedSince = (
  { firstFailure, files }: Exempt,
  { claims, files: now }: Pick<Seen, 'claims' | 'files'>,
): readonly string[] => [
  ...firstFailure
    .filter(({ id, reason, sources }) => {
      const claim = claims.find((one) => one.id === id)
      return endsWithAChange(reason) && claim !== undefined && printOfSources(claim) !== sources
    })
    .map(({ id }) => id),
  ...files
    .filter(({ path, digest: fixed, reason }) => endsWithAChange(reason) && now.has(path) && now.get(path) !== fixed)
    .map(({ path }) => path),
]
const twice = (names: readonly string[]): readonly string[] =>
  names.filter((name, at) => names.indexOf(name) !== at).map((name) => name + ' is exempt twice')
const linkedIn = ({ sources, tests, retiredDeclarations = [] }: Claim): readonly string[] => [
  ...[...sources, ...retiredDeclarations].map(({ path }) => path),
  ...tests.flatMap(({ file, fixtures = [] }) => [file, ...fixtures.map(({ path }) => path)]),
]

export function exemptions({ reasons, firstFailure, sameTests, files, moved }: Exempt, seen: Seen) {
  const errors = [
    ...twice(firstFailure.map(({ id }) => id)),
    ...twice(sameTests),
    ...twice([...files, ...moved].map(({ path }) => path)),
  ]
  const claims = new Map(seen.claims.map((claim) => [claim.id, claim])),
    linked = new Set(seen.claims.flatMap(linkedIn)),
    changed = new Set(seen.changed)
  const spared = new Map<string, string>(),
    paths = new Set<string>()
  const reasonOf = (name: string, reason: string): string | undefined => {
    if (!Object.hasOwn(reasons, reason)) errors.push(name + ' is exempt for the unknown reason ' + reason)
    return Object.hasOwn(reasons, reason) ? reasons[reason] : undefined
  }
  for (const { id, reason, sources } of firstFailure) {
    const why = reasonOf(id, reason),
      claim = claims.get(id)
    if (claim === undefined || !seen.known.has(id)) errors.push(id + ' is exempt but not claimed')
    else if (claim.receipts.some(({ kind }) => kind === 'red'))
      errors.push(id + ' has a first failure and needs no exemption')
    else if (endsWithAChange(reason) && printOfSources(claim) !== sources)
      errors.push(id + ' changed after it was exempt')
    else if (why !== undefined) spared.set(id, why)
  }
  for (const id of sameTests) {
    if (!spared.has(id)) errors.push(id + ' may keep its tests only beside an exemption from a first failure')
    if (claims.get(id)?.tests.some(({ file }) => changed.has(file)) === true)
      errors.push(id + ' has a changed test and needs no exemption')
  }
  for (const { path, digest: fixed, reason } of files) {
    const why = reasonOf(path, reason)
    if (linked.has(path) || !changed.has(path)) errors.push(path + ' is linked and needs no exemption')
    else if (seen.files.get(path) !== fixed) errors.push(path + ' changed after it was exempt')
    else if (why !== undefined) paths.add(path)
  }
  for (const { path, digest: original, now, nowDigest, reason } of moved) {
    const why = reasonOf(path, reason),
      current = seen.files.get(now)
    const claimed = seen.claims.some(({ sources }) =>
      sources.some((source) => source.path === now && source.digest === current),
    )
    if (seen.before.get(path) !== original || seen.files.has(path) || current !== nowDigest || !claimed)
      errors.push(path + ' unproven move to ' + now)
    else if (why !== undefined) paths.add(path)
  }
  return { errors, firstFailure: spared, sameTests: new Set(sameTests), paths }
}

export function refreshed(decision: Exempt, { claims, files, changed }: Seen): Exempt {
  const linked = new Set(claims.flatMap(linkedIn)),
    red = new Set(claims.filter(({ receipts }) => receipts.some(({ kind }) => kind === 'red')).map(({ id }) => id))
  return {
    ...decision,
    firstFailure: decision.firstFailure
      .filter(({ id }) => !red.has(id))
      .map((one) => {
        const claim = endsWithAChange(one.reason) ? claims.find(({ id }) => id === one.id) : undefined
        return claim === undefined ? one : { ...one, sources: printOfSources(claim) }
      }),
    sameTests: decision.sameTests.filter(
      (id) =>
        !red.has(id) && claims.some((one) => one.id === id && !one.tests.some(({ file }) => changed.includes(file))),
    ),
    files: decision.files
      .filter(({ path }) => !linked.has(path) && changed.includes(path) && files.has(path))
      .map((one) => ({ ...one, digest: files.get(one.path) ?? one.digest })),
  }
}
