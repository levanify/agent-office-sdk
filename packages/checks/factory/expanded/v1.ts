import { Schema } from 'effect'
import { taking, calendarDate } from '@office/core'
import { numbersOf } from '../release/standing.ts'
import { original } from './catalog.ts'
import { isOut, movedOutAt } from './moved-out.ts'

const id = Schema.String.check(Schema.isMinLength(1))
const baseline = taking({
  revision: Schema.Literal('6fc28da9847abec3a84111da06d1ffd12ecc8c0f'),
  original: Schema.Array(id).check(Schema.isBetweenLength(241, 241)),
  active: Schema.Record(id, Schema.Array(id).check(Schema.isMinLength(1))),
  deferred: Schema.Array(id).check(Schema.isBetweenLength(196, 196)),
})
const named = Schema.Array(id).check(Schema.isMinLength(1))
const decision = taking({
  decided: calendarDate,
  products: named,
  preview: taking({ why: id, starts: named, families: named }),
  leftOut: Schema.Array(taking({ why: id, ids: named })),
})
type Decision = Omit<typeof decision.Type, 'decided'>
type Place = 'version 1' | 'preview' | 'left out'
export const firstReleaseAt = async (repository: string): Promise<Decision> =>
  Schema.decodeUnknownSync(decision)(JSON.parse(await original(repository, 'first-release.json')))
interface Placed {
  readonly id: string
  readonly family: string
}
const previews = ({ preview }: Decision, one: Placed): boolean =>
  preview.families.includes(one.family) || preview.starts.some((start) => one.id.startsWith(start))
export function placeOf(release: Decision, one: Placed): Place {
  if (release.leftOut.some(({ ids }) => ids.includes(one.id))) return 'left out'
  return previews(release, one) ? 'preview' : 'version 1'
}
interface Proven extends Placed {
  readonly parents: readonly string[]
  readonly missing: readonly string[]
}
function openIn(rows: readonly Proven[]): readonly string[] {
  const inside = new Map(rows.map((row) => [row.id, row])),
    open = new Set(rows.filter(({ missing }) => missing.length > 0).map(({ id }) => id))
  for (const id of open) for (const parent of inside.get(id)?.parents ?? []) if (inside.has(parent)) open.add(parent)
  return rows.filter(({ id }) => open.has(id)).map(({ id }) => id)
}
export function releaseReport(release: Decision, rows: readonly Proven[]) {
  const errors: string[] = []
  const known = new Map(rows.map((row) => [row.id, row])),
    seen = new Set<string>()
  for (const id of release.leftOut.flatMap(({ ids }) => ids)) {
    const row = known.get(id)
    if (row === undefined) errors.push(id + ' is left out of version 1 but is not registered')
    else if (previews(release, row)) errors.push(id + ' is both preview and left out')
    if (seen.has(id)) errors.push(id + ' is left out twice')
    seen.add(id)
  }
  for (const start of release.preview.starts)
    if (!rows.some(({ id }) => id.startsWith(start))) errors.push(start + ' names no registered row')
  const at = (place: Place) => rows.filter((row) => placeOf(release, row) === place)
  const version = at('version 1'),
    preview = at('preview')
  for (const start of release.products)
    if (!version.some(({ id }) => id.startsWith(start))) errors.push(start + ' has nothing in version 1')
  return {
    errors,
    version: version.map(({ id }) => id),
    blocked: openIn(version),
    preview: preview.map(({ id }) => id),
    previewOpen: openIn(preview),
    leftOut: release.leftOut.flatMap(({ why, ids }) => ids.map((id) => ({ id, why }))),
  }
}
export async function v1At(repository: string) {
  const prior = Schema.decodeUnknownSync(baseline)(JSON.parse(await original(repository, 'v1-baseline.json')))
  const active: Record<string, readonly string[]> = { ...prior.active }
  for (const key of prior.deferred) {
    if (Object.hasOwn(active, key)) throw new Error('Duplicate roadmap ID ' + key)
    active[key] = []
  }
  const moved = await movedOutAt(repository),
    stays = Object.entries(active).filter(([key]) => !isOut(moved, key))
  return { ...prior, active: Object.fromEntries(stays), deferred: [] }
}
interface Row {
  readonly id: string
  readonly family: string
  readonly parents: readonly string[]
  readonly release: string
  readonly implementation: string
  readonly tests: readonly { readonly title: string }[]
}
type Scope = Omit<typeof baseline.Type, 'revision'>
export function v1Report(scope: Scope, originals: readonly string[], rows: readonly Row[]) {
  const errors: string[] = []
  const compare = (name: string, expected: readonly string[], actual: readonly string[]) => {
    const remaining = new Set(expected)
    if (remaining.size !== expected.length) errors.push(name + ' duplicate baseline IDs')
    for (const key of actual) if (!remaining.delete(key)) errors.push(name + ' unexpected or duplicate ' + key)
    for (const key of remaining) errors.push(name + ' missing ' + key)
  }
  compare('V1 original', scope.original, originals)
  const active = Object.keys(scope.active)
  const roadmap = rows.filter((row) => row.family === 'Benchmark' || row.family === 'Additional')
  compare(
    'V1 roadmap',
    [...active, ...scope.deferred],
    roadmap.map((row) => row.id),
  )
  const children = new Map<string, string[]>()
  for (const row of rows) {
    for (const parent of row.parents) {
      const list = children.get(parent) ?? []
      list.push(row.id)
      children.set(parent, list)
    }
  }
  for (const row of roadmap) {
    const links = scope.active[row.id]
    if (links === undefined) {
      if (row.implementation !== 'unassessed' || row.release === 'ready')
        errors.push(row.id + ' deferred after V1. Keep existing shared evidence but do not start this feature')
      continue
    }
    if (row.release === 'ready' && row.implementation !== 'implemented')
      errors.push(row.id + ' release requires implementation')
    if (links.length > 0 && row.implementation === 'unassessed')
      errors.push(row.id + ' lost its V1 implementation claim')
    const current = new Set(row.tests.flatMap((test) => numbersOf(test.title)))
    for (const link of links) if (!current.has(link)) errors.push(row.id + ' lost original test link ' + link)
  }
  const included = new Set(active)
  for (const parent of included) for (const child of children.get(parent) ?? []) included.add(child)
  const dependencies = [...included].slice(active.length)
  const blocked = rows.filter((row) => included.has(row.id) && row.release !== 'ready').map((row) => row.id)
  return { active, dependencies, deferred: scope.deferred, blocked, errors }
}
