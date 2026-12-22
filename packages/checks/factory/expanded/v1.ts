import { z } from 'zod'
import { numbersOf } from '../release/standing.ts'
import { original } from './catalog.ts'

const id = z.string().min(1)
const baseline = z.strictObject({
  revision: z.literal('6fc28da9847abec3a84111da06d1ffd12ecc8c0f'),
  original: z.array(id).length(241).readonly(),
  active: z.record(id, z.array(id).nonempty().readonly()),
  deferred: z.array(id).length(196).readonly(),
})
export async function v1At(repository: string) {
  const prior = baseline.parse(JSON.parse(await original(repository, 'v1-baseline.json')))
  const active: Record<string, readonly string[]> = { ...prior.active }
  for (const key of prior.deferred) {
    if (Object.hasOwn(active, key)) throw new Error('Duplicate roadmap ID ' + key)
    active[key] = []
  }
  return { ...prior, active, deferred: [] }
}
interface Row {
  readonly id: string
  readonly family: string
  readonly parents: readonly string[]
  readonly release: string
  readonly implementation: string
  readonly tests: readonly { readonly title: string }[]
}
type Scope = Omit<z.infer<typeof baseline>, 'revision'>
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
