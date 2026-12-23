import { z } from 'zod'
import type { Ran } from '../release/standing.ts'

const text = z.string().trim().min(1)
const digest = z.string().regex(/^[a-f0-9]{64}$/)
const item = z.strictObject({ path: text, digest })
export const surface = z.enum([
  'behavior',
  'boundary',
  'invalid',
  'permissions',
  'isolation',
  'undo',
  'redo',
  'retry',
  'concurrency',
  'persist',
  'import',
  'export',
  'sdk',
  'http',
  'mcp',
  'browser',
  'editor',
  'discover',
  'agent',
  'performance',
  'regression',
  'native',
])
type Surface = z.infer<typeof surface>
const test = z.strictObject({
  file: text,
  title: text,
  digest,
  fixtures: z.array(item).nonempty().readonly().optional(),
  covers: z.array(surface).min(1).readonly(),
})
const proof = z.strictObject({ kind: z.enum(['red', 'integration', 'native', 'performance']), report: item })
const declaration = z.strictObject({
  path: z.string().regex(/^packages\/server\/src\/(?:[a-z0-9-]+\/)+[a-z0-9-]+\.d\.ts$/),
  digest,
})
const product = /^(?<home>packages\/(?!checks\/)[a-z0-9-]+\/src)\/(?:[a-z0-9-]+\/)*(?<name>[a-z0-9-]+\.tsx?)$/
const moved = z
  .strictObject({ path: z.string().regex(product), digest, now: z.string().regex(product) })
  .refine(({ path, now }) => {
    const from = product.exec(path)?.groups,
      to = product.exec(now)?.groups
    return path !== now && from?.['home'] === to?.['home'] && from?.['name'] === to?.['name']
  }, 'A moved file keeps its package and its name')
export const record = z.strictObject({
  id: text,
  stage: z.enum(['partial', 'implemented']),
  sources: z.array(item).min(1).readonly(),
  retiredDeclarations: z.array(declaration).nonempty().readonly().optional(),
  movedFiles: z.array(moved).nonempty().readonly().optional(),
  tests: z.array(test).min(1).readonly(),
  receipts: z.array(proof).readonly(),
})
export type Claim = z.infer<typeof record>
export interface Spec {
  readonly id: string
  readonly required: readonly Surface[]
  readonly parents: readonly string[]
}
type Title = Pick<Ran, 'title' | 'file'>
export interface Inventory {
  readonly specs: readonly Spec[]
  readonly claims: readonly Claim[]
  readonly before?: ReadonlyMap<string, string>
  readonly files: ReadonlyMap<string, string>
  readonly changed: readonly string[]
  readonly harness?: ReadonlyMap<string, ReadonlySet<string>>
  readonly titles: readonly Title[]
  readonly ran: readonly Ran[] | undefined
}
const key = ({ file, title }: Title): string => JSON.stringify([file, title])
export function referencesIn(title: string): readonly string[] | undefined {
  const ids = [...title.matchAll(/\[cap:([A-Z0-9_-]+)\]/g)].map(([, id = '']) => id)
  if (ids.length !== [...title.matchAll(/\[cap\b/gi)].length || new Set(ids).size !== ids.length) return undefined
  return ids
}
function sourceName(id: string, { file, title }: Title): string {
  const formula = /^N05 works out ([A-Z0-9.]+) /.exec(title)?.[1]
  if (formula !== undefined && id === 'FN-' + formula.replaceAll('.', '_'))
    return key({ file, title: title.replace('works out ' + formula + ' ', 'works out ${name} ') })
  const type = new Map([
    ['SL-32', 'deck'],
    ['SH-55', 'spreadsheet'],
  ]).get(id)
  if (type !== undefined && title.endsWith('saved ' + type))
    return key({ file, title: title.slice(0, -type.length) + '${type}' })
  return key({ file, title: title.replace(/\b\d+\b/, '%i') })
}
export function assess({ specs, claims, before, files, changed, titles, ran, harness }: Inventory) {
  const errors: string[] = [],
    registry = new Map<string, Spec>(),
    work = new Map<string, Claim>(),
    children = new Map<string, string[]>()
  for (const spec of specs) {
    if (registry.has(spec.id)) errors.push(spec.id + ' duplicate spec')
    registry.set(spec.id, spec)
  }
  for (const { id, parents } of specs)
    for (const parent of parents) {
      if (!registry.has(parent)) errors.push(id + ' missing parent ' + parent)
      children.set(parent, [...(children.get(parent) ?? []), id])
    }
  const visited = new Set<string>(),
    active = new Set<string>()
  function visit(id: string): void {
    if (active.has(id)) errors.push(id + ' cycle in capabilities')
    if (visited.has(id)) return
    visited.add(id)
    active.add(id)
    for (const child of children.get(id) ?? []) visit(child)
    active.delete(id)
  }
  for (const id of registry.keys()) visit(id)
  const missing = new Set(changed),
    names = new Set(titles.map(key)),
    runs = new Map<string, Ran[]>(),
    links = new Set<string>()
  for (const one of ran ?? []) {
    if (one.state !== 'passed') errors.push(one.file + ' ' + one.state + ' ' + one.title)
    runs.set(key(one), [...(runs.get(key(one)) ?? []), one])
  }
  const stages = new Map<string, string[]>()
  for (const claim of claims) {
    const { id, stage, tests, sources, receipts } = claim,
      spec = registry.get(id)
    if (work.has(id)) errors.push(id + ' duplicate claim')
    work.set(id, claim)
    if (spec === undefined) {
      errors.push(id + ' missing spec')
      continue
    }
    const check = (path: string, hash: string): void => {
      if (files.get(path) !== hash) errors.push(id + ' missing or changed ' + path)
      missing.delete(path)
    }
    const covered = new Set<Surface>(),
      unique = new Set<string>()
    for (const source of sources) check(source.path, source.digest)
    for (const { path, digest: original } of claim.retiredDeclarations ?? []) {
      const replaces = sources.some(
        (source) =>
          source.path.startsWith('packages/server/src/') &&
          source.path.endsWith('.ts') &&
          !source.path.endsWith('.d.ts') &&
          changed.includes(source.path) &&
          files.get(source.path) === source.digest,
      )
      if (
        before?.get(path) !== original ||
        files.has(path) ||
        !missing.delete(path) ||
        !replaces ||
        !receipts.some(({ kind }) => kind === 'red')
      ) {
        errors.push(id + ' unproven declaration removal ' + path)
      }
    }
    for (const { path, digest: original, now } of claim.movedFiles ?? []) {
      const replaced =
        files.get(now) === original &&
        sources.some((source) => source.path === now && source.digest === original) &&
        changed.includes(now) &&
        before?.has(now) === false
      if (
        before?.get(path) !== original ||
        files.has(path) ||
        !missing.delete(path) ||
        !replaced ||
        !receipts.some(({ kind }) => kind === 'red')
      )
        errors.push(id + ' unproven move of ' + path)
    }
    for (const one of tests) {
      check(one.file, one.digest)
      if (one.fixtures !== undefined) {
        const direct = harness?.get(one.file)
        for (const linked of one.fixtures) {
          if (
            direct?.has(linked.path) !== true ||
            (changed.includes(linked.path) && (!changed.includes(one.file) || !one.title.includes('[cap:' + id + ']')))
          )
            errors.push(id + ' unlinked test fixture ' + linked.path)
          else check(linked.path, linked.digest)
        }
      }
      const label = key(one),
        result = runs.get(label)
      if ((!names.has(label) && !names.has(sourceName(id, one))) || unique.has(label))
        errors.push(id + ' missing or duplicate case ' + label)
      unique.add(label)
      links.add(id + label)
      if (ran !== undefined && (result?.length !== 1 || result[0]?.state !== 'passed'))
        errors.push(id + ' expected exactly one passing case ' + one.file + ' ' + one.title)
      for (const name of one.covers) covered.add(name)
    }
    const absent: string[] = spec.required.filter((name) => !covered.has(name))
    if (!receipts.some((one) => one.kind === 'red')) absent.push('red proof')
    if (stage === 'implemented' && absent.length > 0) errors.push(id + ' missing ' + absent.join(', '))
    for (const kind of ['integration', 'performance', ...(spec.required.includes('native') ? ['native'] : [])]) {
      if (!receipts.some((one) => one.kind === kind)) absent.push(kind + ' proof')
    }
    if (!covered.has('behavior')) errors.push(id + ' needs a behavior case')
    if (ran === undefined) absent.push('full run')
    else if (tests.some((one) => runs.get(key(one))?.length !== 1 || runs.get(key(one))?.[0]?.state !== 'passed'))
      absent.push('test failed')
    if (stage === 'partial') absent.push('implementation')
    stages.set(id, absent)
  }
  for (const path of missing) errors.push(path + ' needs an expanded specification and linked test')
  for (const one of [...titles, ...(ran ?? [])]) {
    const ids = referencesIn(one.title)
    if (ids === undefined) {
      errors.push(one.file + ' malformed capability reference in ' + one.title)
      continue
    }
    for (const id of ids) {
      if (!registry.has(id) || !links.has(id + key(one)))
        errors.push(one.file + ' unknown or unlinked capability ' + id)
    }
  }
  for (const id of registry.keys())
    if (id.startsWith('CMD-') && !work.has(id)) errors.push(id + ' missing behavioral claim')
  const unfinished = new Set(
    [...registry.keys()].filter((id) => {
      const absent = stages.get(id)
      return absent === undefined || absent.some((reason) => reason !== 'full run')
    }),
  )
  for (const id of unfinished) for (const parent of registry.get(id)?.parents ?? []) unfinished.add(parent)
  for (const id of unfinished)
    if (work.get(id)?.stage === 'implemented' && children.get(id)?.some((child) => unfinished.has(child)))
      errors.push(id + ' has unfinished children')
  const open = ran === undefined ? new Set(registry.keys()) : unfinished
  const phases = new Map(
    specs.map(({ id, required }) => {
      const claim = work.get(id),
        missing = stages.get(id) ?? []
      const uncovered = required.filter((name) => claim === undefined || missing.includes(name))
      const cases =
        claim === undefined
          ? 'unassessed'
          : ran === undefined
            ? 'not run'
            : missing.includes('test failed')
              ? 'failed'
              : 'passed'
      const automated = cases === 'passed' ? (uncovered.length === 0 ? 'passed' : 'partial') : cases
      const proof = (kind: Claim['receipts'][number]['kind']) =>
        claim?.receipts.some((receipt) => receipt.kind === kind) === true ? 'recorded' : 'missing'
      const childrenOnHold = (children.get(id) ?? []).filter((child) => open.has(child))
      return [
        id,
        {
          specification: 'registered',
          implementation: claim?.stage ?? 'unassessed',
          automated,
          cases,
          uncovered,
          childrenOnHold,
          firstFailure: proof('red'),
          integration: proof('integration'),
          native: required.includes('native') ? proof('native') : 'not applicable',
          performance: proof('performance'),
          release: open.has(id) || errors.length > 0 ? 'hold' : 'ready',
        },
      ] as const
    }),
  )
  return {
    errors: [...new Set(errors)],
    open: [...open],
    stages,
    phases,
    ready: errors.length === 0 && open.size === 0 && registry.size > 0 && ran !== undefined,
  }
}
