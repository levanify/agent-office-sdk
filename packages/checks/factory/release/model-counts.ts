import { Schema, Struct } from 'effect'
import { taking } from '@office/core'

const changes = ['numbers', 'formulas copied', 'references', 'names', 'steering', 'into the model', 'circles'] as const
const fields = Schema.Literals([...changes, 'compared', 'refused', 'undone', 'new circles taken back'])
const digest = Schema.String.check(Schema.isPattern(/^[a-f0-9]{16}$/))
const inventory = Schema.Array(digest).check(
  Schema.isMinLength(1),
  Schema.makeFilter((models) => new Set(models).size === models.length),
)
const commit = Schema.String.check(Schema.isPattern(/^[a-f0-9]{40}$/))
const seed = Schema.Int.check(Schema.isGreaterThan(0), Schema.isLessThan(2_147_483_647))
const chain = taking({
  seed,
  model: digest,
  steps: Schema.Literal(20),
  counts: Schema.Record(
    fields,
    Schema.optional(Schema.Int.check(Schema.isGreaterThanOrEqualTo(0), Schema.isLessThanOrEqualTo(20))),
  ),
})
const batch = taking({
  build: commit,
  models: inventory,
  first: seed,
  size: Schema.Int.check(Schema.isGreaterThan(0)),
  chains: Schema.Array(chain),
})

export const comparison = taking(Struct.omit(batch.fields, ['chains'])).check(
  Schema.makeFilter(({ first, size }) => size <= 2_147_483_647 - first, {
    message: 'N02 would repeat the random generator',
  }),
)
export const workerCount = Schema.Int.check(Schema.isGreaterThanOrEqualTo(1), Schema.isLessThanOrEqualTo(4))
type Comparison = typeof comparison.Type
export function modelPartitions(header: Comparison, workers: number): number[][] {
  const { first, size, models } = Schema.decodeUnknownSync(comparison)(header)
  const groups = Array.from({ length: Schema.decodeUnknownSync(workerCount)(workers) }, (): number[] => [])
  for (let n = first; n < first + size; n++) {
    const group = groups[(n % models.length) % workers]
    if (group === undefined) throw Error('N02 missing worker')
    group.push(n)
  }
  return groups.filter((group) => group.length > 0)
}
export function orderedModelBatch(header: Comparison, replies: readonly unknown[]) {
  const info = Schema.decodeUnknownSync(comparison)(header)
  const parts = Schema.decodeUnknownSync(
    Schema.Array(Schema.Array(chain).check(Schema.isMinLength(1))).check(Schema.isMinLength(1)),
  )(replies)
  const chains = parts.flat().sort((a, b) => a.seed - b.seed)
  const result = { ...info, chains }
  if (chains.length !== info.size) throw Error('N02 incomplete model batch')
  for (const [i, step] of chains.entries()) checkStep(step, info.first + i, info.models)
  return result
}
function checkStep(step: typeof chain.Type, nextSeed: number, models: readonly string[]) {
  if (step.seed !== nextSeed || step.model !== models[nextSeed % models.length])
    throw new Error('N02 unexpected seed or model')
  const counts = step.counts,
    refused = counts.refused ?? 0,
    undone = counts.undone ?? 0,
    reverted = counts['new circles taken back'] ?? 0
  const forward = changes.reduce((total, kind) => total + (counts[kind] ?? 0), 0)
  if (
    counts.compared !== step.steps ||
    forward + refused + undone !== step.steps ||
    reverted > forward - (counts.circles ?? 0)
  )
    throw new Error('N02 inconsistent change counts')
  return { counts, forward, reverted, refused, undone }
}

export function modelCounts(build: string, models: readonly string[], batches: readonly unknown[]) {
  Schema.decodeUnknownSync(commit)(build)
  const rows = Schema.decodeUnknownSync(inventory)(models).map((model) => ({
    model,
    compared: 0,
    accepted: 0,
    refused: 0,
    undone: 0,
    reverted: 0,
    missing: new Set(changes),
  }))
  let nextSeed = 1
  for (const raw of batches) {
    const run = Schema.decodeUnknownSync(batch)(raw)
    if (run.build !== build || run.models.length !== models.length || run.models.some((hash, i) => hash !== models[i]))
      throw new Error('N02 requires the same build and ordered model digests')
    if (run.first !== nextSeed || run.chains.length !== run.size)
      throw new Error('N02 requires complete consecutive batches')
    for (const step of run.chains) {
      const row = rows[nextSeed % models.length]
      if (row === undefined) throw Error('N02 unexpected model')
      const { counts, forward, reverted, refused, undone } = checkStep(step, nextSeed, models)
      row.compared += step.steps
      row.accepted += forward - reverted
      row.refused += refused
      row.undone += undone
      row.reverted += reverted
      for (const kind of changes)
        if ((counts[kind] ?? 0) > (kind === 'circles' ? 0 : reverted)) row.missing.delete(kind)
      nextSeed++
    }
  }
  return {
    nextSeed,
    complete: rows.every((row) => row.accepted >= 10_000 && row.missing.size === 0),
    rows: rows.map((row) => ({ ...row, missing: [...row.missing] })),
  }
}

export const partition = taking({
  header: comparison,
  workers: workerCount,
  index: Schema.Int.check(Schema.isGreaterThanOrEqualTo(0), Schema.isLessThanOrEqualTo(3)),
})
export function checkedPartition(request: typeof partition.Type, input: unknown) {
  const { header, workers, index, chains } = Schema.decodeUnknownSync(
    taking({ ...partition.fields, chains: Schema.Array(chain) }),
  )(input)
  const expected = request.header
  const seeds = modelPartitions(expected, request.workers)[request.index]
  if (
    index !== request.index ||
    workers !== request.workers ||
    header.build !== expected.build ||
    header.first !== expected.first ||
    header.size !== expected.size ||
    header.models.length !== expected.models.length ||
    header.models.some((hash, i) => hash !== expected.models[i]) ||
    seeds === undefined ||
    seeds.length !== chains.length ||
    chains.some((step, i) => step.seed !== seeds[i])
  )
    throw Error('N02 comparison worker returned a different partition')
  return chains
}
