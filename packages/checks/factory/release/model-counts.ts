import { z } from 'zod'

const changes = ['numbers', 'formulas copied', 'references', 'names', 'steering', 'into the model', 'circles'] as const
const fields = z.enum([...changes, 'compared', 'refused', 'undone', 'new circles taken back'])
const digest = z.string().regex(/^[a-f0-9]{16}$/)
const inventory = z
  .array(digest)
  .nonempty()
  .refine((models) => new Set(models).size === models.length)
const commit = z.string().regex(/^[a-f0-9]{40}$/)
const seed = z.int().positive().lt(2_147_483_647)
const chain = z.strictObject({
  seed,
  model: digest,
  steps: z.literal(20),
  counts: z.partialRecord(fields, z.int().min(0).max(20)),
})
const batch = z.strictObject({
  build: commit,
  models: inventory,
  first: seed,
  size: z.int().positive(),
  chains: z.array(chain),
})

export const comparison = batch
  .omit({ chains: true })
  .refine(({ first, size }) => size <= 2_147_483_647 - first, 'N02 would repeat the random generator')
export const workerCount = z.int().min(1).max(4)
type Comparison = z.infer<typeof comparison>
export function modelPartitions(header: Comparison, workers: number): number[][] {
  const { first, size, models } = comparison.parse(header)
  const groups = Array.from({ length: workerCount.parse(workers) }, (): number[] => [])
  for (let n = first; n < first + size; n++) {
    const group = groups[(n % models.length) % workers]
    if (group === undefined) throw Error('N02 missing worker')
    group.push(n)
  }
  return groups.filter((group) => group.length > 0)
}
export function orderedModelBatch(header: Comparison, replies: readonly unknown[]) {
  const info = comparison.parse(header)
  const parts = z.array(z.array(chain).nonempty()).nonempty().parse(replies)
  const chains = parts.flat().sort((a, b) => a.seed - b.seed)
  const result = { ...info, chains }
  if (chains.length !== info.size) throw Error('N02 incomplete model batch')
  for (const [i, step] of chains.entries()) checkStep(step, info.first + i, info.models)
  return result
}
function checkStep(step: z.infer<typeof chain>, nextSeed: number, models: readonly string[]) {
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
  commit.parse(build)
  const rows = inventory.parse(models).map((model) => ({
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
    const run = batch.parse(raw)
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

export const partition = z.strictObject({ header: comparison, workers: workerCount, index: z.int().min(0).max(3) })
export function checkedPartition(request: z.infer<typeof partition>, input: unknown) {
  const { header, workers, index, chains } = partition.extend({ chains: z.array(chain) }).parse(input)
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
