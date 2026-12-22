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
      if (step.seed !== nextSeed || row === undefined || step.model !== row.model)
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
