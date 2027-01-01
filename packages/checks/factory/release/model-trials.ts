import { Schema } from 'effect'
import { knownModels } from '../../src/engines/known-differences.data.ts'
import { modelFiles } from '../../src/engines/model-files.ts'
import { playChain } from '../../src/long-runs/frame.ts'
import { modelRuns } from '../../src/long-runs/model-runs.ts'
import { codeNow } from './all-tests.ts'
import { comparison, partition, modelPartitions } from './model-counts.ts'

export async function cleanBuild(): Promise<string> {
  const { isClean, commit } = await codeNow(process.cwd())
  if (!isClean) throw Error('N02 requires a clean committed build')
  return commit
}
export function identities(): string[] {
  const models = modelFiles().map((file) => file.hash)
  if (models.length !== knownModels.size || models.some((hash) => !knownModels.has(hash)))
    throw Error('N02 requires the complete known model set')
  return models
}
export async function unchanged({ build, models }: typeof comparison.Type) {
  const current = identities()
  if (
    (await cleanBuild()) !== build ||
    models.length !== current.length ||
    current.some((hash, i) => hash !== models[i])
  )
    throw Error('N02 model set or build changed during measurement')
}
export async function measureSeeds(models: readonly string[], seeds: readonly number[]) {
  const run = modelRuns['model-changes'],
    opened = run.opens(),
    chains = []
  for (const seed of seeds) {
    const { wrong, counts, steps } = await playChain(run, opened, { seed, length: 20 })
    if (wrong !== undefined)
      throw Error('N02 comparison failed at seed ' + String(seed) + ' on model ' + String((seed % models.length) + 1))
    chains.push({ seed, model: models[seed % models.length], steps: steps.length, counts })
  }
  return chains
}
export async function runPartition(input: unknown) {
  const { header, workers, index } = Schema.decodeUnknownSync(partition)(input)
  const seeds = modelPartitions(header, workers)[index]
  if (seeds === undefined) throw Error('N02 missing partition')
  await unchanged(header)
  const chains = await measureSeeds(header.models, seeds)
  await unchanged(header)
  return { header, workers, index, chains }
}
