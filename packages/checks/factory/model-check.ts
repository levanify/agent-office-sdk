import { link, mkdir, mkdtemp, readFile, readdir, rm, writeFile } from 'node:fs/promises'
import { join } from 'node:path'
import { parseArgs } from 'node:util'
import { z } from 'zod'
import { knownModels } from '../src/engines/known-differences.data.ts'
import { modelFiles } from '../src/engines/model-files.ts'
import { playChain } from '../src/long-runs/frame.ts'
import { modelRuns } from '../src/long-runs/model-runs.ts'
import { keepsFolder } from './gate/before.ts'
import { codeNow } from './release/all-tests.ts'
import { modelCounts } from './release/model-counts.ts'

const root = process.cwd()
async function cleanBuild(): Promise<string> {
  const { isClean, commit } = await codeNow(root)
  if (!isClean) throw new Error('N02 requires a clean committed build')
  return commit
}
function identities(): string[] {
  const models = modelFiles().map((file) => file.hash)
  if (models.length !== knownModels.size || models.some((hash) => !knownModels.has(hash)))
    throw new Error('N02 requires the complete known model set')
  return models
}

const { values } = parseArgs({ options: { chains: { type: 'string' } } })
const size = Number(values.chains ?? 0)
if (!Number.isSafeInteger(size) || size < 0) throw new Error('Choose a nonnegative number of model chains')
const build = await cleanBuild(),
  models = identities(),
  folder = join(keepsFolder(root), 'n02', build)
await mkdir(folder, { recursive: true, mode: 0o700 })
const batches: unknown[] = []
for (const name of (await readdir(folder)).filter((file) => file.endsWith('.json')).sort()) {
  batches.push(z.json().parse(JSON.parse(await readFile(join(folder, name), 'utf8'))))
}
const previous = modelCounts(build, models, batches)
async function measure(first: number) {
  if (first + size > 2_147_483_647) throw new Error('N02 would repeat the random generator')
  const run = modelRuns['model-changes'],
    opened = run.opens(),
    chains = []
  for (let seed = first; seed < first + size; seed++) {
    const { wrong, counts, steps } = await playChain(run, opened, { seed, length: 20 })
    if (wrong !== undefined)
      throw new Error(
        'N02 comparison failed at seed ' + String(seed) + ' on model ' + String((seed % models.length) + 1),
      )
    chains.push({ seed, model: models[seed % models.length], steps: steps.length, counts })
  }
  return { build, models, first, size, chains }
}
if (size > 0) {
  const next = await measure(previous.nextSeed)
  const result = modelCounts(build, models, [...batches, next])
  if ((await cleanBuild()) !== build || identities().some((hash, i) => hash !== models[i]))
    throw new Error('N02 model set or build changed during measurement')
  const temp = await mkdtemp(join(folder, 'pending-'))
  try {
    const file = join(temp, 'batch.json')
    await writeFile(file, JSON.stringify(next), { flag: 'wx', mode: 0o600 })
    await link(file, join(folder, String(next.first).padStart(10, '0') + '.json'))
  } finally {
    await rm(temp, { recursive: true, force: true })
  }
  process.stdout.write(JSON.stringify(result) + '\n')
} else {
  process.stdout.write(JSON.stringify(previous) + '\n')
  if (!previous.complete) process.exitCode = 1
}
