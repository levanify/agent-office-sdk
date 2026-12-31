import { link, mkdir, mkdtemp, readFile, readdir, rm, writeFile } from 'node:fs/promises'
import { join } from 'node:path'
import { parseArgs } from 'node:util'
import { Result, Schema } from 'effect'
import { readAs } from '@office/core'
import { run } from './closed/programs.ts'
import { cleanBuild, identities, measureSeeds, unchanged } from './release/model-trials.ts'
import { keepsFolder } from './gate/before.ts'
import {
  checkedPartition,
  modelCounts,
  modelPartitions,
  orderedModelBatch,
  workerCount,
  type comparison,
} from './release/model-counts.ts'
const root = process.cwd()
const args = process.argv.slice(2)
const workerError = 'Choose one to four model workers'
for (const [index, option] of args.entries()) {
  if (option === '--workers' && args[index + 1]?.startsWith('-') === true) throw Error(workerError)
}
const { values } = parseArgs({ args, options: { chains: { type: 'string' }, workers: { type: 'string' } } })
const workers = Number(values.workers ?? 1)
if (Result.isFailure(readAs(workerCount, workers))) throw Error(workerError)
const size = Number(values.chains ?? 0)
if (!Number.isSafeInteger(size) || size < 0) throw new Error('Choose a nonnegative number of model chains')
const build = await cleanBuild(),
  models = identities(),
  folder = join(keepsFolder(root), 'n02', build)
await mkdir(folder, { recursive: true, mode: 0o700 })
const batches: unknown[] = []
for (const name of (await readdir(folder)).filter((file) => file.endsWith('.json')).sort()) {
  batches.push(Schema.decodeUnknownSync(Schema.Json)(JSON.parse(await readFile(join(folder, name), 'utf8'))))
}
const previous = modelCounts(build, models, batches)
async function measure(header: typeof comparison.Type) {
  const parts = modelPartitions(header, workers)
  const replies = await Promise.allSettled(
    parts.map(async (seeds, index) => {
      if (parts.length === 1) return measureSeeds(header.models, seeds)
      const command = ['--no-env-file', '--no-install', join(root, 'packages/checks/factory/model-worker.ts')]
      const request = { header, workers, index }
      const child = await run(process.execPath, command, {
        in: root,
        says: JSON.stringify(request),
        minutes: Math.min(35000, 15 * seeds.length + 2),
      })
      if (child.code !== 0 || child.tookTooLong) {
        const message = /N02 comparison failed at seed \d+ on model \d+/.exec(child.out)?.[0]
        throw Error(message ?? 'N02 comparison worker failed for partition ' + String(index + 1))
      }
      return checkedPartition(request, Schema.decodeUnknownSync(Schema.Json)(JSON.parse(child.out)))
    }),
  )
  return orderedModelBatch(
    header,
    replies.map((reply) => {
      if (reply.status === 'rejected') throw reply.reason
      return reply.value
    }),
  )
}
if (size > 0) {
  const next = await measure({ first: previous.nextSeed, size, models, build })
  const result = modelCounts(build, models, [...batches, next])
  await unchanged(next)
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
