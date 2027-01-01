import { copyFile, rm } from 'node:fs/promises'
import { join } from 'node:path'
import { BrokenXml } from '@office/ooxml'
import type { Place } from '../closed/fresh-copy.ts'
import { readIfThere } from '../closed/if-there.ts'
import { runClosed, type Allowed } from '../closed/run-closed.ts'
import { argumentsFor, testTools } from '../runtime/execute.ts'
import { InvalidRun, nativeResults } from '../runtime/junit.ts'
import { allTests, relatedTests } from './related.ts'

export interface Result {
  readonly state: 'passed' | 'failed' | 'could not run'
  readonly says: string
}
export type Results = ReadonlyMap<string, Result>
interface Wanted {
  readonly files: readonly string[] | 'all'
  readonly related?: boolean
  readonly leaveOut?: ReadonlySet<string>
  readonly workers?: number
  readonly allowed: Allowed
}

export const nameOf = (file: string, name: string): string => `${file} > ${name}`
export const fileOf = (name: string): string => name.split(' > ')[0] ?? name

function read(text: string, files: readonly string[], code: number): Results | undefined {
  try {
    const { details, inventory } = nativeResults(text, true)
    if (files.length !== Object.keys(inventory).length || files.some((file) => !Object.hasOwn(inventory, file)))
      return undefined
    if (code !== (details.some((one) => one.state === 'failed') ? 1 : 0)) return undefined
    const results = new Map<string, Result>()
    for (const { file, title, state, suite, failure } of details) {
      const stuck = title === '(unhandled error)',
        name = stuck ? file : nameOf(file, [...(suite ?? []), title].join(' '))
      if (results.get(name)?.state !== 'failed')
        results.set(name, {
          state: stuck ? 'could not run' : state === 'passed' ? 'passed' : 'failed',
          says: failure ?? '',
        })
    }
    return results
  } catch (error) {
    if (error instanceof InvalidRun || error instanceof BrokenXml) return undefined
    throw error
  }
}

export async function runTests(place: Place, wanted: Wanted): Promise<Results> {
  const { files, related = false, workers = 3 } = wanted,
    atOnce = workers * 5
  if (!Number.isInteger(workers) || workers < 1 || workers > 6) throw new Error('Choose one to six workers')
  if (files.length === 0) return new Map()
  const selected = files === 'all' ? allTests(place) : related ? await relatedTests(place, files) : files
  const all = selected.filter((file) => wanted.leaveOut?.has(file) !== true),
    results: [string, Result][] = []
  for (let at = 0; at < all.length; at += atOnce)
    results.push(...(await runSome(place, all.slice(at, at + atOnce), workers, wanted.allowed)))
  return new Map(results)
}

async function runSome(place: Place, files: readonly string[], workers: number, allowed: Allowed): Promise<Results> {
  const told = '.closed/results.xml',
    at = join(place.folder, told)
  await rm(at, { force: true })
  try {
    for (const name of testTools)
      await copyFile(new URL(`../closed/run/${name}`, import.meta.url), join(place.folder, '.closed', name))
    const ran = await runClosed(place, ['node', ...argumentsFor(files, workers, told, { tools: '.closed' })], {
      minutes: 45,
      ...allowed,
    })
    const text = await readIfThere(at),
      results = text === undefined || ran.tookTooLong ? undefined : read(text, files, ran.code)
    if (results !== undefined) return results
    if (ran.tookTooLong || files.length === 1)
      return new Map(
        files.map((file) => [
          file,
          {
            state: 'could not run',
            says: ran.tookTooLong
              ? 'It took too long and was stopped'
              : 'The test runner stopped without a complete result',
          },
        ]),
      )
    const middle = files.length >> 1
    return new Map([
      ...(await runSome(place, files.slice(0, middle), workers, allowed)),
      ...(await runSome(place, files.slice(middle), workers, allowed)),
    ])
  } finally {
    await rm(at, { force: true })
    for (const name of testTools) await rm(join(place.folder, '.closed', name), { force: true })
  }
}
