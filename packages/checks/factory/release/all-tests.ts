import { globSync } from 'node:fs'
import { mkdir, mkdtemp, readFile, rename, rm, writeFile } from 'node:fs/promises'
import { join } from 'node:path'
import { z } from 'zod'
import { readIfThere } from '../closed/if-there.ts'
import { must, run } from '../closed/programs.ts'
import { keepsFolder } from '../gate/before.ts'
import type { Ran } from './standing.ts'

const Kept = z.strictObject({ commit: z.string(), tests: z.array(z.strictObject({ file: z.string(), title: z.string(), state: z.enum(['passed', 'failed', 'did not run']) })).readonly() }).readonly()
const Told = z.object({ success: z.boolean(), testResults: z.array(z.object({ name: z.string(), assertionResults: z.array(z.object({ title: z.string(), status: z.string() })) })) })
const inNames = /(?:\b(?:it|test)(?:\.\w+)?|\))\(\s*['"`]((?:[A-Z]\d{2} )+(?=[A-Za-z$])[^'"`\n]*)/g

export async function titlesIn(repository: string): Promise<readonly { readonly file: string; readonly title: string }[]> {
  const files = globSync('{packages,app,plugin,packaging}/**/*.{test,cases}.{ts,tsx}', { cwd: repository, exclude: (name) => name.includes('node_modules') })
  return (await Promise.all(files.map(async (file) => [...(await readFile(join(repository, file), 'utf8')).matchAll(inNames)].map(([, title = '']) => ({ file, title }))))).flat()
}
export interface Code { readonly commit: string; readonly isClean: boolean }
export async function codeNow(repository: string): Promise<Code> {
  const commit = (await must('git', ['rev-parse', 'HEAD'], { in: repository })).trim(), changed = await must('git', ['status', '--porcelain'], { in: repository })
  return { commit, isClean: changed.trim() === '' }
}
const fileFor = (repository: string, commit: string): string => join(keepsFolder(repository), 'release', `${commit}.json`)
export async function ranOn(repository: string, { commit, isClean }: Code): Promise<readonly Ran[] | undefined> {
  const kept = isClean ? await readIfThere(fileFor(repository, commit)) : undefined
  if (kept === undefined) return undefined
  const report = Kept.parse(JSON.parse(kept))
  return report.commit === commit ? report.tests : undefined
}
export async function runAll(repository: string, workers: number): Promise<'done' | 'not committed' | 'changed meanwhile' | 'no result'> {
  const before = await codeNow(repository), folder = join(keepsFolder(repository), 'release')
  if (!before.isClean) return 'not committed'
  await mkdir(folder, { recursive: true })
  await rm(fileFor(repository, before.commit), { force: true })
  const temp = await mkdtemp(join(folder, 'run-')), told = join(temp, 'told.json')
  try {
    const result = await run(process.execPath, ['node_modules/vitest/vitest.mjs', 'run', '--pool=forks', `--maxWorkers=${workers}`, '--reporter=json', `--outputFile=${told}`], { in: repository, minutes: 240 })
    const text = await readIfThere(told)
    if (text === undefined) return 'no result'
    await rename(told, join(folder, 'told.json'))
    const report = Told.parse(JSON.parse(text))
    const titles = await titlesIn(repository), tests = report.testResults.flatMap(({ name, assertionResults }): readonly Ran[] => {
      const file = name.slice(repository.length).replace(/^\//, '')
      return assertionResults.length === 0 ? titles.filter((one) => one.file === file).map((one) => ({ ...one, state: 'did not run' })) : assertionResults.map((one) => ({ file, title: one.title, state: one.status === 'passed' ? 'passed' : one.status === 'failed' ? 'failed' : 'did not run' }))
    })
    if (tests.length === 0 || result.tookTooLong) return 'no result'
    if ((!report.success || result.code !== 0) && !tests.some((test) => test.state === 'failed')) return 'no result'
    const after = await codeNow(repository)
    if (!after.isClean || after.commit !== before.commit) return 'changed meanwhile'
    const receipt = join(temp, 'receipt.json')
    await writeFile(receipt, JSON.stringify({ commit: before.commit, tests }))
    await rename(receipt, fileFor(repository, before.commit))
    return 'done'
  } finally {
    await rm(temp, { recursive: true, force: true })
  }
}
