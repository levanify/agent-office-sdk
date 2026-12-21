import { globSync } from 'node:fs'
import { mkdir, mkdtemp, readFile, rename, rm, writeFile } from 'node:fs/promises'
import { join } from 'node:path'
import { BrokenXml } from '@office/ooxml'
import { z } from 'zod'
import { readIfThere } from '../closed/if-there.ts'
import { must } from '../closed/programs.ts'
import { discover, parallelism } from '../runtime/discovery.ts'
import { execute } from '../runtime/execute.ts'
import { missingCases, type Inventory } from '../runtime/inventory.ts'
import { InvalidRun, inventoryOf } from '../runtime/junit.ts'
import { keepsFolder } from '../gate/before.ts'
import type { Ran } from './standing.ts'

const Kept = z
  .strictObject({
    commit: z.string(),
    tests: z
      .array(
        z.strictObject({
          file: z.string(),
          suite: z.array(z.string()).readonly().optional(),
          title: z.string(),
          state: z.enum(['passed', 'failed', 'did not run']),
        }),
      )
      .readonly(),
  })
  .readonly()
const inNames = /(?:\b(?:it|test)(?:\.\w+)?|\))\(\s*['"`]((?:[A-Z]\d{2} )+(?=[A-Za-z$])[^'"`\n]*)/g

export async function titlesIn(
  repository: string,
): Promise<readonly { readonly file: string; readonly title: string }[]> {
  const files = globSync('{packages,app,plugin,packaging}/**/*.{test,cases}.{ts,tsx}', {
    cwd: repository,
    exclude: (name) => name.includes('node_modules'),
  })
  return (
    await Promise.all(
      files.map(async (file) =>
        [...(await readFile(join(repository, file), 'utf8')).matchAll(inNames)].map(([, title = '']) => ({
          file,
          title,
        })),
      ),
    )
  ).flat()
}
export interface Code {
  readonly commit: string
  readonly isClean: boolean
}
export async function codeNow(repository: string): Promise<Code> {
  const commit = (await must('git', ['rev-parse', 'HEAD'], { in: repository })).trim(),
    changed = await must('git', ['status', '--porcelain'], { in: repository })
  return { commit, isClean: changed.trim() === '' }
}
type RunKind = 'release' | 'speed'
const fileFor = (repository: string, commit: string, kind: RunKind): string =>
  join(keepsFolder(repository), kind, `${commit}.json`)
export async function ranOn(
  repository: string,
  { commit, isClean }: Code,
  expected: Inventory,
  kind: RunKind = 'release',
): Promise<readonly Ran[] | undefined> {
  const kept = isClean ? await readIfThere(fileFor(repository, commit, kind)) : undefined
  if (kept === undefined) return undefined
  const report = Kept.parse(JSON.parse(kept))
  return report.commit === commit && missingCases(expected, inventoryOf(report.tests)).length === 0
    ? report.tests
    : undefined
}
export async function runAll(
  repository: string,
  workers: number,
  expected: Inventory,
  kind: RunKind = 'release',
  showOutput = false,
): Promise<'done' | 'not committed' | 'changed meanwhile' | 'no result'> {
  const before = await codeNow(repository),
    folder = join(keepsFolder(repository), kind)
  if (!before.isClean) return 'not committed'
  await mkdir(folder, { recursive: true })
  await rm(fileFor(repository, before.commit, kind), { force: true })
  const temp = await mkdtemp(join(folder, 'run-'))
  try {
    const report = await execute(
      repository,
      discover(repository, kind === 'speed'),
      parallelism(kind === 'speed', String(workers)),
      showOutput,
    ).catch((error: unknown) => {
      if (error instanceof InvalidRun || error instanceof BrokenXml || /ENOENT/.test(String(error))) return undefined
      throw error
    })
    if (report === undefined || missingCases(expected, report.inventory).length > 0) return 'no result'
    const tests = report.details.map(({ file, title, state, suite }) => ({ file, title, state, suite }))
    const after = await codeNow(repository)
    if (!after.isClean || after.commit !== before.commit) return 'changed meanwhile'
    const receipt = join(temp, 'receipt.json')
    await writeFile(receipt, JSON.stringify({ commit: before.commit, tests }))
    await rename(receipt, fileFor(repository, before.commit, kind))
    return 'done'
  } finally {
    await rm(temp, { recursive: true, force: true })
  }
}
