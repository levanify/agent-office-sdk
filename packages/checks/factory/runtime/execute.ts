import { existsSync, readFileSync } from 'node:fs'
import { mkdtemp, readFile, rm } from 'node:fs/promises'
import { tmpdir } from 'node:os'
import { join } from 'node:path'
import { fileURLToPath } from 'node:url'
import { element, elementsOf, readXml, writeXml, type Element } from '@office/ooxml'
import { run, type Ran } from '../closed/programs.ts'
import { compiled } from './compiled.ts'
import { InvalidRun, nativeResults } from './junit.ts'
import { problemsIn, type Problem } from './problems.ts'

export const testTools = ['tests.config.ts', 'reporter.ts'] as const
const ownTools = fileURLToPath(new URL('../closed/run', import.meta.url))
interface Options {
  readonly sharesModules?: boolean
  readonly tools?: string
}
export function argumentsFor(
  files: readonly string[],
  workers: number,
  output: string,
  { sharesModules = false, tools = ownTools }: Options = {},
): readonly string[] {
  if (files.length === 0 || !Number.isInteger(workers) || workers < 1 || workers > 6)
    throw new InvalidRun('Choose test files and one to six workers')
  return [
    'node_modules/vitest/vitest.mjs',
    'run',
    '--config=' + join(tools, 'tests.config.ts'),
    sharesModules ? '--no-isolate' : '--isolate',
    '--maxWorkers=' + String(Math.min(files.length, workers)),
    '--reporter=default',
    '--reporter=' + join(tools, 'reporter.ts'),
    '--outputFile=' + output,
    ...files,
  ]
}

const alone = new Set([
  'packages/checks/src/access/hostile-files.test.ts',
  'packages/checks/src/access/slow-patterns.test.ts',
  'packages/checks/src/access/heavy-work.test.ts',
  'packages/checks/src/beside-chat/forty-files.test.ts',
  'packages/checks/src/server/large-files.test.ts',
  'packages/checks/src/server/five-browsers.test.ts',
  'packages/draw/src/charts/kept-in-newer-kinds.test.ts',
  'packages/sheet/src/changing/large-model-repairs.test.ts',
])

type Kind = 'alone' | 'task pane' | 'browser' | 'ordinary' | 'engine'
const sizes: Readonly<Record<Kind, number>> = { alone: 1, 'task pane': 8, browser: 8, ordinary: 16, engine: 32 }
const inAnEngine = /^packages\/(core|ooxml|draw|sheet|deck|doc|pdf)\/src\/.*\.test\.tsx?$/,
  leavesSomething = /process\.env|globalThis|\bvi\.|\bmock\b|spyOn|setSystemTime/
export const sharesModules = (file: string, source: string): boolean =>
  inAnEngine.test(file) && !alone.has(file) && !leavesSomething.test(source)
function kindOf(root: string, file: string): Kind {
  if (alone.has(file)) return 'alone'
  if (inAnEngine.test(file) && sharesModules(file, readFileSync(join(root, file), 'utf8'))) return 'engine'
  if (file.startsWith('packages/office-addins/src/')) return 'task pane'
  return /^packages\/checks\/src\/(beside-chat|access|factory|speed)\//.test(file) ? 'browser' : 'ordinary'
}
const mostAtOnce = (kind: Kind, workers: number): number =>
  kind === 'ordinary' || kind === 'engine' ? workers : kind === 'browser' ? Math.max(1, Math.floor(workers / 2)) : 1

interface Group {
  readonly kind: Kind
  readonly files: readonly string[]
}
export function longestFirst<G extends Pick<Group, 'files'>>(
  groups: readonly G[],
  seconds: Readonly<Record<string, number>>,
): readonly G[] {
  const lasts = ({ files }: G): number => files.reduce((sum, file) => sum + (seconds[file] ?? 1), 0)
  return groups.toSorted((a, b) => lasts(b) - lasts(a))
}
export function spread(
  files: readonly string[],
  size: number,
  seconds: Readonly<Record<string, number>>,
): readonly (readonly string[])[] {
  const lasts = (file: string): number => seconds[file] ?? 1,
    groups = Array.from({ length: Math.ceil(files.length / size) }, () => ({ total: 0, files: new Array<string>() }))
  for (const file of files.toSorted((a, b) => lasts(b) - lasts(a))) {
    const open = groups.filter((group) => group.files.length < size),
      lightest = open.reduce((least, group) => (group.total < least.total ? group : least))
    lightest.total += lasts(file)
    lightest.files.push(file)
  }
  return groups.map((group) => group.files.sort())
}
function groupsOf(
  root: string,
  files: readonly string[],
  workers: number,
  seconds: Readonly<Record<string, number>>,
): readonly Group[] {
  return [...Map.groupBy(files, (file) => kindOf(root, file))].flatMap(([kind, its]) =>
    spread(its, Math.min(sizes[kind], Math.ceil(its.length / mostAtOnce(kind, workers))), seconds).map((group) => ({
      kind,
      files: group,
    })),
  )
}
async function sideBySide(
  groups: readonly Group[],
  workers: number,
  does: (group: Group) => Promise<void>,
): Promise<void> {
  const waiting = groups.filter((group) => group.kind !== 'alone'),
    running = new Map<Promise<void>, Kind>(),
    has = (kind: Kind): number => [...running.values()].filter((one) => one === kind).length
  try {
    while (waiting.length > 0 || running.size > 0) {
      const next = waiting.findIndex(({ kind }) => has(kind) < mostAtOnce(kind, workers)),
        [group] = running.size < workers && next >= 0 ? waiting.splice(next, 1) : []
      if (group === undefined) {
        await Promise.race(running.keys())
        continue
      }
      const work: Promise<void> = does(group).finally(() => running.delete(work))
      running.set(work, group.kind)
    }
  } finally {
    await Promise.allSettled(running.keys())
  }
  for (const group of groups) if (group.kind === 'alone') await does(group)
}

function checked(result: Ran, raw: string, group: readonly string[]) {
  if (result.tookTooLong) throw new InvalidRun('Test process timed out')
  if (raw === '') throw new InvalidRun('Test process left no report')
  const report = nativeResults(raw)
  if (result.code !== (report.tests.some((one) => one.state !== 'passed') ? 1 : 0))
    throw new InvalidRun('Process exit disagrees with test report')
  if (
    Object.keys(report.inventory).length !== group.length ||
    group.some((path) => !Object.hasOwn(report.inventory, path))
  )
    throw new InvalidRun('Different suites ran than requested')
  return report
}

export async function execute(
  root: string,
  files: readonly string[],
  workers: number,
  shows: boolean,
  goesOnAfter?: (problems: readonly Problem[]) => void,
  seconds: Readonly<Record<string, number>> = {},
) {
  if (!Number.isInteger(workers) || workers < 1 || workers > 6) throw new InvalidRun('Choose one to six workers')
  if (files.length === 0 || new Set(files).size !== files.length)
    throw new InvalidRun('Choose a nonempty set of distinct test files')
  const folder = await mkdtemp(join(tmpdir(), 'office-test-')),
    deadline = performance.now() + 240 * 60_000
  const suites: Element[] = []
  const total = { groups: 0, tests: 0, failures: 0, broken: false }
  try {
    await sideBySide(
      longestFirst(groupsOf(root, files, workers, seconds), seconds),
      workers,
      async ({ kind, files: group }) => {
        const output = join(folder, String(total.groups++) + '.xml')
        const seconds = Math.floor((deadline - performance.now()) / 1000)
        if (seconds <= 0) throw new InvalidRun('Test process timed out')
        const result = await run(
          process.execPath,
          argumentsFor(group, 1, output, { sharesModules: kind === 'engine' }),
          {
            in: root,
            env: { ...process.env, NODE_COMPILE_CACHE: compiled },
            minutes: seconds / 60,
          },
        )
        if (shows) process.stdout.write(result.out)
        const raw = existsSync(output) ? await readFile(output, 'utf8') : ''
        let report
        try {
          report = checked(result, raw, group)
        } catch (error) {
          if (goesOnAfter === undefined || !(error instanceof InvalidRun)) throw error
          const found = problemsIn(raw)
          goesOnAfter(found.length > 0 ? found : group.map((file) => ({ file, why: `Its group: ${error.message}` })))
          total.broken = true
          return
        }
        const failed = report.tests.filter((one) => one.state !== 'passed').length
        if (failed > 0) goesOnAfter?.(problemsIn(raw))
        total.tests += report.tests.length
        total.failures += failed
        suites.push(...elementsOf(readXml(raw)))
      },
    )
    if (suites.length === 0 && total.broken) throw new InvalidRun('No group of tests gave a usable report')
    const xml = writeXml(
      element('testsuites', { tests: total.tests, failures: total.failures, skipped: 0, errors: 0 }, suites),
    )
    return { ...nativeResults(xml), xml, failed: total.failures > 0 || total.broken }
  } finally {
    await rm(folder, { recursive: true, force: true })
  }
}
