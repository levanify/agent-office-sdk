import { existsSync } from 'node:fs'
import { mkdtemp, readFile, rm } from 'node:fs/promises'
import { tmpdir } from 'node:os'
import { join } from 'node:path'
import { element, elementsOf, readXml, writeXml, type Element } from '@office/ooxml'
import { run, type Ran } from '../closed/programs.ts'
import { InvalidRun, nativeResults } from './junit.ts'
import { problemsIn, type Problem } from './problems.ts'

export function argumentsFor(files: readonly string[], workers: number, output: string): readonly string[] {
  if (files.length === 0 || !Number.isInteger(workers) || workers < 1 || workers > 6)
    throw new InvalidRun('Choose test files and one to six workers')
  return [
    'test',
    '--no-env-file',
    '--no-install',
    '--isolate',
    '--parallel=' + String(Math.min(files.length, workers)),
    '--timeout=30000',
    '--reporter=junit',
    '--reporter-outfile=' + output,
    ...files.map((file) => './' + file),
  ]
}

const alone = new Set(
  [
    'access/hostile-files',
    'access/slow-patterns',
    'access/heavy-work',
    'beside-chat/forty-files',
    'server/large-files',
    'server/five-browsers',
    'server/bun-executable',
  ].map((part) => 'packages/checks/src/' + part + '.test.ts'),
)

function schedule(file: string) {
  if (alone.has(file)) return 'alone'
  if (file.startsWith('packages/office-addins/src/')) return 'serial'
  if (/^packages\/checks\/src\/(beside-chat|access|factory|speed)\//.test(file)) return 'serial'
  if (file.startsWith('packages/checks/src/')) return 'integration'
  return 'ordinary'
}

function* groupsOf(files: readonly string[], budget: number) {
  const cap = { alone: 1, serial: 8, integration: 12, ordinary: 32 }
  let start = 0
  while (start < files.length) {
    const kind = schedule(files[start] ?? '')
    let end = start + 1
    while (end < files.length && end - start < cap[kind] && schedule(files[end] ?? '') === kind) end++
    const workers = kind === 'alone' || kind === 'serial' ? 1 : kind === 'integration' ? Math.min(2, budget) : budget
    yield { group: files.slice(start, end), workers }
    start = end
  }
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
) {
  if (!Number.isInteger(workers) || workers < 1 || workers > 6) throw new InvalidRun('Choose one to six workers')
  if (files.length === 0 || new Set(files).size !== files.length)
    throw new InvalidRun('Choose a nonempty set of distinct test files')
  const folder = await mkdtemp(join(tmpdir(), 'office-test-')),
    deadline = performance.now() + 240 * 60_000
  const suites: Element[] = []
  let tests = 0,
    failures = 0,
    broken = false
  try {
    for (const { group, workers: count } of groupsOf(files, workers)) {
      const output = join(folder, String(suites.length) + '.xml')
      const seconds = Math.floor((deadline - performance.now()) / 1000)
      if (seconds <= 0) throw new InvalidRun('Test process timed out')
      const result = await run(process.execPath, argumentsFor(group, count, output), {
        in: root,
        minutes: seconds / 60,
        shows,
      })
      const raw = existsSync(output) ? await readFile(output, 'utf8') : ''
      let report
      try {
        report = checked(result, raw, group)
      } catch (error) {
        if (goesOnAfter === undefined || !(error instanceof InvalidRun)) throw error
        const found = problemsIn(raw)
        goesOnAfter(found.length > 0 ? found : group.map((file) => ({ file, why: `Its group: ${error.message}` })))
        broken = true
        continue
      }
      const failed = report.tests.filter((one) => one.state !== 'passed').length
      if (failed > 0) goesOnAfter?.(problemsIn(raw))
      tests += report.tests.length
      failures += failed
      suites.push(...elementsOf(readXml(raw)))
    }
    if (suites.length === 0 && broken) throw new InvalidRun('No group of tests gave a usable report')
    const xml = writeXml(element('testsuites', { tests, failures, skipped: 0, errors: 0 }, suites))
    return { ...nativeResults(xml), xml, failed: failures > 0 || broken }
  } finally {
    await rm(folder, { recursive: true, force: true })
  }
}
