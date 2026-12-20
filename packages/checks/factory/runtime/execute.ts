import { mkdtemp, readFile, rm } from 'node:fs/promises'
import { tmpdir } from 'node:os'
import { join } from 'node:path'
import { element, elementsOf, readXml, writeXml, type Element } from '@office/ooxml'
import { run } from '../closed/programs.ts'
import { InvalidRun, nativeResults } from './junit.ts'

export function argumentsFor(files: readonly string[], workers: number, output: string): readonly string[] {
  if (files.length === 0 || !Number.isInteger(workers) || workers < 1 || workers > 6) throw new InvalidRun('Choose test files and one to six workers')
  return ['test', '--no-env-file', '--no-install', '--isolate', '--parallel=' + String(workers), '--timeout=30000', '--reporter=junit', '--reporter-outfile=' + output, ...files.map((file) => './' + file)]
}

const groupSize = 32
const highMemory = (file: string): boolean => file === 'packages/checks/src/access/hostile-files.test.ts' || file === 'packages/checks/src/access/slow-patterns.test.ts'

function* groupsOf(files: readonly string[]): Generator<readonly string[]> {
  let group: string[] = []
  for (const file of files) {
    if (highMemory(file)) {
      if (group.length > 0) yield group
      yield [file]
      group = []
    } else {
      group.push(file)
      if (group.length === groupSize) { yield group; group = [] }
    }
  }
  if (group.length > 0) yield group
}

export async function execute(root: string, files: readonly string[], workers: number, shows: boolean) {
  if (files.length === 0 || new Set(files).size !== files.length) throw new InvalidRun('Choose a nonempty set of distinct test files')
  const folder = await mkdtemp(join(tmpdir(), 'office-test-')), deadline = performance.now() + 240 * 60_000
  const suites: Element[] = []
  let tests = 0, failures = 0
  try {
    for (const group of groupsOf(files)) {
      const output = join(folder, String(suites.length) + '.xml')
      const seconds = Math.floor((deadline - performance.now()) / 1000)
      if (seconds <= 0) throw new InvalidRun('Test process timed out')
      const result = await run(process.execPath, argumentsFor(group, Math.min(group.length, workers), output), { in: root, minutes: seconds / 60, shows })
      if (result.tookTooLong) throw new InvalidRun('Test process timed out')
      const raw = await readFile(output, 'utf8'), report = nativeResults(raw)
      const failed = report.tests.filter((one) => one.state !== 'passed').length
      if (result.code !== (failed > 0 ? 1 : 0)) throw new InvalidRun('Process exit disagrees with test report')
      if (Object.keys(report.inventory).length !== group.length || group.some((path) => !Object.hasOwn(report.inventory, path))) throw new InvalidRun('Different suites ran than requested')
      tests += report.tests.length
      failures += failed
      suites.push(...elementsOf(readXml(raw)))
    }
    const xml = writeXml(element('testsuites', { tests, failures, skipped: 0, errors: 0 }, suites))
    return { ...nativeResults(xml), xml, failed: failures > 0 }
  } finally {
    await rm(folder, { recursive: true, force: true })
  }
}
