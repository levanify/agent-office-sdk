import { mkdtemp, readFile, rm } from 'node:fs/promises'
import { tmpdir } from 'node:os'
import { join } from 'node:path'
import { run } from '../closed/programs.ts'
import { InvalidRun, nativeResults } from './junit.ts'

export function argumentsFor(files: readonly string[], workers: number, output: string): readonly string[] {
  if (files.length === 0 || !Number.isInteger(workers) || workers < 1 || workers > 6) throw new InvalidRun('Choose test files and one to six workers')
  return ['test', '--no-env-file', '--no-install', '--isolate', '--parallel=' + String(workers), '--timeout=30000', '--reporter=junit', '--reporter-outfile=' + output, ...files.map((file) => './' + file)]
}

export async function execute(root: string, files: readonly string[], workers: number, shows: boolean) {
  const folder = await mkdtemp(join(tmpdir(), 'office-test-')), output = join(folder, 'report.xml')
  try {
    const result = await run(process.execPath, argumentsFor(files, workers, output), { in: root, minutes: 240, shows })
    if (result.tookTooLong) throw new InvalidRun('Test process timed out')
    const xml = await readFile(output, 'utf8'), report = nativeResults(xml)
    const failed = report.tests.some((one) => one.state !== 'passed')
    if (result.code !== (failed ? 1 : 0)) throw new InvalidRun('Process exit disagrees with test report')
    if (Object.keys(report.inventory).length !== files.length || files.some((path) => !Object.hasOwn(report.inventory, path))) throw new InvalidRun('Different suites ran than requested')
    return { ...report, xml, failed }
  } finally {
    await rm(folder, { recursive: true, force: true })
  }
}
