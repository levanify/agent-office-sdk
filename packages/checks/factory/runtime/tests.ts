import { mkdtemp, readFile, realpath, rm, writeFile } from 'node:fs/promises'
import { tmpdir } from 'node:os'
import { dirname, join, relative } from 'node:path'
import { parseArgs } from 'node:util'
import { run } from '../closed/programs.ts'
import { discover, parallelism } from './discovery.ts'
import { requireBaseline } from './inventory.ts'
import { successfulRun } from './junit.ts'

const { values, positionals } = parseArgs({
  options: { workers: { type: 'string' }, report: { type: 'string' }, list: { type: 'boolean' }, speed: { type: 'boolean' } },
  allowPositionals: true,
})
const root = process.cwd(), speed = values.speed === true, workers = parallelism(speed, values.workers)
const report = values.report
if (report !== undefined) {
  const parent = await realpath(dirname(report)), temp = await realpath(tmpdir())
  if (!report.endsWith('.xml') || !parent.startsWith(temp + '/') || values.list === true) throw new Error('Use a private temporary directory for the XML report')
  await rm(report, { force: true })
}
const all = discover(root, speed), selected = new Set<string>()
for (const filter of positionals) {
  const path = relative(root, filter)
  const matches = all.filter((file) => file === path || file.startsWith(path + '/'))
  if (matches.length === 0) throw new Error('Unknown suite ' + filter)
  for (const file of matches) selected.add(file)
}
const files = positionals.length === 0 ? all : [...selected].sort()
if (files.length === 0) throw new Error('No tests found')
if (values.list === true) process.stdout.write(files.join('\n') + '\n')
else {
  const folder = await mkdtemp(join(tmpdir(), 'office-test-')), output = join(folder, 'report.xml')
  try {
    const args = ['test', '--no-env-file', '--no-install', '--isolate', '--parallel=' + String(workers), '--timeout=30000', '--reporter=junit', '--reporter-outfile=' + output, ...files.map((file) => './' + file)]
    const result = await run(process.execPath, args, { in: root, minutes: 240, shows: true })
    if (result.code !== 0 || result.tookTooLong) throw new Error('Test process failed')
    const xml = await readFile(output, 'utf8'), { inventory } = successfulRun(xml)
    if (Object.keys(inventory).length !== files.length || files.some((path) => !Object.hasOwn(inventory, path))) throw new Error('Different suites ran than requested')
    if (!speed && files.length === all.length) await requireBaseline(root, inventory)
    if (report !== undefined) await writeFile(report, xml, { flag: 'wx', mode: 0o600 })
  } finally {
    await rm(folder, { recursive: true, force: true })
  }
}
