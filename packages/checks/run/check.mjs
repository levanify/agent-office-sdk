import { spawn } from 'node:child_process'
import { mkdtemp, readFile, rm } from 'node:fs/promises'
import { availableParallelism, tmpdir } from 'node:os'
import { join } from 'node:path'
import { fileURLToPath } from 'node:url'

const root = fileURLToPath(new URL('../../../', import.meta.url)),
  isAll = process.argv.includes('--all'),
  isSerial = process.env.OFFICE_CHECK_SERIAL === '1',
  lanes = isSerial ? 1 : Math.max(2, Math.floor(availableParallelism() / 2))
// The scripts `lint` and `typecheck` come in as words, so that package.json says what `check` runs.
const { scripts } = JSON.parse(await readFile(join(root, 'package.json'), 'utf8'))
const steps = [
  ...process.argv
    .slice(2)
    .filter((word) => !word.startsWith('--'))
    .map((words) => words.split(' ').at(-1))
    .map((name) => [name, ...scripts[name].replace(/^node /, '').split(' ')]),
  ['rules', 'packages/checks/run/rules.mjs'],
  ['format', 'packages/checks/run/format.mjs'],
  ['known gaps', 'packages/checks/run/capabilities.mjs'],
  ['inventory', 'packages/checks/factory/inventory.ts'],
  ...(isAll ? [] : [['expanded', 'packages/checks/factory/expanded.ts']]),
]
const started = performance.now(),
  failed = []
const run = ([name, ...args]) =>
  new Promise((done) => {
    const from = performance.now(),
      env = name === 'lint' ? { ...process.env, GOMEMLIMIT: process.env.GOMEMLIMIT ?? '1536MiB' } : process.env
    const child = spawn(process.execPath, args, { cwd: root, env })
    let out = ''
    const keep = (part) => {
      out += part
    }
    child.stdout.on('data', keep)
    child.stderr.on('data', keep)
    child.on('close', (code) => {
      if (code !== 0) failed.push(name)
      const seconds = Math.round((performance.now() - from) / 1000)
      console.log(`\n== ${name}: ${code === 0 ? 'passed' : 'FAILED'} in ${seconds} s\n${out.trim()}`)
      done()
    })
  })
await Promise.all(
  Array.from({ length: lanes }, async () => {
    for (let step = steps.shift(); step !== undefined; step = steps.shift()) await run(step)
  }),
)
if (isAll) {
  const folder = await mkdtemp(join(tmpdir(), 'office-check-')),
    report = join(folder, 'tests.xml')
  try {
    const workers = isSerial ? ['--workers=1'] : []
    await run(['tests', 'packages/checks/factory/runtime/tests.ts', '--report=' + report, ...workers])
    await run(['expanded', 'packages/checks/factory/expanded.ts', report])
  } finally {
    await rm(folder, { recursive: true, force: true })
  }
}
console.log(
  `\n${failed.length === 0 ? 'Passed' : `FAILED: ${failed.join(', ')}`} in ${Math.round((performance.now() - started) / 1000)} s`,
)
process.exitCode = failed.length === 0 ? 0 : 1
