import { spawn } from 'node:child_process'
import { mkdtemp, rm } from 'node:fs/promises'
import { tmpdir } from 'node:os'
import { join } from 'node:path'
import { fileURLToPath } from 'node:url'

const root = fileURLToPath(new URL('../../../', import.meta.url))
const folder = await mkdtemp(join(tmpdir(), 'office-check-')),
  report = join(folder, 'tests.xml')
const serial = process.env.OFFICE_CHECK_SERIAL === '1'
const steps = [
  ['rules', 'packages/checks/run/rules.mjs'],
  ['types', 'packages/checks/run/types.mjs'],
  ['lint', 'packages/checks/run/lint.mjs'],
  ['format', 'packages/checks/run/format.mjs'],
  ['known gaps', 'packages/checks/run/capabilities.mjs'],
  ['inventory', 'packages/checks/factory/inventory.ts'],
  ['tests', 'packages/checks/factory/runtime/tests.ts', '--report=' + report, ...(serial ? ['--workers=1'] : [])],
]
const started = performance.now()
const run = ([name, ...args]) =>
  new Promise((done) => {
    const env = name === 'lint' ? { ...process.env, GOMEMLIMIT: process.env.GOMEMLIMIT ?? '1536MiB' } : process.env
    const child = spawn(process.execPath, ['--no-env-file', '--no-install', ...args], { cwd: root, env })
    let out = ''
    child.stdout.on('data', (part) => {
      out += part
    })
    child.stderr.on('data', (part) => {
      out += part
    })
    child.on('close', (code) => done({ name, code, out }))
  })
const results = []
for (const step of steps) results.push(await run(step))
try {
  results.push(await run(['expanded', 'packages/checks/factory/expanded.ts', report]))
} finally {
  await rm(folder, { recursive: true, force: true })
}
for (const r of results) console.log(`\n== ${r.name}: ${r.code === 0 ? 'passed' : 'FAILED'}\n${r.out.trim()}`)
console.log(`\n${Math.round((performance.now() - started) / 100) / 10} s`)
process.exitCode = results.some((r) => r.code !== 0) ? 1 : 0
