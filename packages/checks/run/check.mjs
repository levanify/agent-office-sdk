import { spawn } from 'node:child_process'
import { fileURLToPath } from 'node:url'

const root = fileURLToPath(new URL('../../../', import.meta.url))
const steps = [['rules', 'packages/checks/run/rules.mjs'], ['types', 'packages/checks/run/types.mjs'], ['lint', 'packages/checks/run/lint.mjs'], ['known gaps', 'packages/checks/run/capabilities.mjs'], ['tests', 'node_modules/vitest/vitest.mjs', 'run', '--reporter=dot']]
const started = performance.now()
const run = ([name, ...args]) => new Promise((done) => {
  const child = spawn(process.execPath, args, { cwd: root })
  let out = ''
  child.stdout.on('data', (part) => { out += part })
  child.stderr.on('data', (part) => { out += part })
  child.on('close', (code) => done({ name, code, out }))
})
const results = await Promise.all(steps.map(run))
for (const r of results) console.log(`\n== ${r.name}: ${r.code === 0 ? 'passed' : 'FAILED'}\n${r.out.trim()}`)
console.log(`\n${Math.round((performance.now() - started) / 100) / 10} s`)
process.exitCode = results.some((r) => r.code !== 0) ? 1 : 0
