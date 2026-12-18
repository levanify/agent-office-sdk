import { globSync, readFileSync } from 'node:fs'
import { fileURLToPath } from 'node:url'

const root = fileURLToPath(new URL('../../../', import.meta.url)), listed = new Map()
for (const line of readFileSync(`${root}docs/capabilities.md`, 'utf8').split('\n')) {
  const found = /^\| \**([A-Z]\d{2})\** \| ([^|]+) \|/.exec(line)
  if (found !== null && !listed.has(found[1])) listed.set(found[1], { does: found[2].trim(), unit: line.split('|').at(-2)?.trim() ?? '', tests: 0 })
}
for (const file of globSync('{packages,app,plugin,packaging}/**/*.test.{ts,tsx}', { cwd: root, exclude: (name) => name.includes('node_modules') })) {
  for (const [, words] of readFileSync(`${root}${file}`, 'utf8').matchAll(/\b(?:it|test)(?:\.each\([^)]*\))?\(\s*[`'"]([^`'"]*)/g)) for (const [id] of words.matchAll(/\b[A-Z]\d{2}\b/g)) { const capability = listed.get(id); if (capability !== undefined) capability.tests++ }
}
const unproven = [...listed].filter(([, c]) => c.tests === 0)
for (const [id, { does, unit }] of unproven) process.stdout.write(`${id}  ${unit.padEnd(10)} ${does}\n`)
process.stdout.write(`${listed.size - unproven.length} of ${listed.size} capabilities are named by a test. ${unproven.length} are not\n`)

const gaps = new Map([...readFileSync(`${root}docs/known-gaps.md`, 'utf8').matchAll(/^\| (K\d{2}) \| ([^|]+)/gm)].map(([, id, what]) => [id, { what: what.trim(), tests: 0 }])), unknown = new Set()
const inName = /['"`]((?:[A-Z]\d{2} )*K\d{2}(?: [A-Z]\d{2})*) (?=[A-Za-z$])/g, asNumber = /\bgap(?:: |\()'(K\d{2})'/g, left = /\b(?:it|test|describe)\.(?:skip|todo)\b.*/g
for (const file of globSync(['packages/**/*.{test,cases}.{ts,tsx}', 'packages/checks/lint/*.mjs', 'packages/checks/run/*.mjs', 'packages/checks/src/contracts/planned-changes.ts', 'packages/sheet/src/changing/two-people.ts'], { cwd: root, exclude: (name) => name.includes('node_modules') })) {
  const text = readFileSync(`${root}${file}`, 'utf8').replace(left, '')
  for (const [, words] of [...text.matchAll(inName), ...text.matchAll(asNumber)]) for (const [id] of words.matchAll(/K\d{2}/g)) { const gap = gaps.get(id); if (gap === undefined) unknown.add(`${id} in ${file}`); else gap.tests++ }
}
const open = [...gaps].filter(([, gap]) => gap.tests === 0)
for (const [id, { what }] of open) process.stdout.write(`${id} has no test: ${what}\n`)
for (const where of unknown) process.stdout.write(`${where} is not in docs/known-gaps.md\n`)
process.stdout.write(`${gaps.size - open.length} of ${gaps.size} known gaps are named by a test\n`)
if (open.length + unknown.size > 0 || gaps.size === 0) process.exitCode = 1
if (process.argv.includes('--all')) for (const [id, { does, tests }] of listed) process.stdout.write(`${id} ${String(tests).padStart(3)} ${does}\n`)
