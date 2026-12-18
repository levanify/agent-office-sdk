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
if (process.argv.includes('--all')) for (const [id, { does, tests }] of listed) process.stdout.write(`${id} ${String(tests).padStart(3)} ${does}\n`)
