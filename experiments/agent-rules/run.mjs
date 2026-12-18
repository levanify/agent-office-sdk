// node experiments/agent-rules/run.mjs              proves each rule on its own examples
// node experiments/agent-rules/run.mjs <folder>     counts what the rules find in other code
import { parse, ts } from '../core-types/compiler.mjs'
import { rules, check } from './rules.mjs'
import { twins } from './twins.mjs'
import { homeless, places } from './places.mjs'
import { readdirSync, readFileSync } from 'node:fs'
import { join } from 'node:path'

const folder = process.argv[2]
if (folder) {
  const files = readdirSync(folder, { recursive: true, withFileTypes: true }).filter((f) => f.isFile() && /\.tsx?$/.test(f.name) && !/\.d\.ts$|\.(spec|test|stories)\.tsx?$/.test(f.name) && !/node_modules|\/(dist|lib|__tests?__|mocks?|locale)(\/|$)/.test(f.parentPath)).map((f) => join(f.parentPath, f.name))
  const general = rules.filter((r) => !['import-map', 'known-place', 'folder-order', 'one-thing-one-file', 'one-door', 'hot-code', 'honest-tests'].includes(r.id))
  const counts = Object.fromEntries(general.map((r) => [r.id, 0])), start = performance.now(); let lines = 0
  for (const f of files) { const text = readFileSync(f, 'utf8'); lines += text.split('\n').length
    for (const hit of check(parse(f, text), { file: f.slice(folder.length), engine: true }, general)) counts[hit.rule]++ }
  console.log(`${files.length} files, ${lines} lines, ${((performance.now() - start) / 1000).toFixed(1)} s`); console.table(counts)
} else {
  let problems = 0
  for (const r of rules) {
    console.log(`\n${r.id}: ${r.stops}`)
    for (const kind of ['wrong', 'right']) for (const example of r[kind]) {
      const [file, code] = Array.isArray(example) ? example : [r.at ?? 'packages/react/src/workspace/tabs.ts', example], hits = check(parse(file, code), { file })
      const ok = kind === 'wrong' ? hits.some((h) => h.rule === r.id) : hits.length === 0
      console.log(`  ${ok ? (kind === 'wrong' ? 'refused ' : 'accepted') : 'PROBLEM '} ${kind === 'wrong' ? hits.find((h) => h.rule === r.id)?.message ?? code : `${code.split('\n').at(-1).slice(0, 90)}${Array.isArray(example) ? `  (${file})` : ''}`}`)
      if (!ok) { problems++; console.log('      ', hits) }
    }
  }
  // A folder that a plan names must have a place, or an agent is sent somewhere that the rules refuse.
  const docs = join(import.meta.dirname, '../../docs'), without = readdirSync(docs).filter((f) => f.endsWith('.md')).flatMap((f) => homeless(readFileSync(join(docs, f), 'utf8')).map((x) => `${x} in ${f}`))
  console.log(`\nplaces: ${places.length}. Folders that the plan names and that have none: ${without.join(', ') || 'none'}`)
  if (without.length || homeless('`server/pricing/`').length !== 1 || homeless('`packages/whiteboard/src/model/`').length !== 1) { problems++; console.log('  PROBLEM') }
  // Every folder that a place may use must exist in the same package, or the map allows something that nobody can write.
  const inside = (path) => /^packages\/(\w+|\{type\})/.exec(path)?.[0], lost = places.filter((p) => Array.isArray(p.uses)).flatMap((p) => p.uses.filter((u) => !places.some((q) => q.folder === u && (inside(q.path) === inside(p.path) || q.path.includes('{type}') || p.path.includes('{type}')))).map((u) => `${u} for ${p.path}`))
  if (lost.length) { problems++; console.log(`  PROBLEM the map allows what does not exist: ${lost.join(', ')}`) }
  // The same function under another name, in another file. A report for the reviewer, and not a reason to fail: two functions may look alike and mean different things.
  const first = 'export const total = (cells: number[]) => { let sum = 0; for (const cell of cells) { if (cell > 0) sum += cell } return sum }'
  const pairs = [['a copy with other names', 'export function add(list: readonly number[]) { let n = 0; for (const x of list) { if (x > 0) n += x } return n }'], ['an exact copy', first], ['one that compares the other way', first.replace('> 0', '< 0')], ['one that calls something else', first.replace('sum += cell', 'sum += round(cell)')], ['one that gives back another field', 'export const total = (x: number) => { const a = x * 5; const b = a + 1; const c = b * 2; return { a, b, c } }']]
  const expected = { 'a copy with other names': true, 'an exact copy': true, 'one that compares the other way': false, 'one that calls something else': false, 'one that gives back another field': false }
  console.log('\ntwins, reported and not refused: functions written again because nobody saw the first one')
  for (const [name, code] of pairs) { const found = twins([['a.ts', name.endsWith('field') ? code.replaceAll('c }', 'total }').replace('const c', 'const total') : first], ['b.ts', code]]).length > 0, ok = found === expected[name]; if (!ok) problems++; console.log(`  ${ok ? (found ? 'reported' : 'quiet   ') : 'PROBLEM '} ${name}`) }
  // The small editor is real code that was not written to please the rules. It lies in other folders than a product would, and it has comments, so five rules cannot judge it.
  console.log('\nthe small editor in experiments/front-end')
  const as = { 'states.ts': 'packages/sheet/src/editor/states/cells.ts', 'file.ts': 'packages/sheet/src/editor/open-file.ts', 'view.ts': 'packages/draw/src/editor/hooks/view.ts', 'hooks.ts': 'packages/draw/src/editor/hooks/use-cells.ts', 'grid.tsx': 'packages/sheet/src/editor/grid.tsx' }
  const spoiled = { 'states.ts': 'let last = 0\nexport const bump = () => ++last\n', 'file.ts': 'export const later = (go: () => void) => setTimeout(go, 5)\n', 'view.ts': 'export const half = (x: unknown) => x as string\n', 'hooks.ts': "import { useEffect } from 'react'\nexport const follow = useEffect\n", 'grid.tsx': "import { useMemo } from 'react'\nexport const keep = useMemo\n" }
  const fits = rules.filter((r) => !['import-map', 'folder-order', 'one-thing-one-file', 'known-place', 'no-comments'].includes(r.id))
  for (const [name, file] of Object.entries(as)) {
    const text = readFileSync(new URL(`../front-end/src/${name}`, import.meta.url), 'utf8'), clean = check(parse(file, text), { file }, fits), dirty = check(parse(file, text + spoiled[name]), { file }, fits), ok = !clean.length && dirty.length > 0; if (!ok) problems++
    console.log(`  ${ok ? 'accepted' : 'PROBLEM '} ${name}, and refused after we spoil it${clean.length ? `: ${clean.map((h) => h.rule)}` : ''}`)
  }
  // What an agent will write most often are edits and types of artifact. Our own examples of them must pass as they are.
  console.log('\nthe example edits in experiments/core-types')
  const written = { 'sheet.ts': 'packages/sheet/src/edits/rows/insert-rows.ts', 'draw.ts': 'packages/draw/src/edits/shapes/set-text.ts', 'whiteboard.ts': 'packages/draw/src/edits/notes/add-note.ts' }
  for (const [name, file] of Object.entries(written)) {
    const text = readFileSync(new URL(`../core-types/src/${name}`, import.meta.url), 'utf8').replaceAll("'./core.ts'", "'@office/core'"), own = fits.filter((r) => r.id !== 'one-door'), clean = check(parse(file, text), { file }, own), dirty = check(parse(file, `${text}\nconst shared = { m: new Map<string, number>() }.m\n`), { file }, own), ok = !clean.length && dirty.length === 1; if (!ok) problems++
    console.log(`  ${ok ? 'accepted' : 'PROBLEM '} ${name}, and refused after we spoil it${clean.map((h) => `\n      ${h.rule} at ${text.slice(h.at, h.at + 90).split('\n')[0]}: ${h.message}`).join('')}`)
  }
  const total = (kind) => rules.reduce((n, r) => n + r[kind].length, 0)
  console.log(`\n${rules.length} rules, ${total('wrong')} mistakes refused, ${total('right')} correct examples accepted, ${problems} problems`)
  process.exitCode = problems ? 1 : 0
}
