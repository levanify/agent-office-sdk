// node experiments/core-types/run.mjs [--explain]
import { readdirSync, readFileSync } from 'node:fs'
import { join } from 'node:path'
import { here, problems, tsVersion, effectVersion } from './compiler.mjs'
import { mistakes, wrap } from './mistakes.mjs'

const list = mistakes.flatMap(([group, items]) => items.map(([name, wrong, right]) => ({ group, name, wrong, right })))
// Our own files get every option. An example may leave a name unused.
const src = Object.fromEntries(readdirSync(join(here, 'src')).map((f) => [join(here, 'src', f), readFileSync(join(here, 'src', f), 'utf8')])), files = {}
list.forEach((m, i) => { files[join(here, `pairs/${i}-wrong.ts`)] = wrap(m.wrong); files[join(here, `pairs/${i}-right.ts`)] = wrap(m.right) })
const own = problems(src), start = performance.now(), all = problems(files, { noUnusedLocals: false, noUnusedParameters: false }), took = performance.now() - start, of = (f) => all.filter((e) => e.file === join(here, f))
console.log(`TypeScript ${tsVersion}, effect ${effectVersion}. ${Object.keys(files).length} examples in ${(took / 1000).toFixed(1)} s`)
console.log(`Correct code: ${own.length === 0 ? 'compiles, and other packages can use its declarations' : 'FAILS'}`); own.forEach((e) => console.log('  ', e.file?.replace(here, ''), e.text.slice(0, 400)))
let bad = own.length, group
list.forEach((m, i) => {
  const wrong = of(`pairs/${i}-wrong.ts`), right = of(`pairs/${i}-right.ts`), ok = wrong.length > 0 && right.length === 0
  if (!ok) bad++
  if (m.group !== group) console.log(`\n${group = m.group}`)
  console.log(`  ${ok ? 'refused' : 'PROBLEM'}  ${m.name}`)
  if (!ok || process.argv.includes('--explain')) { wrong.slice(0, 1).forEach((e) => console.log('      wrong:', e.text.slice(0, 230))); if (!wrong.length) console.log('      wrong version compiles'); right.forEach((e) => console.log('      right version fails:', e.text.slice(0, 300))) }
})
console.log(`\n${list.length} mistakes, ${bad} problems`)
process.exitCode = bad ? 1 : 0
