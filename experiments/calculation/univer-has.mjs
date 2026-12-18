// Does Univer's open code really have each of our 235 functions? Reads the list from the document and their code, and runs nothing of theirs.
import { readFileSync, readdirSync, statSync, existsSync } from 'node:fs'
import { join } from 'node:path'
const root = new URL('../..', import.meta.url).pathname
const theirs = join(root, 'reference/univer/packages/engine-formula/src/functions')
const text = readFileSync(join(root, 'docs/formula-coverage.md'), 'utf8')
const part = (from, to) => text.slice(text.indexOf(from), text.indexOf(to))
const ours = [...new Set([...part('## Group 1', 'Our throwaway calculator').matchAll(/`([A-Z][A-Z0-9.]*)`/g), ...part('| Area |', 'This list is my judgement').matchAll(/`([A-Z][A-Z0-9.]*)`/g)].map((m) => m[1]))]
/** True if this function, its parent class or whatever makes it works something out. The empty parent of all functions does not count, because it only returns an error. */
function calculates(file, name) {
  if (!existsSync(file) || file.endsWith('/base-function.ts')) return false
  const code = readFileSync(file, 'utf8')
  if (/^\s+(public |protected |override |async )*calculate\w*\s*\(/m.test(code)) return true
  const parent = new RegExp(`class ${name} extends (\\w+)`).exec(code)?.[1] ?? new RegExp(`const ${name}\\b[^=]*= (\\w+)`).exec(code)?.[1]
  const from = parent && new RegExp(`import \\{[^}]*\\b${parent}\\b[^}]*\\} from '([^']+)'`).exec(code)?.[1]
  if (!from?.startsWith('.')) return false
  const at = join(file, '..', from)
  return calculates(existsSync(`${at}.ts`) ? `${at}.ts` : join(at, 'index.ts'), parent)
}
/** In a function map, each line pairs a class with a name from the enum: [Irr, FUNCTION_NAMES_FINANCIAL.IRR]. The enum gives the name as a person types it. */
const working = new Set(), empty = []
for (const folder of readdirSync(theirs).filter((f) => existsSync(join(theirs, f, 'function-map.ts')))) {
  const typed = new Map([...readFileSync(join(theirs, folder, 'function-names.ts'), 'utf8').matchAll(/^\s*(\w+) = '([^']+)'/gm)].map((m) => [m[1], m[2]]))
  const map = readFileSync(join(theirs, folder, 'function-map.ts'), 'utf8')
  const place = new Map([...map.matchAll(/import \{ (\w+) \} from '(\.[^']+)'/g)].map((m) => [m[1], m[2]]))
  for (const [, made, key] of map.matchAll(/^\s*\[(\w+), FUNCTION_NAMES_\w+\.(\w+)\]/gm)) {
    const at = join(theirs, folder, place.get(made) ?? '?')
    ;(calculates(existsSync(`${at}.ts`) ? `${at}.ts` : join(at, 'index.ts'), made) ? working.add(typed.get(key)) : empty.push(typed.get(key)))
  }
}
const missing = ours.filter((n) => !working.has(n))
console.log(`Our list: ${ours.length}. Univer has code for ${working.size} functions. Of ours it lacks ${missing.length}${missing.length ? `: ${missing.join(' ')}` : ''}`)
if (empty.length) console.log(`Registered, but we found no calculation: ${empty.join(' ')}`)
if (missing.length) process.exitCode = 1
