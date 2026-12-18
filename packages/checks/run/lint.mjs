import { spawnSync } from 'node:child_process'
import { check, rules } from '../lint/rules.mjs'
import { judgePath } from '../lint/places.mjs'
import { parse } from '../lint/parse.mjs'
import { read, root, sourceFiles } from '../lint/source.mjs'

const only = process.argv.slice(2)
const exceptions = JSON.parse(read('exceptions.json'))
const today = new Date().toISOString().slice(0, 10)
const late = exceptions.filter((e) => e.until < today)
for (const e of late) console.log(`exceptions.json: the exception for ${e.file} (${e.rule}) ended on ${e.until}`)
const excused = (file, rule) => exceptions.some((e) => e.rule === rule && (e.file === file || e.file.endsWith('/*') && file.startsWith(e.file.slice(0, -1))))
let found = late.length
const say = (file, line, rule, message) => { if (excused(file, rule)) return; found++; console.log(`${file}:${line} [${rule}] ${message}`) }
for (const file of sourceFiles(only)) {
  const bad = judgePath(file)
  if (bad) say(file, 1, 'known-place', bad)
  if (file.endsWith('.md')) continue
  const text = read(file), source = parse(file, text)
  for (const hit of check(source, { file }, rules.filter((r) => !(bad && r.id === 'known-place')))) say(file, text.slice(0, hit.at).split('\n').length, hit.rule, hit.message)
}
const ox = spawnSync('node_modules/.bin/oxlint', ['--type-aware', '--format', 'unix', ...(only.length ? only : ['packages', 'app'])], { cwd: root, encoding: 'utf8', maxBuffer: 1e8 })
if (ox.status !== 0) { found++; console.log((ox.stdout + ox.stderr).trim().replaceAll(`${root}`, '')) }
console.log(found === 0 ? `lint: no problems (${rules.length} own rules, and Oxlint)` : `lint: ${found} problems`)
process.exitCode = found ? 1 : 0
