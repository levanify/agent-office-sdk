import { execFile } from 'node:child_process'
import { availableParallelism } from 'node:os'
import { checkTypes } from '../lint/by-type.mjs'
import { check, rules } from '../lint/rules.mjs'
import { judgePath } from '../lint/places.mjs'
import { closeParser, parse } from '../lint/parse.mjs'
import { absoluteImports, scriptFiles } from '../lint/scripts.mjs'
import { read, root, sourceFiles } from '../lint/source.mjs'
import { openProject } from '../lint/types.mjs'

const only = process.argv.slice(2)
const exceptions = JSON.parse(read('exceptions.json'))
const today = new Date().toISOString().slice(0, 10)
const late = exceptions.filter((e) => e.until < today)
for (const e of late) console.log(`exceptions.json: the exception for ${e.file} (${e.rule}) ended on ${e.until}`)
const excused = (file, rule) =>
  exceptions.some(
    (e) =>
      e.rule === rule &&
      e.imports === undefined &&
      (e.file === file || (e.file.endsWith('/*') && file.startsWith(e.file.slice(0, -1)))),
  )
let found = late.length
const say = (file, line, rule, message) => {
  if (excused(file, rule)) return
  found++
  console.log(`${file}:${line} [${rule}] ${message}`)
}
const permitted = new Map(
  exceptions
    .filter((e) => e.rule === 'import-map' && e.imports !== undefined && e.until >= today)
    .map((e) => [e.file, new Set(e.imports)]),
)
const inputs = only.length ? only : ['packages', 'app', 'packaging/image-archives.ts'],
  beside = only.length ? [] : ['packaging', 'experiments'],
  isSerial = process.env.OFFICE_CHECK_SERIAL === '1',
  threads = '--threads=' + (isSerial ? 2 : Math.max(2, Math.floor(availableParallelism() / 2)))
const judge = ({ args, paths }) =>
  new Promise((done) => {
    execFile(
      process.execPath,
      ['--no-env-file', '--no-install', ...args, threads, '--type-aware', '--format', 'unix', ...paths],
      { cwd: root, encoding: 'utf8', maxBuffer: 1e8 },
      (error, out, problems) => {
        done(error === null ? undefined : (out + problems).trim().replaceAll(root, '') || String(error))
      },
    )
  })
const delegated = ['typescript/no-misused-promises', 'react/refs'].flatMap((rule) => ['--rule', rule + ': off'])
const linters = [
  { args: ['lint', '--no-script', '--no-inline-config', '--all', ...delegated], paths: inputs },
  { args: ['--bun', 'run', 'oxlint'], paths: [...inputs, ...beside] },
].map(judge)
if (isSerial) await Promise.all(linters)
const paths = sourceFiles(only),
  bad = new Map(
    paths.flatMap((file) => {
      const problem = judgePath(file)
      return problem === undefined ? [] : [[file, problem]]
    }),
  )
for (const [file, problem] of bad) say(file, 1, 'known-place', problem)
const types = await openProject(root),
  code = paths.filter((f) => /\.tsx?$/.test(f) && !f.endsWith('.d.ts'))
const size = 128
async function lintBatch(batch) {
  const known = await types.sourcesOf(batch)
  const files = []
  for (const [i, file] of batch.entries())
    files.push({ file, source: known[i] ?? (await parse(file, read(file))), isTyped: known[i] !== undefined })
  const typed = files.filter((f) => f.isTyped),
    reached = await types.importsOf(typed)
  const lineOf = (source, at) => source.text.slice(0, at).split('\n').length
  for (const { file, source } of files)
    for (const hit of check(
      source,
      { file, permitted: permitted.get(file), found: (what) => reached.get(`${file} ${what}`) },
      rules.filter((r) => !(bad.has(file) && r.id === 'known-place')),
    ))
      say(file, lineOf(source, hit.at), hit.rule, hit.message)
  const sources = new Map(files.map((f) => [f.file, f.source]))
  for (const hit of await checkTypes(typed, types))
    say(hit.file, lineOf(sources.get(hit.file), hit.at), hit.rule, hit.message)
}
for (let start = 0; start < code.length; start += size) {
  const batch = code.slice(start, start + size)
  await lintBatch(batch)
  types.releaseSources()
  if (process.env.OFFICE_CHECK_PROFILE === '1')
    console.log('lint batch', batch.length, 'files rss', process.memoryUsage.rss())
}
await types.close()
for (const file of scriptFiles(root, only))
  for (const line of await absoluteImports(file, read(file)))
    say(
      file,
      line,
      'import-map',
      'Do not import by absolute path. It works on one computer only, and in a copy it reaches back into the real folder',
    )
await closeParser()
for (const said of await Promise.all(linters)) {
  if (said === undefined) continue
  found++
  console.log(said)
}
console.log(found === 0 ? `lint: no problems (${rules.length} own rules, Bun and Oxlint)` : `lint: ${found} problems`)
process.exitCode = found ? 1 : 0
