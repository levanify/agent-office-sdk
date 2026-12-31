import { spawn } from 'node:child_process'
import { readFileSync } from 'node:fs'
import { join } from 'node:path'
import { fileURLToPath } from 'node:url'

const root = fileURLToPath(new URL('../../../', import.meta.url))
// A Bun without the command `bun check` runs the script `check` of package.json instead. That script starts this file again, without end, until the computer has no memory left.
const needed = JSON.parse(readFileSync(join(root, 'package.json'), 'utf8')).engines.bun,
  found = process.versions.bun ?? 'none'
if (found === 'none' || found.localeCompare(needed, 'en', { numeric: true }) < 0) {
  console.error(`The type check needs Bun ${needed} or newer, and this is ${found}. Install it: bun upgrade`)
  process.exit(1)
}
const run = (project) =>
  new Promise((done) => {
    const child = spawn(
      process.execPath,
      [
        '--no-env-file',
        '--no-install',
        'check',
        '--no-script',
        '--all',
        '--no-pretty',
        '--threads=2',
        '--force',
        '-p',
        `tsconfig.${project}.json`,
      ],
      { cwd: root },
    )
    let out = ''
    child.stdout.on('data', (part) => {
      out += part
    })
    child.stderr.on('data', (part) => {
      out += part
    })
    child.on('close', (code) => done({ project, code, out }))
  })
const only = process.argv[2]
const projects = ['engine', 'browser', 'server', 'beside'].filter((p) => only === undefined || p === only)
if (projects.length === 0 || process.argv.length > 3)
  throw Error('Choose one project: engine, browser, server or beside')
const results = []
for (const project of projects) results.push(await run(project))
for (const r of results) console.log(r.code === 0 ? `types ${r.project}: no problems` : `types ${r.project}:\n${r.out}`)
process.exitCode = results.some((r) => r.code !== 0) ? 1 : 0
