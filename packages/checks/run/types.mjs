import { spawn } from 'node:child_process'
import { fileURLToPath } from 'node:url'

const root = fileURLToPath(new URL('../../../', import.meta.url))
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
