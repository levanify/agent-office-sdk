import { spawn } from 'node:child_process'
import { fileURLToPath } from 'node:url'

const root = fileURLToPath(new URL('../../../', import.meta.url))
const run = (project) => new Promise((done) => {
  const child = spawn(process.execPath, ['node_modules/typescript/bin/tsc', '-p', `tsconfig.${project}.json`, '--pretty', 'false'], { cwd: root })
  let out = ''
  child.stdout.on('data', (part) => { out += part })
  child.stderr.on('data', (part) => { out += part })
  child.on('close', (code) => done({ project, code, out }))
})
const only = process.argv[2]
const projects = ['engine', 'browser', 'server'].filter((p) => only === undefined || p === only)
const results = []
if (process.env.OFFICE_CHECK_SERIAL === '1') {
  for (const project of projects) results.push(await run(project))
} else results.push(...await Promise.all(projects.map(run)))
for (const r of results) console.log(r.code === 0 ? `types ${r.project}: no problems` : `types ${r.project}:\n${r.out}`)
process.exitCode = results.some((r) => r.code !== 0) ? 1 : 0
