import { spawnSync } from 'node:child_process'
import { mkdirSync, realpathSync } from 'node:fs'
import { tmpdir } from 'node:os'
import { join, relative, resolve, sep } from 'node:path'
import { fileURLToPath } from 'node:url'
import { parseArgs } from 'node:util'
import { profile } from '../factory/closed/profile.ts'

const root = realpathSync(fileURLToPath(new URL('../../../', import.meta.url)))
const { values } = parseArgs({
  options: {
    into: { type: 'string', default: join(tmpdir(), 'agent-office-invented') },
    small: { type: 'string', default: '10000' },
  },
})
const small = Number(values.small)
function refuse(why) {
  console.log(why)
  process.exit(1)
}
if (!Number.isSafeInteger(small) || small < 0) refuse('Say how many small files with a whole number: --small 10000')
if (process.execArgv.some((arg) => arg.startsWith('--allow-fs-read')))
  refuse('This program may read the licensed models, so it makes nothing')
if (process.platform !== 'darwin') refuse('The synthetic writer requires a verified operating system sandbox')
function mustBeOutside(path) {
  const separate = (from, to) => relative(from, to).startsWith('..' + sep)
  if (!separate(root, path) || !separate(path, root))
    refuse('Choose a folder outside the repository. These files do not belong in it')
}
mustBeOutside(resolve(values.into))
mkdirSync(resolve(values.into), { recursive: true })
const into = realpathSync(values.into)
mustBeOutside(into)
const writer = fileURLToPath(new URL('./write-invented.mjs', import.meta.url))
const sources = [
  'core',
  'ooxml',
  'draw',
  'sheet',
  'deck',
  'doc',
  'checks/run',
  'checks/package.json',
  'checks/node_modules',
].map((part) => join(root, 'packages', part))
const policy = profile({
  folder: into,
  libraries: join(root, 'node_modules'),
  runtime: realpathSync(process.execPath),
  sources,
  directories: [join(root, 'packages'), join(root, 'packages/checks')],
  doors: [],
})
const args = ['-p', policy, process.execPath, writer, '--into', into, '--small', String(small)]
const result = spawnSync('/usr/bin/sandbox-exec', args, {
  cwd: into,
  env: { HOME: into, TMPDIR: into },
  stdio: 'inherit',
  timeout: 1_800_000,
})
if (result.error) throw result.error
process.exitCode = result.status ?? 1
