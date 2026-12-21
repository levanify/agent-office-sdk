import { execFileSync, spawnSync } from 'node:child_process'
import { lstatSync } from 'node:fs'
import { fileURLToPath } from 'node:url'

const cwd = fileURLToPath(new URL('../../../', import.meta.url))
const baseline = '76d305320669273486e800357a6eca37853297ea'
const roots = ['packages', 'app', 'plugin', 'packaging']
const write = process.argv[2] === '--write'
const targets = process.argv.slice(write ? 3 : 2).map((name) => name.replace(/^\.\//, '').replace(/\/$/, ''))
function git(...args) {
  return execFileSync('git', [...args, '--', ...roots], { cwd, encoding: 'utf8', maxBuffer: 16 * 1024 * 1024 })
    .split('\0')
    .filter(Boolean)
}
const changed = git('diff', '--name-only', '--no-renames', '--diff-filter=ACMT', '-z', baseline)
const added = git('ls-files', '--others', '--exclude-standard', '-z')
const files = [...new Set([...changed, ...added])].filter((path) => /\.[cm]?[jt]sx?$/.test(path))
for (const target of targets) {
  if (!files.some((path) => path === target || path.startsWith(target + '/')))
    throw Error('No changed source matches ' + target)
}
const paths = files
  .filter((path) => targets.length === 0 || targets.some((target) => path === target || path.startsWith(target + '/')))
  .sort()
for (const file of paths) if (!lstatSync(cwd + file).isFile()) throw Error('Expected a regular source file: ' + file)
for (let offset = 0; offset < paths.length; offset += 128) {
  const result = spawnSync(
    process.execPath,
    [
      '--no-env-file',
      '--no-install',
      'fmt',
      '--no-script',
      '--threads=2',
      '--no-config',
      '--no-editorconfig',
      '--no-semi',
      '--single-quote',
      '--print-width=120',
      ...(write ? [] : ['--check']),
      ...paths.slice(offset, offset + 128),
    ],
    { cwd, stdio: 'inherit' },
  )
  if (result.status !== 0) process.exitCode = 1
}
console.log('format: ' + paths.length + ' changed source files')
