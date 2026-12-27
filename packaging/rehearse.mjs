import { execFile, spawn } from 'node:child_process'
import { createHash, randomBytes } from 'node:crypto'
import { once } from 'node:events'
import { createWriteStream } from 'node:fs'
import { mkdir, mkdtemp, readdir, readFile, rm, writeFile } from 'node:fs/promises'
import { tmpdir } from 'node:os'
import { join } from 'node:path'
import { fileURLToPath } from 'node:url'
import { parseArgs, promisify } from 'node:util'
import { localTag } from './image-tag.mjs'

const { values } = parseArgs({
  options: {
    tag: { type: 'string' },
    from: { type: 'string', default: 'origin/main' },
    offline: { type: 'boolean', default: false },
  },
})
const run = promisify(execFile),
  root = fileURLToPath(new URL('..', import.meta.url)),
  out = join(root, 'packaging/dist'),
  git = async (...args) => (await run('git', ['-C', root, ...args])).stdout.trim(),
  commit = await git('rev-parse', 'HEAD')
if ((await git('status', '--porcelain')) !== '') throw new Error('Commit or remove every change first')
const tag = localTag(values.tag ?? `rehearsal-${commit.slice(0, 10)}`),
  logs = join(out, 'rehearsal', commit),
  done = []
await rm(logs, { recursive: true, force: true })
await mkdir(logs, { recursive: true })

async function follow(name, command, args, { cwd = root, env = {} } = {}) {
  const log = createWriteStream(join(logs, `${name}.log`), { flags: 'a' }),
    child = spawn(command, args, { cwd, env: { ...process.env, ...env }, stdio: ['ignore', 'pipe', 'pipe'] })
  let text = ''
  for (const stream of [child.stdout, child.stderr])
    stream.on('data', (part) => {
      text += part
      log.write(part)
    })
  const [code] = await once(child, 'close')
  await new Promise((go) => log.end(go))
  if (code !== 0) throw new Error(`${name} stopped with ${code}:\n${text.slice(-3000)}`)
  return text
}
const script = (name, file, ...args) =>
  follow(name, process.execPath, ['--no-env-file', '--no-install', `packaging/${file}.mjs`, ...args])
async function step(name, says, go) {
  const began = performance.now()
  process.stdout.write(`      ${says}\n`)
  const text = await go(),
    seconds = Math.round((performance.now() - began) / 1000),
    counted = /^\d+ good, \d+ bad$/m.exec(text)?.[0] ?? ''
  done.push({ name, says, seconds, counted })
  process.stdout.write(`good  ${name}: ${seconds} s${counted === '' ? '' : `, ${counted}`}\n`)
  return text
}

async function smoke(archive) {
  const folder = await mkdtemp(join(tmpdir(), 'office-rehearsal-')),
    port = 20_000 + Math.floor(Math.random() * 20_000),
    record = join(folder, 'record'),
    secret = randomBytes(24).toString('hex'),
    compose = (...args) => follow('smoke', 'docker', ['compose', ...args], { cwd: folder })
  try {
    await follow('smoke', 'tar', ['-xzf', archive, '-C', folder, '--strip-components', '1'])
    await mkdir(record)
    await writeFile(
      join(folder, '.env'),
      `COMPOSE_PROJECT_NAME=office-rehearsal-${randomBytes(3).toString('hex')}\nOFFICE_PORT=${port}\nOFFICE_RECORD=${record}\nOFFICE_PDF_PAGES=true\nHOST_APP_URL=http://localhost:1/\nHOST_APP_SECRET=${secret}\n`,
    )
    await follow('smoke', './start.sh', [], { cwd: folder })
    return await follow(
      'smoke',
      process.execPath,
      ['--no-env-file', '--no-install', 'packaging/try.mjs', `http://localhost:${port}`],
      { env: { HOST_APP_SECRET: secret } },
    )
  } finally {
    await compose('--profile', 'tools', 'down', '--volumes', '--timeout', '5')
    await rm(folder, { recursive: true, force: true, maxRetries: 5, retryDelay: 500 })
  }
}
async function checksums(files) {
  const lines = []
  for (const file of files)
    lines.push(
      `${createHash('sha256')
        .update(await readFile(join(out, file)))
        .digest('hex')}  ${file}`,
    )
  await writeFile(join(out, 'SHA256SUMS'), `${lines.join('\n')}\n`)
  return lines.join('\n')
}

try {
  await step('app', 'Build the app', () => follow('app', process.execPath, ['run', '--cwd', 'app', 'build']))
  await step('packages', 'Check the types and pack the ten packages', () => script('packages', 'packages'))
  await step('sdk-install', 'Follow the guide in a new project with the packed packages', () =>
    script('sdk-install', 'follow-guide'),
  )
  await step('image', 'Build the server and the tools', () =>
    script('image', 'image', '--tag', tag, ...(values.offline ? ['--offline'] : [])),
  )
  const [archive = ''] = (
    await step('bundle', 'Make the archive that people install', () => script('bundle', 'bundle', '--tag', tag))
  ).split('\n')
  await step('smoke', 'Install the archive and try every kind of file', () => smoke(archive))
  await step('engines', 'Calculate a large workbook with both engines', () => script('engines', 'try-engines', archive))
  await step('restore', 'Back up, restore on a new server, over the old one, and from a damaged backup', () =>
    script('restore', 'try-restore', archive),
  )
  await step('upgrade', `Upgrade from ${values.from} and go back, or say why its data cannot come along`, () =>
    script('upgrade', 'going-back', values.from),
  )
  const archives = (await readdir(join(out, 'archives'))).sort().map((name) => `archives/${name}`)
  await step('checksums', 'Write SHA256SUMS', () => checksums([archive.slice(out.length + 1), ...archives]))
  if ((await git('rev-parse', 'HEAD')) !== commit || (await git('status', '--porcelain')) !== '')
    throw new Error('The files changed during the rehearsal, so it says nothing about one commit')
  await writeFile(
    join(logs, 'summary.json'),
    `${JSON.stringify({ commit, tag, from: values.from, steps: done }, undefined, 2)}\n`,
  )
  process.stdout.write(`\nEverything passed on ${commit}. The logs are in ${logs}\n`)
} catch (error) {
  process.stdout.write(`BAD   ${error instanceof Error ? error.message : String(error)}\n\nThe logs are in ${logs}\n`)
  process.exitCode = 1
}
