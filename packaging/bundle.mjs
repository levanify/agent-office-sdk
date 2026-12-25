import { execFile } from 'node:child_process'
import { cp, mkdir, readFile, rm, writeFile } from 'node:fs/promises'
import { join } from 'node:path'
import { fileURLToPath } from 'node:url'
import { parseArgs, promisify } from 'node:util'
import { localTag, version } from './image-tag.mjs'

const { values } = parseArgs({ options: { tag: { type: 'string' } } })
const tag = localTag(values.tag)

const run = promisify(execFile),
  here = fileURLToPath(new URL('.', import.meta.url)),
  out = join(here, 'dist'),
  images = [`office-server:${tag}`, `office-tools:${tag}`, 'postgres:16']
const kinds = await Promise.all(
    images.map(async (image) =>
      (await run('docker', ['image', 'inspect', '--format', '{{.Architecture}}', image])).stdout.trim(),
    ),
  ),
  [cpu] = kinds
if (kinds.some((kind) => kind !== cpu))
  throw new Error(
    `The images are for different computers: ${images.map((image, i) => `${image} for ${kinds[i]}`).join(', ')}. Pull postgres:16 with --platform linux/${cpu}`,
  )
const name = `office-${tag}-${cpu}`,
  folder = join(out, name),
  archive = join(out, `${name}.tar.gz`)
await rm(folder, { recursive: true, force: true })
await mkdir(join(folder, 'settings'), { recursive: true })
const compose = await readFile(join(here, 'container/compose.yaml'), 'utf8')
const selected = compose
  .replaceAll('office-server:' + version, images[0])
  .replaceAll('office-tools:' + version, images[1])
await writeFile(join(folder, 'compose.yaml'), selected)
for (const file of ['start.sh', 'backup.sh', 'restore.sh']) await cp(join(here, 'container', file), join(folder, file))
for (const file of ['try.mjs', 'tried.mjs', 'talk.mjs']) await cp(join(here, file), join(folder, 'tools', file))
await cp(join(here, '../docs/guide'), join(folder, 'guide'), { recursive: true })
await cp(join(here, '../LICENSE'), join(folder, 'LICENSE'))
await cp(join(out, 'THIRD-PARTY-LICENCES.txt'), join(folder, 'THIRD-PARTY-LICENCES.txt'))
await writeFile(
  join(folder, 'settings/README.txt'),
  'Files for the server go here, such as licence.txt. The server sees this folder as /settings\n',
)
await run('docker', ['save', '--output', join(folder, 'images.tar'), ...images])
await run('tar', ['-czf', archive, '-C', out, name])
await rm(folder, { recursive: true })
const { stdout: parts } = await run('docker', [
  'run',
  '--rm',
  '--network',
  'none',
  images[0],
  'ls',
  '/app/node_modules/@napi-rs',
])
process.stdout.write(
  `${archive}\n${/canvas-linux/.test(parts) ? '' : 'THIS SERVER CANNOT DRAW PICTURES. Do not give this archive to a customer\n'}`,
)
