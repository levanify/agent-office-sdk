import { deepStrictEqual, match, ok } from 'node:assert/strict'
import { execFile } from 'node:child_process'
import { cp, mkdir, mkdtemp, readdir, readFile, rm, writeFile } from 'node:fs/promises'
import { tmpdir } from 'node:os'
import { join } from 'node:path'
import { fileURLToPath } from 'node:url'
import { promisify } from 'node:util'
import { filesInGuide } from './guide.ts'

const here = fileURLToPath(new URL('../../../../packaging/', import.meta.url)),
  guide = filesInGuide(await readFile(join(here, '../docs/guide/use-a-deck-without-a-server.md'), 'utf8')),
  folder = await mkdtemp(join(tmpdir(), 'office-deck-')),
  packed = join(here, 'dist/archives')
const run = async (...args: readonly string[]) =>
  (await promisify(execFile)(process.execPath, ['--no-env-file', ...args], { cwd: folder })).stdout

try {
  deepStrictEqual(
    guide.map((file) => file.name),
    ['package.json', 'report.ts'],
  )
  await mkdir(join(folder, 'archives'))
  for (const { name, text } of guide) await writeFile(join(folder, name), text)
  for (const name of await readdir(packed))
    if (/^office-(core|ooxml|draw|deck)-/.test(name)) await cp(join(packed, name), join(folder, 'archives', name))
  await run('install', '--prefer-offline', '--ignore-scripts')
  deepStrictEqual((await readdir(join(folder, 'node_modules/@office'))).sort(), ['core', 'deck', 'draw', 'ooxml'])
  match(await run('--no-install', 'report.ts'), /Ferries a day/)
  const png = await readFile(join(folder, 'Harbour.png'))
  deepStrictEqual([png.readUInt32BE(16), png.readUInt32BE(20)], [1920, 1080])
  ok((await readFile(join(folder, 'Harbour.pptx'))).length > 1000)
  process.stdout.write('A deck was opened, edited, read, drawn and saved with four packages and no server.\n')
} finally {
  await rm(folder, { recursive: true, force: true })
}
