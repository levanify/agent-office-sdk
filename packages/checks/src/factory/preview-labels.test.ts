import { spawnSync } from 'node:child_process'
import { readFile } from 'node:fs/promises'
import { expect, it } from 'vitest'
import { z } from 'zod'

const root = new URL('../../../../', import.meta.url)
const read = async (path: string): Promise<string> =>
  (await readFile(new URL(path, root), 'utf8')).replaceAll(/\s+/g, ' ')
const meaning =
  'Preview means you can use it now, but it may change without our compatibility promise. Do not keep important files in it yet.'
const pdfLimit = '342 opened, and none of those could be displayed, searched or edited'
const packed = z.object({ about: z.record(z.string(), z.string()) })

it.each([
  ['packages/board/README.md', 'Boards are in preview.'],
  ['packages/table/README.md', 'Contact tables are in preview.'],
  ['packages/pdf/README.md', 'PDF editing is in preview.'],
])('T20 says in %s that the package is a preview and what that means [cap:WORK-H4]', async (path, says) => {
  const text = await read(path)
  expect(text).toContain(says)
  expect(text).toContain(meaning)
  expect(text).toContain('Known limits: ')
})

it.each([
  'README.md',
  'docs/status.md',
  'docs/release-1.md',
  'docs/guide/agents.md',
  'docs/guide/put-it-in-your-app.md',
])('T20 names the three previews in %s and keeps the PDF export out of them [cap:WORK-H4]', async (path) => {
  const text = await read(path)
  for (const says of ['Boards', 'Contact tables', 'PDF editing']) expect(text).toContain(says)
  expect(text).toContain(meaning)
  expect(text).toMatch(/PDF[^.]* is not a preview\./)
})

it('T20 gives the measured limit of PDF editing wherever its limits are listed [cap:WORK-H4]', async () => {
  for (const path of ['packages/pdf/README.md', 'docs/status.md', 'docs/release-1.md'])
    expect(await read(path), path).toContain(pdfLimit)
})

it('T20 starts the npm description of the three preview packages, and of no other, with the word Preview [cap:WORK-H4]', () => {
  const script = "import { about } from './packaging/about.ts'; console.log(JSON.stringify({ about }))"
  const { status, stdout } = spawnSync(process.execPath, ['--no-env-file', '--no-install', '-e', script], {
    cwd: root,
    encoding: 'utf8',
  })
  expect(status).toBe(0)
  const { about } = packed.parse(JSON.parse(stdout))
  const marked = Object.keys(about).filter((name) => about[name]?.startsWith('Preview: '))
  expect(marked.toSorted()).toEqual(['board', 'pdf', 'table'])
  expect(Object.keys(about)).toHaveLength(12)
})
