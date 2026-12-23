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
  ['packages/office-addins/README.md', 'The Office add-ins are in preview.'],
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

it('T20 starts the npm description of every package with Beta, and of the four preview packages with Preview [cap:WORK-H4]', () => {
  const script = "import { about } from './packaging/about.ts'; console.log(JSON.stringify({ about }))"
  const { status, stdout } = spawnSync(process.execPath, ['--no-env-file', '--no-install', '-e', script], {
    cwd: root,
    encoding: 'utf8',
  })
  expect(status).toBe(0)
  const { about } = packed.parse(JSON.parse(stdout))
  const marked = Object.keys(about).filter((name) => about[name]?.startsWith('Preview: '))
  expect(marked.toSorted()).toEqual(['board', 'office-addins', 'pdf', 'table'])
  expect(Object.values(about).filter((says) => says.startsWith('Beta: '))).toHaveLength(8)
  expect(Object.keys(about)).toHaveLength(12)
})

it.each([
  'README.md',
  'docs/release-1.md',
  'docs/guide/agents.md',
  'docs/guide/put-it-in-your-app.md',
  'docs/guide/run-it.md',
])('T20 says near the start of %s that this is a beta and to keep the originals [cap:WORK-H4]', async (path) => {
  const start = (await read(path)).slice(0, 1_500)
  expect(start).toContain('**Beta.**')
  expect(start).toContain('Keep the original of every file that matters')
})

it('T20 marks the Excel and PowerPoint add-ins as previews in Office and in their pane [cap:WORK-H4]', async () => {
  for (const [file, says] of [
    ['excel.xml', 'DisplayName DefaultValue="Agent Office Excel (preview)"'],
    ['powerpoint.xml', 'DisplayName DefaultValue="Agent Office PowerPoint (preview)"'],
    ['index.html', '<header>Agent Office <small>Preview</small></header>'],
  ] as const)
    expect(await read('packages/office-addins/' + file)).toContain(says)
})
