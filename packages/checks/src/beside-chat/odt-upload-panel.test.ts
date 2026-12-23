import { Buffer } from 'node:buffer'
import { readFile } from 'node:fs/promises'
import { join } from 'node:path'
import { fileFormats, fileKindForName } from '@office/core'
import { OfficePackage } from '@office/ooxml'
import { joinedTypes } from '@office/server'
import { expect, it } from 'vitest'
import { fontFolder } from '../access/office-with-real-files.ts'
import { odtFixture, story } from '../engines/odt-fixture.ts'
import { given, sent, textsOf } from '../server/changed-in-office.ts'
import { withInstalledClient } from '../server/installed-client.ts'
import { overHttp } from '../server/over-http.ts'
import { overMcp } from '../server/over-mcp.ts'
import { agentOf, company, good, idIn, joins, numberIn, type Caller } from '../server/test-office.ts'
import { Site } from './site.ts'

const pictures = process.env['PICTURES']
const plan = odtFixture({
  body: `${story}<x:p>Checked<d:annotation><x:p>private remark</x:p></d:annotation></x:p>`,
})
const launch: unknown = expect.arrayContaining([
  'Launch plan',
  expect.stringMatching(/^Ship on time/),
  'Budget',
  'Checked',
])
const leftOut: unknown = expect.arrayContaining([
  'Comments were left out.',
  expect.stringMatching(/^ODT conversion keeps/),
])
const wordOf = (bytes: Uint8Array) => OfficePackage.open(bytes).text('word/document.xml') ?? ''

it('F01 lists the ODT ending once among the document endings in every discovery surface [cap:DO-70]', async () => {
  expect(fileFormats.document.endings.filter((ending: string) => ending === 'odt')).toEqual(['odt'])
  expect(fileKindForName('Launch.plan.ODT')).toBe('document')
  const types = await joinedTypes(fontFolder)
  expect(types.filter((type) => type.endings.includes('odt')).map((type) => type.name)).toEqual(['document'])
})
it('F01 F02 opens an uploaded ODT file over HTTP and MCP with its notes, rights, retry and original [cap:DO-70]', async () => {
  const site = await Site.open()
  try {
    const acme = await site.found(),
      { boss, shared } = acme,
      author = await agentOf(boss),
      viewer = await agentOf(await joins(site.office, acme, 'reader', 'viewer')),
      outsider = await agentOf((await company(site.office, 'outside')).boss)
    for (const over of [
      (who: Caller) => overHttp(who, site.address).caller,
      (who: Caller) => overMcp(who, site.address),
    ]) {
      const owner = over(author),
        create = {
          type: 'document',
          title: 'Launch',
          in: shared,
          from: await sent(boss, 'Launch.odt', plan),
          changeId: author.changeId(),
        }
      const made = good(await owner.send('create', create)),
        id = idIn(made)
      expect(made).toHaveProperty('notes', leftOut)
      expect(idIn(good(await owner.send('create', create)))).toBe(id)
      expect(await textsOf(owner, id)).toEqual(launch)
      const revision = numberIn(await owner.read(id))
      await owner.edit(id, [{ edit: 'replaceText', find: 'on time', replacement: 'early' }])
      const word = wordOf(await given(owner, id))
      expect(word).toContain('early')
      expect(word).not.toContain('private remark')
      expect(wordOf(await given(owner, id, { revision }))).toContain('on time')
      expect(await given(owner, id, { format: 'original' })).toEqual(plan)
      expect(await over(viewer).send('download', { id, format: 'original' })).toHaveProperty('refused', 'not_allowed')
      expect(wordOf(await given(over(viewer), id))).toContain('early')
      expect(await over(outsider).send('fetch', { id, what: 'content' })).toHaveProperty('refused', 'not_found')
      const before = await textsOf(owner, id)
      const again = idIn(
        await owner.do('create', {
          ...create,
          from: await sent(boss, 'Launch.odt', plan),
          changeId: author.changeId(),
        }),
      )
      expect(again).not.toBe(id)
      expect(await textsOf(owner, id)).toEqual(before)
    }
    const owner = overHttp(author, site.address).caller
    const damaged: readonly (readonly [string, Uint8Array])[] = [
      ['cut short', plan.slice(0, 700)],
      ['another kind', odtFixture({ media: 'application/vnd.oasis.opendocument.presentation' })],
      ['signed', odtFixture({ files: [['META-INF/documentsignatures.xml', '<a/>']] })],
    ]
    for (const [name, bytes] of damaged) {
      const from = await sent(boss, name + '.odt', bytes)
      const answer = await owner.send('create', {
        type: 'document',
        title: name,
        in: shared,
        from,
        changeId: author.changeId(),
      })
      expect([name, answer]).toEqual([name, expect.objectContaining({ refused: 'invalid' })])
      expect(await owner.do('search', { query: name })).toHaveProperty('results', [])
    }
    for (const type of ['deck', 'spreadsheet']) {
      const from = await sent(boss, 'Launch.odt', plan)
      const answer = await owner.send('create', { type, title: 'Wrong', in: shared, from, changeId: author.changeId() })
      expect([type, answer]).toEqual([type, expect.objectContaining({ refused: 'invalid' })])
    }
    await withInstalledClient(async (connect) => {
      const from = await sent(boss, 'Installed.odt', plan)
      const made = good(
        await connect(author).act('create', {
          type: 'document',
          title: 'Installed',
          in: shared,
          from,
          changeId: author.changeId(),
        }),
      )
      expect(made.notes).toEqual(leftOut)
      const read = good(await connect(viewer).act('fetch', { id: idIn(made), what: 'content' }))
      expect(read.text?.map((line) => line.text)).toEqual(launch)
    })
  } finally {
    await site.close()
  }
}, 180_000)
it('F01 U10 uploads an ODT file in the browser, says what was left out and opens it for editing [cap:DO-70]', async () => {
  const site = await Site.open()
  try {
    const { boss, shared } = await site.found(),
      { page, problems } = await site.as(boss, `/files/${shared}`)
    await page.getByRole('button', { name: 'New', exact: true }).first().click()
    const [chooser] = await Promise.all([
      page.waitForEvent('filechooser'),
      page.getByRole('menuitem', { name: 'Upload files' }).click(),
    ])
    const kind = 'application/vnd.oasis.opendocument.text'
    await chooser.setFiles([{ name: 'Launch.odt', mimeType: kind, buffer: Buffer.from(plan) }])
    await expect.poll(() => page.getByText('Launch.odt: Comments were left out.').count(), { timeout: 20_000 }).toBe(1)
    await page.getByRole('button', { name: 'Launch', description: 'Rename', exact: true }).waitFor()
    const field = page.getByRole('textbox', { name: 'Document', exact: true }),
      id = new URL(page.url()).pathname.split('/').at(-1) ?? ''
    await field.waitFor()
    expect(await textsOf(boss, id)).toEqual(launch)
    await field.focus()
    await field.press('ControlOrMeta+End')
    await expect.poll(() => field.inputValue()).toBe('Checked')
    if (pictures !== undefined) await page.screenshot({ path: join(pictures, 'odt-upload.png') })
    await page.keyboard.type(' twice')
    await expect.poll(() => textsOf(boss, id), { timeout: 20_000 }).toContain('Checked twice')
    await page.getByRole('button', { name: 'Download', exact: true }).click()
    await page.getByRole('menuitem', { name: 'The file as it was uploaded' }).click()
    await expect.poll(() => page.getByText('without what was changed here since').count(), { timeout: 20_000 }).toBe(1)
    const [download] = await Promise.all([
      page.waitForEvent('download'),
      page.getByRole('button', { name: 'Download it anyway' }).click(),
    ])
    expect(download.suggestedFilename()).toBe('Launch.odt')
    expect(Buffer.compare(await readFile(await download.path()), Buffer.from(plan))).toBe(0)
    expect(problems).toEqual([])
  } finally {
    await site.close()
  }
}, 180_000)
