import { readFile } from 'node:fs/promises'
import { actionClient } from '@office/core'
import { ownList } from '@office/server'
import { expect, it } from 'vitest'
import { z } from 'zod'
import { agentOf, good, joins } from '../server/test-office.ts'
import { saved, until } from './hands.ts'
import { Site } from './site.ts'

const fields = [
  { id: 'f_1', kind: 'text', label: 'Name', required: true },
  { id: 'f_2', kind: 'email', label: 'Work', required: true },
  { id: 'f_3', kind: 'phone', label: 'Phone', required: false },
  { id: 'f_4', kind: 'url', label: 'Website', required: false },
]
const object = z.object({
  id: z.string(),
  record: z.object({ cells: z.array(z.object({ display: z.string().nullable(), value: z.string().nullable() })) }),
})

it('U02 A02 edits a contact alongside a typed agent and reopens the downloaded table [cap:RT-01] [cap:CMD-RECORDS-CREATE-TABLE]', async () => {
  const current = await ownList()
  const announcements = Object.fromEntries(
    ['createTable', 'addRecord', 'setField', 'deleteRecord'].map((name) => ['edit records ' + name, '2026-12-21']),
  )
  const site = await Site.open({
    contactTables: true,
    announced: { ...current, announced: { ...current.announced, ...announcements } },
  })
  try {
    const company = await site.found(),
      { boss, shared } = company
    const agent = await agentOf(await joins(site.office, company, 'writer', 'editor'))
    const sdk = actionClient((name, body) => agent.send(name, body))
    const folder = '/folders/' + shared
    const { page, problems } = await site.as(boss, folder)
    const editor = page.getByRole('region', { name: 'Contact tables' })
    const button = (name: string) => page.getByRole('button', { name, exact: true })
    const entry = (name: string) => page.getByRole('menuitem', { name, exact: true })
    const input = (name: string) => editor.getByLabel(name, { exact: true })
    await button('New').first().click()
    await entry('Contact tables').click({ timeout: 10000 })
    const dialog = page.getByRole('dialog')
    await dialog.getByLabel('Name', { exact: true }).fill('Directory')
    await dialog.getByRole('button', { name: 'Create', exact: true }).click()
    await editor.waitFor()
    const id = new URL(page.url()).pathname.split('/').at(-1)
    if (id === undefined || id === '') throw Error('Missing contact file')
    await button('New table').click()
    await input('Table name').fill('People')
    await input('Field 2 name').fill('Work')
    await input('Field 2 required').check()
    await button('Create table').click()
    await saved(page)
    const fetchObjects = async (place?: string) =>
      good(await sdk.act('fetch', { id, what: 'object', ...(place === undefined ? {} : { place }) }))
    await until(async () => (await fetchObjects()).objects?.map((item) => item.fields), [fields])
    const [header] = z.tuple([z.object({ id: z.string() })]).parse((await fetchObjects()).objects)
    const table = header.id
    const rows = async () => z.array(object).parse((await fetchObjects(table)).objects)
    await button('Add contact').click()
    const name = 'Zoë, QA'
    await input('Name').fill(name)
    await input('Work').fill('not an email')
    await button('Save contact').click()
    expect(await editor.getByRole('alert').innerText()).toContain('Work')
    expect(await rows()).toEqual([])
    await input('Work').fill('QA@EXAMPLE.org')
    await input('Phone').fill('+65 1234-5678')
    await button('Save contact').click()
    await saved(page)
    const initial = [
      { display: name, value: name },
      { display: 'QA@EXAMPLE.org', value: 'QA@example.org' },
      { display: '+65 1234-5678', value: '+6512345678' },
      { display: null, value: null },
    ]
    await until(async () => (await rows()).map((item) => item.record.cells), [initial])
    const [row] = await rows()
    if (!row) throw Error('No saved contact')
    await button('Edit ' + name).click()
    await input('Work').fill('draft@example.org')
    const look = await fetchObjects(table)
    const patch = { edit: 'setField', table, record: row.id, field: 'f_2', display: 'agent@example.org' }
    expect(
      good(
        await sdk.act('edit', {
          id,
          edits: [patch],
          request: look.request,
          seen: [look.seen],
          baseRevision: look.revision,
          changeId: agent.changeId(),
        }),
      ).status,
    ).toBe('done')
    await editor.getByText('agent@example.org', { exact: true }).first().waitFor()
    expect(await input('Work').inputValue()).toBe('draft@example.org')
    expect(await button('Save contact').isDisabled()).toBe(true)
    await button('Reload contact').click()
    expect(await input('Work').inputValue()).toBe('agent@example.org')
    const url = 'https://example.org/path?q=one'
    await input('Website').fill(url)
    await button('Save contact').click()
    await until(async () => (await rows())[0]?.record.cells.at(-1)?.value, url)
    await button('Undo').click()
    await until(async () => (await rows())[0]?.record.cells.at(-1)?.value, null)
    await button('Redo').click()
    await until(async () => (await rows())[0]?.record.cells.at(-1)?.value, url)
    await button('Edit ' + name).click()
    await button('Delete contact').click()
    await button('Confirm deletion').click()
    await until(rows, [])
    await button('Undo').click()
    await until(async () => (await rows())[0]?.id, row.id)
    await page.reload()
    await editor.getByText(url, { exact: true }).first().waitFor()
    const view = await site.as(
      await joins(site.office, company, 'reader', 'viewer'),
      '/files/' + id + '?place=' + table + '/' + row.id,
    )
    await view.page.getByText(name, { exact: true }).first().waitFor()
    expect(await view.page.getByRole('button', { name: /Add contact|New table|Edit Zoë|Delete contact/ }).count()).toBe(
      0,
    )
    await button('Download').click()
    const [download] = await Promise.all([page.waitForEvent('download'), entry('Contact file (.records)').click()])
    expect(download.suggestedFilename()).toBe('Directory.records')
    const bytes = await readFile(await download.path())
    await page.goto(site.address + folder)
    await button('New').first().click()
    const [chooser] = await Promise.all([page.waitForEvent('filechooser'), entry('Upload files').click()])
    await chooser.setFiles({ name: 'Imported.records', mimeType: 'application/json', buffer: bytes })
    await editor.getByText(url, { exact: true }).first().waitFor()
    const copy = new URL(page.url()).pathname.split('/').at(-1)
    if (copy === undefined || copy === '') throw Error('No reopened file')
    expect(copy).not.toBe(id)
    const restored = good(await sdk.act('fetch', { id: copy, what: 'object', place: table }))
    expect(z.array(object).parse(restored.objects)).toEqual(await rows())
    expect([...problems, ...view.problems].filter((message) => !message.includes('401'))).toEqual([])
  } finally {
    await site.close()
  }
}, 180_000)
