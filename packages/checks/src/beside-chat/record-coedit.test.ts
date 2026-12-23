import { actionClient } from '@office/core'
import { ownList } from '@office/server'
import { expect, it } from 'vitest'
import { agentOf, good, idIn, joins } from '../server/test-office.ts'
import { saved, until } from './hands.ts'
import { Site } from './site.ts'

it('U02 E08 keeps independent contact edits and requires fresh consent to remove changed rows [cap:RT-41] [cap:CMD-RECORDS-ADD-RECORD] [cap:CMD-RECORDS-SET-FIELD] [cap:CMD-RECORDS-DELETE-RECORD]', async () => {
  const current = await ownList()
  const announcements = Object.fromEntries(
    ['createTable', 'addRecord', 'setField', 'deleteRecord'].map((name) => ['edit records ' + name, '2026-12-21']),
  )
  const site = await Site.open({
    contactTables: true,
    announced: { ...current, announced: { ...current.announced, ...announcements } },
  })
  try {
    const company = await site.found()
    const agent = await agentOf(await joins(site.office, company, 'writer', 'editor'))
    const sdk = actionClient((name, body) => agent.send(name, body))
    const id = idIn(await company.boss.do('create', { type: 'records', in: company.shared, title: 'Directory' }))
    const { page, problems } = await site.as(company.boss, '/files/' + id)
    const editor = page.getByRole('region', { name: 'Contact tables' })
    const button = (name: string) => editor.getByRole('button', { name, exact: true })
    const input = (name: string) => editor.getByLabel(name, { exact: true })
    await button('New table').click()
    await button('Create table').click()
    await saved(page)
    await button('Add contact').click()
    await input('Name').fill('North')
    await button('Save contact').click()
    await saved(page)
    const table = idIn(good(await sdk.act('fetch', { id, what: 'object' })).objects?.[0] ?? {})
    const rows = async () => good(await sdk.act('fetch', { id, what: 'object', place: table }))
    const values = async () => (await rows()).objects?.[0]?.record?.cells.map((c) => c.display)
    await until(values, ['North', null, null, null])
    const record = idIn((await rows()).objects?.[0] ?? {})
    const view = await site.as(
      await joins(site.office, company, 'watch', 'viewer'),
      '/files/' + id + '?place=' + table + '/' + record,
    )
    const viewer = view.page.getByRole('complementary', { name: 'Contact details' })
    await viewer.waitFor()
    const rename = async (display: string) => {
      await agent.edit(id, [{ edit: 'setField', table, record, field: 'f_1', display }])
      await button('Edit ' + display).waitFor()
    }
    await button('Edit North').click()
    await input('Email').fill('first@example.org')
    await rename('South')
    expect(await button('Save contact').isEnabled()).toBe(true)
    expect(await input('Name').inputValue()).toBe('South')
    expect(await input('Email').inputValue()).toBe('first@example.org')
    await until(() => viewer.getByLabel('Name', { exact: true }).inputValue(), 'South')
    expect(await viewer.getByRole('button', { name: /Save contact|Delete contact/ }).count()).toBe(0)
    await button('Save contact').click()
    await until(values, ['South', 'first@example.org', null, null])
    await button('Undo').click()
    await until(values, ['South', null, null, null])
    await button('Redo').click()
    await until(values, ['South', 'first@example.org', null, null])
    await button('Edit South').click()
    await rename('West')
    await input('Name').fill('Mine')
    await input('Website').fill('https://example.org')
    await rename('East')
    expect(await input('Name').inputValue()).toBe('Mine')
    expect(await button('Save contact').isDisabled()).toBe(true)
    expect(await editor.getByRole('alert').innerText()).toContain('Name')
    await button('Reload contact').click()
    expect(await input('Name').inputValue()).toBe('East')
    expect(await input('Website').inputValue()).toBe('https://example.org')
    await button('Save contact').click()
    await until(values, ['East', 'first@example.org', null, 'https://example.org'])
    await button('Edit East').click()
    await input('Name').fill('Same')
    await rename('Same')
    const revision = (await rows()).revision
    await button('Save contact').click()
    await button('Edit Same').click()
    expect((await rows()).revision).toBe(revision)
    await button('Delete contact').click()
    await button('Confirm deletion').waitFor()
    await rename('Changed')
    expect(await button('Confirm deletion').count()).toBe(0)
    await button('Delete contact').click()
    await button('Confirm deletion').click()
    await until(async () => (await rows()).objects, [])
    await button('Undo').click()
    await until(async () => (await rows()).objects?.[0]?.id, record)
    await button('Edit Changed').click()
    await input('Name').fill('Pending')
    await agent.edit(id, [{ edit: 'deleteRecord', table, record }])
    await editor.getByText('This contact was deleted.').waitFor()
    expect(await button('Save contact').isDisabled()).toBe(true)
    expect(await input('Name').inputValue()).toBe('Pending')
    await button('Cancel').click()
    expect((await rows()).objects).toEqual([])
    expect([...problems, ...view.problems].filter((message) => !message.includes('401'))).toEqual([])
  } finally {
    await site.close()
  }
}, 180_000)
