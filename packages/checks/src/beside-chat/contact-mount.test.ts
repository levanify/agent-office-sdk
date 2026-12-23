import { expect, it } from 'vitest'
import { ownList } from '@office/server'
import { Caller, idIn } from '../server/test-office.ts'
import { builtPage } from './built-pages.ts'
import { until } from './hands.ts'
import { Site } from './site.ts'

it('U07 shows a live record in the embedded chat with independent Board and contact controls [cap:RT-01]', async () => {
  const current = await ownList()
  const site = await Site.open({
    contactTables: true,
    boardFrames: true,
    announced: {
      ...current,
      announced: {
        ...current.announced,
        'edit board addFrame': '2026-12-21',
        'edit records createTable': '2026-12-21',
        'edit records addRecord': '2026-12-21',
        'edit records setField': '2026-12-21',
      },
    },
  })
  try {
    await site.found()
    const address = await site.chat(await builtPage('chat-while-developing'))
    const user = new Caller(site.office, await (await fetch(address + '/office-token', { method: 'POST' })).text())
    const id = idIn(await user.do('create', { type: 'records', title: 'Clients' }))
    await user.edit(id, [
      { edit: 'createTable', label: 'Contacts', fields: [{ id: 'f_1', label: 'Work', kind: 'email', required: true }] },
    ])
    const { page, problems } = await site.window()
    await page.goto(address)
    const panel = page.locator('.page')
    await panel.getByRole('button', { name: 'Clients', exact: true }).click()
    const editor = panel.getByRole('region', { name: 'Contact tables' })
    await editor.getByRole('button', { name: 'Add contact', exact: true }).click()
    await editor.getByLabel('Work', { exact: true }).fill('Q@EXAMPLE.org')
    await editor.getByRole('button', { name: 'Save contact', exact: true }).click()
    await until(async () => (await user.read(id))['revision'], 2)
    await editor.getByRole('button', { name: 'Edit Q@EXAMPLE.org', exact: true }).click()
    expect(await editor.getByRole('button', { name: 'Delete contact', exact: true }).count()).toBe(0)
    expect(await editor.getByText('Q@example.org', { exact: true }).count()).toBeGreaterThan(0)
    expect(problems.filter((message) => !message.includes('401'))).toEqual([])
  } finally {
    await site.close()
  }
}, 180_000)
