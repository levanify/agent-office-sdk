import { ownList } from '@office/server'
import { expect, it } from 'vitest'
import { idIn } from '../server/test-office.ts'
import { Site } from './site.ts'

it('U01 opens an agent contact file and offers only announced table creation [cap:RT-01] [cap:CMD-RECORDS-CREATE-TABLE] [cap:WORK-K2]', async () => {
  const current = await ownList()
  const site = await Site.open({
    contactTables: true,
    announced: { ...current, announced: { ...current.announced, 'edit records createTable': '2026-12-21' } },
  })
  try {
    const { boss, shared } = await site.found()
    const id = idIn(await boss.do('create', { type: 'records', title: 'People', in: shared }))
    await boss.edit(id, [
      { edit: 'createTable', label: 'Clients', fields: [{ id: 'f_1', kind: 'email', label: 'Work', required: true }] },
    ])
    const { page } = await site.as(boss, '/files/' + id)
    const editor = page.getByRole('region', { name: 'Contact tables' })
    await editor.or(page.getByText('This file cannot be opened')).first().waitFor()
    expect(await editor.count()).toBe(1)
    expect(await editor.getByRole('button', { name: 'New table', exact: true }).count()).toBe(1)
    expect(await editor.getByRole('columnheader', { name: 'Work', exact: true }).count()).toBe(1)
    expect(await editor.getByRole('button', { name: 'Add contact', exact: true }).count()).toBe(0)
  } finally {
    await site.close()
  }
}, 120_000)
