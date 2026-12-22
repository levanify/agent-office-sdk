import { actionClient } from '@office/core'
import { ownList } from '@office/server'
import { expect, it } from 'vitest'
import { agentOf, good, idIn, joins } from '../server/test-office.ts'
import { saved, until } from './hands.ts'
import { Site } from './site.ts'

const schema = {
  edit: 'createTable',
  label: 'Tasks',
  fields: [
    { id: 'f_1', kind: 'text', label: 'Name', required: true },
    {
      id: 'f_2',
      kind: 'choice',
      label: 'Stage',
      required: false,
      multiple: false,
      options: [
        { id: 'o_1', label: 'New' },
        { id: 'o_2', label: 'Done' },
      ],
    },
    { id: 'f_3', kind: 'decimal', label: 'Rank', precision: 0, unit: '', required: true },
  ],
}
it('U02 drags a card into another lane and rejects a stale keyboard move [cap:RT-20]', async () => {
  const current = await ownList()
  const announcements = Object.fromEntries(
    ['createTable', 'addRecord', 'setField', 'renameOption'].map((name) => ['edit records ' + name, '2026-12-21']),
  )
  const site = await Site.open({
    contactTables: true,
    scalarFields: true,
    announced: { ...current, announced: { ...current.announced, ...announcements } },
  })
  try {
    const company = await site.found()
    const boss = company.boss
    const agent = await agentOf(await joins(site.office, company, 'writer', 'editor'))
    const sdk = actionClient((name, body) => agent.send(name, body))
    const id = idIn(await company.boss.do('create', { type: 'records', in: company.shared, title: 'Directory' }))
    await boss.edit(id, [schema])
    const table = idIn(good(await sdk.act('fetch', { id, what: 'object' })).objects?.[0] ?? {})
    const add = (name: string, lane: string | null, rank: string) => ({
      edit: 'addRecord',
      table,
      values: [
        { field: 'f_1', display: name },
        { field: 'f_2', display: lane },
        { field: 'f_3', display: rank },
      ],
    })
    await boss.edit(id, [add('A', 'o_1', '1'), add('B', 'o_2', '10'), add('C', 'o_2', '2'), add('D', null, '1')])
    const { page, problems } = await site.as(company.boss, '/files/' + id)
    const editor = page.getByRole('region', { name: 'Contact tables' })
    const button = (name: string) => editor.getByRole('button', { name, exact: true })
    const input = (name: string) => editor.getByLabel(name, { exact: true })

    const watch = await site.as(await joins(site.office, company, 'watch', 'viewer'), '/files/' + id)
    const viewer = watch.page.getByRole('region', { name: 'Contact tables' })
    const card = (name: string) => editor.getByRole('article', { name, exact: true })
    const order = async (label: string) =>
      viewer
        .getByRole('region', { name: label, exact: true })
        .getByRole('article')
        .evaluateAll((items) => items.map((item) => item.getAttribute('aria-label')))
    await button('Kanban').click()
    await card('B').waitFor()
    await viewer.getByRole('button', { name: 'View A' }).waitFor()
    expect(await viewer.getByRole('article').count()).toBe(0)
    await viewer.getByRole('button', { name: 'Kanban' }).click()
    await until(() => order('Done'), ['C', 'B'])
    expect(await viewer.getByRole('button', { name: 'Move A' }).count()).toBe(0)
    await card('A').dragTo(card('B'))
    await saved(page)
    await until(() => order('Done'), ['C', 'A', 'B'])
    expect(good(await sdk.act('fetch', { id, what: 'outline' })).revision).toBe(3)
    await button('Undo').click()
    await until(() => order('Done'), ['C', 'B'])
    await button('Redo').click()
    await until(() => order('Done'), ['C', 'A', 'B'])
    await button('Move A').click()
    await input('Destination').selectOption({ label: 'Unassigned' })
    await input('Position').fill('0')
    await agent.edit(id, [{ edit: 'renameOption', table, field: 'f_2', option: 'o_2', label: 'Closed' }])
    await editor.getByRole('region', { name: 'Closed', exact: true }).waitFor()
    await button('Move card').click()
    await editor.getByText('Read the current card order').waitFor()
    expect(await order('Unassigned')).toEqual(['D'])
    await button('Move A').click()
    await input('Destination').selectOption({ label: 'Unassigned' })
    await input('Position').fill('0')
    await button('Move card').click()
    await saved(page)
    await until(() => order('Unassigned'), ['A', 'D'])
    await card('A').dragTo(editor.getByRole('region', { name: 'Unassigned', exact: true }))
    await until(() => order('Unassigned'), ['D', 'A'])
    await button('Grid').click()
    await button('Edit A').click()
    expect(await input('Rank').inputValue()).toBe('2')
    expect([...problems, ...watch.problems].filter((msg) => !msg.includes('401'))).toEqual([])
  } finally {
    await site.close()
  }
}, 180_000)
