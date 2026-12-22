import { actionClient } from '@office/core'
import { ownList } from '@office/server'
import { expect, it } from 'vitest'
import { agentOf, good, idIn, joins } from '../server/test-office.ts'
import { saved, until } from './hands.ts'
import { Site } from './site.ts'

const schema = {
  edit: 'createTable',
  label: 'Projects',
  fields: [
    { id: 'f_1', kind: 'text', label: 'Name', required: true },
    { id: 'f_2', kind: 'date', label: 'Start', required: false },
    { id: 'f_3', kind: 'date', label: 'Finish', required: false },
  ],
}
it('U02 moves a collapsed outline in a shared editor and restores the sibling order [cap:RT-14] [cap:RT-23] [cap:CMD-RECORDS-MOVE-RECORD] [cap:CMD-RECORDS-COLLAPSE-RECORD]', async () => {
  const current = await ownList()
  const announcements = Object.fromEntries(
    ['createTable', 'addRecord', 'setField', 'moveRecord', 'collapseRecord'].map((name) => [
      'edit records ' + name,
      '2026-12-21',
    ]),
  )
  const site = await Site.open({
    contactTables: true,
    scalarFields: true,
    recordOutlines: true,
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
    const add = (name: string, start: string | null, end: string | null) => ({
      edit: 'addRecord',
      table,
      values: [
        { field: 'f_1', display: name },
        { field: 'f_2', display: start },
        { field: 'f_3', display: end },
      ],
    })

    await boss.edit(id, [
      add('A', '2024-02-28', '2024-03-01'),
      add('B', '2024-02-29', '2024-03-01'),
      add('C', '2024-03-02', '2024-03-02'),
      add('D', null, null),
    ])
    const { page, problems } = await site.as(company.boss, '/files/' + id)
    const editor = page.getByRole('region', { name: 'Contact tables' })
    const button = (name: string) => editor.getByRole('button', { name, exact: true })
    const input = (name: string) => editor.getByLabel(name, { exact: true })

    const watch = await site.as(await joins(site.office, company, 'watch', 'viewer'), '/files/' + id)
    const viewer = watch.page.getByRole('region', { name: 'Contact tables' })

    const outline = editor.getByRole('region', { name: 'Outline list' })
    const names = () => outline.getByRole('button', { name: /^Open row / }).allTextContents()
    await button('Outline').click()
    await viewer.getByRole('button', { name: 'Outline', exact: true }).click()
    const watcher = viewer.getByRole('region', { name: 'Outline list' })
    const move = async (name: string, parent: string) => {
      await button('Move ' + name).click()
      await input('New parent').selectOption({ label: parent })
      await input('Sibling position').fill('1')
      await button('Move branch').click()
    }
    await move('C', 'A')
    await saved(page)
    await move('D', 'A')
    await saved(page)
    await button('Collapse A').click()
    await saved(page)
    await move('A', 'B')
    await saved(page)
    await until(names, ['B', 'A'])
    await watcher.getByRole('button', { name: 'Open row A' }).waitFor()
    await until(() => watcher.getByRole('button', { name: /^Open row / }).allTextContents(), ['B', 'A'])
    expect(await watcher.getByRole('button', { name: /^(Move|Expand|Collapse) / }).count()).toBe(0)
    await page.reload()
    await button('Outline').click()
    await until(names, ['B', 'A'])
    await button('Expand A').click()
    await saved(page)
    await until(names, ['B', 'A', 'D', 'C'])
    await button('Undo').click()
    await until(names, ['B', 'A'])
    await button('Redo').click()
    await until(names, ['B', 'A', 'D', 'C'])
    await button('Move B').click()
    await input('New parent').selectOption({ label: 'C' })
    await button('Move branch').click()
    await outline.getByRole('alert').filter({ hasText: 'acyclic' }).waitFor()
    await button('Cancel move').click()
    await button('Move C').click()
    await agent.edit(id, [add('Later', null, null)])
    await editor.getByText('5 contacts').waitFor()
    await button('Move branch').click()
    await outline.getByRole('alert').filter({ hasText: 'Refresh' }).waitFor()
    await button('Grid').click()
    expect(await editor.getByRole('table', { name: 'Projects' }).getByRole('row').count()).toBe(6)
    expect([...problems, ...watch.problems].filter((msg) => !msg.includes('401'))).toEqual([])
  } finally {
    await site.close()
  }
}, 180_000)
