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
it('U02 links two tasks and preserves original dates after reviewing a successor move [cap:RT-25] [cap:RT-26] [cap:CMD-RECORDS-SET-DEPENDENCIES] [cap:CMD-RECORDS-FREEZE-BASELINE]', async () => {
  const current = await ownList()
  const announcements = Object.fromEntries(
    ['createTable', 'addRecord', 'setField', 'freezeBaseline', 'setDependencies'].map((name) => [
      'edit records ' + name,
      '2026-12-21',
    ]),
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
    ])
    const { page, problems } = await site.as(company.boss, '/files/' + id)
    const editor = page.getByRole('region', { name: 'Contact tables' })
    const button = (name: string) => editor.getByRole('button', { name, exact: true })
    const input = (name: string) => editor.getByLabel(name, { exact: true })

    const watch = await site.as(await joins(site.office, company, 'watch', 'viewer'), '/files/' + id)
    const viewer = watch.page.getByRole('region', { name: 'Contact tables' })

    const currentDates = async () =>
      good(await sdk.act('fetch', { id, what: 'object', place: table }))
        .objects?.find((row) => row.record?.cells[0]?.display === 'B')
        ?.record?.cells.map((cell) => cell.display)
    await button('Gantt').click()
    await viewer.getByRole('button', { name: 'Gantt' }).click()
    await button('Freeze baseline').click()
    await saved(page)
    await viewer.getByText('Baseline frozen').waitFor()
    expect(await viewer.getByRole('button', { name: 'Add dependency' }).count()).toBe(0)
    const link = async (from: string, to: string, lag: string) => {
      await button('Add dependency').click()
      await input('Predecessor').selectOption({ label: from })
      await input('Successor').selectOption({ label: to })
      await input('Lag days').fill(lag)
      await button('Save link').click()
    }
    await link('A', 'B', '1')
    await saved(page)
    await viewer.getByText('A → B · 1 day').waitFor()
    await link('B', 'A', '0')
    await editor.getByRole('alert').filter({ hasText: 'acyclic' }).waitFor()
    await button('Cancel link').click()
    await button('Preview changes').click()
    await editor.getByText('B → 2024-03-03 – 2024-03-04').waitFor()
    expect(await currentDates()).toEqual(['B', '2024-02-29', '2024-03-01'])
    await agent.edit(id, [add('Later', null, null)])
    await editor.getByText('4 contacts').waitFor()
    await button('Apply changes').click()
    await editor.getByText('Refresh the schedule preview').waitFor()
    await button('Preview changes').click()
    await button('Apply changes').click()
    await saved(page)
    await until(currentDates, ['B', '2024-03-03', '2024-03-04'])
    await viewer.getByText('B · 2024-02-29 – 2024-03-01 · +3 / +3 days').waitFor()
    await button('Undo').click()
    await until(currentDates, ['B', '2024-02-29', '2024-03-01'])
    await button('Redo').click()
    await until(currentDates, ['B', '2024-03-03', '2024-03-04'])
    await page.reload()
    await button('Gantt').click()
    await editor.getByText('B · 2024-02-29 – 2024-03-01 · +3 / +3 days').waitFor()
    await button('Remove A to B').click()
    await saved(page)
    await until(() => viewer.getByText('A → B · 1 day').count(), 0)
    expect(await editor.getByText('Baseline frozen').count()).toBe(1)
    expect([...problems, ...watch.problems].filter((msg) => !msg.includes('401'))).toEqual([])
  } finally {
    await site.close()
  }
}, 180_000)
