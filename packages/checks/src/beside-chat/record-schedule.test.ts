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
it('U02 moves real calendar spans across a month and checks local daylight dates [cap:RT-21] [cap:RT-27]', async () => {
  const current = await ownList()
  const announcements = Object.fromEntries(
    ['createTable', 'addRecord', 'setField'].map((name) => ['edit records ' + name, '2026-12-21']),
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
      add('D', null, null),
    ])
    const { page, problems } = await site.as(company.boss, '/files/' + id)
    const editor = page.getByRole('region', { name: 'Contact tables' })
    const button = (name: string) => editor.getByRole('button', { name, exact: true })
    const input = (name: string) => editor.getByLabel(name, { exact: true })

    const watch = await site.as(await joins(site.office, company, 'watch', 'viewer'), '/files/' + id)
    const viewer = watch.page.getByRole('region', { name: 'Contact tables' })

    const dates = async () =>
      good(await sdk.act('fetch', { id, what: 'object', place: table }))
        .objects?.find((row) => row.record?.cells[0]?.display === 'A')
        ?.record?.cells.map((cell) => cell.display)
    await button('Calendar').click()
    const calendar = editor.getByRole('region', { name: 'Record calendar' })
    await calendar.waitFor()
    await viewer.getByRole('button', { name: 'View A' }).waitFor()
    expect(await viewer.getByRole('region', { name: 'Record calendar' }).count()).toBe(0)
    await viewer.getByRole('button', { name: 'Timeline' }).click()
    const timeline = viewer.getByRole('region', { name: 'Record timeline' })
    await timeline.waitFor()
    expect(await timeline.getByRole('button', { name: 'Move A' }).count()).toBe(0)
    const watched = timeline.getByRole('article', { name: 'A', exact: true })
    await watched.getByText('2024-02-28 – 2024-03-01').waitFor()
    await calendar
      .getByRole('article', { name: 'A', exact: true })
      .dragTo(calendar.getByRole('button', { name: 'Day 2024-03-01' }))
    await saved(page)
    await until(dates, ['A', '2024-03-01', '2024-03-03'])
    await watched.getByText('2024-03-01 – 2024-03-03').waitFor()
    await button('Undo').click()
    await until(dates, ['A', '2024-02-28', '2024-03-01'])
    await button('Redo').click()
    await until(dates, ['A', '2024-03-01', '2024-03-03'])
    await button('Timeline').click()
    await button('Move A').click()
    await input('Time zone').fill('Unknown/Zone')
    await input('UTC instant').fill('2024-03-10T04:30')
    expect(await button('Move item').isDisabled()).toBe(true)
    await input('Time zone').fill('America/New_York')
    await editor.getByText('New dates 2024-03-09 – 2024-03-11').waitFor()
    await input('UTC instant').fill('2024-03-11T04:30')
    await editor.getByText('New dates 2024-03-11 – 2024-03-13').waitFor()
    await agent.edit(id, [{ edit: 'addRecord', table, values: [{ field: 'f_1', display: 'Later' }] }])
    await editor.getByText('5 contacts').waitFor()
    await button('Move item').click()
    await editor.getByText('Refresh the schedule preview').waitFor()
    expect(await dates()).toEqual(['A', '2024-03-01', '2024-03-03'])
    await button('Move A').click()
    await input('Time zone').fill('America/New_York')
    await input('UTC instant').fill('2024-03-11T04:30')
    await button('Move item').click()
    await until(dates, ['A', '2024-03-11', '2024-03-13'])
    await watched.getByText('2024-03-11 – 2024-03-13').waitFor()
    await button('Grid').click()
    await button('Edit A').click()
    expect(await input('Finish').inputValue()).toBe('2024-03-13')
    expect([...problems, ...watch.problems].filter((msg) => !msg.includes('401'))).toEqual([])
  } finally {
    await site.close()
  }
}, 180_000)
