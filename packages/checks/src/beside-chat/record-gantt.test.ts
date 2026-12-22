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
it('U02 drags a Gantt finish edge and resizes a previously offscreen task [cap:RT-24]', async () => {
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
      ...Array.from({ length: 200 }, (_, i) => add('Task ' + String(i), '2024-03-03', '2024-03-04')),
      add('Z', '2024-03-08', '2024-03-09'),
    ])
    const { page, problems } = await site.as(company.boss, '/files/' + id)
    const editor = page.getByRole('region', { name: 'Contact tables' })
    const button = (name: string) => editor.getByRole('button', { name, exact: true })
    const input = (name: string) => editor.getByLabel(name, { exact: true })

    const watch = await site.as(await joins(site.office, company, 'watch', 'viewer'), '/files/' + id)
    const viewer = watch.page.getByRole('region', { name: 'Contact tables' })

    const dates = async () =>
      good(
        await sdk.act('fetch', { id, what: 'object', place: table, recordOrder: [{ field: 'f_1', direction: 'asc' }] }),
      )
        .objects?.find((row) => row.record?.cells[0]?.display === 'A')
        ?.record?.cells.map((cell) => cell.display)

    await button('Gantt').click()
    const tasks = editor.getByRole('region', { name: 'Gantt tasks' })
    await tasks.waitFor()
    const first = tasks.getByRole('article', { name: 'A', exact: true })
    const last = tasks.getByRole('article', { name: 'Z', exact: true })
    expect(await tasks.getByRole('article').count()).toBeLessThan(60)
    expect(await last.count()).toBe(0)
    const width = async () => first.evaluate((node) => node.getBoundingClientRect().width)
    const start = await width()
    await input('Time scale').selectOption('month')
    expect(await width()).toBeLessThan(start)
    await input('Time scale').selectOption('week')
    const prior = await width()
    const watchButton = (name: string) => viewer.getByRole('button', { name, exact: true })
    await watchButton('Gantt').click()
    const preview = viewer.getByRole('article', { name: 'A', exact: true })
    await preview.getByText('2024-02-28 – 2024-03-01').waitFor()
    expect(await watchButton('Resize A').count()).toBe(0)
    await button('Finish A').dragTo(button('Day 2024-03-03'))
    await saved(page)
    await until(dates, ['A', '2024-02-28', '2024-03-03'])
    await preview.getByText('2024-02-28 – 2024-03-03').waitFor()
    expect(await width()).toBeGreaterThan(prior)
    await button('Undo').click()
    await until(dates, ['A', '2024-02-28', '2024-03-01'])
    await button('Redo').click()
    await until(dates, ['A', '2024-02-28', '2024-03-03'])
    await tasks.evaluate((box) => {
      box.scrollTop = box.scrollHeight
    })
    await last.waitFor()
    expect(await first.count()).toBe(0)
    await button('Resize Z').click()
    await input('Task start').fill('2024-03-10')
    expect(await button('Apply dates').isDisabled()).toBe(true)
    await input('Task end').fill('2024-03-11')
    await button('Apply dates').click()
    await saved(page)
    const end = async () =>
      good(
        await sdk.act('fetch', {
          id,
          what: 'object',
          place: table,
          recordOrder: [{ field: 'f_1', direction: 'desc' }],
        }),
      ).objects?.[0]?.record?.cells.map((c) => c.display)
    await until(end, ['Z', '2024-03-10', '2024-03-11'])
    await button('Resize Z').click()
    await input('Task start').fill('2024-03-09')
    await agent.edit(id, [add('Other', null, null)])
    await editor.getByText('205 contacts').waitFor()
    await button('Apply dates').click()
    await editor.getByText('Refresh the schedule preview').waitFor()
    expect(await end()).toEqual(['Z', '2024-03-10', '2024-03-11'])
    expect([...problems, ...watch.problems].filter((msg) => !msg.includes('401'))).toEqual([])
  } finally {
    await site.close()
  }
}, 180_000)
