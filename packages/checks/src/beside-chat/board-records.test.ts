import { ownList } from '@office/server'
import { expect, it } from 'vitest'
import { z } from 'zod'
import { idIn, joins, listIn } from '../server/test-office.ts'
import { Site } from './site.ts'
import { until, saved } from './hands.ts'

const fields = [
  { id: 'f_1', kind: 'text', label: 'Title', required: true },
  {
    id: 'f_2',
    kind: 'choice',
    label: 'Status',
    required: false,
    multiple: false,
    options: [
      { id: 'o_1', label: 'New' },
      { id: 'o_2', label: 'Done' },
    ],
  },
  { id: 'f_3', kind: 'decimal', label: 'Rank', precision: 0, unit: '', required: true },
]
it('U02 A02 binds an editable Board, filters grouped records and moves a card in the source table by drag and keyboard with explicit title order [cap:BO-18] [cap:BO-21]', async () => {
  const current = await ownList()
  const names = ['board addFrame', 'board bindRecords', 'records createTable', 'records addRecord', 'records setField']
  const edits = Object.fromEntries(names.map((name) => ['edit ' + name, '2026-12-21']))
  const site = await Site.open({
    boardFrames: true,
    contactTables: true,
    scalarFields: true,
    announced: { ...current, announced: { ...current.announced, ...edits } },
  })
  try {
    const team = await site.found(),
      { boss, shared } = team,
      viewer = await joins(site.office, team, 'reader', 'viewer')
    const source = idIn(await boss.do('create', { type: 'records', title: 'Tasks', in: shared }))
    await boss.edit(source, [{ edit: 'createTable', label: 'Tasks', fields }])
    const table = idIn(
      listIn(await boss.read(source, { what: 'object' }), 'objects', z.object({ id: z.string() }))[0] ?? {},
    )
    const add = (name: string, status: string, rank: string) => ({
      edit: 'addRecord',
      table,
      values: [
        { field: 'f_1', display: name },
        { field: 'f_2', display: status },
        { field: 'f_3', display: rank },
      ],
    })
    await boss.edit(source, [add('Estimate', 'o_1', '1'), add('Review', 'o_2', '1')])
    const id = idIn(await boss.do('create', { type: 'board', title: 'Sprint', in: shared }))
    await boss.edit(id, [{ edit: 'addFrame', x: 10, y: 20, width: 420, height: 210, label: 'Backlog', clip: true }])
    const read = async () =>
      listIn(
        await viewer.read(source, { what: 'object', place: table, recordOrder: [{ field: 'f_1', direction: 'asc' }] }),
        'objects',
        z.object({ record: z.object({ cells: z.array(z.object({ value: z.unknown() })) }) }),
      ).map((row) => row.record.cells.map((c) => c.value))
    const { page, problems } = await site.as(boss, '/files/' + id, { width: 1560, height: 1050 })
    const button = (name: string) => page.getByRole('button', { name, exact: true })
    const label = (name: string) => page.getByLabel(name, { exact: true })
    const card = (name: string) => page.getByRole('article', { name, exact: true })
    await button('Add frame').waitFor()
    expect(await button('Link records').count()).toBe(1)
    await button('Link records').click()
    await label('Records file ID').fill(source)
    await button('Load tables').click()
    await label('Card status').selectOption('f_2')
    await label('Card rank').selectOption('f_3')
    await label('Display Title').check()
    await button('Attach table').click()
    await saved(page)
    await button('Show cards').click()
    await card('Estimate').waitFor()
    await card('Estimate').dragTo(card('Review'))
    await until(read, [
      ['Estimate', 'o_2', '1'],
      ['Review', 'o_2', '2'],
    ])
    const done = page.getByRole('region', { name: 'Done', exact: true }).getByRole('article')
    await until(
      () => done.evaluateAll((cards) => cards.map((c) => c.getAttribute('aria-label'))),
      ['Estimate', 'Review'],
    )
    await button('Move Estimate').click()
    await label('Move to lane').selectOption('o_1')
    await label('Lane position').fill('0')
    await button('Move card').click()
    await until(read, [
      ['Estimate', 'o_1', '1'],
      ['Review', 'o_2', '2'],
    ])
    await label('Filter value').fill('Review')
    await button('Group records').click()
    await page.getByRole('region', { name: 'Grouped records' }).waitFor()
    const groups = page.getByRole('region', { name: 'Grouped records' })
    expect(await groups.innerText()).toContain('Review')
    expect(await groups.innerText()).not.toContain('Estimate')
    expect((await viewer.read(id))['revision']).toBe(2)
    const watch = await site.as(viewer, '/files/' + id)
    await watch.page.getByRole('button', { name: 'Show cards' }).click()
    await watch.page.getByRole('article', { name: 'Review' }).waitFor()
    expect(await watch.page.getByRole('button', { name: 'Move Estimate' }).count()).toBe(0)
    await page.reload()
    await button('Show cards').click()
    await card('Estimate').waitFor()
    await button('Detach table').click()
    await saved(page)
    await button('Link records').waitFor()
    expect([...problems, ...watch.problems].filter((message) => !message.includes('401'))).toEqual([])
  } finally {
    await site.close()
  }
}, 120000)
