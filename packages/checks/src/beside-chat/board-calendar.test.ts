import { ownList } from '@office/server'
import { expect, it } from 'vitest'
import { z } from 'zod'
import { idIn, joins, listIn } from '../server/test-office.ts'
import { Site } from './site.ts'
import { until, saved } from './hands.ts'

it('U02 A02 resizes a linked Board schedule and shifts standalone dependencies in the editor [cap:BO-19] [cap:BO-19-EXT] [cap:CMD-BOARD-SET-CALENDAR]', async () => {
  const current = await ownList()
  const names = ['board addFrame', 'board setCalendar', 'records createTable', 'records addRecord', 'records setField']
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
    const source = idIn(await boss.do('create', { type: 'records', title: 'Dates', in: shared }))
    const fields = [
      { id: 'f_1', label: 'Start', kind: 'date', required: true },
      { id: 'f_2', label: 'Finish', kind: 'date', required: true },
    ]
    await boss.edit(source, [{ edit: 'createTable', label: 'Tasks', fields }])
    const table = idIn(
      listIn(await boss.read(source, { what: 'object' }), 'objects', z.object({ id: z.string() }))[0] ?? {},
    )
    await boss.edit(source, [
      {
        edit: 'addRecord',
        table,
        values: [
          { field: 'f_1', display: '2024-02-28' },
          { field: 'f_2', display: '2024-03-01' },
        ],
      },
    ])
    const read = async () =>
      listIn(
        await viewer.read(source, { what: 'object', place: table }),
        'objects',
        z.object({ record: z.object({ cells: z.array(z.object({ value: z.string() })) }) }),
      )[0]?.record.cells.map((c) => c.value)
    const id = idIn(await boss.do('create', { type: 'board', title: 'Milestones', in: shared }))
    await boss.edit(id, [{ edit: 'addFrame', label: 'Plan', width: 580, height: 320, x: 0, y: 0, clip: true }])
    const { page, problems } = await site.as(boss, '/files/' + id, { width: 1560, height: 1050 })
    const button = (name: string) => page.getByRole('button', { name, exact: true })
    const field = (name: string) => page.getByLabel(name, { exact: true })
    await button('Add frame').waitFor()
    expect(await button('Link schedule').count()).toBe(1)
    await button('Link schedule').click()
    await field('Records file ID').fill(source)
    await button('Load tables').click()
    await field('Start field').selectOption('f_1')
    await field('Finish field').selectOption('f_2')
    await button('Attach schedule').click()
    await saved(page)
    await field('Window start').fill('2024-02-29')
    await field('Window end').fill('2024-03-03')
    await button('Show schedule').click()
    const timeline = page.getByRole('region', { name: 'Schedule bars' })
    await timeline.waitFor()
    expect(await timeline.innerText()).toContain('2024-02-28')
    const bar = timeline.getByRole('img')
    expect(await bar.getAttribute('aria-label')).toContain('2 days')
    await field('Task finish').fill('2024-03-02')
    await button('Resize task').click()
    await until(read, ['2024-02-28', '2024-03-02'])
    await until(() => bar.getAttribute('aria-label').then((label) => label?.includes('3 days')), true)
    expect((await viewer.read(id))['revision']).toBe(2)
    await button('Detach schedule').click()
    await saved(page)
    await button('New schedule').click()
    const add = async (label: string, start: string, end: string, after?: string) => {
      await field('New task name').fill(label)
      await field('New task start').fill(start)
      await field('New task finish').fill(end)
      if (after !== undefined) await field('After task').selectOption({ label: after })
      await button('Add task').click()
      await saved(page)
    }
    await add('Design', '2024-02-28', '2024-02-29')
    await add('Build', '2024-03-01', '2024-03-02', 'Design')
    await button('Change Design').click()
    await field('Task finish').fill('2024-03-02')
    await button('Resize task').click()
    await saved(page)
    await page.reload()
    await button('Change Build').waitFor()
    expect(await timeline.innerText()).toContain('2024-03-04')
    const remote = await site.as(viewer, '/files/' + id)
    const display = remote.page.getByRole('region', { name: 'Schedule bars' })
    await display.waitFor()
    expect(await display.innerText()).toContain('Build')
    expect(await remote.page.getByRole('button', { name: 'Change Build' }).count()).toBe(0)
    expect([...problems, ...remote.problems].filter((line) => !line.includes('401'))).toEqual([])
  } finally {
    await site.close()
  }
}, 120000)
it('U02 A02 shows a locked standalone schedule without edit controls and restores them on unlock [cap:BO-19] [cap:BO-19-EXT] [cap:CMD-BOARD-SET-CALENDAR]', async () => {
  const current = await ownList()
  const edits = {
    'edit board addFrame': '2026-12-21',
    'edit board setCalendar': '2026-12-21',
    'edit board lockFrame': '2026-12-21',
  }
  const site = await Site.open({
    boardFrames: true,
    announced: { ...current, announced: { ...current.announced, ...edits } },
  })
  try {
    const { boss, shared } = await site.found()
    const id = idIn(await boss.do('create', { type: 'board', title: 'Plan', in: shared }))
    await boss.edit(id, [{ edit: 'addFrame', label: 'Plan', width: 460, height: 230, x: 0, y: 0, clip: true }])
    const frame = idIn(
      listIn(await boss.read(id, { what: 'object' }), 'objects', z.object({ id: z.string() }))[0] ?? {},
    )
    const calendar = {
      kind: 'standalone',
      tasks: [{ id: 'r_1', label: 'Draft', start: '2024-02-29', end: '2024-03-02', lane: 1 }],
      links: [],
    }
    const lock = { edit: 'lockFrame', id: frame, locked: true }
    await boss.edit(id, [{ edit: 'setCalendar', id: frame, calendar }, lock])
    const { page } = await site.as(boss, '/files/' + id)
    const button = (name: string) => page.getByRole('button', { name, exact: true })
    await button('Add frame').waitFor()
    const bars = page.getByRole('region', { name: 'Schedule bars' })
    expect(await bars.count()).toBe(1)
    expect(await bars.innerText()).toContain('Draft')
    expect(await button('Change Draft').count()).toBe(0)
    await boss.edit(id, [{ ...lock, locked: false }])
    await button('Change Draft').waitFor()
    expect(await button('Remove schedule').count()).toBe(1)
  } finally {
    await site.close()
  }
}, 120000)
