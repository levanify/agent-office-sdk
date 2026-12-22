import { boardFrames, contactTables } from '@office/server'
import { expect, it } from 'vitest'
import { z } from 'zod'
import { company, good, idIn, joins, makePlace, openOffice, emailOf } from './test-office.ts'

const first = z.array(z.object({ id: z.string() }))
const fields = [
  { id: 'f_1', kind: 'text', label: 'Title', required: true },
  { id: 'f_2', kind: 'date', label: 'Start', required: true },
  { id: 'f_3', kind: 'date', label: 'End', required: true },
]
it('A07 T13 checks Board schedule access, field types, child permissions and historical restore [cap:BO-19] [cap:CMD-BOARD-SET-CALENDAR]', async () => {
  const place = await makePlace()
  const office = openOffice(place, {
    types: [
      contactTables({ scalarFields: true }),
      boardFrames({ layout: true, allow: (name) => name === 'setCalendar' }),
    ],
  })
  try {
    const team = await company(office, 'private'),
      { boss } = team
    const editor = await joins(office, team, 'writer', 'editor')
    const separate = good(await office.settings.addWorkspace(boss.key, 'Confidential', 'UTC')).id
    const id = idIn(await boss.do('create', { type: 'board', title: 'Sprint', in: team.shared }))
    const source = idIn(await boss.do('create', { type: 'records', title: 'Roadmap', in: separate }))
    await boss.edit(source, [{ edit: 'createTable', label: 'Tasks', fields }])
    const table = idIn(first.parse((await boss.read(source, { what: 'object' }))['objects'])[0] ?? {})
    await boss.edit(id, [{ edit: 'addFrame', label: 'Cards', x: 0, y: 0, width: 460, height: 300, clip: true }])
    const frame = idIn(first.parse((await editor.read(id, { what: 'object' }))['objects'])[0] ?? {})
    const calendar = { kind: 'records', source, table, start: 'f_2', end: 'f_3' }
    const bind = { edit: 'setCalendar', id: frame, calendar }
    expect(await editor.tryEdit(id, [bind])).toMatchObject({ refused: 'not_allowed' })
    expect((await boss.read(id))['revision']).toBe(1)
    const who = emailOf(team, 'writer')
    good(
      await boss.approve(await boss.do('share', { id: separate, change: { kind: 'give', to: who, role: 'viewer' } })),
    )
    expect(await editor.tryEdit(id, [{ ...bind, calendar: { ...calendar, start: 'f_1' } }])).toMatchObject({
      refused: 'invalid',
    })
    expect((await editor.edit(id, [bind]))['revision']).toBe(2)
    const schedule = {
      mode: 'gantt',
      scale: 'day',
      start: 'f_2',
      end: 'f_3',
      from: '2024-02-29',
      through: '2024-03-02',
      timezone: 'UTC',
    }
    const read = {
      what: 'object',
      place: table,
      boardAt: { id, frame, revision: 2 },
      recordGrid: { columns: ['f_2', 'f_3'], frozen: 0, schedule },
    }
    expect(await editor.read(source, read)).toMatchObject({ recordSchedule: { total: 0, days: 3 } })
    const resize = { record: 'r_1', start: '2024-03-01', end: '2024-03-02' }
    expect(
      await editor.send('fetch', {
        id: source,
        ...read,
        recordGrid: { ...read.recordGrid, schedule: { ...schedule, resize } },
      }),
    ).toMatchObject({ refused: 'not_allowed' })
    good(await boss.approve(await boss.do('share', { id: separate, change: { kind: 'remove', from: who } })))
    expect(await editor.send('fetch', { id: source, ...read })).toHaveProperty('refused')
    const detach = await editor.edit(id, [{ ...bind, calendar: null }])
    expect(detach['revision']).toBe(3)
    expect(await editor.send('undo', { of: [idIn(detach, 'change')], changeId: editor.changeId() })).toHaveProperty(
      'refused',
    )
    expect(
      await editor.send('restore', { id, revision: 2, baseRevision: 3, changeId: editor.changeId() }),
    ).toMatchObject({ refused: 'not_allowed' })
    expect((await boss.read(id))['revision']).toBe(3)
    expect((await boss.do('restore', { id, revision: 2, baseRevision: 3 }))['revision']).toBe(4)
    expect((await boss.read(id, { what: 'object', place: frame }))['objects']).toMatchObject([
      { id: frame, frame: { calendar } },
    ])
  } finally {
    await office.close()
    await place.drop()
  }
}, 120000)
