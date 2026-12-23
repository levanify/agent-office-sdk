import { boardFrames, contactTables } from '@office/server'
import { expect, it } from 'vitest'
import { z } from 'zod'
import { company, good, idIn, joins, makePlace, openOffice, emailOf } from './test-office.ts'

const first = z.array(z.object({ id: z.string() }))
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
it('A07 T13 checks current source access at binding, detach, undo and revision restore [cap:BO-18] [cap:BO-21] [cap:CMD-BOARD-BIND-RECORDS]', async () => {
  const place = await makePlace()
  const office = openOffice(place, {
    types: [
      contactTables({ scalarFields: true }),
      boardFrames({ layout: true, allow: (name) => name === 'bindRecords' }),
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
    const binding = { source, table, group: 'f_2', order: 'f_3', measure: null, fields: ['f_1', 'f_2', 'f_3'] }
    const bind = { edit: 'bindRecords', id: frame, binding }
    expect(await editor.tryEdit(id, [bind])).toMatchObject({ refused: 'not_allowed' })
    expect((await boss.read(id))['revision']).toBe(1)
    const who = emailOf(team, 'writer')
    good(
      await boss.approve(await boss.do('share', { id: separate, change: { kind: 'give', to: who, role: 'viewer' } })),
    )
    expect(await editor.tryEdit(id, [{ ...bind, binding: { ...binding, order: 'f_1' } }])).toMatchObject({
      refused: 'invalid',
    })
    expect((await editor.edit(id, [bind]))['revision']).toBe(2)
    good(await boss.approve(await boss.do('share', { id: separate, change: { kind: 'remove', from: who } })))
    const detach = await editor.edit(id, [{ ...bind, binding: null }])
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
      { id: frame, frame: { binding } },
    ])
  } finally {
    await office.close()
    await place.drop()
  }
}, 120000)
