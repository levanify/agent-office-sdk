import { boardFrames, contactTables } from '@office/server'
import { expect, it } from 'vitest'
import { z } from 'zod'
import { company, idIn, listIn, makePlace, openOffice } from './test-office.ts'

it('A09 T13 checks the duration field before saving a Board projection and returns only selected cells with its group total [cap:BO-21] [cap:CMD-BOARD-BIND-RECORDS]', async () => {
  const place = await makePlace()
  const office = openOffice(place, {
    types: [
      contactTables({ scalarFields: true }),
      boardFrames({ layout: true, allow: (name) => name === 'bindRecords' }),
    ],
  })
  try {
    const { boss, shared } = await company(office, 'time')
    const id = idIn(await boss.do('create', { type: 'board', title: 'Board', in: shared }))
    const source = idIn(await boss.do('create', { type: 'records', title: 'Roster', in: shared }))
    const fields = [
      { id: 'f_1', kind: 'text', label: 'Title', required: true },
      {
        id: 'f_2',
        kind: 'choice',
        label: 'Status',
        required: true,
        multiple: false,
        options: [{ id: 'o_1', label: 'Done' }],
      },
      { id: 'f_3', kind: 'decimal', label: 'Rank', precision: 0, unit: '', required: true },
      { id: 'f_4', kind: 'duration', label: 'Time', required: false },
    ]
    await boss.edit(source, [{ edit: 'createTable', label: 'Tasks', fields }])
    const first = async (file: string) =>
      idIn(listIn(await boss.read(file, { what: 'object' }), 'objects', z.object({ id: z.string() }))[0] ?? {})
    const table = await first(source)
    const add = (title: string, rank: string, time: string) => ({
      edit: 'addRecord',
      table,
      values: [
        { field: 'f_1', display: title },
        { field: 'f_2', display: 'o_1' },
        { field: 'f_3', display: rank },
        { field: 'f_4', display: time },
      ],
    })
    await boss.edit(source, [add('Draft', '2', '1:30:00'), add('Review', '1', '0:30:00')])
    await boss.edit(id, [{ edit: 'addFrame', label: 'Sprint', x: 0, y: 0, width: 460, height: 300, clip: true }])
    const frame = await first(id)
    const bind = (measure: string) => ({
      edit: 'bindRecords',
      id: frame,
      binding: { source, table, group: 'f_2', order: 'f_3', measure, fields: ['f_1'] },
    })
    expect(await boss.tryEdit(id, [bind('f_1')])).toMatchObject({ refused: 'invalid' })
    expect((await boss.read(id))['revision']).toBe(1)
    await boss.edit(id, [bind('f_4')])
    const result = await boss.read(source, {
      what: 'object',
      place: table,
      boardAt: { id, frame, revision: 2 },
      recordGrid: { columns: ['f_1'], frozen: 0 },
      recordGroup: { dimensions: ['f_2'], duration: 'f_4' },
    })
    const projected = (name: string) => ({
      text: name,
      record: { cells: [{ field: 'f_1', display: name }], groups: [{ key: 'o_1', count: 2, seconds: 7200 }] },
    })
    expect(result['objects']).toMatchObject([projected('Review'), projected('Draft')])
  } finally {
    await office.close()
    await place.drop()
  }
}, 120000)
