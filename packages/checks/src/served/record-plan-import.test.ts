import { contactTables } from '@office/server'
import { expect, it } from 'vitest'

it('A09 rejects malformed plan snapshots and dangling task dates [cap:RT-25] [cap:RT-26] [cap:CMD-RECORDS-SET-DEPENDENCIES] [cap:CMD-RECORDS-FREEZE-BASELINE]', () => {
  const fields = [
    { id: 'f_1', label: 'Start', kind: 'date', required: true },
    { id: 'f_2', label: 'Finish', kind: 'date', required: true },
  ]
  const definition = { id: 't_1', label: 'Schedule', fields }
  const rows = ['r_1', 'r_2'].map((id) => ({ id, values: fields.map((f) => ({ field: f.id, display: '2025-01-01' })) }))
  const edge = { kind: 'finishToStart', from: 'r_1', to: 'r_2', lag: 0 }
  const entry = { id: 'r_1', start: '2024-12-29', end: '2024-12-31' }
  const planning = { start: 'f_1', end: 'f_2', links: [edge], baseline: { id: 'b_1', items: [entry] } }
  const bytes = (extra: object) =>
    new TextEncoder().encode(
      JSON.stringify({
        version: 1,
        title: 'Office',
        tables: [{ definition, rows, planning: { ...planning, ...extra } }],
      }),
    )
  const provider = contactTables({ scalarFields: true })
  const data = bytes({})
  expect(provider.readOffice(data, 'Schedule.records')).toHaveProperty('snapshot')
  expect(contactTables().readOffice(data, 'Schedule.records')).toHaveProperty('refused', 'invalid')
  const file = provider.open(data)
  let key = 2
  const now = '2026-01-01T00:00:00Z'
  for (const record of ['r_1', 'r_2']) {
    expect(
      file.request(
        [{ edit: 'deleteRecord', table: 't_1', record }],
        { author: 'u_1', ids: { next: () => String(++key) }, now, linked: () => undefined, upload: () => undefined },
        { now, fresh: 'no' },
      ),
    ).toMatchObject({ index: 0, refusal: { refused: 'invalid' } })
  }
  for (const change of [
    { start: 'f_2' },
    { links: [edge, { ...edge, from: 'r_2', to: 'r_1' }] },
    { links: [{ ...edge, to: 'r_3' }] },
    { links: [edge, edge] },
    { links: [{ ...edge, lag: -1 }] },
    ...[
      [entry, entry],
      [{ ...entry, id: 'r_3' }],
      [{ ...entry, end: '2023-12-01' }],
      [{ ...entry, start: '2025-02-29' }],
    ].map((items) => ({ baseline: { id: 'b_1', items } })),
  ]) {
    expect(provider.readOffice(bytes(change), 'Schedule.records')).toHaveProperty('refused', 'invalid')
  }
})
