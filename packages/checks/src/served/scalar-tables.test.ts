import { type Context } from '@office/core'
import { contactTables } from '@office/server'
import { type TableEdit } from '@office/table'
import { expect, it } from 'vitest'

const now = '2026-01-01T00:00:00Z'
const settle = { now, fresh: 'no' } as const
const options = [
  { id: 'o_1', label: 'Open' },
  { id: 'o_2', label: 'Waiting' },
]
const schema = {
  edit: 'createTable',
  label: 'Ledger',
  fields: [
    { id: 'f_1', label: 'Amount', required: false, kind: 'currency', currency: 'SGD', precision: 4 },
    { id: 'f_2', label: 'Due', required: false, kind: 'date' },
    { id: 'f_3', label: 'Units', required: false, kind: 'decimal', unit: 'kg', precision: 6 },
    { id: 'f_4', label: 'State', required: false, kind: 'choice', multiple: false, options },
    { id: 'f_5', label: 'Tags', required: false, kind: 'choice', multiple: true, options },
    { id: 'f_6', label: 'Priority', required: false, kind: 'rating', maximum: 5 },
    { id: 'f_7', label: 'Paid', required: false, kind: 'flag' },
  ],
} satisfies TableEdit
const add = {
  edit: 'addRecord',
  table: 't_1',
  values: ['+9007199254740993.0090', '2028-02-29', '-0.000001', 'o_1', 'o_2,o_1', '5', 'false'].map((display, i) => ({
    field: 'f_' + String(i + 1),
    display,
  })),
} satisfies TableEdit
const ask = { what: 'object', place: 't_1', after: undefined, limit: 4, role: 'viewer' } as const

it('A02 enables scalar records only on the selected provider and preserves choice IDs across rename [cap:RT-02] [cap:RT-03] [cap:RT-04] [cap:CMD-RECORDS-RENAME-OPTION]', () => {
  let next = 0
  const context: Context = {
    ids: { next: () => String(++next) },
    author: 'u_1',
    now,
    linked: () => undefined,
    upload: () => undefined,
  }
  const provider = contactTables({ scalarFields: true })
  const file = provider.open(provider.empty('Ledger'))
  const created = file.request([schema, add], context, settle)
  expect('edits' in created).toBe(true)
  const before = file.save()
  const contacts = contactTables()
  expect(() => contacts.open(before)).toThrow()
  expect(contacts.readOffice(before, 'Ledger.records')).toHaveProperty('refused', 'invalid')
  expect(provider.readOffice(before, 'Ledger.records')).toHaveProperty('snapshot')
  const rename = {
    edit: 'renameOption',
    table: 't_1',
    field: 'f_5',
    option: 'o_1',
    label: 'Reviewed',
  } satisfies TableEdit
  expect(file.request([rename], context, settle)).toHaveProperty('edits')
  const reopened = provider.open(file.save())
  expect(reopened.read(ask)).toMatchObject({
    objects: [
      {
        record: {
          cells: [
            { display: '+9007199254740993.0090', value: '9007199254740993.009' },
            { display: '2028-02-29', value: '2028-02-29' },
            { value: '-0.000001' },
            { display: 'Open', value: 'o_1' },
            { display: 'Waiting, Reviewed', value: 'o_2,o_1' },
            { value: 5 },
            { value: false },
          ],
        },
      },
    ],
  })
  const valid = reopened.save()
  const change = { edit: 'setField', table: 't_1', record: 'r_2', field: 'f_1', display: '12' } satisfies TableEdit
  for (const [field, display] of [
    ['f_1', '1.00001'],
    ['f_2', '2027-02-29'],
    ['f_3', '1e2'],
    ['f_4', 'o_1,o_2'],
    ['f_5', 'o_2,o_2'],
    ['f_6', '6'],
    ['f_7', 'no'],
  ] as const) {
    expect(reopened.request([change, { ...change, field, display }], context, settle)).toHaveProperty('refusal')
    expect(reopened.save()).toEqual(valid)
  }
})
