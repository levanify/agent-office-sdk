import { contactTables } from '@office/server'
import { expect, it } from 'vitest'

it('A02 reads EAN-13 text from the scalar provider with all leading zeros [cap:RT-09]', () => {
  const provider = contactTables({ scalarFields: true })
  const file = provider.open(provider.empty('Stock'))
  let key = 0
  const now = '2026-01-01T00:00:00Z'
  const commands = [
    {
      edit: 'createTable',
      label: 'Products',
      fields: [{ id: 'f_1', label: 'SKU', kind: 'barcode', symbology: 'ean13', required: true }],
    },
    { edit: 'addRecord', table: 't_1', values: [{ field: 'f_1', display: '0036000291452' }] },
  ]
  expect(
    file.request(
      commands,
      { author: 'u_1', ids: { next: () => String(++key) }, now, linked: () => undefined, upload: () => undefined },
      { now, fresh: 'no' },
    ),
  ).toHaveProperty('edits')
  const bytes = file.save()
  expect(contactTables().readOffice(bytes, 'Store.records')).toHaveProperty('refused', 'invalid')
  const opened = provider.open(bytes)
  const request = { what: 'object', role: 'viewer', after: undefined, limit: 10 } as const
  expect(opened.read({ ...request, place: undefined })).toMatchObject({
    objects: [{ fields: [{ kind: 'barcode', symbology: 'ean13' }] }],
  })
  expect(opened.read({ ...request, place: 't_1' })).toMatchObject({
    objects: [{ record: { cells: [{ kind: 'barcode', display: '0036000291452', value: '0036000291452' }] } }],
  })
  expect(opened.save()).toEqual(bytes)
})
