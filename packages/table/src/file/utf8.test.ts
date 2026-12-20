import { isRefusal, type Context, type Refusal } from '@office/core'
import { bytesOfText, textOfBytes } from '@office/ooxml'
import { expect, it } from 'vitest'
import { tables, type TableEdit } from '../public.ts'

function value<T>(result: T | Refusal): T {
  if (isRefusal(result)) throw new Error(result.message)
  return result
}

function host() {
  let id = 0
  const context = (): Context => ({ ids: { next: () => String(++id) }, author: 'u_1', now: '2026-01-01T00:00:00Z', linked: () => undefined, upload: () => undefined })
  return { context }
}
const column = { id: 'f_1', kind: 'text', label: 'Name', required: true } satisfies Extract<TableEdit, { readonly edit: 'createTable' }>['fields'][number]
const create = { edit: 'createTable', label: 'Guests', fields: [column] } satisfies TableEdit
const add = { edit: 'addRecord', table: 't_1', values: [{ field: 'f_1', display: '李🌊' }] } satisfies TableEdit
const patch = { edit: 'setField', table: 't_1', record: 'r_2', field: 'f_1', display: '�🌊' } satisfies TableEdit

it('E08 rejects a broken field without consuming the other writer revision [cap:RT-41] [cap:RT-50] [cap:RT-51]', () => {
  const session = tables.create('Base', host())
  value(session.edit([create, add]))
  const revision = session.revision
  const csv = () => textOfBytes(value(session.csv('t_1', ['r_2'], ['f_1'])))
  expect(session.editAt(revision, [{ ...patch, display: '\ud800' }])).toMatchObject({ refused: 'invalid' })
  expect(csv()).toBe('Name\r\n李🌊\r\n')
  value(session.editAt(revision, [patch]))
  expect(csv()).toBe('Name\r\n�🌊\r\n')
  expect(session.editAt(revision, [patch])).toMatchObject({ refused: 'changed_since' })
  value(session.undo())
  expect(csv()).toBe('Name\r\n李🌊\r\n')
})

it('F09 refuses a lossy CSV header and a malformed record before export [cap:RT-50]', () => {
  const session = tables.create('Base', host())
  expect(session.edit([{ ...create, fields: [{ ...column, label: 'Name\udfff' }] }])).toMatchObject({ refused: 'invalid' })
  const clean = tables.create('Base', host())
  value(clean.edit([create]))
  expect(clean.edit([{ ...add, values: [{ field: 'f_1', display: '\udfff' }] }])).toMatchObject({ refused: 'invalid' })
  expect(textOfBytes(value(clean.csv('t_1', [], ['f_1'])))).toBe('Name\r\n')
})

it('A02 distinguishes damaged record bytes from a literal replacement character [cap:RT-51]', () => {
  const bytes = bytesOfText('{"version":1,"title":"~","tables":[]}')
  bytes[bytes.indexOf(126)] = 255
  expect(tables.open(bytes, host())).toMatchObject({ refused: 'invalid' })
  const valid = value(tables.create('�', host()).save())
  expect(value(tables.open(valid, host())).save()).toEqual(valid)
  expect(tables.open(bytesOfText('{'), host())).toMatchObject({ refused: 'invalid' })
})
