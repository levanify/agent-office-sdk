import { isRefusal, type Refusal } from '@office/core'
import { textOfBytes } from '@office/ooxml'
import { expect, test } from 'vitest'
import { tables, type Access, type ResourceProvider, type TableEdit } from '../public.ts'

function value<T>(result: T | Refusal): T {
  if (isRefusal(result)) throw new Error(result.message)
  return result
}
function host() {
  let id = 0
  return { context: () => ({ ids: { next: () => String(++id) }, author: 'u_1', now: '2026-05-01T00:00:00Z', linked: () => undefined, upload: () => undefined }) }
}

const create = { edit: 'createTable', label: 'Stories', fields: [
  { id: 'f_1', label: 'Owner', kind: 'person', required: false },
  { id: 'f_2', label: 'Files', kind: 'file', required: false },
  { id: 'f_3', label: 'Hero', kind: 'file', required: false },
  { id: 'f_4', label: 'Story', kind: 'text', required: true },
] } satisfies TableEdit
const grant = { table: 't_1', rows: ['r_2'], read: ['f_1', 'f_2', 'f_3', 'f_4'], write: ['f_1', 'f_2', 'f_3'] }
const owner = { table: 't_1', record: 'r_2', field: 'f_1', display: 'u_2' }
const files = { ...owner, field: 'f_2', display: 'p_1,p_2' }
function sample() {
  const session = tables.create('News', host())
  expect(session.edit([create])).toMatchObject({ revision: 1 })
  value(session.edit([{ edit: 'addRecord', table: 't_1', values: [{ field: 'f_4', display: 'First' }] }]))
  let access: Access | undefined = { role: 'editor', tables: [grant] }
  let active = true, available = true
  const calls: string[] = []
  const bytes = new Uint8Array([8, 9, 10])
  const provider: ResourceProvider = {
    member: target => {
      calls.push(target.id)
      return target.id === 'u_2' ? { id: target.id, name: 'Writer', active } : undefined
    },
    asset: (target, part) => {
      calls.push(target.id + '/' + part)
      if (!available || !['p_1', 'p_2', 'p_3'].includes(target.id)) return undefined
      return { id: target.id, name: 'Private ' + target.id, bytes: part === 'thumbnail' ? new Uint8Array([target.id === 'p_3' ? 3 : 1]) : bytes }
    },
  }
  return {
    session, api: tables.authorize(session, () => access, provider), provider, calls,
    disable: () => { active = false }, revoke: () => { available = false }, set: (next?: Access) => { access = next },
  }
}

test('A06 resolves an assigned tenant member again after deactivation and denies new assignments [cap:RT-05]', () => {
  const { session, api, disable } = sample()
  value(api.patch(2, [owner]))
  const saved = value(session.save())
  expect(api.members('t_1', 'r_2', 'f_1')).toEqual([{ id: 'u_2', name: 'Writer', active: true }])
  disable()
  expect(api.members('t_1', 'r_2', 'f_1')).toEqual([{ id: 'u_2', name: 'Writer', active: false }])
  expect(api.patch(3, [owner])).toMatchObject({ refused: 'not_allowed' })
  expect(api.patch(3, [{ ...owner, display: 'u_99' }])).toMatchObject({ refused: 'not_allowed' })
  expect(session.save()).toEqual(saved)
  expect(textOfBytes(saved)).not.toContain('Writer')
})

test('A01 restores attachment IDs on undo and checks each download against the provider [cap:RT-06]', () => {
  const { session, api, provider, revoke } = sample()
  value(api.patch(2, [files]))
  const saved = value(session.save())
  expect(textOfBytes(saved)).not.toContain('Private')
  const file = value(api.download('t_1', 'r_2', 'f_2', 'p_2'))
  file.bytes.fill(0)
  value(api.patch(3, [{ ...files, display: 'p_1' }]))
  expect(api.download('t_1', 'r_2', 'f_2', 'p_2')).toMatchObject({ refused: 'not_allowed' })
  value(session.undo())
  expect(session.save()).toEqual(saved)
  expect(value(api.download('t_1', 'r_2', 'f_2', 'p_2')).bytes).toEqual(new Uint8Array([8, 9, 10]))
  value(session.redo())
  const copy = value(tables.open(saved, host()))
  const reader = tables.authorize(copy, () => ({ role: 'viewer', tables: [grant] }), provider)
  expect(value(reader.download('t_1', 'r_2', 'f_2', 'p_2')).name).toBe('Private p_2')
  revoke()
  expect(reader.download('t_1', 'r_2', 'f_2', 'p_2')).toMatchObject({ refused: 'not_allowed' })
})

test('R01 switches gallery covers and keeps the requested visible fields in order [cap:RT-22]', () => {
  const { session, api, calls, revoke } = sample()
  value(api.patch(2, [files, { ...files, field: 'f_3', display: 'p_3' }]))
  const saved = session.save()
  const view = (cover: string) => api.gallery('t_1', ['r_2'], cover, ['f_4', 'f_1'])
  expect(value(view('f_2'))).toMatchObject([{ id: 'r_2', cover: { bytes: new Uint8Array([1]) }, cells: [{ display: 'First' }, { display: null }] }])
  expect(value(view('f_3')).at(0)?.cover?.bytes).toEqual(new Uint8Array([3]))
  expect(calls.slice(-2)).toEqual(['p_1/thumbnail', 'p_3/thumbnail'])
  revoke()
  expect(value(view('f_2')).at(0)?.cover).toBeUndefined()
  expect(session.save()).toEqual(saved)
})

test('A06 checks the whole patch and gallery projection before contacting a provider [cap:RT-05] [cap:RT-06] [cap:RT-22]', () => {
  const { session, api, calls, set } = sample()
  const before = session.save()
  set({ role: 'editor', tables: [{ ...grant, read: ['f_1', 'f_4'], write: ['f_1'] }] })
  expect(api.patch(2, [owner, files])).toMatchObject({ refused: 'not_allowed' })
  expect(api.gallery('t_1', ['r_2'], 'f_2', ['f_4'])).toMatchObject({ refused: 'not_allowed' })
  expect(api.download('t_1', 'r_2', 'f_2', 'p_1')).toMatchObject({ refused: 'not_allowed' })
  set()
  expect(api.members('t_1', 'r_2', 'f_1')).toMatchObject({ refused: 'not_allowed' })
  expect(calls).toEqual([])
  expect(session.save()).toEqual(before)
})
