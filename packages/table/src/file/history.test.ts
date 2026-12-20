import { actions, isRefusal, type Refusal } from '@office/core'
import { expect, test } from 'vitest'
import { tables, type TableEdit } from '../public.ts'

function value<T>(result: T | Refusal): T {
  if (isRefusal(result)) throw new Error(result.message)
  return result
}
function host() {
  let id = 0
  return { context: () => ({ ids: { next: () => String(++id) }, author: 'u_1', now: '2026-01-01T00:00:00Z', linked: () => undefined, upload: () => undefined }) }
}
const input = { id: 'a_1', changeId: 'g1-restore', baseRevision: 3, revision: 1 }
const add = { edit: 'addRecord', table: 't_1', values: [{ field: 'f_1', display: 'o_1' }] } satisfies TableEdit
function example() {
  const session = tables.create('Plan', host())
  const options = [{ id: 'o_1', label: 'Blue' }, { id: 'o_2', label: 'Red' }]
  value(session.edit([{ edit: 'createTable', label: 'Tasks', fields: [{ id: 'f_1', label: 'Color', kind: 'choice', required: true, multiple: false, options }] }, add, add]))
  const target = { revision: 1, bytes: value(session.save()) }
  value(session.edit([{ edit: 'renameOption', table: 't_1', field: 'f_1', option: 'o_1', label: 'Sky' }]))
  value(session.edit([{ edit: 'deleteRecord', table: 't_1', record: 'r_2' }, { edit: 'setField', table: 't_1', record: 'r_3', field: 'f_1', display: 'o_2' }, add]))
  const head = { revision: 3, bytes: value(session.save()) }
  return { id: 'a_1', subject: 'u_1', role: 'editor', fullHistory: true, head, target }
}

test('A02 reopens earlier field labels and distinct record IDs from an audited change set [cap:RT-43]', () => {
  expect(tables.history).toBeTypeOf('function')
  const source = example()
  const preview = value(tables.history(input, () => source))
  expect(preview.changes).toMatchObject([{ table: 't_1', schema: true, added: ['r_2'], removed: ['r_4'], changed: [{ id: 'r_3', fields: ['f_1'] }] }])
  const versions = [source.target.bytes, source.head.bytes]
  expect(preview.restore((request, bytes) => {
    expect(actions.restore.input.parse(request)).toEqual(input)
    versions.push(bytes)
    return 4
  })).toBe(4)
  const restored = versions.at(-1)
  if (restored === undefined) throw new Error('Missing restoration')
  expect(restored).not.toBe(source.target.bytes)
  const reopened = value(tables.open(restored, host()))
  expect(reopened.save()).toEqual(source.target.bytes)
  expect(value(reopened.page('t_1')).rows).toMatchObject([{ id: 'r_2', cells: [{ display: 'Blue' }] }, { id: 'r_3', cells: [{ display: 'Blue' }] }])
  expect(value(value(tables.open(source.head.bytes, host())).page('t_1')).rows).toMatchObject([{ id: 'r_3' }, { id: 'r_4' }])
})

test('A06 requires unrestricted history authority at preview and at commit [cap:RT-43]', () => {
  expect(tables.history).toBeTypeOf('function')
  const source = example()
  let active = source
  const preview = value(tables.history(input, () => active))
  let writes = 0
  for (active of [{ ...source, role: 'commenter' }, { ...source, fullHistory: false }, { ...source, id: 'a_9' }]) {
    expect(tables.history(input, () => active)).toMatchObject({ refused: 'not_allowed' })
    expect(preview.restore(() => ++writes)).toMatchObject({ refused: 'not_allowed' })
  }
  active = { ...source, subject: 'u_9' }
  expect(preview.restore(() => ++writes)).toMatchObject({ refused: 'not_allowed' })
  active = { ...source, head: { ...source.head, revision: 4 } }
  expect(preview.restore(() => ++writes)).toMatchObject({ refused: 'changed_since' })
  expect(writes).toBe(0)
})

test('A09 rejects a historical field reusing a stable ID for an incompatible kind and damaged records [cap:RT-43]', () => {
  expect(tables.history).toBeTypeOf('function')
  const source = example()
  const prior = tables.create('Plan', host())
  value(prior.edit([{ edit: 'createTable', label: 'Tasks', fields: [{ id: 'f_1', label: 'Color', kind: 'text', required: true }] }, add]))
  expect(tables.history(input, () => ({ ...source, target: { revision: 1, bytes: value(prior.save()) } }))).toMatchObject({ refused: 'unsupported' })
  expect(tables.history(input, () => ({ ...source, target: { revision: 1, bytes: source.target.bytes.slice(1) } }))).toMatchObject({ refused: 'invalid' })
  expect(tables.history({ ...input, revision: 3 }, () => source)).toMatchObject({ refused: 'invalid' })
})
