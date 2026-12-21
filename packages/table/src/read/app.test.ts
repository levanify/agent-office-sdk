import { isRefusal, type Refusal } from '@office/core'
import { bytesOfText, textOfBytes } from '@office/ooxml'
import { expect, test } from 'vitest'
import { tables, type AppLayout, type TableEdit } from '../public.ts'

function value<T>(result: T | Refusal): T {
  if (isRefusal(result)) throw new Error(result.message)
  return result
}
const filter = { id: 'active', kind: 'filter', table: 't_1', field: 'f_2', span: 2 } satisfies AppLayout['pages'][number]['components'][number]
const list = { id: 'list', kind: 'grid', table: 't_1', columns: ['f_1'], span: 6 } satisfies AppLayout['pages'][number]['components'][number]
const total = { id: 'time', kind: 'metric', table: 't_1', dimension: 'f_2', measure: 'f_3', span: 4 } satisfies AppLayout['pages'][number]['components'][number]
const button = { id: 'finish', kind: 'button', table: 't_1', label: 'Complete', field: 'f_2', actionRef: 'done', span: 3 } satisfies AppLayout['pages'][number]['components'][number]
const display = { id: 'badge', kind: 'display', table: 't_1', field: 'f_1', package: 'badge', version: 1, span: 3 } satisfies AppLayout['pages'][number]['components'][number]
const spec = { version: 1, pages: [{ id: 'plan', label: 'Projects', components: [filter, list, total, button] }] } satisfies AppLayout
const selected = [{ id: 'active', equals: true }]

function example() {
  let next = 0
  const context = () => ({ ids: { next: () => String(++next) }, author: 'u_1', now: '2026-01-01T00:00:00Z', linked: () => undefined, upload: () => undefined })
  const session = tables.create('Review', { context })
  const row = (name: string, active: string, duration: string): TableEdit => ({ edit: 'addRecord', table: 't_1', values: [
    { field: 'f_1', display: name }, { field: 'f_2', display: active }, { field: 'f_3', display: duration },
  ] })
  value(session.edit([{ edit: 'createTable', label: 'Work', fields: [
    { id: 'f_1', label: 'Name', kind: 'text', required: true }, { id: 'f_2', label: 'Active', kind: 'flag', required: true },
    { id: 'f_3', label: 'Time', kind: 'duration', required: true },
  ] }, row('Alpha', 'true', '00:15:00'), row('Beta', 'false', '00:10:00'), row('Hidden', 'true', '01:00:00')]))
  const grant = { rows: ['r_2', 'r_3'], read: ['f_1', 'f_2', 'f_3'], write: ['f_2'] }
  const review = { id: 'a_1', subject: 'u_1', actions: [{ ref: 'done', table: 't_1', field: 'f_2', display: 'false' }],
    displays: [1, 2].map(version => ({ package: 'badge', version, table: 't_1', field: 'f_1', prefix: version === 1 ? '(' : '[', suffix: version === 1 ? ')' : ']' })) }
  const view = tables.authorize(session, () => ({ role: 'editor', tables: [{ table: 't_1', ...grant }] }))
  expect(view.app).toBeTypeOf('function')
  const app = value(view.app(spec, () => review))
  return { app, session, view, grant, review }
}

test('A02 reopens a responsive view and applies a typed control to both grid and metric [cap:RT-38] [cap:RT-38-EXT]', () => {
  const { app, view, review } = example()
  const bytes = value(app.save())
  expect(textOfBytes(bytes)).not.toContain('Alpha')
  const copy = value(view.openApp(bytes, () => review))
  const wide = value(copy.show('plan', 12, selected))
  expect(wide).toMatchObject([
    { id: 'active', row: 0, column: 0, span: 2 },
    { id: 'list', row: 0, column: 2, rows: [{ id: 'r_2', cells: [{ field: 'f_1', display: 'Alpha' }] }] },
    { id: 'time', row: 0, column: 8, count: 1, seconds: 900 },
    { id: 'finish', row: 1, column: 0 },
  ])
  expect(copy.show('plan', 12, selected)).toEqual(app.show('plan', 12, selected))
  expect(value(copy.show('plan', 3, [])).map(item => item.row)).toEqual([0, 1, 2, 3])
  expect(value(copy.show('plan', 3, [])).at(2)).toMatchObject({ count: 2, seconds: 1500, span: 3 })
  expect(copy.show('plan', 12, [{ id: 'active', equals: 'true' }])).toMatchObject({ refused: 'invalid' })
})

test('A01 composes reversible page placements separately from row changes [cap:RT-38] [cap:RT-38-EXT]', () => {
  const { app, session } = example()
  const initial = value(app.save()), rows = session.save()
  value(app.place('plan', 0, total))
  value(app.remove('plan', 'list'))
  const final = value(app.save())
  expect(value(app.show('plan', 12, [])).map(item => item.id)).toEqual(['time', 'active', 'finish'])
  value(app.undo())
  value(app.undo())
  expect(app.save()).toEqual(initial)
  value(app.redo())
  value(app.redo())
  expect(app.save()).toEqual(final)
  expect(session.save()).toEqual(rows)
})

test('A07 invokes an approved row button only once and rejects changed input under its request ID [cap:RT-11]', () => {
  const { app, session, grant } = example()
  const before = session.save()
  const effect = value(app.invoke('finish', 'r_2', 1, 'q_A'))
  expect(effect).toMatchObject({ revision: 2 })
  expect(app.invoke('finish', 'r_2', 1, 'q_A')).toEqual(effect)
  expect(app.invoke('finish', 'r_3', 1, 'q_A')).toMatchObject({ refused: 'changed_since' })
  expect(app.invoke('finish', 'r_4', 2, 'q_B')).toMatchObject({ refused: 'not_allowed' })
  expect(value(app.show('plan', 12, selected)).at(2)).toMatchObject({ count: 0, seconds: 0 })
  grant.write = []
  expect(app.invoke('finish', 'r_2', 1, 'q_A')).toMatchObject({ refused: 'not_allowed' })
  expect(session.revision).toBe(2)
  value(session.undo())
  expect(session.save()).toEqual(before)
})

test('A01 switches a reviewed display version, undoes it and uninstalls without retaining its data [cap:RT-40] [cap:RT-38-EXT]', () => {
  const { app, review } = example()
  value(app.place('plan', 0, display))
  expect(value(app.show('plan', 12, selected)).at(0)).toMatchObject({ values: [{ id: 'r_2', display: '(Alpha)' }] })
  value(app.place('plan', 0, { ...display, version: 2 }))
  expect(value(app.show('plan', 12, selected)).at(0)).toMatchObject({ values: [{ id: 'r_2', display: '[Alpha]' }] })
  value(app.undo())
  expect(value(app.show('plan', 12, selected)).at(0)).toMatchObject({ values: [{ id: 'r_2', display: '(Alpha)' }] })
  value(app.redo())
  review.displays = []
  expect(app.show('plan', 12, selected)).toMatchObject({ refused: 'not_allowed' })
  value(app.remove('plan', 'badge'))
  expect(app.undo()).toMatchObject({ refused: 'not_allowed' })
  expect(textOfBytes(value(app.save()))).not.toContain('badge')
})

test('A06 rechecks action scope, current account and selected fields before reads or effects [cap:RT-11] [cap:RT-38] [cap:RT-40]', () => {
  const { app, review, grant, session } = example()
  const before = session.save()
  expect(app.place('plan', 0, { ...display, field: 'f_3' })).toMatchObject({ refused: 'not_allowed' })
  review.subject = 'u_2'
  expect(app.save()).toMatchObject({ refused: 'not_allowed' })
  expect(app.invoke('finish', 'r_2', 1, 'q_A')).toMatchObject({ refused: 'not_allowed' })
  review.subject = 'u_1'
  grant.read = ['f_2', 'f_3']
  expect(app.show('plan', 12, [])).toMatchObject({ refused: 'not_allowed' })
  review.actions = []
  expect(app.invoke('finish', 'r_2', 1, 'q_B')).toMatchObject({ refused: 'not_allowed' })
  expect(session.save()).toEqual(before)
})

test('F03 refuses duplicate controls, unsupported versions and corrupt layout bytes [cap:RT-38] [cap:RT-38-EXT] [cap:RT-40]', () => {
  const { app, view, review } = example()
  const valid = value(app.save())
  const text = textOfBytes(valid)
  for (const bytes of [new Uint8Array([255]), valid.slice(2), bytesOfText(text.replace('"version":1', '"version":2')), bytesOfText(text.replace('"list"', '"active"'))]) {
    expect(view.openApp(bytes, () => review)).toMatchObject({ refused: 'invalid' })
  }
  expect(app.place('plan', 0, { ...display, version: 9 })).toMatchObject({ refused: 'not_allowed' })
  expect(app.place('plan', 5, list)).toMatchObject({ refused: 'invalid' })
  expect(app.save()).toEqual(valid)
})
