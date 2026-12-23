import { actions, isRefusal, placeFrom, type Context, type Refusal } from '@office/core'
import * as server from '@office/server'
import { tables, type TableEdit } from '@office/table'
import { expect, it } from 'vitest'
import { z } from 'zod'

const now = '2026-01-01T00:00:00Z',
  settle = { now, fresh: 'no' } as const
function host() {
  let id = 0
  const context = (): Context => ({
    ids: { next: () => String(++id) },
    author: 'u_1',
    now,
    linked: () => undefined,
    upload: () => undefined,
  })
  return { context }
}
function value<T>(result: T | Refusal): T {
  if (isRefusal(result)) throw new Error(result.message)
  return result
}
const create = {
  edit: 'createTable',
  label: 'People',
  fields: [
    { id: 'f_1', label: 'Work', kind: 'email', required: true },
    { id: 'f_2', label: 'Mobile', kind: 'phone', required: false },
    { id: 'f_3', label: 'Site', kind: 'url', required: false },
    { id: 'f_4', label: 'Notes', kind: 'text', required: false },
  ],
} satisfies TableEdit
const add = {
  edit: 'addRecord',
  table: 't_1',
  values: [
    { field: 'f_1', display: 'L@EXAMPLE.org' },
    { field: 'f_2', display: '+65 1234-5678' },
    { field: 'f_4', display: 'not a link' },
  ],
} satisfies TableEdit
const change = {
  edit: 'setField',
  table: 't_1',
  record: 'r_2',
  field: 'f_3',
  display: 'https://example.org',
} satisfies TableEdit
const ask = { what: 'object', place: undefined, after: undefined, limit: 1, role: 'viewer' } as const
const choice = z.object({
  input: z.object({ properties: z.object({ type: z.object({ enum: z.array(z.string()) }) }) }),
})
const catalog = z.object({
  actions: z.object({
    create: choice,
    search: choice,
    fetch: z.object({
      reply: z.object({
        properties: z.object({
          objects: z.object({ items: z.object({ properties: z.record(z.string(), z.unknown()) }) }),
        }),
      }),
    }),
  }),
})

it('T13 scopes contact table discovery to installed hosts [cap:RT-01]', () => {
  const contract = new server.Contract()
  for (const installed of [true, false]) {
    const { create, search, fetch } = catalog.parse(
      contract.describe({ version: 'test', speaks: [] }, new Map(installed ? [['records', []]] : [])),
    ).actions
    for (const action of [create, search]) expect(action.input.properties.type.enum.includes('records')).toBe(installed)
    const object = fetch.reply.properties.objects.items.properties
    for (const key of ['record', 'fields']) expect(Object.hasOwn(object, key)).toBe(installed)
  }
  const provider = server.contactTables()
  expect(provider.edits.map((edit) => edit.name).sort()).toEqual([
    'addRecord',
    'createTable',
    'deleteRecord',
    'setField',
  ])
  expect(provider.edits.every((edit) => edit.role === 'editor')).toBe(true)
  expect(provider.capabilities.office).toBe(false)
})

it('A02 reopens typed SDK contacts with original displays and stable record pages [cap:RT-01]', () => {
  const local = tables.create('Book', host())
  value(local.edit([create, add, add]))
  expect(actions.search.input.safeParse({ type: 'records' }).success).toBe(true)
  const provider = server.contactTables(),
    file = provider.open(value(local.save()))
  expect(file.read(ask)).toMatchObject({ objects: [{ id: 't_1', text: 'People', fields: create.fields }] })
  const first = value(file.read({ ...ask, place: 't_1' }))
  const cells = [
    { field: 'f_1', kind: 'email', display: 'L@EXAMPLE.org', value: 'L@example.org' },
    { field: 'f_2', kind: 'phone', display: '+65 1234-5678', value: '+6512345678' },
    { field: 'f_3', kind: 'url', display: null, value: null },
    { field: 'f_4', kind: 'text', display: 'not a link', value: 'not a link' },
  ]
  expect(first.objects).toMatchObject([{ id: 'r_2', place: 't_1/r_2', record: { table: 't_1', cells } }])
  expect(file.read({ ...ask, place: 't_1', after: first.next })).toMatchObject({ objects: [{ id: 'r_3' }] })
  expect(file.read({ ...ask, place: 't_1/r_4' })).toHaveProperty('refused', 'deleted')
  const place = placeFrom('t_1/r_2'),
    mark = file.markOf(place)
  expect(mark).toBeDefined()
  const changed = file.request([change], host().context(), settle)
  if ('refusal' in changed) throw new Error(changed.refusal.message)
  expect(file.markOf(place)).not.toBe(mark)
  expect(file.searchEntries().find((entry) => entry.place === place)?.text).toBe(
    'L@EXAMPLE.org\t+65 1234-5678\thttps://example.org\tnot a link',
  )
  expect(file.differences(value(local.save()))).toMatchObject([{ place }])
  const saved = value(tables.open(file.save(), host()))
  expect(value(saved.page('t_1')).rows[0]?.cells[2]?.value).toBe(change.display)
  for (const role of ['viewer', 'commenter'] as const) expect(file.changeFor(changed, role)).toBe('open it again')
  file.takeBack(changed)
  expect(file.save()).toEqual(local.save())
})

it('A08 rejects richer tables and rolls back invalid contact batches [cap:RT-01]', () => {
  expect(actions.create.input.safeParse({ type: 'records', title: 'People', changeId: 'g1-1' }).success).toBe(true)
  const provider = server.contactTables(),
    file = provider.open(provider.empty('Book')),
    context = host().context()
  const rich = {
    edit: 'createTable',
    label: 'Dates',
    fields: [{ id: 'f_1', kind: 'date', label: 'Date', required: true }],
  } satisfies TableEdit
  const local = tables.create('Book', host())
  value(local.edit([rich]))
  expect(() => provider.open(value(local.save()))).toThrow()
  expect(
    file.accept(
      [
        {
          edit: 'createTable',
          version: 1,
          recorded: { kind: 'create', definition: { id: 't_1', label: rich.label, fields: rich.fields } },
        },
      ],
      settle,
    ),
  ).toHaveProperty('refusal')
  expect(file.request([create, add], context, settle)).toHaveProperty('edits')
  const before = file.save()
  const structured = {
    edit: 'addRecord',
    version: 1,
    recorded: {
      kind: 'add',
      table: 't_1',
      row: {
        id: 'r_3',
        values: [...add.values.slice(0, 2), { field: 'f_3', display: null }, ...add.values.slice(2)],
        placement: { parent: null, collapsed: false, position: 0 },
      },
    },
  }
  expect(file.accept([structured], settle)).toHaveProperty('refusal')
  for (const [field, display] of [
    ['f_1', null],
    ['f_1', 'wrong'],
    ['f_2', 'bad'],
    ['f_3', 'not a link'],
  ] as const) {
    expect(file.request([change, { ...change, field, display }], context, settle)).toMatchObject({
      refusal: { refused: 'invalid' },
    })
    expect(file.save()).toEqual(before)
  }
  const removed = file.request([{ edit: 'deleteRecord', table: 't_1', record: 'r_2' }], context, settle)
  if ('refusal' in removed) throw new Error(removed.refusal.message)
  expect(file.read({ ...ask, place: 't_1' })).toMatchObject({ objects: [] })
  file.takeBack(removed)
  expect(file.save()).toEqual(before)
})
