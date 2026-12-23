import { boards, scene, type BoardEdit } from '@office/board'
import { actions, isRefusal, placeFrom, type Context, type Refusal } from '@office/core'
import * as server from '@office/server'
import { expect, it } from 'vitest'
import { z } from 'zod'

function unwrap<T>(answer: T | Refusal): T {
  if (isRefusal(answer)) throw new Error(answer.message)
  return answer
}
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
const parent = {
  edit: 'addFrame',
  label: 'Parent',
  x: 1e12,
  y: 20,
  width: 100,
  height: 80,
  clip: true,
} satisfies BoardEdit
const child = { ...parent, x: 1e12 + 90, label: 'Child', y: 40, width: 30 }
const attach = { edit: 'reparentFrame', id: 'b_2', parent: 'b_1' } satisfies BoardEdit
const move = { edit: 'moveFrame', id: 'b_1', x: -500, y: 200 } satisfies BoardEdit
const ask = { what: 'object', place: undefined, after: undefined, limit: 1, role: 'viewer' } as const
const choices = z.object({
  input: z.object({ properties: z.object({ type: z.object({ enum: z.array(z.string()) }) }) }),
})
const catalog = z.object({ actions: z.object({ create: choices, search: choices }) })

it('T13 scopes Board creation and search to the provider registry [cap:WORK-K2]', () => {
  const contract = new server.Contract()
  const description = contract.describe({ version: 'now', speaks: [] }, new Map([['board', []]]))
  const { create, search } = catalog.parse(description).actions
  expect(create.input.properties.type.enum).toEqual(['board', 'folder'])
  expect(search.input.properties.type.enum).toEqual(['board', 'folder'])
  const provider = server.boardFrames()
  expect(provider.edits.map((edit) => edit.name).sort()).toEqual([
    'addFrame',
    'lockFrame',
    'moveFrame',
    'renameFrame',
    'reparentFrame',
  ])
  expect(provider.edits.every((edit) => edit.role === 'editor')).toBe(true)
  expect(provider.capabilities).toEqual({
    office: false,
    pages: false,
    view: false,
    links: false,
    citations: false,
    values: false,
  })
  expect(provider.readOffice(new Uint8Array(), 'x.board')).toHaveProperty('refused', 'unsupported')
  const file = provider.open(provider.empty('Plan'))
  expect(file.writeOffice({ copy: 'full', format: 'office', title: 'Plan', place: undefined })).toHaveProperty(
    'refused',
    'unsupported',
  )
  expect(file.request([{ edit: 'hideFrame', id: 'b_1', hidden: true }], host().context(), settle)).toHaveProperty(
    'refusal',
  )
  const rich = boards.create('Plan', host())
  unwrap(rich.edit([parent, { edit: 'hideFrame', id: 'b_1', hidden: true }]))
  const bytes = unwrap(rich.save())
  expect(() => provider.open(bytes)).toThrow()
})

it('A02 pages stable Board objects in world coordinates and refreshes child marks when their parent moves [cap:BO-01] [cap:BO-02]', () => {
  expect(actions.search.input.safeParse({ type: 'board' }).success).toBe(true)
  const local = boards.create('Plan', host())
  unwrap(local.edit([parent, child, attach]))
  const provider = server.boardFrames(),
    file = provider.open(unwrap(local.save()))
  const first = unwrap(file.read(ask))
  expect(first.objects).toMatchObject([{ id: 'b_1', text: 'Parent', frame: { x: 1e12, parent: null, clip: true } }])
  expect(first.next).toBeDefined()
  expect(file.read({ ...ask, after: first.next })).toMatchObject({
    objects: [
      {
        id: 'b_2',
        place: 'b_2',
        kind: 'frame',
        text: 'Child',
        frame: { parent: 'b_1', x: 1e12 + 90, y: 40, width: 30, height: 80, locked: false },
      },
    ],
  })
  expect(file.read({ ...ask, place: 'b_9' })).toHaveProperty('refused', 'deleted')
  expect(file.read({ ...ask, find: { text: 'Child', inside: 'value' } })).toHaveProperty('refused', 'invalid')
  const before = file.save(),
    at = placeFrom('b_2'),
    mark = file.markOf(at)
  expect(mark).toBeDefined()
  const result = file.request([move], host().context(), settle)
  if ('refusal' in result) throw new Error(result.refusal.message)
  expect(file.markOf(at)).not.toBe(mark)
  expect(file.read({ ...ask, place: at })).toMatchObject({ objects: [{ frame: { x: -410, y: 220 } }] })
  expect(file.differences(before).map((item) => item.place)).toEqual(['b_1', 'b_2'])
  const saved = file.snapshotFor('viewer')
  expect(scene(unwrap(boards.open(saved, host())).reader).at(1)).toMatchObject({ id: 'b_2', x: -410, y: 220 })
  file.takeBack(result)
  expect(file.save()).toEqual(before)
  file.replay(result)
  expect(file.save()).toEqual(saved)
})

it('A08 applies Board containment through the server and rolls back a cycle and a locked move [cap:BO-02]', () => {
  expect(actions.create.input.safeParse({ type: 'board', title: 'Plan', changeId: 'g1-1' }).success).toBe(true)
  const provider = server.boardFrames(),
    file = provider.open(provider.empty('Plan')),
    context = host().context()
  const result = file.request([parent, child, attach], context, settle)
  if ('refusal' in result) throw new Error(result.refusal.message)
  expect(file.read({ ...ask, what: 'outline', limit: 2 })).toMatchObject({
    outline: [
      { id: 'b_1', title: 'Parent' },
      { id: 'b_2', title: 'Child', parent: 'b_1' },
    ],
  })
  expect(file.searchEntries()).toContainEqual(expect.objectContaining({ place: 'b_2', text: 'Child', role: 'viewer' }))
  const before = file.save()
  expect(file.request([move, { ...attach, id: 'b_1', parent: 'b_2' }], context, settle)).toMatchObject({
    refusal: { refused: 'invalid' },
  })
  expect(
    file.request(
      [
        { edit: 'lockFrame', id: 'b_1', locked: true },
        { ...move, id: 'b_2' },
      ],
      context,
      settle,
    ),
  ).toMatchObject({ refusal: { refused: 'locked' } })
  expect(file.save()).toEqual(before)
})
