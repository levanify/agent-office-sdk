import { readFile } from 'node:fs/promises'
import { boards, copyBoard, vector } from '@office/board'
import { isRefusal, placeFrom, type Refusal } from '@office/core'
import { loadFonts, shelfContext } from '@office/draw'
import { bytesOfText, textOfBytes } from '@office/ooxml'
import { boardFrames } from '@office/server'
import { expect, it } from 'vitest'

function value<T>(result: T | Refusal): T {
  if (isRefusal(result)) throw Error(result.message)
  return result
}
const root = {
  id: 'b_1',
  x: 0,
  y: 0,
  width: 160,
  height: 60,
  parent: null,
  locked: false,
  clip: false,
  label: 'Project',
}
const branches = [
  { id: 'n_a', parent: null, label: 'Review' },
  { id: 'n_b', parent: 'n_a', label: 'Totals & tax' },
  { id: 'n_c', parent: null, label: 'Approve' },
]
const bytes = () => bytesOfText(JSON.stringify({ version: 1, title: 'Mind', frames: [{ ...root, branches }] }))
const read = { what: 'object', place: root.id, role: 'viewer', after: undefined, limit: 20 } as const
const add = { edit: 'addBranch', id: 'b_1', label: 'Memo', parent: 'n_a', position: 0 }
const move = { edit: 'moveBranch', id: 'b_1', branch: 'n_a', parent: 'n_c', position: 0 }
it('T13 A02 exposes branch count on Board lists and ordered world positions on demand through a subtree move [cap:BO-14] [cap:CMD-BOARD-ADD-BRANCH] [cap:CMD-BOARD-MOVE-BRANCH]', () => {
  const basic = boardFrames({ layout: true })
  const names = ['addBranch', 'moveBranch']
  expect(() => basic.open(bytes())).toThrow()
  const provider = boardFrames({ layout: true, allow: (name) => names.includes(name) })
  expect(
    provider.edits
      .filter((e) => names.includes(e.name))
      .map((e) => e.name)
      .sort(),
  ).toEqual(names)
  const file = provider.open(bytes())
  const context = shelfContext(),
    settle = { now: context.now, fresh: 'no' } as const
  const list = () => file.read({ ...read, place: undefined })
  expect(list()).toMatchObject({ objects: [{ frame: { mindMap: { count: 3 } } }] })
  expect(JSON.stringify(list())).not.toContain('Totals')
  expect(file.read(read)).toMatchObject({
    objects: [
      {
        frame: {
          mindMap: {
            nodes: [
              { id: 'n_a', x: 320, y: 30 },
              { id: 'n_b', x: 560, y: 30 },
              { id: 'n_c', x: 320, y: 110 },
            ],
          },
        },
      },
    ],
  })
  const camera = { center: { x: 560, y: 30 }, width: 20, height: 10, zoom: 1 }
  const region = file.read({ ...read, place: 'board.viewport:' + JSON.stringify(camera) })
  expect(region).toMatchObject({ objects: [{ id: root.id, frame: { mindMap: { count: 3 } } }] })
  expect(JSON.stringify(region)).not.toContain('Totals')
  expect(file.request([add], context, settle)).not.toHaveProperty('refusal')
  const mark = () => file.marks()(placeFrom(root.id))
  const before = mark()
  expect(file.request([move], context, settle)).not.toHaveProperty('refusal')
  expect(mark()).not.toEqual(before)
  const reopened = provider.open(file.snapshotFor('viewer'))
  expect(reopened.read(read)).toMatchObject({
    objects: [
      {
        frame: {
          mindMap: {
            nodes: [
              { id: 'n_c', x: 320, y: 70 },
              { id: 'n_a', parent: 'n_c', x: 560, y: 70 },
              { label: 'Memo', x: 800, y: 30 },
              { id: 'n_b', x: 800, y: 110 },
            ],
          },
        },
      },
    ],
  })
  const stored = reopened.save()
  expect(reopened.request([{ ...move, branch: 'n_c', parent: 'n_b' }], context, settle)).toHaveProperty('refusal')
  expect(reopened.save()).toEqual(stored)
})
it('A02 remaps branch identifiers and parent references within each detached mind map [cap:BO-14]', () => {
  let next = 20
  const data = value(copyBoard(bytes(), 'New', () => String(++next)))
  const board = value(boards.open(data, { context: shelfContext }))
  const layout = value(boards.mindMap(board, 'b_21').layout())
  expect(layout.nodes.map((n) => [n.id, n.parent, n.label])).toEqual([
    ['n_22', null, 'Review'],
    ['n_23', 'n_22', 'Totals & tax'],
    ['n_24', null, 'Approve'],
  ])
  expect(copyBoard(bytes(), 'Invalid', () => 'same')).toMatchObject({ refused: 'invalid' })
})
it('F09 renders branch labels in a cropped SVG after the Board root moves outside the crop [cap:BO-14]', async () => {
  const fonts = await loadFonts((name) => readFile(new URL('../../../draw/fonts/' + name, import.meta.url)))
  const board = value(boards.open(bytes(), { context: shelfContext }))
  value(board.edit([{ edit: 'moveFrame', id: 'b_1', x: 100, y: 60 }]))
  const saved = value(board.save())
  const reopened = value(boards.open(saved, { context: shelfContext }))
  const show = (x: number) =>
    textOfBytes(value(vector(reopened.reader, { x, y: 50, width: 200, height: 80 }, fonts)).bytes)
  expect(show(560)).toContain('Totals &amp; tax')
  expect(show(560)).not.toContain('Approve')
  expect(show(1000)).not.toContain('Totals')
  expect(reopened.save()).toEqual(saved)
})
