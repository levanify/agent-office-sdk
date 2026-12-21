import { readFile } from 'node:fs/promises'
import { isRefusal, type Refusal } from '@office/core'
import { chartSays, loadFonts, type FontBook } from '@office/draw'
import { bytesOfText, textOfBytes } from '@office/ooxml'
import { beforeAll, expect, test } from 'vitest'
import { board, boards, viewport, type BoardEdit } from '../public.ts'

let fonts: FontBook
beforeAll(async () => { fonts = await loadFonts(file => readFile(new URL('../../../draw/fonts/' + file, import.meta.url))) })
function value<T>(result: T | Refusal): T {
  if (isRefusal(result)) throw new Error(result.message)
  return result
}
function host() {
  let next = 0
  return { context: () => ({ ids: { next: () => String(++next) }, author: 'u_1', linked: () => undefined, upload: () => undefined, now: '2026-01-01T00:00:00Z' }) }
}
const grid = {
  edit: 'setBoardTable', id: 'b_1',
  columns: [{ id: 'c_A', label: 'City', width: 80 }, { id: 'c_B', label: 'Orders', width: 110 }, { id: 'c_C', label: 'Notes', width: 70 }],
  rows: [{ id: 'r_A', height: 35, cells: ['East', 12, ''] }, { id: 'r_B', height: 25, cells: ['West', 20, null] }],
} satisfies BoardEdit
const patch = { edit: 'setBoardCell', id: 'b_1', row: 'r_A', column: 'c_B', value: 0 } satisfies BoardEdit
const plot = { edit: 'plotBoardTable', id: 'b_1', kind: 'column', labels: 'c_A', values: 'c_B' } satisfies BoardEdit
const first = { row: 'r_A', column: 'c_B' }, last = { row: 'r_B', column: 'c_C' }
function sample() {
  expect(board.listed('setBoardTable')?.role).toBe('editor')
  const session = boards.create('Data', host())
  value(session.edit([{ edit: 'addFrame', label: 'Deliveries', x: 100, y: 20, width: 500, height: 300, clip: true }, grid]))
  return session
}
function camera(zoom: number) {
  return value(viewport({ center: { x: 100, y: 20 }, width: 1200, height: 800, zoom }))
}

test('A01 edits a native cell and resizes one row in world units with one undo [cap:BO-20]', () => {
  const session = sample()
  const before = session.save()
  value(session.edit([patch, { edit: 'resizeBoardRow', id: 'b_1', row: 'r_A', height: 48 }]))
  const range = value(boards.range(session.reader, 'b_1', first, last))
  expect(range).toMatchObject([
    [{ x: 180, y: 20, width: 110, height: 48, value: 0 }, { x: 290, value: '' }],
    [{ x: 180, y: 68, height: 25, value: 20 }, { x: 290, value: null }],
  ])
  const bytes = value(session.save())
  value(session.undo())
  expect(session.save()).toEqual(before)
  value(session.redo())
  expect(session.save()).toEqual(bytes)
  expect(boards.range(value(boards.open(bytes, host())).reader, 'b_1', first, last)).toEqual(range)
})

test('A09 rejects incomplete rows, duplicate keys, stale corners and locked edits [cap:BO-20]', () => {
  const session = sample()
  const before = session.save()
  expect(session.edit([patch, { ...grid, rows: [{ id: 'r_X', height: 2, cells: ['short'] }] }])).toMatchObject({ refused: 'invalid' })
  expect(session.edit([{ ...grid, rows: [...grid.rows, ...grid.rows] }])).toMatchObject({ refused: 'invalid' })
  expect(boards.range(session.reader, 'b_1', first, { ...last, row: 'r_X' })).toMatchObject({ refused: 'deleted' })
  expect(session.save()).toEqual(before)
  value(session.edit([{ edit: 'lockFrame', id: 'b_1', locked: true }]))
  expect(session.edit([patch])).toMatchObject({ refused: 'locked' })
})

test('A02 reopens a native plot using just its selected fields and shared chart model [cap:BO-24]', () => {
  const session = sample()
  value(session.edit([plot]))
  const bytes = value(session.save())
  const copy = value(boards.open(bytes, host()))
  const data = value(boards.chart(copy, copy.revision, 'b_1', camera(1), fonts))
  expect(chartSays(data.chart)).toMatchObject({ title: 'Deliveries', columns: ['Label', 'Orders'], rows: [['East', '12'], ['West', '20']] })
  expect(data.drawing.targets.length).toBeGreaterThan(0)
  expect(data.drawing.instructions.length).toBeGreaterThan(0)
  expect(copy.save()).toEqual(bytes)
  const malformed = textOfBytes(bytes).replace('"values":"c_B"', '"values":"c_Z"')
  expect(boards.open(bytesOfText(malformed), host())).toMatchObject({ refused: 'invalid' })
})

test('A01 refreshes a chart at two zoom levels and restores its drawing on undo and redo [cap:BO-24] [cap:BO-25]', () => {
  const session = sample()
  value(session.edit([plot]))
  const read = (zoom: number) => value(boards.chart(session, session.revision, 'b_1', camera(zoom), fonts))
  const before = read(1), previous = session.revision
  value(session.edit([{ ...patch, value: 36 }]))
  expect(boards.chart(session, previous, 'b_1', camera(1), fonts)).toMatchObject({ refused: 'changed_since' })
  const changed = read(1), small = read(0.5)
  expect(changed.drawing.instructions).not.toEqual(before.drawing.instructions)
  expect(chartSays(small.chart).rows).toEqual([['East', '36'], ['West', '20']])
  expect(small.world).toEqual(changed.world)
  expect(small.pixels).toEqual({ x: 600, y: 400, width: 250, height: 150 })
  expect(changed.pixels).toEqual({ x: 600, y: 400, width: 500, height: 300 })
  value(session.undo())
  expect(read(1).drawing.instructions).toEqual(before.drawing.instructions)
  value(session.redo())
  expect(read(1).drawing.instructions).toEqual(changed.drawing.instructions)
})

test('A09 refuses incompatible source columns and text replacing an active measure [cap:BO-24] [cap:BO-25]', () => {
  const session = sample()
  expect(session.edit([{ ...plot, values: 'c_A' }])).toMatchObject({ refused: 'invalid' })
  expect(session.edit([{ ...plot, values: 'c_C' }])).toMatchObject({ refused: 'invalid' })
  value(session.edit([plot]))
  const before = session.save()
  expect(session.edit([{ ...patch, value: 'not a number' }])).toMatchObject({ refused: 'invalid' })
  expect(session.save()).toEqual(before)
})
