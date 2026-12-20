import { isRefusal, type Refusal, type Role } from '@office/core'
import { expect, test } from 'vitest'
import { board, boards, type SheetRange } from '../public.ts'

function value<T>(result: T | Refusal): T {
  if (isRefusal(result)) throw new Error(result.message)
  return result
}
function host() {
  let id = 0
  return { context: () => ({ ids: { next: () => String(++id) }, author: 'u_1', now: '2026-01-01T00:00:00Z', linked: () => undefined, upload: () => undefined }) }
}
const sheet = { source: 'a_2', range: 'totals' }
const point = { space: 'world', x: 170, y: 110 } satisfies Parameters<ReturnType<typeof boards.sheet>['hit']>[0]
function example() {
  expect(board.listed('bindSheet')?.role).toBe('editor')
  const parent = boards.create('Summary', host())
  value(parent.edit([
    { edit: 'addFrame', x: 50, y: 30, width: 140, height: 120, clip: true, label: 'Report' },
    { edit: 'addFrame', x: 60, y: 50, width: 200, height: 100, clip: true, label: 'Details' },
    { edit: 'reparentFrame', id: 'b_2', parent: 'b_1' },
  ]))
  const before = value(parent.save())
  value(parent.edit([{ edit: 'bindSheet', id: 'b_2', sheet }]))
  return { parent, before }
}

test('A01 maps a nested clipped frame to child cells across undo, redo and reopen [cap:BO-23]', () => {
  const { parent, before } = example()
  const saved = value(parent.save())
  value(parent.undo())
  expect(parent.save()).toEqual(before)
  value(parent.redo())
  expect(parent.save()).toEqual(saved)
  const reopened = value(boards.open(saved, host()))
  const calls: unknown[] = []
  const range: SheetRange = {
    revision: 4,
    read: () => ({ cells: [[{ state: 'typed', value: 2 }, { state: 'calculated', value: 4 }], [{ state: 'empty' }, { state: 'typed', value: true }]] }),
    write: (...args) => { calls.push(args); return true },
  }
  const view = boards.sheet(reopened, 'b_2', () => 'editor', (source, key) => source === 'a_2' && key === 'totals' ? range : undefined)
  expect(view.hit(point)).toEqual({ row: 1, column: 1 })
  expect(view.hit({ ...point, x: 190 })).toBeNull()
  expect(view.hit({ ...point, x: 60, y: 50 })).toEqual({ row: 0, column: 0 })
  expect(view.read()).toMatchObject({ revision: 4, cells: [[{ value: 2 }, { value: 4 }], [{ state: 'empty' }, { value: true }]] })
  expect(view.set(0, 4, point, false)).toBe(true)
  expect(calls).toEqual([[4, 1, 1, false]])
  expect(reopened.save()).toEqual(saved)
})

test('A06 blocks revoked, locked and stale sheet writes and rejects incomplete pages [cap:BO-23]', () => {
  const { parent } = example()
  let role: Role = 'editor', granted = true, valid = true, writes = 0
  const view = boards.sheet(parent, 'b_2', () => role, () => granted ? {
    revision: 2, read: () => ({ cells: [[{ state: 'empty' }]], ...valid ? {} : { next: '1' } }),
    write: () => { writes++; return true },
  } : undefined)
  expect(view.set(1, 2, point, 1)).toMatchObject({ refused: 'changed_since' })
  expect(view.set(2, 1, point, 1)).toMatchObject({ refused: 'changed_since' })
  expect(view.set(2, 2, { ...point, x: 191 }, 1)).toMatchObject({ refused: 'invalid' })
  expect(view.set(2, 2, point, Infinity)).toMatchObject({ refused: 'invalid' })
  valid = false
  expect(view.read()).toMatchObject({ refused: 'invalid' })
  valid = true
  role = 'viewer'
  expect(view.set(2, 2, point, 1)).toMatchObject({ refused: 'not_allowed' })
  role = 'editor'
  value(parent.edit([{ edit: 'lockFrame', id: 'b_1', locked: true }]))
  expect(view.set(3, 2, point, 1)).toMatchObject({ refused: 'locked' })
  granted = false
  expect(view.read()).toMatchObject({ refused: 'not_allowed' })
  expect(writes).toBe(0)
})
