import { frameEngine, frameEngineFor } from '@office/board'
import { boardFrames } from '@office/server'
import { expect, it } from 'vitest'

it('T13 offers sibling stacking only on a layout host that permits it [cap:BO-05] [cap:CMD-BOARD-STACK-FRAME]', () => {
  const host = boardFrames({ layout: true, allow: (name) => name === 'stackFrame' })
  expect(host.edits.map((e) => e.name)).toContain('stackFrame')
  expect(host.edits.map((e) => e.name)).not.toContain('hideFrame')
  expect(frameEngineFor((name) => name === 'stackFrame').listed('stackFrame')?.role).toBe('editor')
  expect(boardFrames().edits.map((e) => e.name)).not.toContain('stackFrame')
})

it('T13 offers presentation hiding independently of sibling stacking [cap:BO-05] [cap:CMD-BOARD-HIDE-FRAME]', () => {
  const host = boardFrames({ layout: true, allow: (name) => name === 'hideFrame' })
  expect(host.edits.map((e) => e.name)).toContain('hideFrame')
  expect(host.edits.map((e) => e.name)).not.toContain('stackFrame')
  expect(frameEngineFor((name) => name === 'hideFrame').listed('hideFrame')?.role).toBe('editor')
  expect(boardFrames().edits.map((e) => e.name)).not.toContain('hideFrame')
})

it('T13 keeps presentation edits outside the geometry engine [cap:BO-05] [cap:CMD-BOARD-HIDE-FRAME] [cap:CMD-BOARD-STACK-FRAME]', () => {
  const from = (name: string) => ['stackFrame', 'hideFrame'].includes(name)
  expect(frameEngine.edits.filter((edit) => from(edit.name)).map((edit) => edit.name)).toEqual([])
  expect(
    frameEngineFor(from)
      .edits.filter((edit) => from(edit.name))
      .map((edit) => edit.name)
      .sort(),
  ).toEqual(['hideFrame', 'stackFrame'])
})
