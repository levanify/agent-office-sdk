import { frameEngine } from '@office/board'
import { boardFrames } from '@office/server'
import { expect, it } from 'vitest'

it('T13 offers sibling stacking only on a layout host that permits it [cap:BO-05] [cap:CMD-BOARD-STACK-FRAME]', () => {
  const host = boardFrames({ layout: true, allow: (name) => name === 'stackFrame' })
  expect(host.edits.map((e) => e.name)).toContain('stackFrame')
  expect(host.edits.map((e) => e.name)).not.toContain('hideFrame')
  expect(frameEngine.listed('stackFrame')?.role).toBe('editor')
  expect(boardFrames().edits.map((e) => e.name)).not.toContain('stackFrame')
})

it('T13 offers presentation hiding independently of sibling stacking [cap:BO-05] [cap:CMD-BOARD-HIDE-FRAME]', () => {
  const host = boardFrames({ layout: true, allow: (name) => name === 'hideFrame' })
  expect(host.edits.map((e) => e.name)).toContain('hideFrame')
  expect(host.edits.map((e) => e.name)).not.toContain('stackFrame')
  expect(frameEngine.listed('hideFrame')?.role).toBe('editor')
  expect(boardFrames().edits.map((e) => e.name)).not.toContain('hideFrame')
})
