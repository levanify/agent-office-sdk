import { frameEngine } from '@office/board'
import { boardFrames } from '@office/server'
import { expect, it } from 'vitest'

it('T13 supports a Board divider in the editor engine without adding it to the default provider [cap:BO-03] [cap:CMD-BOARD-RESIZE-LANE]', () => {
  expect(boardFrames().edits.map((edit) => edit.name)).not.toContain('resizeLane')
  expect(frameEngine.listed('resizeLane')?.role).toBe('editor')
  expect(frameEngine.listed('resizeLane')?.example).toMatchObject({ axis: 'x', index: 0, lanes: ['b_1', 'b_2'] })
  expect(frameEngine.listed('hideFrame')).toBeUndefined()
})
