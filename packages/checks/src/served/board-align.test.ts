import { frameEngine } from '@office/board'
import { boardFrames } from '@office/server'
import { expect, it } from 'vitest'

it('T13 adds group alignment and rotation to the explicit Board layout provider only [cap:BO-04] [cap:CMD-BOARD-ARRANGE-FRAMES] [cap:CMD-BOARD-STYLE-FRAME]', () => {
  const base = boardFrames().edits.map((edit) => edit.name)
  const extended = boardFrames({ layout: true })
    .edits.filter((edit) => edit.role === 'editor')
    .map((edit) => edit.name)
  for (const name of ['arrangeFrames', 'styleFrame']) {
    expect(base).not.toContain(name)
    expect(extended).toContain(name)
    expect(frameEngine.listed(name)?.role).toBe('editor')
  }
})
