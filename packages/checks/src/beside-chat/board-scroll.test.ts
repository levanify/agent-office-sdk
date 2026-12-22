import { expect, it } from 'vitest'
import { editedBoard, travel } from './board-travel.ts'

it('U02 pans, zooms and changes distant regions after a rendered Board edit [cap:BO-01]', async () => {
  const board = await editedBoard()
  try {
    const { states } = await travel(board.page, 2)
    expect(states.map((row) => row.width)).toEqual([250, 200, 250, 250, 250, 200, 200, 250, 250, 250, 200, 200])
    expect(states.filter((row) => row.name === 'West')).toHaveLength(5)
    expect(states.filter((row) => row.dx > 1)).toHaveLength(2)
    expect(await board.verify()).toBe(2)
  } finally {
    await board.close()
  }
}, 180_000)
