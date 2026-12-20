import { defineEdit, refuse } from '@office/core'
import { z } from 'zod'
import type { Board, BoardReader } from '../../model/frame.ts'
import { divider, invalidLane } from '../../model/lane.ts'
import { objectId } from '../../model/spatial-index.ts'
import { frameChange } from '../undo/restore-frame.ts'

export const resizeLane = defineEdit<BoardReader, Board>()({
  ...frameChange, name: 'resizeLane', role: 'editor', says: 'Resize adjacent lanes without losing their members', stored: divider,
  input: z.strictObject({
    lanes: z.array(z.string()).min(2).readonly(), axis: z.enum(['x', 'y']), index: z.int().nonnegative(),
    size: z.number().positive(), minimum: z.number().positive(),
  }),
  example: { lanes: ['b_1', 'b_2'], axis: 'x', index: 0, size: 200, minimum: 40 },
  resolve: (state, input) => {
    const { lanes, index, axis, size, minimum } = input
    const ids = z.array(objectId).safeParse(lanes)
    if (!ids.success || new Set(lanes).size !== lanes.length) return invalidLane()
    const id = ids.data[index], other = ids.data[index + 1]
    if (id === undefined || other === undefined) return invalidLane()
    const first = state.frames.get(id), second = state.frames.get(other)
    if (first === undefined || second === undefined) return refuse('deleted', 'Choose existing lanes')
    const dimension = axis === 'x' ? 'width' : 'height'
    const before = { first: first[dimension], second: second[dimension], boundary: second[axis] }
    const boundary = first[axis] + size
    const after = { first: size, second: second[axis] + second[dimension] - boundary, boundary }
    const result = divider.safeParse({ kind: 'divider', id, other, axis, minimum, before, after })
    return result.success ? result.data : invalidLane()
  },
})
