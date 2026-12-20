import { z } from 'zod'
import { defineEdit, refuse } from '@office/core'
import { type Board, type BoardReader, frame } from '../../model/frame.ts'
import { create } from '../../model/frame-change.ts'
import { frameChange } from '../undo/restore-frame.ts'

export const addFrame = defineEdit<BoardReader, Board>()({
  ...frameChange, name: 'addFrame', role: 'editor', says: 'Create a root frame in world coordinates', stored: create,
  input: z.strictObject({ x: z.number(), y: z.number(), width: z.number().positive(), height: z.number().positive(), label: z.string(), clip: z.boolean() }),
  example: { x: 0, y: 0, width: 320, height: 200, label: 'Plan', clip: true },
  resolve: (_state, input, context) => {
    const id = 'b_' + context.ids.next().replace(/[^a-zA-Z0-9]/g, '')
    const item = frame.safeParse({ ...input, id, parent: null, locked: false })
    return item.success ? create.parse({ kind: 'create', item: item.data }) : refuse('invalid', 'Supply finite board bounds and a valid label')
  },
})
