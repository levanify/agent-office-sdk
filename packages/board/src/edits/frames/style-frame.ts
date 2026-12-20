import { defineEdit, record, refuse } from '@office/core'
import { z } from 'zod'
import type { Board, BoardReader } from '../../model/frame.ts'
import { restyle } from '../../model/frame-change.ts'
import { objectId } from '../../model/spatial-index.ts'
import { preset, style } from '../../model/style.ts'
import { frameChange } from '../undo/restore-frame.ts'

export const styleFrame = defineEdit<BoardReader, Board>()({
  ...frameChange, name: 'styleFrame', role: 'editor', says: 'Set the frame shape, fill and label style',
  input: record({ id: z.string(), preset, fill: z.string(), colour: z.string(), size: z.number(), degrees: z.number().optional(), bold: z.boolean(), italic: z.boolean() }),
  stored: restyle,
  example: { id: 'b_1', preset: 'note', fill: '#ffdd66', colour: '#102040', size: 16, bold: false, italic: false },
  resolve: (state, { id, ...input }) => {
    const key = objectId.safeParse(id), result = style.safeParse(input)
    if (!key.success || !result.success) return refuse('invalid', 'Choose a valid ID, hex colors, positive size up to 1000 and a turn within 360 degrees')
    const item = state.frames.get(key.data)
    if (item === undefined) return refuse('deleted', 'Choose an existing frame')
    return restyle.parse({ kind: 'style', id, before: item.style ?? null, after: result.data })
  },
})
