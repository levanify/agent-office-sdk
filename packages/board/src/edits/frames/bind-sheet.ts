import { defineEdit, record, refuse } from '@office/core'
import { z } from 'zod'
import { sheetLink, type SheetLink } from '../../model/binding.ts'
import type { Board, BoardReader } from '../../model/frame.ts'
import { bindRange } from '../../model/frame-change.ts'
import { objectId } from '../../model/spatial-index.ts'
import { frameChange } from '../undo/restore-frame.ts'

const input: z.ZodType<{ readonly id: string; readonly sheet: SheetLink | null }> = record({ id: z.string(), sheet: sheetLink.nullable() })

export const bindSheet = defineEdit<BoardReader, Board>()({
  ...frameChange, name: 'bindSheet', role: 'editor', says: 'Bind or detach a live spreadsheet range on a frame',
  input, stored: bindRange,
  example: { id: 'b_1', sheet: { source: 'a_2', range: 'totals' } },
  resolve: (state, input) => {
    const id = objectId.safeParse(input.id)
    if (!id.success) return refuse('invalid', 'Use a frame ID')
    const frame = state.frames.get(id.data)
    return frame === undefined ? refuse('deleted', 'Choose an existing frame') :
      bindRange.parse({ kind: 'sheet', id: frame.id, before: frame.sheet ?? null, after: input.sheet })
  },
})
