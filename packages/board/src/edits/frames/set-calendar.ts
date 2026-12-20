import { defineEdit, record, refuse } from '@office/core'
import { z } from 'zod'
import { calendar, type CalendarInput } from '../../model/calendar.ts'
import type { Board, BoardReader } from '../../model/frame.ts'
import { replaceCalendar } from '../../model/frame-change.ts'
import { objectId } from '../../model/spatial-index.ts'
import { frameChange } from '../undo/restore-frame.ts'

const input: z.ZodType<{ readonly id: string; readonly calendar: CalendarInput | null }> = record({ id: z.string(), calendar: calendar.nullable() })

export const setCalendar = defineEdit<BoardReader, Board>()({
  ...frameChange, name: 'setCalendar', role: 'editor', says: 'Attach, edit or remove an all-day schedule on a frame',
  input, stored: replaceCalendar,
  example: { id: 'b_1', calendar: { kind: 'records', source: 'a_2', table: 't_1', start: 'f_1', end: 'f_2' } },
  resolve: (state, input) => {
    const id = objectId.safeParse(input.id)
    if (!id.success) return refuse('invalid', 'Use a frame ID')
    const frame = state.frames.get(id.data)
    return frame === undefined ? refuse('deleted', 'Choose an existing frame') :
      replaceCalendar.parse({ kind: 'calendar', id: frame.id, before: frame.calendar ?? null, after: input.calendar })
  },
})
