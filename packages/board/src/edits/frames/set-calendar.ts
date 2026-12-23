import { defineEdit, record, refuse, isRefusal } from '@office/core'
import { z } from 'zod'
import { calendar, invalidCalendar, resizePlan, type CalendarInput } from '../../model/calendar.ts'
import type { Board, BoardReader } from '../../model/frame.ts'
import { replaceCalendar } from '../../model/frame-change.ts'
import { objectId } from '../../model/spatial-index.ts'
import { frameChange } from '../undo/restore-frame.ts'

interface Resize {
  readonly kind: 'resize'
  readonly id: string
  readonly start: string
  readonly end: string
}
const input: z.ZodType<{ readonly id: string; readonly calendar: CalendarInput | Resize | null }> = record({
  id: z.string(),
  calendar: z
    .union([
      calendar,
      record({ kind: z.literal('resize'), id: z.string(), start: z.string().date(), end: z.string().date() }).refine(
        (r) => r.start <= r.end,
      ),
    ])
    .nullable(),
})
export const setCalendar = defineEdit<BoardReader, Board>()({
  ...frameChange,
  name: 'setCalendar',
  role: 'editor',
  says: 'Attach, edit or remove an all-day schedule on a frame',
  input,
  stored: replaceCalendar,
  example: { id: 'b_1', calendar: { kind: 'records', source: 'a_2', table: 't_1', start: 'f_1', end: 'f_2' } },
  resolve: (state, input) => {
    const id = objectId.safeParse(input.id)
    if (!id.success) return refuse('invalid', 'Use a frame ID')
    const frame = state.frames.get(id.data)
    if (!frame) return refuse('deleted', 'Choose an existing frame')
    const next = input.calendar
    const after =
      next?.kind !== 'resize'
        ? next
        : frame.calendar?.kind === 'standalone'
          ? resizePlan(frame.calendar, next.id, next.start, next.end)
          : invalidCalendar()
    if (after !== null && isRefusal(after)) return after
    return replaceCalendar.parse({ kind: 'calendar', id: frame.id, before: frame.calendar ?? null, after })
  },
})
