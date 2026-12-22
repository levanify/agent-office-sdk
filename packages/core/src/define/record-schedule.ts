import { z } from 'zod'
import { giving, taking } from './action.ts'
import { id } from './fields.ts'
import { fieldChange } from './record-write.ts'
const date = z.iso.date()
const move = z.union([taking({ record: id, day: date }), taking({ record: id, utc: z.iso.datetime({ precision: 0 }) })])
export const scheduleWindow = taking({
  mode: z.enum(['calendar', 'timeline']),
  start: id,
  end: id,
  from: date,
  through: date,
  timezone: z.string().min(1).max(128).describe('Named time zone used for UTC drops, for example America/New_York.'),
  move: move.optional(),
})
export type ScheduleWindow = Readonly<z.infer<typeof scheduleWindow>>
const natural = z.int().nonnegative()
const entry = giving({ id, start: date, end: date, lane: natural, offset: natural, days: z.int().positive() })
export const recordSchedule = giving({
  total: natural,
  lanes: natural,
  days: z.int().positive().max(366),
  entries: z.array(entry).readonly(),
  edits: z.array(fieldChange).max(2).readonly().optional(),
})
export type RecordSchedule = Readonly<z.infer<typeof recordSchedule>>
