import { isRefusal, refuse, type ScheduleWindow, type RecordSchedule, type Refusal } from '@office/core'
import { day, format, interval, invalidDates, timeline } from '../model/intervals.ts'
import type { TableReader } from '../model/records.ts'
import { scheduledItems } from './schedule.ts'

export function projectSchedule(
  table: TableReader,
  selection: ScheduleWindow,
  local?: string,
): RecordSchedule | Refusal {
  const { from, through, start, end, move, resize, mode } = selection
  const range = interval('', from, through)
  if (range === undefined || range.end - range.start >= 366)
    return refuse('invalid', 'Choose a date range of 1 to 366 days')
  const items = scheduledItems(table, start, end)
  if (isRefusal(items)) return items
  const shown = timeline(items, from, through, mode === 'gantt' ? 'tasks' : 'packed')
  if (isRefusal(shown)) return shown
  let lanes = 0
  const entries = shown.map((entry) => {
    const item = items.get(entry.id)
    if (item === undefined) throw Error('Missing scheduled interval')
    const begin = format(item.start),
      finish = format(item.end)
    if (begin === undefined || finish === undefined) throw Error('Invalid stored dates')
    lanes = Math.max(lanes, entry.lane + 1)
    return { ...entry, start: begin, end: finish }
  })
  const result = { total: entries.length, lanes, days: range.end - range.start + 1, entries }
  const selected = move ?? resize
  if (selected === undefined) return result
  const item = items.get(selected.record)
  if (item === undefined || item.start > range.end || item.end < range.start)
    return refuse('not_allowed', 'Choose a visible scheduled record')
  const change = { edit: 'setField' as const, table: table.definition.id, record: item.id }
  if (resize !== undefined) {
    const desired = interval(item.id, resize.start, resize.end)
    if (desired === undefined) return invalidDates()
    return {
      ...result,
      edits: [
        ...(desired.start === item.start ? [] : [{ ...change, field: start, display: resize.start }]),
        ...(desired.end === item.end ? [] : [{ ...change, field: end, display: resize.end }]),
      ],
    }
  }
  const first = 'day' in selected ? selected.day : local
  const next = first === undefined ? undefined : day(first)
  if (next === undefined) return invalidDates()
  if (item.start === next) return { ...result, edits: [] }
  const begin = format(next),
    finish = format(next + (item.end - item.start))
  if (begin === undefined || finish === undefined) return invalidDates()
  return {
    ...result,
    edits: [
      { ...change, field: start, display: begin },
      { ...change, field: end, display: finish },
    ],
  }
}
