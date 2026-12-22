import { isRefusal, refuse, type ScheduleWindow, type RecordSchedule, type Refusal } from '@office/core'
import { day, format, interval, invalidDates, timeline, scheduledItems, successors } from '../model/intervals.ts'
import type { TableReader } from '../model/records.ts'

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
  const plan = table.planning?.start === start && table.planning.end === end ? table.planning : undefined
  const computed =
    plan === undefined || plan.links.length === 0
      ? { changes: [] }
      : successors(
          items,
          plan.links.map(({ from, to, lag }) => ({ from, to, lag })),
        )
  if (isRefusal(computed)) return computed
  const future = new Map(computed.changes.map((change) => [change.id, change]))
  const original = new Map<string, { readonly start: string; readonly end: string }>(
    plan?.baseline?.items.map((item) => [item.id, item]),
  )
  let lanes = 0
  const entries = shown.map((entry) => {
    const item = items.get(entry.id)
    if (item === undefined) throw Error('Missing scheduled interval')
    const begin = format(item.start),
      finish = format(item.end)
    if (begin === undefined || finish === undefined) throw Error('Invalid stored dates')
    lanes = Math.max(lanes, entry.lane + 1)
    const old = original.get(item.id),
      proposal = future.get(item.id)
    const saved = old === undefined ? undefined : interval(item.id, old.start, old.end)
    return {
      ...entry,
      start: begin,
      end: finish,
      ...(old === undefined || saved === undefined
        ? {}
        : {
            baseline: {
              start: old.start,
              end: old.end,
              startDays: item.start - saved.start,
              endDays: item.end - saved.end,
            },
          }),
      ...(proposal === undefined ? {} : { proposal: { start: proposal.start, end: proposal.end } }),
    }
  })
  const result = {
    total: entries.length,
    lanes,
    days: range.end - range.start + 1,
    entries,
    ...(plan === undefined ? {} : { links: plan.links }),
    ...(plan?.baseline === undefined ? {} : { baseline: plan.baseline.id }),
  }
  if (selection.preview === true) {
    const visible = new Set(entries.map((entry) => entry.id))
    if (computed.changes.some((change) => !visible.has(change.id) || change.start < from || change.end > through))
      return refuse('invalid', 'Extend the range to review all affected dates')
    return {
      ...result,
      edits: computed.changes.flatMap((change) => [
        {
          edit: 'setField' as const,
          table: table.definition.id,
          record: change.id,
          field: start,
          display: change.start,
        },
        { edit: 'setField' as const, table: table.definition.id, record: change.id, field: end, display: change.end },
      ]),
    }
  }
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
