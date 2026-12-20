import { refuse, type Refusal } from '@office/core'
import { z } from 'zod'
import { calendarOf, formatNumber } from '../locale/number-format.ts'

const id = z.string().regex(/^[a-zA-Z0-9_-]{1,64}$/)
const label = z.string().trim().min(1).max(120)
const date = z.string().date().refine((value) => value >= '1901-01-01', 'Use a date from 1901 onwards')
const edge = z.union([date, z.strictObject({ anchor: id })])
const activity = z.discriminatedUnion('kind', [
  z.strictObject({ id, label, kind: z.enum(['bar', 'arrow', 'chevron', 'pentagon']), start: edge, end: edge }),
  z.strictObject({ id, label, kind: z.literal('milestone'), date: edge }),
])
export const Timeline = z.strictObject({
  start: date, end: date, scale: z.enum(['day', 'week', 'month', 'quarter', 'year']),
  locale: z.string().min(1).max(40).optional(), today: date.optional(),
  anchors: z.array(z.strictObject({ id, date })).max(128).optional(),
  rows: z.array(z.strictObject({ id, label, items: z.array(activity).max(32) })).min(1).max(32),
})
export type Timeline = z.infer<typeof Timeline>
type Activity = z.infer<typeof activity>
interface Span { readonly left: number; readonly right: number }
interface Period extends Span { readonly label: string }
interface Mark extends Period { readonly id: string; readonly kind: Activity['kind']; readonly track: number }
interface Row { readonly id: string; readonly label: string; readonly track: number; readonly count: number }
interface CalendarPlan {
  readonly periods: readonly Period[]
  readonly rows: readonly Row[]
  readonly items: readonly Mark[]
  readonly tracks: number
  readonly today: number | undefined
}

const serial = (year: number, month: number, day: number): number => Date.UTC(year, month - 1, day) / 86_400_000 + 25_569
const dayOf = (value: string): number => serial(Number(value.slice(0, 4)), Number(value.slice(5, 7)), Number(value.slice(8)))
function period(day: number, { scale, locale }: Timeline) {
  const { year, month, weekday } = calendarOf(day, false)
  const label = (code: string, at = day) => formatNumber(at, code, { locale }).text
  switch (scale) {
    case 'day': return { label: label('d mmm'), next: day + 1 }
    case 'week': {
      const monday = day - (weekday + 6) % 7
      return { label: label('d mmm', monday), next: monday + 7 }
    }
    case 'month': return { label: label('mmm yyyy'), next: serial(year, month + 1, 1) }
    case 'quarter': {
      const quarter = Math.ceil(month / 3)
      return { label: 'Q' + quarter + ' ' + year, next: serial(year, quarter * 3 + 1, 1) }
    }
    case 'year': return { label: String(year), next: serial(year + 1, 1, 1) }
  }
}

export function timeline(source: Timeline): CalendarPlan | Refusal<'invalid'> {
  const first = dayOf(source.start), after = dayOf(source.end) + 1
  if (first >= after) return refuse('invalid', 'The calendar must end on or after its first day')
  const x = (day: number) => (day - first) / (after - first)
  const periods: Period[] = [], rows: Row[] = [], items: Mark[] = []
  for (let day = first; day < after;) {
    if (periods.length >= 64) return refuse('invalid', 'Choose a coarser scale or show at most 64 calendar periods')
    const { next, label } = period(day, source)
    periods.push({ label, left: x(day), right: x(Math.min(after, next)) })
    day = next
  }
  const anchors = new Map<string, number>()
  for (const anchor of source.anchors ?? []) {
    if (anchors.has(anchor.id)) return refuse('invalid', 'Duplicate anchor ' + anchor.id)
    anchors.set(anchor.id, dayOf(anchor.date))
  }
  const resolve = (at: z.infer<typeof edge>) => typeof at === 'string' ? dayOf(at) : anchors.get(at.anchor)
  const rowIds = new Set<string>(), itemIds = new Set<string>()
  let tracks = 0
  for (const row of source.rows) {
    if (rowIds.has(row.id)) return refuse('invalid', 'Duplicate row ' + row.id)
    rowIds.add(row.id)
    const intervals: { readonly item: Activity; readonly from: number; readonly to: number }[] = []
    for (const item of row.items) {
      if (itemIds.has(item.id)) return refuse('invalid', 'Duplicate activity ' + item.id)
      if (itemIds.size >= 256) return refuse('invalid', 'Supply at most 256 timeline activities')
      itemIds.add(item.id)
      const from = resolve(item.kind === 'milestone' ? item.date : item.start), to = item.kind === 'milestone' ? from : resolve(item.end)
      if (from === undefined || to === undefined) return refuse('invalid', 'Missing date anchor for ' + item.id)
      if (from > to) return refuse('invalid', 'Activity ends before it starts: ' + item.id)
      intervals.push({ item, from, to })
    }
    const ends: number[] = []
    for (const { item, from, to } of intervals.sort((a, b) => a.from - b.from)) {
      const available = ends.findIndex((last) => last < from), index = available < 0 ? ends.length : available
      ends[index] = to
      if (from >= after || to < first) continue
      const left = x(Math.max(first, from)), right = x(Math.min(after, to + 1))
      items.push({ id: item.id, kind: item.kind, label: item.label, track: tracks + index, left, right })
    }
    const count = Math.max(1, ends.length)
    rows.push({ id: row.id, label: row.label, track: tracks, count })
    tracks += count
  }
  const now = source.today === undefined ? undefined : dayOf(source.today)
  return { periods, rows, items, tracks, today: now !== undefined && now >= first && now < after ? x(now + 0.5) : undefined }
}
