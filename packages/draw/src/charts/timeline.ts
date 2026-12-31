import { oneBy, isCalendarDate, taking, issuesIn, readAs, refuse, type Refusal } from '@office/core'
import { Result, Schema } from 'effect'
import { calendarOf, formatNumber } from '../locale/number-format.ts'

const id = Schema.String.check(Schema.isPattern(/^[a-zA-Z0-9_-]{1,64}$/))
const label = Schema.Trim.check(Schema.isMinLength(1), Schema.isMaxLength(120))
const date = Schema.String.check(isCalendarDate).check(
  Schema.makeFilter((value) => value >= '1901-01-01', { message: 'Use a date from 1901 onwards' }),
)
const edge = Schema.Union([date, taking({ anchor: id })])
const activity = oneBy('kind', [
  taking({ id, label, kind: Schema.Literals(['bar', 'arrow', 'chevron', 'pentagon']), start: edge, end: edge }),
  taking({ id, label, kind: Schema.Literal('milestone'), date: edge }),
])
const guide = oneBy('kind', [
  taking({ id, kind: Schema.Literal('line'), date: edge }),
  taking({ id, kind: Schema.Literal('shade'), start: edge, end: edge }),
  taking({ id, kind: Schema.Literal('bracket'), start: edge, end: edge, label }),
])
export const Timeline = taking({
  start: date,
  end: date,
  scale: Schema.Literals(['day', 'week', 'month', 'quarter', 'year']),
  fiscalStartMonth: Schema.optional(
    Schema.Int.check(Schema.isGreaterThanOrEqualTo(1), Schema.isLessThanOrEqualTo(12)).annotate({
      description: 'Fiscal start month. End year names the year. Omit for calendar periods.',
    }),
  ),
  locale: Schema.optional(Schema.String.check(Schema.isMinLength(1), Schema.isMaxLength(40))),
  today: Schema.optional(date),
  guides: Schema.optional(Schema.Array(guide).check(Schema.isMaxLength(32))),
  anchors: Schema.optional(Schema.Array(taking({ id, date })).check(Schema.isMaxLength(128))),
  rows: Schema.Array(taking({ id, label, items: Schema.Array(activity).check(Schema.isMaxLength(32)) })).check(
    Schema.isMinLength(1),
    Schema.isMaxLength(32),
  ),
})
export type Timeline = typeof Timeline.Type
type Activity = typeof activity.Type
interface Span {
  readonly left: number
  readonly right: number
}
interface Period extends Span {
  readonly label: string
}
interface Mark extends Period {
  readonly id: string
  readonly kind: Activity['kind']
  readonly track: number
}
interface Row {
  readonly id: string
  readonly label: string
  readonly track: number
  readonly count: number
}
interface Line {
  readonly id: string
  readonly at: number
}
interface Shade extends Span {
  readonly id: string
}
interface Bracket extends Shade {
  readonly label: string
  readonly starts: boolean
  readonly ends: boolean
}
interface CalendarPlan {
  readonly source: Timeline
  readonly lines: readonly Line[]
  readonly shades: readonly Shade[]
  readonly brackets: readonly Bracket[]
  readonly periods: readonly Period[]
  readonly rows: readonly Row[]
  readonly items: readonly Mark[]
  readonly tracks: number
  readonly today: number | undefined
}

const serial = (year: number, month: number, day: number): number =>
  Date.UTC(year, month - 1, day) / 86_400_000 + 25_569
const dayOf = (value: string): number =>
  serial(Number(value.slice(0, 4)), Number(value.slice(5, 7)), Number(value.slice(8)))
function period(day: number, { scale, locale, fiscalStartMonth }: Timeline) {
  const { year, month, weekday } = calendarOf(day, false)
  const label = (code: string, at = day) => formatNumber(at, code, { locale }).text
  switch (scale) {
    case 'day':
      return { label: label('d mmm'), next: day + 1 }
    case 'week': {
      const monday = day - ((weekday + 6) % 7)
      return { label: label('d mmm', monday), next: monday + 7 }
    }
    case 'month':
      return { label: label('mmm yyyy'), next: serial(year, month + 1, 1) }
    case 'quarter':
    case 'year': {
      const start = fiscalStartMonth ?? 1,
        base = month < start ? year - 1 : year
      const name = fiscalStartMonth === undefined ? String(year) : 'FY ' + (start === 1 ? base : base + 1)
      if (scale === 'year') return { label: name, next: serial(base + 1, start, 1) }
      const quarter = 1 + Math.floor(((month - start + 12) % 12) / 3)
      return { label: 'Q' + quarter + ' ' + name, next: serial(base, start + quarter * 3, 1) }
    }
  }
}

export function timeline(input: unknown): CalendarPlan | Refusal<'invalid'> {
  const parsed = readAs(Timeline, input)
  if (Result.isFailure(parsed)) {
    const path = ['calendar', ...(issuesIn(parsed.failure)[0]?.path ?? [])].join('.')
    return refuse('invalid', 'Check ' + path + '. Use YYYY-MM-DD dates, known shapes and simple IDs.')
  }
  const source = parsed.success
  const first = dayOf(source.start),
    after = dayOf(source.end) + 1
  if (first >= after) return refuse('invalid', 'The calendar must end on or after its first day')
  const x = (day: number) => (day - first) / (after - first)
  const periods: Period[] = [],
    rows: Row[] = [],
    items: Mark[] = []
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
  const resolve = (at: typeof edge.Type) => (typeof at === 'string' ? dayOf(at) : anchors.get(at.anchor))
  const clip = (from: number, to: number) => ({ left: x(Math.max(first, from)), right: x(Math.min(after, to + 1)) })
  const lines: Line[] = [],
    shades: Shade[] = [],
    brackets: Bracket[] = [],
    guideIds = new Set<string>()
  const guides = source.guides ?? []
  if (guides.filter((g) => g.kind === 'bracket').length > 8)
    return refuse('invalid', 'Supply at most eight calendar brackets')
  for (const g of guides) {
    if (guideIds.has(g.id)) return refuse('invalid', 'Duplicate guide ' + g.id)
    guideIds.add(g.id)
    const from = resolve(g.kind === 'line' ? g.date : g.start),
      to = g.kind === 'line' ? from : resolve(g.end)
    if (from === undefined || to === undefined) return refuse('invalid', 'Missing date anchor for guide ' + g.id)
    if (from > to) return refuse('invalid', 'Guide ends before it starts: ' + g.id)
    if (from >= after || to < first) continue
    if (g.kind === 'line') lines.push({ id: g.id, at: x(from + 0.5) })
    else if (g.kind === 'shade') shades.push({ id: g.id, ...clip(from, to) })
    else brackets.push({ id: g.id, ...clip(from, to), label: g.label, starts: from >= first, ends: to < after })
  }
  const rowIds = new Set<string>(),
    itemIds = new Set<string>()
  let tracks = 0
  for (const row of source.rows) {
    if (rowIds.has(row.id)) return refuse('invalid', 'Duplicate row ' + row.id)
    rowIds.add(row.id)
    const intervals: { readonly item: Activity; readonly from: number; readonly to: number }[] = []
    for (const item of row.items) {
      if (itemIds.has(item.id)) return refuse('invalid', 'Duplicate activity ' + item.id)
      if (itemIds.size >= 256) return refuse('invalid', 'Supply at most 256 timeline activities')
      itemIds.add(item.id)
      const from = resolve(item.kind === 'milestone' ? item.date : item.start),
        to = item.kind === 'milestone' ? from : resolve(item.end)
      if (from === undefined || to === undefined) return refuse('invalid', 'Missing date anchor for ' + item.id)
      if (from > to) return refuse('invalid', 'Activity ends before it starts: ' + item.id)
      intervals.push({ item, from, to })
    }
    const ends: number[] = []
    for (const { item, from, to } of intervals.sort((a, b) => a.from - b.from)) {
      const available = ends.findIndex((last) => last < from),
        index = available < 0 ? ends.length : available
      ends[index] = to
      if (from >= after || to < first) continue
      items.push({ id: item.id, kind: item.kind, label: item.label, track: tracks + index, ...clip(from, to) })
    }
    const count = Math.max(1, ends.length)
    rows.push({ id: row.id, label: row.label, track: tracks, count })
    tracks += count
  }
  const now = source.today === undefined ? undefined : dayOf(source.today)
  return {
    source,
    periods,
    rows,
    items,
    tracks,
    lines,
    shades,
    brackets,
    today: now !== undefined && now >= first && now < after ? x(now + 0.5) : undefined,
  }
}
