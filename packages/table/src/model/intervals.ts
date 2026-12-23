import { record, refuse } from '@office/core'
import { z } from 'zod'
import { calendarDay } from './contact.ts'
import { recordId, type TableReader } from './records.ts'

const instant = z.string().datetime({ precision: 0 })
const dayLength = 86_400_000
const dependency = record({ from: recordId, to: recordId, lag: z.int().nonnegative() })
const links = z.array(dependency).max(1000).readonly()
export type Dependency = z.input<typeof dependency>
export interface Interval {
  readonly id: string
  readonly start: number
  readonly end: number
}
export interface Span {
  readonly id: string
  readonly start: string
  readonly end: string
}
export const invalidDates = () => refuse('invalid', 'Choose two distinct date fields and a valid inclusive date range')

export function day(input: string) {
  if (!calendarDay.safeParse(input).success) return undefined
  const year = Number(input.slice(0, 4)),
    month = Number(input.slice(5, 7)),
    day = Number(input.slice(8, 10))
  return new Date(0).setUTCFullYear(year, month - 1, day) / dayLength
}
export function format(value: number) {
  if (!Number.isSafeInteger(value) || Math.abs(value) > 100_000_000) return undefined
  const text = new Date(value * dayLength).toISOString().slice(0, 10)
  return calendarDay.safeParse(text).success ? text : undefined
}

export function interval(id: string, first: string, last: string): Interval | undefined {
  const start = day(first),
    end = day(last)
  return start === undefined || end === undefined || start > end ? undefined : { id, start, end }
}
function shift(item: Interval, first: number): Span | undefined {
  const start = format(first),
    end = format(first + (item.end - item.start))
  return start === undefined || end === undefined ? undefined : { id: item.id, start, end }
}
export function dropAt(item: Interval, utc: string, offset: number) {
  if (!instant.safeParse(utc).success || !Number.isInteger(offset) || Math.abs(offset) > 840) return undefined
  const date = day(utc.slice(0, 10))
  if (date === undefined) return undefined
  const minute = Number(utc.slice(11, 13)) * 60 + Number(utc.slice(14, 16))
  return shift(item, date + Math.floor((minute + offset) / 1440))
}

export function timeline(
  items: ReadonlyMap<string, Interval>,
  first: string,
  last: string,
  layout: 'packed' | 'tasks' = 'packed',
) {
  const range = interval('', first, last)
  if (range === undefined) return invalidDates()
  const lanes: number[] = []
  const visible = Array.from(items.values()).filter((item) => item.end >= range.start && item.start <= range.end)
  visible.sort((a, b) => (a.start !== b.start ? a.start - b.start : a.id < b.id ? -1 : a.id > b.id ? 1 : 0))
  return visible.map((item) => {
    const start = Math.max(item.start, range.start),
      end = Math.min(item.end, range.end)
    const empty = layout === 'tasks' ? -1 : lanes.findIndex((finish) => finish < start)
    const lane = empty === -1 ? lanes.length : empty
    lanes[lane] = end
    return { id: item.id, lane, offset: start - range.start, days: end - start + 1 }
  })
}

export function scheduledItems(data: TableReader, first: string, last: string) {
  const start = data.definition.fields.findIndex((f) => f.id === first && f.kind === 'date')
  const end = data.definition.fields.findIndex((f) => f.id === last && f.kind === 'date')
  if (start < 0 || end < 0 || start === end) return invalidDates()
  const items = new Map<string, Interval>()
  for (const row of data.rows.values()) {
    const a = row.values[start]?.display ?? null,
      b = row.values[end]?.display ?? null
    if (a === null && b === null) continue
    if (a === null || b === null) return invalidDates()
    const task = interval(row.id, a, b)
    if (task === undefined) return invalidDates()
    items.set(row.id, task)
  }
  return items
}

export function successors(items: ReadonlyMap<string, Interval>, input: readonly Dependency[]) {
  const parsed = links.safeParse(input)
  const invalid = () =>
    refuse('invalid', 'Choose distinct acyclic finish-to-start constraints with valid whole-day lag')
  if (!parsed.success) return invalid()
  const outgoing = new Map<string, Map<string, number>>(),
    incoming = new Map<string, number>()
  for (const { from, to, lag } of parsed.data) {
    if (!items.has(from) || !items.has(to)) return refuse('not_allowed', 'Choose visible tasks with scheduled dates')
    const next = outgoing.get(from) ?? new Map<string, number>()
    if (from === to || next.has(to)) return invalid()
    next.set(to, lag)
    outgoing.set(from, next)
    incoming.set(to, (incoming.get(to) ?? 0) + 1)
  }
  const queue = Array.from(items.keys()).filter((id) => !incoming.has(id))
  const earliest = new Map<string, number>(),
    changes: Span[] = []
  for (const id of queue) {
    const item = items.get(id)
    if (item === undefined) return invalid()
    const start = Math.max(item.start, earliest.get(id) ?? item.start)
    if (start > item.start) {
      const span = shift(item, start)
      if (span === undefined) return invalid()
      changes.push(Object.freeze(span))
    }
    const finish = start + (item.end - item.start)
    for (const [next, lag] of outgoing.get(id) ?? []) {
      const pending = (incoming.get(next) ?? 0) - 1
      incoming.set(next, pending)
      if (pending === 0) queue.push(next)
      const required = finish + 1 + lag
      if (!Number.isSafeInteger(required)) return invalid()
      earliest.set(next, Math.max(required, earliest.get(next) ?? required))
    }
  }
  if (queue.length !== items.size || changes.length > 500) return invalid()
  return { links: parsed.data, changes: Object.freeze(changes) }
}
