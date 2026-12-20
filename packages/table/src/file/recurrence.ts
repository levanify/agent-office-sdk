import { ArtifactId, atLeast, isRefusal, PersonId, record, refuse, roles } from '@office/core'
import { bytesOfText, strictUtf8 } from '@office/ooxml'
import { z } from 'zod'
import { calendarDay } from '../model/contact.ts'
import { day, format } from '../model/intervals.ts'
import { tableId } from '../model/records.ts'
import { reference } from '../model/workflow.ts'

const scope = Object.freeze({ artifact: ArtifactId, workflow: reference, table: tableId })
const rule = record({
  ...scope, version: z.literal(1), first: calendarDay, time: z.string().regex(/^([01]\d|2[0-3]):[0-5]\d$/),
  zone: z.string().max(128).regex(/^[A-Za-z][A-Za-z0-9_+/-]*$/),
  every: z.enum(['daily', 'weekly']), catchUp: z.enum(['all', 'latest']),
})
const access = record({ ...scope, role: z.enum(roles), subject: PersonId })
const instant = z.string().datetime({ precision: 0 })
const candidates = z.array(instant).max(2)
const occurrence = record({ day: calendarDay, at: instant, key: z.string().min(1) })
const state = record({
  rule, subject: PersonId, next: calendarDay.nullable(), last: occurrence.nullable(), pending: occurrence.nullable(),
})
type State = z.output<typeof state>
type Occurrence = z.output<typeof occurrence>
export type Recurrence = z.input<typeof rule>
interface Grant extends Omit<z.input<typeof access>, 'role'> { readonly role: string }
type Authorize = () => Grant | undefined
type Resolver = (zone: string, date: string, time: string) => readonly string[] | undefined
const denied = () => refuse('not_allowed', 'Use the authorized scheduler account for this workflow')
const invalid = () => refuse('invalid', 'Use a valid civil date, local time and consistent UTC occurrences')
const minute = (time: string) => Number(time.slice(0, 2)) * 60 + Number(time.slice(3, 5))

function cursor(initial: State, authorize: Authorize, resolve: Resolver) {
  const { rule, subject } = initial
  const { artifact, table, workflow, zone, time } = rule
  const stride = rule.every === 'daily' ? 1 : 7
  let { next, last, pending } = initial
  function allowed() {
    const current = access.safeParse(authorize())
    return current.success && current.data.subject === subject && current.data.artifact === artifact && current.data.table === table &&
      current.data.workflow === workflow && atLeast(current.data.role, 'editor')
  }
  function following(date: string) {
    const value = day(date)
    return value === undefined ? null : format(value + stride) ?? null
  }
  function mapped(date: string) {
    const localDay = day(date)
    const utc = candidates.safeParse(resolve(zone, date, time))
    if (!utc.success || localDay === undefined || new Set(utc.data).size !== utc.data.length) return invalid()
    for (const value of utc.data) {
      const utcDay = day(value.slice(0, 10))
      if (utcDay === undefined || value.slice(17, 19) !== '00' ||
        Math.abs(1440 * (utcDay - localDay) + minute(value.slice(11)) - minute(time)) > 840) return invalid()
    }
    const at = utc.data.sort().at(0)
    if (at === undefined) return null
    return Object.freeze({ day: date, at, key: [artifact, table, workflow, zone, date, time].join('/') })
  }
  function consistent(item: Occurrence) {
    const first = day(rule.first), current = day(item.day)
    if (first === undefined || current === undefined || current < first || (current - first) % stride !== 0) return false
    const expected = mapped(item.day)
    return expected !== null && !isRefusal(expected) && expected.key === item.key && expected.at === item.at
  }
  if (!allowed()) return denied()
  if ((last !== null && !consistent(last)) || (pending !== null && (!consistent(pending) || next !== pending.day))) return invalid()
  const earliest = last === null ? rule.first : following(last.day)
  if (next !== null) {
    const start = earliest === null ? undefined : day(earliest), current = day(next)
    if (start === undefined || current === undefined || current < start || (current - start) % stride !== 0) return invalid()
  }
  function poll(now: string) {
    if (!allowed()) return denied()
    if (!instant.safeParse(now).success) return invalid()
    if (pending !== null) return pending
    let date = next, chosen: Occurrence | null = null
    for (let count = 0; count < 366 && date !== null; count++) {
      const item = mapped(date)
      if (isRefusal(item)) return item
      if (item !== null) {
        if (item.at > now) break
        if ((last !== null && item.at <= last.at) || (chosen !== null && item.at <= chosen.at)) return invalid()
        chosen = item
        if (rule.catchUp === 'all') break
      }
      date = following(date)
    }
    next = chosen?.day ?? date
    pending = chosen
    return pending
  }
  return Object.freeze({
    poll,
    confirm: (key: string) => {
      if (!allowed()) return denied()
      if (last?.key === key) return true
      if (pending === null || pending.key !== key) return refuse('changed_since', 'Confirm only the pending occurrence')
      last = pending
      next = following(last.day)
      pending = null
      return true
    },
    save: () => allowed() ? bytesOfText(JSON.stringify({ rule, subject, next, last, pending })) : denied(),
  })
}

export function recurrence(input: Recurrence, authorize: Authorize, resolve: Resolver) {
  const parsed = rule.safeParse(input), current = access.safeParse(authorize())
  if (!current.success) return denied()
  if (!parsed.success) return invalid()
  return cursor({ rule: parsed.data, subject: current.data.subject, next: parsed.data.first, last: null, pending: null }, authorize, resolve)
}
export function openRecurrence(bytes: Uint8Array, authorize: Authorize, resolve: Resolver) {
  const text = strictUtf8(bytes)
  if (text === undefined) return invalid()
  let parsed
  try { parsed = state.safeParse(JSON.parse(text)) } catch (error) {
    if (error instanceof SyntaxError) return invalid()
    throw error
  }
  return parsed.success ? cursor(parsed.data, authorize, resolve) : invalid()
}
