import { atLeast, isRefusal, refuse, Revision, roles, type Refusal, type Role, type SessionEvent } from '@office/core'
import { z } from 'zod'
import { invalidCalendar, ordinal, resizePlan, validRange, type CalendarInput } from '../model/calendar.ts'
import { ancestry, type BoardReader } from '../model/frame.ts'
import { objectId } from '../model/spatial-index.ts'

interface Session {
  readonly revision: number
  readonly reader: BoardReader | undefined
  readonly editAt: (revision: number, edits: readonly { readonly edit: 'setCalendar'; readonly id: string; readonly calendar: CalendarInput }[]) => SessionEvent | Refusal
}
const key = z.string().regex(/^r_[0-9A-Za-z]+$/)
const bar = z.strictObject({ id: key, lane: z.int().nonnegative(), offset: z.int().nonnegative(), days: z.int().positive() })
export interface CalendarSource {
  readonly schedule: (table: string, start: string, end: string) => {
    readonly window: (first: string, last: string) => readonly Readonly<z.output<typeof bar>>[] | Refusal
    readonly resize: (revision: number, id: string, start: string, end: string) => SessionEvent | Refusal | undefined
  }
}
const denied = () => refuse('not_allowed', 'Choose an accessible schedule on a visible frame')

export function schedule(session: Session, id: string, role: () => Role | undefined, lookup?: (source: string) => CalendarSource | undefined) {
  function resolve(edit: boolean) {
    const current = role()
    const frame = objectId.safeParse(id)
    if (!frame.success || session.reader === undefined || current === undefined || !roles.includes(current) || (edit && !atLeast(current, 'editor'))) return denied()
    const chain = ancestry(session.reader, frame.data)
    if (isRefusal(chain) || chain.some(item => item.hidden)) return denied()
    if (edit && chain.some(item => item.locked)) return refuse('locked', 'Unlock the calendar frame and its ancestors')
    const plan = chain.at(-1)?.calendar
    if (plan === undefined) return denied()
    if (plan.kind === 'standalone') return plan
    const child = lookup?.(plan.source)
    return child === undefined ? denied() : child.schedule(plan.table, plan.start, plan.end)
  }
  function visible(first: string, last: string) {
    const plan = resolve(false)
    if (isRefusal(plan)) return plan
    if (!validRange(first, last)) return invalidCalendar()
    const start = ordinal(first), end = ordinal(last)
    if ('window' in plan) {
      const result = plan.window(first, last)
      if (isRefusal(result)) return result
      const bars = z.array(bar).safeParse(result)
      if (!bars.success || new Set(bars.data.map(b => b.id)).size !== bars.data.length || bars.data.some(b => b.offset + b.days > end - start + 1)) return invalidCalendar()
      return bars.data
    }
    const tasks = plan.tasks.filter(item => item.end >= first && item.start <= last)
    tasks.sort((a, b) => a.start === b.start ? a.lane - b.lane : ordinal(a.start) - ordinal(b.start))
    return tasks.map(item => {
      const visible = Math.max(start, ordinal(item.start))
      return { id: item.id, label: item.label, lane: item.lane, offset: visible - start, days: Math.min(end, ordinal(item.end)) - visible + 1 }
    })
  }
  function resize(revision: number, childRevision: number | null, task: string, first: string, last: string) {
    const plan = resolve(true)
    if (isRefusal(plan)) return plan
    if (session.revision !== revision) return refuse('changed_since', 'Refresh the board schedule')
    if (!validRange(first, last) || !key.safeParse(task).success) return invalidCalendar()
    if ('resize' in plan) {
      const parsed = Revision.safeParse(childRevision)
      return parsed.success ? plan.resize(parsed.data, task, first, last) : invalidCalendar()
    }
    if (childRevision !== null) return invalidCalendar()
    const calendar = resizePlan(plan, task, first, last)
    return isRefusal(calendar) ? calendar : session.editAt(revision, [{ edit: 'setCalendar', id, calendar }])
  }
  return Object.freeze({ window: visible, resize })
}
