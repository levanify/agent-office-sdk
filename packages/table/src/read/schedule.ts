import type { TableReader } from '../model/records.ts'
import { isRefusal, refuse } from '@office/core'
import {
  dropAt,
  interval,
  invalidDates,
  successors,
  timeline,
  type Dependency,
  type Interval,
  type Span,
} from '../model/intervals.ts'
import type { ViewHost } from './view-host.ts'

export interface Baseline {
  readonly revision: number
}
export interface Plan extends Baseline {
  readonly changes: readonly Span[]
}
const denied = () => refuse('not_allowed', 'Choose visible scheduled records and dates')
const stale = () => refuse('changed_since', 'Refresh the schedule preview')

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

export function schedule(host: ViewHost, table: string, first: string, last: string) {
  const baselines = new WeakMap<Baseline, ReadonlyMap<string, Interval>>()
  const plans = new WeakMap<Plan, readonly Dependency[]>()

  function current() {
    const data = host.current(table)
    if (isRefusal(data)) return data
    return scheduledItems(data, first, last)
  }
  function write(revision: number, changes: readonly Span[]) {
    if (revision !== host.revision()) return stale()
    if (changes.length === 0) return undefined
    return host.patch(
      revision,
      changes.flatMap((change) => [
        { table, record: change.id, field: first, display: change.start },
        { table, record: change.id, field: last, display: change.end },
      ]),
    )
  }

  return Object.freeze({
    window: (start: string, end: string) => {
      const items = current()
      return isRefusal(items) ? items : timeline(items, start, end)
    },
    resize: (revision: number, id: string, start: string, end: string) => {
      const items = current()
      if (isRefusal(items)) return items
      if (!items.has(id)) return denied()
      if (interval(id, start, end) === undefined) return invalidDates()
      return write(revision, [{ id, start, end }])
    },
    drop: (revision: number, id: string, utc: string, offset: number) => {
      const items = current()
      if (isRefusal(items)) return items
      const item = items.get(id)
      if (item === undefined) return denied()
      const next = dropAt(item, utc, offset)
      return next === undefined ? invalidDates() : write(revision, [next])
    },
    preview: (links: readonly Dependency[]) => {
      const items = current()
      if (isRefusal(items)) return items
      const result = successors(items, links)
      if (isRefusal(result)) return result
      const plan = Object.freeze({ revision: host.revision(), changes: result.changes })
      plans.set(plan, result.links)
      return plan
    },
    commit: (plan: Plan) => {
      const links = plans.get(plan)
      if (links === undefined) return denied()
      if (plan.revision !== host.revision()) return stale()
      const items = current()
      if (isRefusal(items)) return items
      if (links.some((link) => !items.has(link.from) || !items.has(link.to))) return denied()
      return write(plan.revision, plan.changes)
    },
    baseline: () => {
      const items = current()
      if (isRefusal(items)) return items
      const baseline = Object.freeze({ revision: host.revision() })
      baselines.set(baseline, items)
      return baseline
    },
    drift: (baseline: Baseline) => {
      const prior = baselines.get(baseline)
      if (prior === undefined) return denied()
      const items = current()
      if (isRefusal(items)) return items
      return Array.from(items.values()).flatMap((item) => {
        const old = prior.get(item.id)
        return old === undefined
          ? []
          : [{ id: item.id, startDays: item.start - old.start, endDays: item.end - old.end }]
      })
    },
  })
}
