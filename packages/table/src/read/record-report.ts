import {
  dashboardLayout,
  refuse,
  type DashboardLayout,
  type RecordBar,
  type RecordDashboard,
  type RecordGroup,
  type Refusal,
} from '@office/core'
import { elapsed, type ProjectedRow } from './private-rows.ts'

export function reportForRows(
  rows: readonly ProjectedRow[],
  group: RecordGroup,
  layout: DashboardLayout,
): RecordDashboard | Refusal {
  const parsed = dashboardLayout.safeParse(layout)
  if (!parsed.success) return refuse('invalid', 'Choose distinct dashboard widgets and set a window only for bars')
  const { widgets, offset = 0, limit = 100 } = parsed.data
  const items: RecordBar[] = []
  const totals = (count: number, seconds: number) =>
    group.duration === undefined ? { count } : { count, seconds, elapsed: elapsed(seconds, group.unit ?? 'hours') }
  let sum = 0,
    total = 0
  for (let i = 0; i < rows.length;) {
    const groups = rows[i]?.groups
    const leaf = groups?.at(-1)
    if (groups === undefined || leaf === undefined || leaf.count < 1 || i + leaf.count > rows.length)
      return refuse('invalid', 'Group every row before displaying a dashboard')
    sum += leaf.seconds ?? 0
    if (!Number.isSafeInteger(sum)) return refuse('invalid', 'Reduce the dashboard duration total')
    if (widgets.includes('bars') && total >= offset && items.length < limit) {
      const path = groups.map(({ field, key }) => ({ field, key }))
      items.push({ path, ...totals(leaf.count, leaf.seconds ?? 0) })
    }
    total++
    i += leaf.count
  }
  if (offset !== 0 && offset >= total) return refuse('invalid', 'Choose a window within the visible groups')
  return {
    widgets: widgets.map((kind) =>
      kind === 'bars' ? { kind, offset, total, items } : { kind, ...totals(rows.length, sum) },
    ),
  }
}
