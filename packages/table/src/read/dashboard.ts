import { isRefusal, record, refuse } from '@office/core'
import { z } from 'zod'
import type { TableReader } from '../model/records.ts'
import { compile, groupRows, query, type Predicate, type RecordView } from './query.ts'

const widget = z.enum(['bars', 'metric'])
const rule = record({ when: z.unknown(), color: z.string().regex(/^#[0-9a-fA-F]{6}$/) })
const request = record({
  revision: z.int().nonnegative(), dimensions: z.array(z.string()).min(1).max(32).readonly(),
  measure: z.string().optional(), filter: z.unknown().optional(),
  widgets: z.array(widget).min(1).max(2).readonly(),
  rules: z.array(rule).max(64).readonly().optional(),
})
export interface DashboardRequest {
  readonly revision: number
  readonly dimensions: readonly string[]
  readonly measure?: string
  readonly widgets: readonly z.output<typeof widget>[]
  readonly filter?: Predicate
  readonly rules?: readonly { readonly when: Predicate; readonly color: string }[]
}

export function dashboard(table: TableReader, revision: number, input: DashboardRequest) {
  const result = request.safeParse(input)
  if (!result.success) return refuse('invalid', 'Choose dimensions, widgets and up to 64 ordered color rules')
  const { widgets, dimensions, measure, filter, rules } = result.data
  if (new Set(widgets).size !== widgets.length) return refuse('invalid', 'Choose distinct widgets')
  if (result.data.revision !== revision) return refuse('changed_since', 'Refresh the dashboard at the latest revision')
  const colors: { readonly matches: (row: RecordView) => boolean; readonly color: string }[] = []
  for (const item of rules ?? []) {
    const matches = compile(table, item.when, 0)
    if (isRefusal(matches)) return matches
    colors.push({ matches, color: item.color })
  }
  const rows = query(table, { where: filter })
  if (isRefusal(rows)) return rows
  const groups = groupRows(table, rows, dimensions, measure)
  if (isRefusal(groups)) return groups
  const seconds = groups.reduce((sum, group) => sum + group.seconds, 0)
  if (!Number.isSafeInteger(seconds)) return refuse('invalid', 'Reduce the dashboard duration total')
  const highlights: { readonly id: string; readonly color: string }[] = []
  for (const row of rows) {
    const match = colors.find(item => item.matches(row))
    if (match !== undefined) highlights.push({ id: row.id, color: match.color })
  }
  return {
    revision, highlights,
    widgets: widgets.map(kind => kind === 'bars' ? { kind, groups } : { kind, count: rows.length, seconds }),
  }
}
