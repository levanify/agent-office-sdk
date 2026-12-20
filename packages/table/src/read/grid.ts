import { isRefusal, refuse, type Refusal, type SessionEvent } from '@office/core'
import { gridSpec, readGrid, saveGrid, type GridSpec } from '../file/grid.ts'
import { recordId, type TableReader } from '../model/records.ts'
import type { RecordView } from './query.ts'

interface Change { readonly table: string; readonly record: string; readonly field: string; readonly display: string | null }
interface Host {
  readonly current: (id: string) => TableReader | Refusal
  readonly revision: () => number
  readonly patch: (revision: number, changes: readonly Change[]) => SessionEvent | Refusal
}
interface Anchor { readonly id: string | undefined; readonly offset: number; readonly limit: number }
const denied = () => refuse('not_allowed', 'Choose an accessible table, record and visible fields')
const invalid = () => refuse('invalid', 'Choose distinct columns and sections with a valid frozen column count')

function grid(host: Host, input: GridSpec) {
  const result = gridSpec.safeParse(input)
  if (!result.success) return invalid()
  const spec = result.data
  const sections = spec.detail ?? [{ label: '', fields: spec.columns }]
  const keys = new Set([...spec.columns, ...sections.flatMap(s => s.fields)])
  function current() {
    const table = host.current(spec.table)
    if (isRefusal(table)) return table
    const allowed = new Set(table.definition.fields.map(f => f.id))
    for (const id of keys) if (!allowed.has(id)) return denied()
    return table
  }
  const initial = current()
  if (isRefusal(initial)) return initial
  let anchor: Anchor = { id: undefined, offset: 0, limit: 50 }
  function page(request: Anchor, advance: boolean) {
    if (!Number.isSafeInteger(request.limit) || request.limit < 1 || request.limit > 500 ||
        !Number.isFinite(request.offset) || request.offset < 0) return refuse('invalid', 'Choose a nonnegative offset and one to 500 rows')
    const table = current()
    if (isRefusal(table)) return table
    const all = Array.from(table.rows.values())
    const first = request.id === undefined ? 0 : all.findIndex(row => row.id === request.id)
    if (first < 0) return denied()
    const start = first + (advance ? request.limit : 0)
    const rows: RecordView[] = []
    for (const row of all.slice(start, start + request.limit)) {
      const values = table.schema.row(row.values)
      if (isRefusal(values)) return values
      const cells = new Map(values.map(cell => [cell.field, cell]))
      rows.push({ id: row.id, cells: spec.columns.flatMap(id => cells.get(id) ?? []) })
    }
    if (rows.length > 0) anchor = { ...request, id: rows.at(0)?.id }
    return { revision: host.revision(), frozen: spec.frozen, offset: request.offset, rows, hasNext: all.length > start + request.limit }
  }
  function detail(record: string) {
    const table = current()
    if (isRefusal(table)) return table
    const key = recordId.safeParse(record)
    const item = key.success ? table.rows.get(key.data) : undefined
    if (item === undefined) return denied()
    const values = table.schema.row(item.values)
    if (isRefusal(values)) return values
    const labels = new Map(table.definition.fields.map(field => [field.id, field.label]))
    const cells = new Map(values.map(cell => [cell.field, cell]))
    return sections.map(section => ({
      label: section.label,
      fields: section.fields.map(id => ({ field: id, label: labels.get(id), display: cells.get(id)?.display ?? null })),
    }))
  }
  return Object.freeze({
    read: () => page(anchor, false),
    next: () => page({ ...anchor, offset: 0 }, true),
    scroll: (id: string, offset: number, limit: number) => page({ id, offset, limit }, false),
    edit: (revision: number, record: string, field: string, display: string | null) => {
      if (!spec.columns.some(id => id === field)) return denied()
      return host.patch(revision, [{ table: spec.table, record, field, display }])
    },
    save: () => saveGrid(spec),
    detail,
  })
}

export function gridViews(host: Host) {
  return {
    grid: (input: GridSpec) => grid(host, input),
    openGrid: (bytes: Uint8Array) => {
      const parsed = readGrid(bytes)
      return isRefusal(parsed) ? parsed : grid(host, parsed)
    },
  }
}
