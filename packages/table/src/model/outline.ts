import { isRefusal, listOf, placeFrom, record, refuse, type NonEmpty, type Touch } from '@office/core'
import { z } from 'zod'
import {
  ordered,
  placement,
  recordId,
  rowData,
  tableId,
  type Base,
  type BaseReader,
  type Row,
  type TableReader,
} from './records.ts'

const entry = record({ id: recordId, placement: placement.nullable() })
const entries = listOf(entry)
export const outlineChange = record({ table: tableId, before: entries, after: entries })
export type OutlineChange = z.output<typeof outlineChange>
type Entry = z.output<typeof entry>
type Id = Row['id']
type Parent = Id | null
type Operation = { readonly parent: string | null; readonly position: number } | { readonly collapsed: boolean }
const invalid = () => refuse('invalid', 'Choose a valid sibling position and an acyclic record hierarchy')
const missing = () => refuse('deleted', 'Choose an existing table, record and parent')
const current = (table: TableReader) =>
  ordered(table.rows).map((row) => ({ id: row.id, placement: row.placement ?? null }))

function children(items: readonly Entry[]) {
  const groups = new Map<Parent, Entry[]>()
  for (const item of items) {
    const parent = item.placement?.parent ?? null
    const group = groups.get(parent) ?? []
    group.push(item)
    groups.set(parent, group)
  }
  for (const group of groups.values()) {
    group.sort(
      (a, b) => (a.placement?.position ?? Number.MAX_SAFE_INTEGER) - (b.placement?.position ?? Number.MAX_SAFE_INTEGER),
    )
  }
  return groups
}

function walk(items: readonly Entry[], includeCollapsed: boolean) {
  const groups = children(items)
  const pending = (groups.get(null) ?? []).reverse().map((item) => ({ item, depth: 0 }))
  const rows: { readonly id: Id; readonly depth: number; readonly collapsed: boolean; readonly parent: Parent }[] = []
  while (pending.length > 0) {
    const next = pending.pop()
    if (next === undefined) break
    const { item, depth } = next
    const collapsed = item.placement?.collapsed ?? false
    rows.push({ id: item.id, depth, collapsed, parent: item.placement?.parent ?? null })
    if (collapsed && !includeCollapsed) continue
    for (const child of (groups.get(item.id) ?? []).reverse()) pending.push({ item: child, depth: depth + 1 })
  }
  return rows
}

function valid(items: readonly Entry[]) {
  const slots = new Set<string>()
  for (const item of items) {
    if (item.placement === null) continue
    const slot = (item.placement.parent ?? '') + '/' + item.placement.position
    if (slots.has(slot)) return false
    slots.add(slot)
  }
  return walk(items, true).length === items.length
}

export function validOutline(table: TableReader) {
  return valid(current(table))
}
export function outline(table: TableReader) {
  const counts = new Map<Parent, number>()
  for (const row of table.rows.values()) {
    const parent = row.placement?.parent ?? null
    counts.set(parent, (counts.get(parent) ?? 0) + 1)
  }
  const positions = new Map<Parent, number>()
  return walk(current(table), false).map((item) => {
    const position = positions.get(item.parent) ?? 0
    positions.set(item.parent, position + 1)
    return { ...item, position, children: counts.get(item.id) ?? 0 }
  })
}

function move(before: readonly Entry[], item: Entry, parent: Parent, index: number) {
  const groups = children(before.filter((row) => row.id !== item.id))
  const group = groups.get(parent) ?? []
  if (index > group.length) return invalid()
  group.splice(index, 0, item)
  groups.set(parent, group)
  const positions = new Map<Id, z.output<typeof placement>>()
  for (const [key, members] of groups) {
    for (const [position, row] of members.entries()) {
      positions.set(row.id, placement.parse({ parent: key, position, collapsed: row.placement?.collapsed ?? false }))
    }
  }
  return before.map((row) => ({ id: row.id, placement: positions.get(row.id) ?? null }))
}

export function arrange(state: BaseReader, tableKey: string, key: string, operation: Operation) {
  const id = tableId.safeParse(tableKey)
  if (!id.success) return invalid()
  const table = state.tables.get(id.data)
  if (table === undefined) return missing()
  const before = current(table),
    item = before.find((row) => row.id === key)
  if (item === undefined) return missing()
  const parent = recordId
    .nullable()
    .safeParse('parent' in operation ? operation.parent : (item.placement?.parent ?? null))
  if (!parent.success) return invalid()
  if (parent.data !== null && !table.rows.has(parent.data)) return missing()
  const index =
    'position' in operation
      ? operation.position
      : children(before)
          .get(parent.data)
          ?.findIndex((row) => row.id === key)
  if (index === undefined || index < 0) return invalid()
  const after = move(before, item, parent.data, index)
  if (isRefusal(after)) return after
  if ('collapsed' in operation) {
    const row = after.find((row) => row.id === key)
    if (row === undefined || row.placement === null) return missing()
    row.placement = placement.parse({ ...row.placement, collapsed: operation.collapsed })
  }
  return outlineChange.parse({ table: id.data, before, after })
}

export function checkOutline(state: BaseReader, edit: OutlineChange) {
  const table = state.tables.get(edit.table)
  if (table === undefined) return missing()
  if (JSON.stringify(current(table)) !== JSON.stringify(edit.before))
    return refuse('changed_since', 'Read the current outline')
  if (
    edit.before.length !== edit.after.length ||
    edit.after.some((item, index) => item.id !== edit.before[index]?.id) ||
    !valid(edit.after)
  )
    return invalid()
  return undefined
}

export function outlineTouches(_state: BaseReader, edit: OutlineChange): NonEmpty<Touch> {
  const rows: Touch[] = edit.before.map((row) => ({ uses: placeFrom(edit.table + '/' + row.id), what: 'existence' }))
  return [{ writes: placeFrom(edit.table + '/outline'), what: 'content' }, ...rows]
}

export function applyOutline(state: Base, edit: OutlineChange): OutlineChange {
  const table = state.tables.get(edit.table)
  if (table === undefined) throw new Error('Missing checked outline')
  for (const item of edit.after) {
    const row = table.rows.get(item.id)
    if (row === undefined) throw new Error('Missing checked record')
    table.put(rowData.parse({ id: item.id, values: row.values, placement: item.placement ?? undefined }))
  }
  return { table: edit.table, before: edit.after, after: edit.before }
}
