import type { TableReader } from '../model/records.ts'
import { cardEdits, type CardMove, isRefusal, refuse } from '@office/core'
import { query } from './query.ts'
import type { ViewChange, ViewHost } from './view-host.ts'

export interface Lane {
  readonly id: string | null
  readonly label: string
  readonly ids: readonly string[]
}
const invalid = () => refuse('invalid', 'Choose a single choice group, decimal rank field and valid drop position')
const denied = () => refuse('not_allowed', 'Choose an accessible card and fields')

export function cardLanes(data: TableReader, group: string, order: string) {
  const table = data.definition.id
  const fields = data.definition.fields
  const status = fields.findIndex((f) => f.id === group),
    rank = fields.findIndex((f) => f.id === order)
  const column = fields[status],
    position = fields[rank]
  if (column === undefined || position === undefined) return denied()
  if (column.kind !== 'choice' || column.multiple || position.kind !== 'decimal') return invalid()
  const rows = query(data, { order: [{ field: order, direction: 'asc' }] })
  if (isRefusal(rows)) return rows
  const members = new Map<string | null, string[]>()
  const ranks = new Map<string, string | null>()
  for (const row of rows) {
    const key = row.cells[status]?.value
    if (typeof key !== 'string' && key !== null) return invalid()
    const bucket = members.get(key) ?? []
    bucket.push(row.id)
    members.set(key, bucket)
    ranks.set(row.id, row.cells[rank]?.display ?? null)
  }
  const lanes: Lane[] = column.options.map(({ id, label }) => ({ id, label, ids: members.get(id) ?? [] }))
  if (!column.required) lanes.push({ id: null, label: '', ids: members.get(null) ?? [] })

  function move({ record, destination, position }: CardMove) {
    if (!ranks.has(record)) return denied()
    const lane = lanes.find((item) => item.id === destination)
    if (lane === undefined || !Number.isSafeInteger(position) || position < 0) return invalid()
    const previous = lane.ids.indexOf(record)
    if (previous === position) return []
    const ids = lane.ids.filter((id) => id !== record)
    if (position > ids.length) return invalid()
    ids.splice(position, 0, record)
    const changes: ViewChange[] = []
    if (previous < 0) changes.push({ table, record, field: group, display: destination })
    for (const [index, id] of ids.entries()) {
      const display = String(index + 1)
      if (ranks.get(id) !== display) changes.push({ table, record: id, field: order, display })
    }

    return changes
  }
  function plan(request: CardMove) {
    const changes = move(request)
    if (isRefusal(changes)) return changes
    const edits = cardEdits.safeParse(changes.map((change) => ({ edit: 'setField', ...change })))
    return edits.success ? edits.data : refuse('invalid', 'Move fewer cards in a single change')
  }
  return { lanes, rows: new Map(rows.map((row) => [row.id, row])), move, plan }
}
export function kanban(host: ViewHost, table: string, group: string, order: string) {
  function project() {
    const data = host.current(table)
    return isRefusal(data) ? data : cardLanes(data, group, order)
  }
  return Object.freeze({
    read: () => {
      const result = project()
      return isRefusal(result) ? result : result.lanes
    },
    move: (revision: number, record: string, destination: string | null, position: number) => {
      const result = project()
      if (isRefusal(result)) return result
      if (revision !== host.revision()) return refuse('changed_since', 'Read the current card order')

      const changes = result.move({ record, destination, position })
      if (isRefusal(changes)) return changes
      return changes.length === 0 ? undefined : host.patch(revision, changes)
    },
  })
}
