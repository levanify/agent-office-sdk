import { placeFrom, record, refuse, type NonEmpty, type Touch } from '@office/core'
import { z } from 'zod'
import { displayText, fieldId } from './contact.ts'
import { definition, Table, recordId, rowData, tableId, validateRow, type Base, type BaseReader, type Row } from './records.ts'

export const create = record({ kind: z.literal('create'), definition })
export const add = record({ kind: z.literal('add'), table: tableId, row: rowData })
export const remove = record({ kind: z.literal('delete'), table: tableId, row: rowData })
export const patch = record({ kind: z.literal('patch'), table: tableId, id: recordId, field: fieldId, before: displayText, after: displayText })
export const change = z.discriminatedUnion('kind', [create, record({ kind: z.literal('drop'), definition }), add, remove, patch])
export type Change = z.output<typeof change>
type Patch = z.output<typeof patch>

function updated(row: Row, edit: Patch): Row {
  return rowData.parse({ id: row.id, values: row.values.map(v => v.field === edit.field ? { field: edit.field, display: edit.after } : v) })
}

const stale = () => refuse('changed_since', 'Read the current record before editing')
export const missing = () => refuse('deleted', 'Choose an existing table, record and field')
export function checkRecord(state: BaseReader, edit: Change) {
  if ('definition' in edit) {
    const table = state.tables.get(edit.definition.id)
    if (edit.kind === 'create') return table === undefined ? undefined : stale()
    if (table === undefined) return missing()
    for (const { spec } of state.relations.values()) {
      if (spec.sourceTable === edit.definition.id || spec.targetTable === edit.definition.id) return stale()
    }
    return table.rows.size === 0 && JSON.stringify(table.definition) === JSON.stringify(edit.definition) ? undefined : stale()
  }
  const table = state.tables.get(edit.table)
  if (table === undefined) return missing()
  const row = table.rows.get(edit.kind === 'patch' ? edit.id : edit.row.id)
  if (edit.kind === 'add') return row === undefined ? validateRow(table.schema, edit.row) : stale()
  if (row === undefined) return missing()
  if (edit.kind === 'delete') {
    for (const { spec, forward, reverse } of state.relations.values()) {
      if ((spec.sourceTable === edit.table && forward.has(row.id)) || (spec.targetTable === edit.table && reverse.has(row.id))) {
        return refuse('invalid', 'Remove links to or from this record before deleting it')
      }
    }
    return JSON.stringify(row) === JSON.stringify(edit.row) ? undefined : stale()
  }
  const prior = row.values.find(v => v.field === edit.field)
  if (prior === undefined) return missing()
  return prior.display === edit.before ? validateRow(table.schema, updated(row, edit)) : stale()
}

export function recordTouches(_state: BaseReader, edit: Change): NonEmpty<Touch> {
  if ('definition' in edit) return [{ writes: placeFrom(edit.definition.id), what: 'existence' }]
  if (edit.kind === 'patch') return [{ writes: placeFrom([edit.table, edit.id, edit.field].join('/')), what: 'content' }]
  return [{ writes: placeFrom(edit.table + '/' + edit.row.id), what: 'existence' }]
}

export function applyRecord(state: Base, edit: Change): Change {
  if ('definition' in edit) {
    if (edit.kind === 'create') state.put(new Table(edit.definition))
    else state.remove(edit.definition.id)
    return { kind: edit.kind === 'create' ? 'drop' : 'create', definition: edit.definition }
  }
  const table = state.tables.get(edit.table)
  if (table === undefined) throw new Error('Missing checked table')
  if (edit.kind === 'patch') {
    const row = table.rows.get(edit.id)
    if (row === undefined) throw new Error('Missing checked row')
    table.put(updated(row, edit))
    return { ...edit, before: edit.after, after: edit.before }
  }
  if (edit.kind === 'add') table.put(edit.row)
  else table.remove(edit.row.id)
  return { ...edit, kind: edit.kind === 'add' ? 'delete' : 'add' }
}
