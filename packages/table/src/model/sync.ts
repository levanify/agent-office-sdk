import { keepsLinks, planned } from './planning.ts'
import {
  isRefusal,
  lastingNumber,
  lastingText,
  placeFrom,
  record,
  refuse,
  type NonEmpty,
  type Touch,
} from '@office/core'
import { z } from 'zod'
import {
  hasDiscussion,
  recordId,
  rowData,
  tableId,
  validateRow,
  type Base,
  type BaseReader,
  type Row,
} from './records.ts'

const source = lastingText('RemoteSource', 200, /\S/)
const external = lastingText('ExternalKey', 500, /\S/)
const watermark = lastingNumber('Watermark').refine((n) => Number.isSafeInteger(n) && n >= 0)
export const mapping = record({
  table: tableId,
  source,
  key: external,
  id: recordId,
  watermark,
  remote: rowData.nullable(),
})
export type Mapping = z.output<typeof mapping>
const stateOfRow = record({ mapping: mapping.nullable(), row: rowData.nullable() })
export const transition = record({ before: stateOfRow, after: stateOfRow })
export type Transition = z.output<typeof transition>
export const sourceKey = (table: string, source: string, key: string) => JSON.stringify([table, source, key])
const indexKey = (item: Mapping) => sourceKey(item.table, item.source, item.key)
const conflict = () => refuse('changed_since', 'Reconcile this source key against the latest record and watermark')
const invalid = () => refuse('invalid', 'Use one stable record and a complete remote row for this source key')
const equal = (a: unknown, b: unknown) => JSON.stringify(a) === JSON.stringify(b)

export function incoming(state: BaseReader, next: Mapping) {
  const table = state.tables.get(next.table)
  if (table === undefined) return refuse('deleted', 'Choose an existing table')
  const prior = state.mappings.get(indexKey(next)) ?? null
  const local = table.rows.get(next.id) ?? null
  const before = { mapping: prior, row: local }
  if (next.remote !== null && (next.remote.id !== next.id || validateRow(table.schema, next.remote) !== undefined))
    return invalid()
  if (prior === null) {
    if (local !== null || state.bound(next.table, next.id)) return conflict()
  } else {
    if (prior.id !== next.id || prior.watermark > next.watermark) return conflict()
    if (prior.watermark === next.watermark) return equal(prior, next) ? { before, after: before } : conflict()
  }
  let row = next.remote
  if (local !== null && prior?.remote !== undefined && prior.remote !== null) {
    const baseline = prior.remote
    if (row === null) {
      if (!equal(local, baseline)) return conflict()
    } else {
      const values: Row['values'][number][] = []
      for (const [index, remote] of row.values.entries()) {
        const ours = local.values[index],
          previous = baseline.values[index]
        if (ours === undefined || previous === undefined) return invalid()
        if (ours.display !== previous.display && remote.display !== previous.display && remote.display !== ours.display)
          return conflict()
        values.push(remote.display === previous.display ? ours : remote)
      }
      row = rowData.parse({ ...local, values })
    }
  }
  return { before, after: { mapping: next, row } }
}

export function validMapping(state: BaseReader, item: Mapping): boolean {
  const table = state.tables.get(item.table)
  if (table === undefined) return false
  return item.remote === null
    ? !table.rows.has(item.id)
    : item.remote.id === item.id && table.rows.has(item.id) && validateRow(table.schema, item.remote) === undefined
}
export function checkSync(state: BaseReader, step: Transition) {
  const item = step.after.mapping
  if (item === null) return invalid()
  const expected = incoming(state, item)
  if (isRefusal(expected)) return expected
  if (!equal(expected, step)) return conflict()
  return checkRestore(state, step)
}

export function checkRestore(state: BaseReader, step: Transition) {
  const item = step.before.mapping ?? step.after.mapping
  if (item === null) return invalid()
  const table = state.tables.get(item.table)
  if (table === undefined) return refuse('deleted', 'Choose an existing table')
  if (
    !equal(state.mappings.get(indexKey(item)) ?? null, step.before.mapping) ||
    !equal(table.rows.get(item.id) ?? null, step.before.row)
  )
    return conflict()
  if (step.after.row !== null && !keepsLinks(table, step.after.row))
    return refuse('invalid', 'Remove task links before clearing a linked date')
  if (step.after.row === null && step.before.row !== null) {
    if (planned(table, item.id)) return refuse('invalid', 'Keep linked and baseline tasks')
    if (hasDiscussion(state, item.table, item.id))
      return refuse('invalid', 'Delete the discussions on this record before removing it')
    for (const child of table.rows.values()) {
      if (child.placement?.parent === item.id)
        return refuse('invalid', 'Move the children before deleting a synchronized parent')
    }
    for (const { spec, forward, reverse } of state.relations.values()) {
      if (
        (spec.sourceTable === item.table && forward.has(item.id)) ||
        (spec.targetTable === item.table && reverse.has(item.id))
      ) {
        return refuse('invalid', 'Unlink the row before removing it')
      }
    }
  }
  return undefined
}

export function syncTouches(_state: BaseReader, step: Transition): NonEmpty<Touch> {
  const item = step.before.mapping ?? step.after.mapping
  if (item === null) throw new Error('Missing checked mapping')
  return [{ writes: placeFrom(item.table + '/' + item.id), what: 'existence' }]
}

export function applySync(state: Base, step: Transition): Transition {
  const item = step.before.mapping ?? step.after.mapping
  if (item === null) throw new Error('Missing checked mapping')
  const table = state.tables.get(item.table)
  if (table === undefined) throw new Error('Missing checked table')
  if (step.after.row === null) table.remove(item.id)
  else table.put(step.after.row)
  if (step.after.mapping === null) state.unbind(indexKey(item), item)
  else state.bind(indexKey(item), step.after.mapping)
  return { before: step.after, after: step.before }
}
