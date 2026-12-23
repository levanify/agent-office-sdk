import { keepsLinks, planned } from './planning.ts'
import { form, formId, formVersion, evaluate, validForm } from './form.ts'
import { isRefusal, type Context, placeFrom, record, refuse, type NonEmpty, type Touch } from '@office/core'
import { z } from 'zod'
import { optionId, optionLabel } from './scalar.ts'
import { displayText, fieldId, storedAssignment } from './contact.ts'
import {
  definition,
  Table,
  hasDiscussion,
  recordId,
  rowData,
  tableId,
  validateRow,
  type Base,
  type BaseReader,
  type Row,
} from './records.ts'

export const rename = record({
  kind: z.literal('renameOption'),
  table: tableId,
  field: fieldId,
  option: optionId,
  before: optionLabel,
  after: optionLabel,
})
export const create = record({ kind: z.literal('create'), definition })
export const add = record({ kind: z.literal('add'), table: tableId, row: rowData })
export const remove = record({ kind: z.literal('delete'), table: tableId, row: rowData })
export const patch = record({
  kind: z.literal('patch'),
  table: tableId,
  id: recordId,
  field: fieldId,
  before: displayText,
  after: displayText,
})
export const createIntake = record({ kind: z.literal('createForm'), spec: form })
export const revise = record({ kind: z.literal('reviseForm'), before: form, after: form })
export const submission = record({
  kind: z.literal('submission'),
  form: formId,
  version: formVersion,
  table: tableId,
  row: rowData,
})
export const answerList = z.array(z.strictObject({ field: z.string(), display: z.string().nullable() })).readonly()
export const change = z.discriminatedUnion('kind', [
  rename,
  revise,
  createIntake,
  record({ kind: z.literal('removeForm'), spec: form }),
  submission,
  create,
  record({ kind: z.literal('drop'), definition }),
  add,
  remove,
  patch,
])
export type Change = z.output<typeof change>
type Patch = z.output<typeof patch>

function updated(row: Row, edit: Patch): Row {
  return rowData.parse({
    ...row,
    values: row.values.map((v) => (v.field === edit.field ? { field: edit.field, display: edit.after } : v)),
  })
}

const stale = () => refuse('changed_since', 'Read the current record before editing')
export const missing = () => refuse('deleted', 'Choose an existing table, record and field')
export function newRow(state: BaseReader, key: string, input: z.output<typeof answerList>, context: Context) {
  const id = tableId.safeParse(key)
  if (!id.success) return refuse('invalid', 'Supply a table ID')
  const table = state.tables.get(id.data)
  if (table === undefined) return missing()
  const cells = table.schema.row(input)
  if (isRefusal(cells)) return refuse('invalid', cells.message)
  const row = { id: 'r_' + context.ids.next().replace(/[^a-zA-Z0-9]/g, ''), values: cells.map(storedAssignment) }
  const result = add.safeParse({ kind: 'add', table: id.data, row })
  return result.success ? result.data : refuse('invalid', 'Use a valid record identifier')
}

export function checkRecord(state: BaseReader, edit: Change) {
  if (edit.kind === 'reviseForm') {
    const { before, after } = edit
    const table = state.tables.get(before.table)
    if (table === undefined || JSON.stringify(state.forms.get(before.id)) !== JSON.stringify(before)) return stale()
    if (
      before.id !== after.id ||
      before.table !== after.table ||
      Math.abs(before.version - after.version) !== 1 ||
      !validForm(table, after)
    ) {
      return refuse('invalid', 'Update one form with distinct fields and conditions on earlier questions')
    }
    return undefined
  }
  if ('spec' in edit) {
    const table = state.tables.get(edit.spec.table)
    if (table === undefined) return missing()
    if (!validForm(table, edit.spec))
      return refuse('invalid', 'Include required fields and reference earlier questions')
    const existing = state.forms.get(edit.spec.id)
    if (edit.kind === 'createForm') return existing === undefined ? undefined : stale()
    return JSON.stringify(existing) === JSON.stringify(edit.spec) ? undefined : stale()
  }
  if ('definition' in edit) {
    const table = state.tables.get(edit.definition.id)
    if (edit.kind === 'create') return table === undefined ? undefined : stale()
    if (table === undefined) return missing()
    if (table.planning !== undefined || state.calculations.has(edit.definition.id)) return stale()
    for (const mapping of state.mappings.values()) if (mapping.table === edit.definition.id) return stale()
    for (const spec of state.forms.values()) if (spec.table === edit.definition.id) return stale()
    for (const { spec } of state.relations.values()) {
      if (spec.sourceTable === edit.definition.id || spec.targetTable === edit.definition.id) return stale()
    }
    return table.rows.size === 0 && JSON.stringify(table.definition) === JSON.stringify(edit.definition)
      ? undefined
      : stale()
  }
  const table = state.tables.get(edit.table)
  if (table === undefined) return missing()
  if (edit.kind === 'renameOption') {
    const field = table.definition.fields.find((f) => f.id === edit.field)
    const option = field?.kind === 'choice' ? field.options.find((o) => o.id === edit.option) : undefined
    if (option === undefined) return missing()
    return option.label === edit.before ? undefined : stale()
  }
  const row = table.rows.get(edit.kind === 'patch' ? edit.id : edit.row.id)
  if (edit.kind === 'submission') {
    const spec = state.forms.get(edit.form)
    if (spec === undefined || spec.table !== edit.table || spec.version !== edit.version) return stale()
    const visible = evaluate(
      spec,
      edit.row.values.filter((v) => v.display !== null),
      true,
    )
    if (isRefusal(visible)) return visible
  }
  if (edit.kind === 'add' || edit.kind === 'submission')
    return !state.bound(edit.table, edit.row.id) && row === undefined ? validateRow(table.schema, edit.row) : stale()
  if (row === undefined) return missing()
  if (edit.kind === 'delete') {
    if (planned(table, row.id))
      return refuse('invalid', 'Remove dependencies or undo the task baseline before deleting this task')
    if (hasDiscussion(state, edit.table, row.id))
      return refuse('invalid', 'Delete the discussions on this record before removing it')
    for (const child of table.rows.values()) {
      if (child.placement?.parent === row.id)
        return refuse('invalid', 'Move the children out of this branch before deleting the parent')
    }
    if (state.bound(edit.table, row.id)) return refuse('invalid', 'Remove a synchronized record through its source key')
    for (const { spec, forward, reverse } of state.relations.values()) {
      if (
        (spec.sourceTable === edit.table && forward.has(row.id)) ||
        (spec.targetTable === edit.table && reverse.has(row.id))
      ) {
        return refuse('invalid', 'Remove links to or from this record before deleting it')
      }
    }
    return JSON.stringify(row) === JSON.stringify(edit.row) ? undefined : stale()
  }
  const prior = row.values.find((v) => v.field === edit.field)
  if (prior === undefined) return missing()
  if (prior.display !== edit.before) return stale()
  const next = updated(row, edit)
  if (!keepsLinks(table, next)) return refuse('invalid', 'Remove task links before clearing a linked date')
  return validateRow(table.schema, next)
}

export function recordTouches(_state: BaseReader, edit: Change): NonEmpty<Touch> {
  if (edit.kind === 'reviseForm')
    return [
      { writes: placeFrom(edit.before.id), what: 'content' },
      { uses: placeFrom(edit.before.table), what: 'existence' },
    ]
  if (edit.kind === 'renameOption')
    return [{ writes: placeFrom([edit.table, edit.field, edit.option].join('/')), what: 'content' }]
  if ('spec' in edit)
    return [
      { writes: placeFrom(edit.spec.id), what: 'existence' },
      { uses: placeFrom(edit.spec.table), what: 'existence' },
    ]
  if (edit.kind === 'submission')
    return [
      { writes: placeFrom(edit.table + '/' + edit.row.id), what: 'existence' },
      { uses: placeFrom(edit.form), what: 'content' },
    ]
  if ('definition' in edit) return [{ writes: placeFrom(edit.definition.id), what: 'existence' }]
  if (edit.kind === 'patch')
    return [{ writes: placeFrom([edit.table, edit.id, edit.field].join('/')), what: 'content' }]
  return [{ writes: placeFrom(edit.table + '/' + edit.row.id), what: 'existence' }]
}

export function applyRecord(state: Base, edit: Change): Change {
  if (edit.kind === 'reviseForm') {
    state.putForm(edit.after)
    return { ...edit, before: edit.after, after: edit.before }
  }
  if ('spec' in edit) {
    if (edit.kind === 'createForm') state.putForm(edit.spec)
    else state.removeForm(edit.spec.id)
    return { kind: edit.kind === 'createForm' ? 'removeForm' : 'createForm', spec: edit.spec }
  }
  if ('definition' in edit) {
    if (edit.kind === 'create') state.put(new Table(edit.definition))
    else state.remove(edit.definition.id)
    return { kind: edit.kind === 'create' ? 'drop' : 'create', definition: edit.definition }
  }
  const table = state.tables.get(edit.table)
  if (table === undefined) throw new Error('Missing checked table')
  if (edit.kind === 'renameOption') {
    table.renameOption(edit.field, edit.option, edit.after)
    return { ...edit, before: edit.after, after: edit.before }
  }
  if (edit.kind === 'patch') {
    const row = table.rows.get(edit.id)
    if (row === undefined) throw new Error('Missing checked row')
    table.put(updated(row, edit))
    return { ...edit, before: edit.after, after: edit.before }
  }
  if (edit.kind === 'delete') {
    table.remove(edit.row.id)
    return { ...edit, kind: 'add' }
  }
  table.put(edit.row)
  return { kind: 'delete', table: edit.table, row: edit.row }
}
