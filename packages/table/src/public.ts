import { setDependencies } from './edits/records/set-dependencies.ts'
import { freezeBaseline } from './edits/records/freeze-baseline.ts'
import { restorePlan } from './edits/undo/restore-plan.ts'
export { projectSchedule } from './read/project-schedule.ts'
export { cardLanes } from './read/kanban.ts'
export { reportForRows } from './read/record-report.ts'
import { createTable as createScalarTable, scalarFields } from './edits/scalars/create-table.ts'
import { createTable as createContactTable, contactFields } from './edits/contacts/create-table.ts'
import { addRecord as addContactRecord } from './edits/contacts/add-record.ts'
import { importXlsx } from './file/xlsx.ts'
export type { WorkbookGrant, ImportPreview } from './file/xlsx.ts'
export type { ModuleReview, TransformTicket } from './read/transform.ts'
export type { DeliveryHost, DeliveryPreview } from './read/delivery.ts'
import { recurrence, openRecurrence } from './file/recurrence.ts'
export type { Recurrence } from './file/recurrence.ts'
import { workflow, openWorkflow } from './read/workflow.ts'
export type { WorkflowAccess } from './read/workflow.ts'
export type { Workflow } from './model/workflow.ts'
export type { AppLayout } from './file/app.ts'
export type { AppReview } from './read/app.ts'
import { auditFields, type AuditHistory, type Sequence } from './read/audit-fields.ts'
import { deleteComment, editComment, putMarginBack, replyToComment, resolveComment } from '@office/draw'
import { addComment } from './edits/margin/add-comment.ts'
import { history } from './file/history.ts'
import { calculated } from './read/calculations.ts'
import { setCalculations } from './edits/relations/set-calculations.ts'
import { restoreCalculations } from './edits/undo/restore-calculations.ts'
import { reviseForm } from './edits/forms/revise-form.ts'
import { publications } from './read/intake.ts'
export type { PublicationAccess } from './read/publication.ts'
export type { GridSpec } from './file/grid.ts'
export type { ResourceProvider } from './read/resources.ts'
import { moveRecord } from './edits/records/move-record.ts'
import { collapseRecord } from './edits/records/collapse-record.ts'
import { restoreOutline } from './edits/undo/restore-outline.ts'
import { outline } from './model/outline.ts'
export type { DashboardRequest } from './read/dashboard.ts'
import { authorize } from './read/access.ts'
export type { Access } from './read/access.ts'
import { syncRecord } from './edits/sync/sync-record.ts'
import { restoreSync } from './edits/undo/restore-sync.ts'
import { outgoing } from './read/sync.ts'
export { consolidate } from './read/sync.ts'
import { createForm } from './edits/forms/create-form.ts'
import { submitForm } from './edits/forms/submit-form.ts'
import { preview } from './model/form.ts'
import { createRelation } from './edits/relations/create-relation.ts'
import { setLinks } from './edits/relations/set-links.ts'
import { restoreLinks } from './edits/undo/restore-links.ts'
import { links, related } from './read/related.ts'
export { contactSchema, type ContactSchema, type ContactValue } from './model/contact.ts'
import {
  defineType,
  isRefusal,
  LocalSession,
  refuse,
  type EditCommand,
  type Refusal,
  type SessionHost,
} from '@office/core'
import { renameOption } from './edits/records/rename-option.ts'
import { createTable } from './edits/records/create-table.ts'
import { addRecord } from './edits/records/add-record.ts'
import { deleteRecord } from './edits/records/delete-record.ts'
import { setField } from './edits/records/set-field.ts'
import { restoreRecord } from './edits/undo/restore-record.ts'
import { readBase, saveBase } from './file/snapshot.ts'
import { csv } from './file/csv.ts'
import { query, group, type Query, type RecordView } from './read/query.ts'
export type { Query, Predicate, RecordView, Group } from './read/query.ts'
import { ordered, tableId, Base, type BaseReader, type TableReader } from './model/records.ts'

const edits = Object.freeze([
  addComment,
  replyToComment,
  editComment,
  resolveComment,
  deleteComment,
  createTable,
  setDependencies,
  freezeBaseline,
  moveRecord,
  collapseRecord,
  renameOption,
  syncRecord,
  createForm,
  reviseForm,
  submitForm,
  createRelation,
  setLinks,
  setCalculations,
  addRecord,
  deleteRecord,
  setField,
])
export type TableEdit = EditCommand<(typeof edits)[number]>
export const records = defineType<BaseReader, Base>()({
  name: 'records',
  edits,
  inverses: [putMarginBack, restoreRecord, restoreLinks, restoreCalculations, restoreSync, restoreOutline, restorePlan],
  empty: (title) => saveBase(new Base(title)),
  open: (bytes) => {
    const parsed = readBase(bytes)
    if (isRefusal(parsed)) throw new Error(parsed.message)
    return parsed
  },
  save: saveBase,
  overlaps: (_state, a, b) => typeof a === 'string' && (a === b || a.startsWith(b + '/') || b.startsWith(a + '/')),
  settle: () => undefined,
  putResults: () => undefined,
})

export interface RecordCursor {
  readonly offset: number
  readonly revision: number
  readonly table: string
}
export interface RecordPage {
  readonly rows: readonly RecordView[]
  readonly next?: RecordCursor
}
class TableSession {
  readonly #session: LocalSession<BaseReader, Base, TableEdit>
  constructor(bytes: Uint8Array, host: SessionHost) {
    this.#session = new LocalSession(records, bytes, host)
  }
  get revision() {
    return this.#session.revision
  }
  get reader() {
    return this.#session.reader
  }
  get edit() {
    return this.#session.edit
  }
  get editAt() {
    return this.#session.editAt
  }
  undo() {
    return this.#session.undo()
  }
  redo() {
    return this.#session.redo()
  }
  save() {
    return this.#session.save()
  }
  dispose() {
    this.#session.dispose()
  }
  readonly publish = publications(this)
  readonly #cursors = new WeakSet<RecordCursor>()
  #table(id: string): TableReader | Refusal {
    const key = tableId.safeParse(id)
    if (!key.success) return refuse('invalid', 'Supply a table ID')
    return this.reader?.tables.get(key.data) ?? refuse('deleted', 'Open a session and choose an existing table')
  }
  page(id: string, limit = 500, cursor?: RecordCursor): RecordPage | Refusal {
    if (!Number.isInteger(limit) || limit < 1 || limit > 500) return refuse('invalid', 'Choose between 1 and 500 rows')
    if (
      cursor !== undefined &&
      (!this.#cursors.has(cursor) || cursor.revision !== this.revision || cursor.table !== id)
    ) {
      return refuse('changed_since', 'Start this query at the current revision')
    }
    const table = this.#table(id)
    if (isRefusal(table)) return table
    const offset = cursor?.offset ?? 0
    const rows: RecordView[] = []
    for (const row of ordered(table.rows).slice(offset, offset + limit)) {
      const cells = table.schema.row(row.values)
      if (isRefusal(cells)) return cells
      rows.push({ id: row.id, cells })
    }
    if (offset + limit >= table.rows.size) return { rows }
    const next = Object.freeze({ table: id, revision: this.revision, offset: offset + limit })
    this.#cursors.add(next)
    return { rows, next }
  }
  outline(id: string) {
    const table = this.#table(id)
    return isRefusal(table) ? table : outline(table)
  }
  outgoing(table: string, source: string, key: string) {
    return outgoing(this.reader, table, source, key)
  }
  preview(id: string, answers: Parameters<typeof preview>[2]) {
    return preview(this.reader, id, answers)
  }
  links(relation: string, id: string, direction: 'forward' | 'reverse') {
    return links(this.reader, relation, id, direction)
  }
  calculated(table: string, row: string) {
    return calculated(this.reader, table, row)
  }
  related(relation: string, id: string, field: string) {
    return related(this.reader, relation, id, field)
  }
  query(id: string, input: Query) {
    const table = this.#table(id)
    return isRefusal(table) ? table : query(table, input)
  }
  group(id: string, input: Query, dimensions: readonly string[], measure?: string) {
    const table = this.#table(id)
    return isRefusal(table) ? table : group(table, input, dimensions, measure)
  }
  csv(id: string, rows: readonly string[], fields: readonly string[]) {
    const table = this.#table(id)
    return isRefusal(table) ? table : csv(table, rows, fields)
  }
}

export const tables = Object.freeze({
  workflow,
  openWorkflow,
  recurrence,
  openRecurrence,
  auditFields: (input: Sequence, source: () => AuditHistory | undefined) => auditFields(records, input, source),
  importXlsx,
  history,
  authorize,
  publish: (session: TableSession, ...input: Parameters<TableSession['publish']>) => session.publish(...input),
  create: (title: string, host: SessionHost) => new TableSession(records.empty(title), host),
  open: (bytes: Uint8Array, host: SessionHost) => {
    const parsed = readBase(bytes)
    return isRefusal(parsed) ? parsed : new TableSession(bytes, host)
  },
})

export type { BaseReader, TableReader, Row } from './model/records.ts'
export { tableId, recordId, ordered } from './model/records.ts'
export { outline }
function providerBase(bytes: Uint8Array, accepts: typeof contactFields, nested = false) {
  const base = records.open(bytes)
  if (
    base.margin.comments.length > 0 ||
    base.forms.size > 0 ||
    base.mappings.size > 0 ||
    base.calculations.size > 0 ||
    base.relations.size > 0
  )
    throw new Error('Expected an ordinary contact base')
  for (const table of base.tables.values()) {
    if (!accepts(table.definition)) throw new Error('Unsupported flat table field')
    if (!nested)
      for (const row of table.rows.values())
        if (row.placement !== undefined) throw new Error('Expected flat contact records')
  }
  return base
}
export const contactEngine = defineType<BaseReader, Base>()({
  ...records,
  edits: [createContactTable, addContactRecord, setField, deleteRecord],
  inverses: [restoreRecord],
  open: (bytes) => providerBase(bytes, contactFields),
})
export const scalarEngine = defineType<BaseReader, Base>()({
  ...records,
  edits: [createScalarTable, addContactRecord, setField, deleteRecord, renameOption, setDependencies, freezeBaseline],
  inverses: [restoreRecord, restorePlan],
  open: (bytes) => providerBase(bytes, scalarFields),
})
export const outlineEngine = defineType<BaseReader, Base>()({
  ...records,
  edits: [...scalarEngine.edits, moveRecord, collapseRecord],
  inverses: [restoreRecord, restorePlan, restoreOutline],
  open: (bytes) => providerBase(bytes, scalarFields, true),
})
export { query }
export { privateRows, type ProjectedRow } from './read/private-rows.ts'
export function contactSnapshot(base: BaseReader, title = base.title) {
  return saveBase({
    title,
    margin: base.margin,
    forms: base.forms,
    mappings: base.mappings,
    calculations: base.calculations,
    relations: base.relations,
    tables: base.tables,
    bound: base.bound,
    anchorFor: base.anchorFor,
    addressOf: base.addressOf,
  })
}
