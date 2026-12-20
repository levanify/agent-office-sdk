import { transform, type ModuleReview } from './transform.ts'
import { appViews } from './app.ts'
import { Comment } from '@office/draw'
import { calculatedId } from '../model/calculations.ts'
import { calculated } from './calculations.ts'
import { cards, type CardColumns, type CardFilter } from './cards.ts'
import { schedule } from './schedule.ts'
import { kanban } from './kanban.ts'
import { gridViews } from './grid.ts'
import { resources, checkReferences, type ResourceProvider } from './resources.ts'
import { dashboard, type DashboardRequest } from './dashboard.ts'
import { atLeast, isRefusal, listOf, record, refuse, roles, type Refusal, type SessionEvent } from '@office/core'
import { z } from 'zod'
import { csv } from '../file/csv.ts'
import { fieldId } from '../model/contact.ts'
import { Base, Table, recordId, tableId, type BaseReader } from '../model/records.ts'
import { Relation } from '../model/relation.ts'
import { query, type Query } from './query.ts'
import { related } from './related.ts'

const scope = record({ table: tableId, rows: listOf(recordId), read: listOf(fieldId), write: listOf(fieldId), computed: z.array(calculatedId).max(128).readonly().optional() })
const permission = record({ role: z.enum(roles), tables: listOf(scope) })
const patch = record({ table: tableId, record: recordId, field: fieldId, display: z.string().nullable() })
export type Access = z.input<typeof permission>
interface Host {
  readonly revision: number
  readonly reader: BaseReader | undefined
  readonly editAt: (revision: number, changes: readonly (z.output<typeof patch> & { readonly edit: 'setField' })[]) => SessionEvent | Refusal
}
const denied = () => refuse('not_allowed', 'Choose a permitted table, record and field')

function project(source: BaseReader, grants: z.output<typeof permission>) {
  const base = new Base(source.title)
  for (const grant of grants.tables) {
    if (base.tables.has(grant.table)) return denied()
    const original = source.tables.get(grant.table)
    if (original === undefined) return denied()
    const read = new Set(grant.read)
    const fields = original.definition.fields.filter(field => read.has(field.id))
    if (fields.length === 0 || fields.length !== grant.read.length || grant.write.some(id => !read.has(id))) return denied()
    const table = new Table({ ...original.definition, fields })
    for (const id of grant.rows) {
      const row = original.rows.get(id)
      if (row !== undefined) table.put({ id, values: row.values.filter(value => read.has(value.field)) })
    }
    base.put(table)
    const definitions = source.calculations.get(grant.table)
    if (definitions !== undefined && grant.computed !== undefined) base.define(grant.table, definitions.filter(c => grant.computed?.includes(c.id)))
  }
  for (const link of source.relations.values()) {
    const from = base.tables.get(link.spec.sourceTable), to = base.tables.get(link.spec.targetTable)
    if (from === undefined || to === undefined) continue
    const filtered = new Relation(link.spec)
    for (const id of from.rows.keys()) {
      const destinations = link.forward.get(id)
      if (destinations !== undefined) filtered.replace(id, destinations.filter(key => to.rows.has(key)))
    }
    base.addRelation(filtered)
  }
  return base
}

export function authorize(session: Host, access: () => Access | undefined, provider?: ResourceProvider) {
  function current() {
    const grants = permission.safeParse(access())
    if (!grants.success || session.reader === undefined) return denied()
    const base = project(session.reader, grants.data)
    if (isRefusal(base)) return base
    return { base, grants: grants.data }
  }
  function permittedTable(id: string) {
    const result = current()
    if (isRefusal(result)) return result
    const key = tableId.safeParse(id)
    return key.success ? result.base.tables.get(key.data) ?? denied() : denied()
  }
  const applyPatch = (revision: number, changes: readonly z.input<typeof patch>[]) => {
    const result = current()
    if (isRefusal(result) || !atLeast(result.grants.role, 'editor')) return denied()
    const parsed = z.array(patch).min(1).max(1000).safeParse(changes)
    if (!parsed.success) return refuse('invalid', 'Supply up to 1,000 field assignments')
    for (const change of parsed.data) {
      const grant = result.grants.tables.find(g => g.table === change.table)
      if (!grant?.write.includes(change.field) || !result.base.tables.get(change.table)?.rows.has(change.record)) return denied()
    }
    const refused = checkReferences(result.base, provider, parsed.data)
    if (refused !== undefined) return refused
    return session.editAt(revision, parsed.data.map(change => ({ ...change, edit: 'setField' })))
  }
  function canWrite(table: string, field: string, row: string) {
    const grants = permission.safeParse(access())
    if (!grants.success || !atLeast(grants.data.role, 'editor')) return false
    const scope = grants.data.tables.find(g => g.table === table)
    return scope !== undefined && scope.rows.some(id => id === row) && scope.write.some(id => id === field)
  }
  const host = { current: permittedTable, revision: () => session.revision, patch: applyPatch }
  return Object.freeze({
    discussions: (table: string, record: string) => {
      const current = permittedTable(table), row = recordId.safeParse(record)
      if (isRefusal(current) || !row.success || !current.rows.has(row.data) || session.reader === undefined) return denied()
      const at = table + '/' + record
      const visible = new Set([at, ...current.schema.fields.map(field => at + '/' + field.id)])
      return session.reader.margin.comments.filter(c => visible.has(c.at)).map(c => Comment.parse(c))
    },
    calculated: (table: string, record: string) => {
      const result = current()
      if (isRefusal(result)) return result
      const grant = result.grants.tables.find(t => t.table === table)
      return calculated(result.base, table, record, grant?.computed ?? [])
    },
    cards: (id: string, columns: CardColumns, filter?: CardFilter) => {
      const table = permittedTable(id)
      return isRefusal(table) ? table : cards(table, session.revision, columns, filter)
    },
    schedule: (table: string, start: string, end: string) => schedule(host, table, start, end),
    kanban: (table: string, group: string, order: string) => kanban(host, table, group, order),
    transform: (resolve: () => ModuleReview | undefined) => transform(host, canWrite, resolve),
    ...appViews({ ...host, scope: current }),
    ...gridViews(host),
    ...resources(permittedTable, provider),
    dashboard: (id: string, input: DashboardRequest) => {
      const table = permittedTable(id)
      return isRefusal(table) ? table : dashboard(table, session.revision, input)
    },
    query: (id: string, input: Query) => {
      const table = permittedTable(id)
      return isRefusal(table) ? table : query(table, input)
    },
    related: (relation: string, id: string, field: string) => {
      const result = current()
      return isRefusal(result) ? result : related(result.base, relation, id, field)
    },
    csv: (id: string, columns: readonly string[]) => {
      const table = permittedTable(id)
      if (isRefusal(table)) return table
      const selected = listOf(fieldId).safeParse(columns)
      if (!selected.success || selected.data.some(key => !table.definition.fields.some(f => f.id === key))) return denied()
      return csv(table, Array.from(table.rows.keys()), selected.data)
    },
    patch: applyPatch,
  })
}
