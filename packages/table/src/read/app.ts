import { ArtifactId, atLeast, isRefusal, PersonId, record, refuse, RequestId, Revision, type Refusal, type Role, type SessionEvent } from '@office/core'
import { z } from 'zod'
import { component, componentName, invalidLayout, layout, readApp, saveApp, width, type AppLayout, type Component, type Layout } from '../file/app.ts'
import { displayText, fieldId } from '../model/contact.ts'
import { recordId, tableId, type BaseReader, type TableReader } from '../model/records.ts'
import { compile, groupRows, query, type Predicate } from './query.ts'
import type { ViewHost } from './view-host.ts'

const action = record({ ref: componentName, table: tableId, field: fieldId, display: displayText })
const display = record({ package: componentName, version: z.int().positive(), table: tableId, field: fieldId, prefix: z.string().max(64), suffix: z.string().max(64) })
const review = record({
  id: ArtifactId, subject: PersonId, actions: z.array(action).max(256).readonly(), displays: z.array(display).max(256).readonly(),
}).refine(r => new Set(r.actions.map(a => a.ref)).size === r.actions.length &&
  new Set(r.displays.map(d => d.package + '/' + String(d.version))).size === r.displays.length)
const filter = record({ id: componentName, equals: z.union([z.string(), z.number(), z.boolean(), z.null()]) })
const inputs = z.array(filter).max(64).refine(items => new Set(items.map(item => item.id)).size === items.length)
export type AppReview = z.input<typeof review>
type Approval = () => AppReview | undefined
interface Scope {
  readonly base: BaseReader
  readonly grants: { readonly role: Role; readonly tables: readonly { readonly table: string; readonly write: readonly string[] }[] }
}
interface Host extends ViewHost { readonly scope: () => Scope | Refusal }

const denied = () => refuse('not_allowed', 'Choose a current app component with access to its table, fields and approved command')
function format(item: Extract<Component, { readonly kind: 'display' }>, approved: z.output<typeof review>) {
  return approved.displays.find(d => d.package === item.package && d.version === item.version && d.table === item.table && d.field === item.field)
}
function command(item: Extract<Component, { readonly kind: 'button' }>, approved: z.output<typeof review>) {
  return approved.actions.find(a => a.ref === item.actionRef && a.table === item.table && a.field === item.field)
}
function available(item: Component, table: TableReader, approved: z.output<typeof review>) {
  const fields = table.definition.fields
  const has = (id: string) => fields.some(f => f.id === id)
  switch (item.kind) {
    case 'grid': return item.columns.every(has)
    case 'metric': return has(item.dimension) && fields.some(f => f.id === item.measure && f.kind === 'duration')
    case 'filter': return has(item.field)
    case 'display': return has(item.field) && format(item, approved) !== undefined
    case 'button': return has(item.field) && command(item, approved) !== undefined
  }
}

function render(item: Component, table: TableReader, approved: z.output<typeof review>, where: Predicate) {
  if (item.kind === 'filter') return { field: item.field }
  if (item.kind === 'button') return { label: item.label }
  const rows = query(table, { where })
  if (isRefusal(rows)) return rows
  if (item.kind === 'grid') {
    return { rows: rows.map(row => {
      const cells = new Map(row.cells.map(cell => [cell.field, cell]))
      return { id: row.id, cells: item.columns.flatMap(field => cells.get(field) ?? []) }
    }) }
  }
  if (item.kind === 'display') {
    const style = format(item, approved)
    if (style === undefined) return denied()
    return { values: rows.map(row => {
      const text = row.cells.find(c => c.field === item.field)?.display
      return { id: row.id, display: text === null || text === undefined ? null : style.prefix + text + style.suffix }
    }) }
  }
  const groups = groupRows(table, rows, [item.dimension], item.measure)
  if (isRefusal(groups)) return groups
  const seconds = groups.reduce((sum, group) => sum + group.seconds, 0)
  return Number.isSafeInteger(seconds) ? { count: rows.length, seconds } : refuse('invalid', 'Reduce the metric duration')
}

function open(host: Host, initial: AppLayout, resolve: Approval) {
  const parsed = layout.safeParse(initial)
  if (!parsed.success) return invalidLayout()
  const identity = review.safeParse(resolve())
  if (!identity.success) return denied()
  const { id, subject } = identity.data
  const past: Layout[] = [], future: Layout[] = []
  const receipts = new Map<string, { readonly key: string; readonly event: SessionEvent }>()
  let app = parsed.data
  function authorize(candidate: Layout, edit: boolean) {
    const current = review.safeParse(resolve())
    if (!current.success || current.data.id !== id || current.data.subject !== subject) return denied()
    const scope = host.scope()
    if (isRefusal(scope) || (edit && !atLeast(scope.grants.role, 'editor'))) return denied()
    for (const page of candidate.pages) {
      for (const item of page.components) {
        const table = scope.base.tables.get(item.table)
        if (table === undefined || !available(item, table, current.data)) return denied()
      }
    }
    return { ...scope, approved: current.data }
  }
  const access = authorize(app, false)
  if (isRefusal(access)) return access

  function show(pageId: string, columns: number, values: readonly z.input<typeof filter>[]) {
    const scope = authorize(app, false)
    if (isRefusal(scope)) return scope
    const page = app.pages.find(p => p.id === pageId)
    const controls = inputs.safeParse(values)
    if (page === undefined || !width.safeParse(columns).success || !controls.success) return invalidLayout()
    const filters = new Map<string, Predicate[]>()
    for (const control of controls.data) {
      const item = page.components.find(c => c.id === control.id)
      if (item?.kind !== 'filter') return invalidLayout()
      const table = scope.base.tables.get(item.table)
      if (table === undefined) return denied()
      const term = { field: item.field, equals: control.equals }
      const predicate = compile(table, term, 0)
      if (isRefusal(predicate)) return predicate
      const group = filters.get(item.table) ?? []
      group.push(term)
      filters.set(item.table, group)
    }
    let row = 0, column = 0
    const result = []
    for (const item of page.components) {
      const table = scope.base.tables.get(item.table)
      if (table === undefined) return denied()
      const content = render(item, table, scope.approved, { all: filters.get(item.table) ?? [] })
      if (isRefusal(content)) return content
      const span = Math.min(item.span, columns)
      if (column + span > columns) { row++; column = 0 }
      result.push({ id: item.id, kind: item.kind, row, column, span, ...content })
      column += span
    }
    return result
  }

  function revise(pageId: string, key: string, position: number, next?: Component) {
    const page = app.pages.find(p => p.id === pageId)
    if (page === undefined) return invalidLayout()
    const components = page.components.filter(c => c.id !== key)
    if (next === undefined && components.length === page.components.length) return invalidLayout()
    if (!Number.isInteger(position) || position < 0 || position > components.length) return invalidLayout()
    if (next !== undefined) components.splice(position, 0, next)
    const updated = layout.safeParse({ ...app, pages: app.pages.map(p => p === page ? { ...page, components } : p) })
    if (!updated.success) return invalidLayout()
    const scope = authorize(updated.data, true)
    if (isRefusal(scope)) return scope
    past.push(app)
    app = updated.data
    future.length = 0
    return true
  }
  function reverse(direction: 'undo' | 'redo') {
    const from = direction === 'undo' ? past : future
    const to = direction === 'undo' ? future : past
    const candidate = from.at(-1)
    if (candidate === undefined) return invalidLayout()
    const scope = authorize(candidate, true)
    if (isRefusal(scope)) return scope
    to.push(app)
    from.pop()
    app = candidate
    return true
  }

  function invoke(key: string, row: string, revision: number, request: string) {
    const scope = authorize(app, true)
    if (isRefusal(scope)) return scope
    const item = app.pages.flatMap(p => p.components).find(c => c.id === key)
    if (item?.kind !== 'button') return denied()
    const approved = command(item, scope.approved)
    const target = recordId.safeParse(row)
    const grant = scope.grants.tables.find(g => g.table === item.table)
    if (approved === undefined || !target.success || !grant?.write.includes(item.field) ||
      !scope.base.tables.get(item.table)?.rows.has(target.data)) return denied()
    if (!RequestId.safeParse(request).success || !Revision.safeParse(revision).success) return refuse('invalid', 'Supply the request ID and current revision')
    const signature = JSON.stringify([key, row, revision, approved])
    const prior = receipts.get(request)
    if (prior !== undefined) return prior.key === signature ? prior.event : refuse('changed_since', 'Use a new request ID for a different action')
    const result = host.patch(revision, [{ table: item.table, record: row, field: item.field, display: approved.display }])
    if (isRefusal(result)) return result
    const event = Object.freeze({ ...result })
    receipts.set(request, { key: signature, event })
    return event
  }
  return Object.freeze({
    show, invoke,
    save: () => isRefusal(authorize(app, false)) ? denied() : saveApp(app),
    place: (page: string, index: number, input: z.input<typeof component>) => {
      const next = component.safeParse(input)
      return next.success ? revise(page, next.data.id, index, next.data) : invalidLayout()
    },
    remove: (page: string, key: string) => revise(page, key, 0),
    undo: () => reverse('undo'),
    redo: () => reverse('redo'),
  })
}

export function appViews(host: Host) {
  return {
    app: (input: AppLayout, resolve: Approval) => open(host, input, resolve),
    openApp: (bytes: Uint8Array, resolve: Approval) => {
      const app = readApp(bytes)
      return isRefusal(app) ? app : open(host, app, resolve)
    },
  }
}
