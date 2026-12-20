import { ArtifactId, atLeast, cell, frozen, isRefusal, record, refuse, Revision, roles, type CellReply, type Refusal, type SessionEvent } from '@office/core'
import { z } from 'zod'
import { calendarDay, displayText, fieldId, type ContactSchema } from '../model/contact.ts'
import { tableId, type BaseReader } from '../model/records.ts'

interface Append {
  readonly edit: 'addRecord'
  readonly table: string
  readonly values: readonly { readonly field: string; readonly display: string | null }[]
}
interface Session {
  readonly reader: BaseReader | undefined
  readonly revision: number
  readonly editAt: (revision: number, edits: readonly Append[]) => SessionEvent | Refusal
}
export interface WorkbookGrant {
  readonly source: string
  readonly table: string
  readonly role: string
  readonly append: boolean
  readonly revision: number
  readonly read: () => { readonly cells: readonly (readonly CellReply[])[]; readonly next?: string } | Refusal
}
type Kind = 'text' | 'decimal' | 'flag' | 'date'
interface Problem { readonly row: number; readonly column: number; readonly reason: 'invalid' | 'unavailable' | 'coercion' | 'cached' }
export interface ImportPreview {
  readonly rows: number
  readonly inferred: readonly Kind[]
  readonly warnings: readonly Problem[]
  readonly errors: readonly Problem[]
}
const mapping = z.array(record({ column: z.int().nonnegative(), field: fieldId })).min(1).max(10000).readonly()
const page = z.array(z.array(cell).min(1)).min(1).max(500)
const rectangle = z.array(z.unknown()).min(1).max(500).refine(rows => {
  const first = rows[0]
  if (!Array.isArray(first) || first.length === 0 || first.length * rows.length > 10000) return false
  return rows.every(row => Array.isArray(row) && row.length === first.length)
})
const denied = () => refuse('not_allowed', 'Require a current workbook range and table append grant')
const invalid = () => refuse('invalid', 'Map a complete range of up to 500 rows and 10,000 cells to valid fields')
const stale = () => refuse('changed_since', 'Preview the workbook and table again')
function kind(value: string | number | boolean): Kind {
  if (typeof value === 'number') return 'decimal'
  if (typeof value === 'boolean') return 'flag'
  return calendarDay.safeParse(value).success ? 'date' : 'text'
}

function infer(cells: readonly (readonly CellReply[])[], width: number) {
  return Array.from({ length: width }, (_, column) => {
    let found: Kind | undefined
    for (const row of cells) {
      const value = row[column]?.value
      if (value === undefined || value === null) continue
      const current = kind(value)
      if (found !== undefined && current !== found) return 'text'
      found = current
    }
    return found ?? 'text'
  })
}

function stage(table: string, schema: ContactSchema, cells: readonly (readonly CellReply[])[], columns: z.output<typeof mapping>) {
  const width = cells[0]?.length ?? 0
  const known = new Map(schema.fields.map(field => [field.id, field]))
  const used = new Set(columns.map(item => item.field))
  if (new Set(columns.map(item => item.column)).size !== columns.length || used.size !== columns.length ||
    schema.fields.some(field => field.required && !used.has(field.id))) return invalid()
  const targets = []
  for (const item of columns) {
    const field = known.get(item.field)
    if (item.column >= width || field === undefined || field.kind === 'person' || field.kind === 'file') return invalid()
    targets.push({ column: item.column, field })
  }
  const warnings: Problem[] = [], errors: Problem[] = [], edits: Append[] = []
  for (const [row, line] of cells.entries()) {
    const values = []
    for (const { column, field } of targets) {
      const item = line[column]
      if (item === undefined || item.error !== undefined || (item.state !== 'empty' &&
        (item.value === undefined || !['typed', 'saved', 'calculated'].includes(item.state)))) {
        errors.push({ row, column, reason: 'unavailable' })
        continue
      }
      const value = item.state === 'empty' ? null : item.value ?? null
      const display = value === null ? null : String(value)
      if (!displayText.safeParse(display).success || (display === null ? field.required : !schema.accepts(field.id, display))) {
        errors.push({ row, column, reason: 'invalid' })
        continue
      }
      if (item.state === 'saved') warnings.push({ row, column, reason: 'cached' })
      if (value !== null && kind(value) !== field.kind) warnings.push({ row, column, reason: 'coercion' })
      values.push({ field: field.id, display })
    }
    edits.push({ edit: 'addRecord', table, values })
  }
  return { edits, preview: frozen({ rows: cells.length, inferred: infer(cells, width), warnings, errors }) }
}

export function importXlsx(session: Session, grant: () => WorkbookGrant | undefined) {
  const tickets = new WeakMap<ImportPreview, { readonly revision: number; readonly source: string; readonly edits: readonly Append[] }>()
  function resolve() {
    const scope = grant()
    if (scope === undefined || scope.append !== true) return denied()
    const role = z.enum(roles).safeParse(scope.role), key = tableId.safeParse(scope.table)
    if (!role.success || !atLeast(role.data, 'editor') || !key.success || !ArtifactId.safeParse(scope.source).success || !Revision.safeParse(scope.revision).success) return denied()
    const table = session.reader?.tables.get(key.data)
    if (table === undefined) return denied()
    const content = scope.read()
    if (isRefusal(content)) return content
    if (content.next !== undefined || !rectangle.safeParse(content.cells).success) return invalid()
    const result = page.safeParse(content.cells)
    if (!result.success) return invalid()
    return { table, cells: result.data, source: JSON.stringify([scope.source, scope.revision, key.data, result.data]) }
  }
  return Object.freeze({
    preview: (input: z.input<typeof mapping>): ImportPreview | Refusal => {
      const source = resolve()
      if (isRefusal(source)) return source
      const columns = mapping.safeParse(input)
      if (!columns.success) return invalid()
      const result = stage(source.table.definition.id, source.table.schema, source.cells, columns.data)
      if (isRefusal(result)) return result
      tickets.set(result.preview, { revision: session.revision, source: source.source, edits: result.edits })
      return result.preview
    },
    commit: (preview: ImportPreview) => {
      const ticket = tickets.get(preview)
      if (ticket === undefined) return denied()
      tickets.delete(preview)
      const source = resolve()
      if (isRefusal(source)) return source
      if (ticket.revision !== session.revision || ticket.source !== source.source) return stale()
      if (preview.errors.length > 0) return invalid()
      return session.editAt(ticket.revision, ticket.edits)
    },
  })
}
