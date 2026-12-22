import type { Planning } from './planning.ts'
import { Margin, type Comment, type HasMargin } from '@office/draw'
import type { Column } from './calculations.ts'
import type { Mapping } from './sync.ts'
import type { Form } from './form.ts'
import type { Relation, RelationReader, RelationSpec } from './relation.ts'
import {
  isRefusal,
  lastingId,
  UserText,
  lastingNumber,
  lastingText,
  listOf,
  record,
  refuse,
  type Refusal,
} from '@office/core'
import { z } from 'zod'
import { assignment, contactSchema, fields, type ContactSchema } from './contact.ts'

export const tableId = lastingId('Table', 't_')
export const recordId = lastingId('Record', 'r_')
export const tableLabel = lastingText('TableLabel', 256, /\S/)
export const definition = record({ id: tableId, label: tableLabel, fields })
export const placement = record({
  parent: recordId.nullable(),
  position: lastingNumber('SiblingPosition').refine((n) => Number.isSafeInteger(n) && n >= 0),
  collapsed: z.boolean(),
})
export const rowData = record({ id: recordId, values: listOf(assignment), placement: placement.optional() })
export type Definition = z.output<typeof definition>
export type Row = z.output<typeof rowData>
export interface TableReader {
  readonly planning?: Planning | undefined
  readonly definition: Definition
  readonly schema: ContactSchema
  readonly rows: ReadonlyMap<Row['id'], Row>
}
export class Table implements TableReader {
  #planning: Planning | undefined
  get planning() {
    return this.#planning
  }
  plan(next: Planning | undefined) {
    this.#planning = next
  }
  #definition: Definition
  #schema: ContactSchema
  get definition() {
    return this.#definition
  }
  get schema() {
    return this.#schema
  }
  readonly #rows = new Map<Row['id'], Row>()
  constructor(spec: Definition) {
    this.#definition = spec
    const schema = contactSchema(spec.fields)
    if (isRefusal(schema)) throw new Error(schema.message)
    this.#schema = schema
  }
  renameOption(field: string, option: string, label: string): void {
    const fields = this.definition.fields.map((f) =>
      f.id === field && f.kind === 'choice'
        ? { ...f, options: f.options.map((o) => (o.id === option ? { ...o, label } : o)) }
        : f,
    )
    const spec = definition.parse({ ...this.definition, fields })
    const schema = contactSchema(spec.fields)
    if (isRefusal(schema)) throw new Error(schema.message)
    this.#definition = spec
    this.#schema = schema
  }
  get rows(): ReadonlyMap<Row['id'], Row> {
    return this.#rows
  }
  put(row: Row): void {
    this.#rows.set(row.id, row)
  }
  remove(id: Row['id']): void {
    this.#rows.delete(id)
  }
}
export interface BaseReader extends HasMargin {
  readonly calculations: ReadonlyMap<Definition['id'], readonly Column[]>
  readonly mappings: ReadonlyMap<string, Mapping>
  readonly bound: (table: string, id: string) => boolean
  readonly forms: ReadonlyMap<Form['id'], Form>
  readonly relations: ReadonlyMap<RelationSpec['id'], RelationReader>
  readonly title: string
  readonly tables: ReadonlyMap<Definition['id'], TableReader>
}
export class Base implements BaseReader {
  readonly margin: Margin
  readonly anchorFor = (at: string) => {
    const [key, row, field, rest] = at.split('/')
    const id = tableId.safeParse(key),
      item = recordId.safeParse(row)
    if (!id.success || !item.success || rest !== undefined) return undefined
    const table = this.tables.get(id.data)
    if (!table?.rows.has(item.data) || (field !== undefined && !table.schema.fields.some((f) => f.id === field)))
      return undefined
    return UserText.safeParse(at).data
  }
  readonly addressOf = (at: UserText) => this.anchorFor(at)
  readonly title: string
  readonly #calculations = new Map<Definition['id'], readonly Column[]>()
  get calculations(): ReadonlyMap<Definition['id'], readonly Column[]> {
    return this.#calculations
  }
  define(table: Definition['id'], columns: readonly Column[]): void {
    if (columns.length === 0) this.#calculations.delete(table)
    else this.#calculations.set(table, columns)
  }
  readonly #mappings = new Map<string, Mapping>()
  readonly #bound = new Set<string>()
  get mappings(): ReadonlyMap<string, Mapping> {
    return this.#mappings
  }
  readonly bound = (table: string, id: string): boolean => this.#bound.has(table + '/' + id)
  bind(key: string, item: Mapping): void {
    this.#mappings.set(key, item)
    this.#bound.add(item.table + '/' + item.id)
  }
  unbind(key: string, item: Mapping): void {
    this.#mappings.delete(key)
    this.#bound.delete(item.table + '/' + item.id)
  }
  readonly #forms = new Map<Form['id'], Form>()
  get forms(): ReadonlyMap<Form['id'], Form> {
    return this.#forms
  }
  putForm(form: Form): void {
    this.#forms.set(form.id, form)
  }
  removeForm(id: Form['id']): void {
    this.#forms.delete(id)
  }
  readonly #relations = new Map<RelationSpec['id'], Relation>()
  get relations(): ReadonlyMap<RelationSpec['id'], Relation> {
    return this.#relations
  }
  addRelation(relation: Relation): void {
    this.#relations.set(relation.spec.id, relation)
  }
  dropRelation(id: RelationSpec['id']): void {
    this.#relations.delete(id)
  }
  readonly #tables = new Map<Definition['id'], Table>()
  constructor(title: string, comments: readonly Comment[] = []) {
    this.margin = new Margin({ comments, links: [], sources: [] })
    this.title = title
  }
  get tables(): ReadonlyMap<Definition['id'], Table> {
    return this.#tables
  }
  put(table: Table): void {
    this.#tables.set(table.definition.id, table)
  }
  remove(id: Definition['id']): void {
    this.#tables.delete(id)
  }
}

export function hasDiscussion(state: BaseReader, table: string, id: string) {
  const at = table + '/' + id
  return state.margin.comments.some((c) => c.at === at || c.at.startsWith(at + '/'))
}

export function validateRow(schema: ContactSchema, row: Row): Refusal<'invalid'> | undefined {
  if (
    row.values.length !== schema.fields.length ||
    row.values.some((v, index) => v.field !== schema.fields[index]?.id)
  ) {
    return refuse('invalid', 'Supply one value per field in schema order')
  }
  const values = schema.row(row.values)
  return isRefusal(values) ? refuse('invalid', values.message) : undefined
}

export function ordered(rows: ReadonlyMap<Row['id'], Row>): readonly Row[] {
  return Array.from(rows.values()).sort((a, b) => (a.id < b.id ? -1 : a.id > b.id ? 1 : 0))
}
