import { planning, validPlanning } from '../model/planning.ts'
import { Comment } from '@office/draw'
import { formulas, plan } from '../model/calculations.ts'
import { validOutline } from '../model/outline.ts'
import { mapping, sourceKey, validMapping } from '../model/sync.ts'
import { form, validForm } from '../model/form.ts'
import { Relation, relationSpec, targets } from '../model/relation.ts'
import { isRefusal, refuse, type Refusal } from '@office/core'
import { bytesOfText, strictUtf8 } from '@office/ooxml'
import { z } from 'zod'
import { definition, recordId, Table, ordered, rowData, validateRow, Base, type BaseReader } from '../model/records.ts'

const stored = z.strictObject({ definition, rows: z.array(rowData), planning: planning.optional() })
const links = z.strictObject({ source: recordId, targets })
const relation = z.strictObject({ spec: relationSpec, links: z.array(links) })
const snapshot = z.strictObject({
  version: z.literal(1),
  comments: z.array(Comment).optional(),
  title: z.string(),
  tables: z.array(stored),
  relations: z.array(relation).optional(),
  forms: z.array(form).optional(),
  mappings: z.array(mapping).optional(),
  calculations: z.array(formulas).optional(),
})

export function saveBase(state: BaseReader): Uint8Array {
  const tables = Array.from(state.tables.values(), (table) => ({
    definition: table.definition,
    rows: ordered(table.rows),
    planning: table.planning,
  }))
  const relations =
    state.relations.size === 0
      ? undefined
      : Array.from(state.relations.values(), (item) => ({
          spec: item.spec,
          links: Array.from(item.forward, ([source, targets]) => ({ source, targets })).sort((a, b) =>
            a.source < b.source ? -1 : a.source > b.source ? 1 : 0,
          ),
        })).sort((a, b) => (a.spec.id < b.spec.id ? -1 : a.spec.id > b.spec.id ? 1 : 0))
  const forms =
    state.forms.size === 0
      ? undefined
      : Array.from(state.forms.values()).sort((a, b) => (a.id < b.id ? -1 : a.id > b.id ? 1 : 0))
  const mappings =
    state.mappings.size === 0
      ? undefined
      : Array.from(state.mappings.entries())
          .sort(([a], [b]) => (a < b ? -1 : a > b ? 1 : 0))
          .map(([, v]) => v)
  const calculations =
    state.calculations.size === 0
      ? undefined
      : Array.from(state.calculations, ([table, columns]) => ({ table, columns })).sort((a, b) =>
          a.table < b.table ? -1 : a.table > b.table ? 1 : 0,
        )
  const comments = state.margin.comments.length === 0 ? undefined : state.margin.comments
  return bytesOfText(
    JSON.stringify({ version: 1, title: state.title, comments, tables, relations, forms, mappings, calculations }),
  )
}
export function readBase(bytes: Uint8Array): Base | Refusal {
  const invalid = () => refuse('invalid', 'Supply a version 1 base with valid schemas and unique records')
  const text = strictUtf8(bytes)
  if (text === undefined) return invalid()
  let parsed
  try {
    parsed = snapshot.safeParse(JSON.parse(text))
  } catch (error) {
    if (error instanceof SyntaxError) return refuse('invalid', 'Supply valid JSON')
    throw error
  }
  if (!parsed.success) return invalid()
  const base = new Base(parsed.data.title, parsed.data.comments)
  for (const data of parsed.data.tables) {
    if (base.tables.has(data.definition.id)) return invalid()
    const table = new Table(data.definition)
    for (const row of data.rows) {
      if (table.rows.has(row.id) || validateRow(table.schema, row) !== undefined) return invalid()
      table.put(row)
    }
    if (!validOutline(table)) return invalid()
    if (data.planning !== undefined) {
      if (!validPlanning(table, data.planning)) return invalid()
      table.plan(data.planning)
    }
    base.put(table)
  }
  for (const item of parsed.data.relations ?? []) {
    const source = base.tables.get(item.spec.sourceTable),
      target = base.tables.get(item.spec.targetTable)
    if (source === undefined || target === undefined || base.relations.has(item.spec.id)) return invalid()
    const link = new Relation(item.spec)
    for (const row of item.links) {
      if (
        !source.rows.has(row.source) ||
        link.forward.has(row.source) ||
        row.targets.length === 0 ||
        row.targets.some((id) => !target.rows.has(id))
      )
        return invalid()
      link.replace(row.source, row.targets)
    }
    base.addRelation(link)
  }
  for (const { table, columns } of parsed.data.calculations ?? []) {
    if (
      columns.length === 0 ||
      !base.tables.has(table) ||
      base.calculations.has(table) ||
      isRefusal(plan(base, table, columns))
    )
      return invalid()
    base.define(table, columns)
  }
  for (const spec of parsed.data.forms ?? []) {
    const table = base.tables.get(spec.table)
    if (table === undefined || base.forms.has(spec.id) || !validForm(table, spec)) return invalid()
    base.putForm(spec)
  }
  for (const item of parsed.data.mappings ?? []) {
    const key = sourceKey(item.table, item.source, item.key)
    if (base.mappings.has(key) || base.bound(item.table, item.id) || !validMapping(base, item)) return invalid()
    base.bind(key, item)
  }
  const ids = new Set<string>()
  for (const comment of base.margin.comments) {
    if (base.addressOf(comment.at) === undefined) return invalid()
    for (const message of [comment, ...comment.replies]) {
      if (ids.has(message.id) || message.text.trim() === '' || message.text.length > 10000) return invalid()
      ids.add(message.id)
    }
  }
  return base
}
