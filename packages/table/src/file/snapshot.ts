import { Relation, relationSpec, targets } from '../model/relation.ts'
import { refuse, type Refusal } from '@office/core'
import { bytesOfText, textOfBytes } from '@office/ooxml'
import { z } from 'zod'
import { definition, recordId, Table, ordered, rowData, validateRow, Base, type BaseReader } from '../model/records.ts'

const stored = z.strictObject({ definition, rows: z.array(rowData) })
const links = z.strictObject({ source: recordId, targets })
const relation = z.strictObject({ spec: relationSpec, links: z.array(links) })
const snapshot = z.strictObject({ version: z.literal(1), title: z.string(), tables: z.array(stored), relations: z.array(relation).optional() })

export function saveBase(state: BaseReader): Uint8Array {
  const tables = Array.from(state.tables.values(), table => ({ definition: table.definition, rows: ordered(table.rows) }))
  const relations = state.relations.size === 0 ? undefined : Array.from(state.relations.values(), item => ({
    spec: item.spec,
    links: Array.from(item.forward, ([source, targets]) => ({ source, targets })).sort((a, b) => a.source < b.source ? -1 : a.source > b.source ? 1 : 0),
  })).sort((a, b) => a.spec.id < b.spec.id ? -1 : a.spec.id > b.spec.id ? 1 : 0)
  return bytesOfText(JSON.stringify({ version: 1, title: state.title, tables, relations }))
}
export function readBase(bytes: Uint8Array): Base | Refusal {
  const invalid = () => refuse('invalid', 'Supply a version 1 base with valid schemas and unique records')
  let parsed
  try { parsed = snapshot.safeParse(JSON.parse(textOfBytes(bytes))) } catch { return invalid() }
  if (!parsed.success) return invalid()
  const base = new Base(parsed.data.title)
  for (const data of parsed.data.tables) {
    if (base.tables.has(data.definition.id)) return invalid()
    const table = new Table(data.definition)
    for (const row of data.rows) {
      if (table.rows.has(row.id) || validateRow(table.schema, row) !== undefined) return invalid()
      table.put(row)
    }
    base.put(table)
  }
  for (const item of parsed.data.relations ?? []) {
    const source = base.tables.get(item.spec.sourceTable), target = base.tables.get(item.spec.targetTable)
    if (source === undefined || target === undefined || base.relations.has(item.spec.id)) return invalid()
    const link = new Relation(item.spec)
    for (const row of item.links) {
      if (!source.rows.has(row.source) || link.forward.has(row.source) || row.targets.length === 0 || row.targets.some(id => !target.rows.has(id))) return invalid()
      link.replace(row.source, row.targets)
    }
    base.addRelation(link)
  }
  return base
}
