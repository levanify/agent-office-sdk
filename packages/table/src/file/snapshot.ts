import { refuse, type Refusal } from '@office/core'
import { bytesOfText, strictUtf8 } from '@office/ooxml'
import { z } from 'zod'
import { definition, Table, ordered, rowData, validateRow, Base, type BaseReader } from '../model/records.ts'

const stored = z.strictObject({ definition, rows: z.array(rowData) })
const snapshot = z.strictObject({ version: z.literal(1), title: z.string(), tables: z.array(stored) })

export function saveBase(state: BaseReader): Uint8Array {
  const tables = Array.from(state.tables.values(), table => ({ definition: table.definition, rows: ordered(table.rows) }))
  return bytesOfText(JSON.stringify({ version: 1, title: state.title, tables }))
}
export function readBase(bytes: Uint8Array): Base | Refusal {
  const invalid = () => refuse('invalid', 'Supply a version 1 base with valid schemas and unique records')
  const text = strictUtf8(bytes)
  if (text === undefined) return invalid()
  let parsed
  try { parsed = snapshot.safeParse(JSON.parse(text)) } catch (error) {
    if (error instanceof SyntaxError) return refuse('invalid', 'Supply valid JSON')
    throw error
  }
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
  return base
}
