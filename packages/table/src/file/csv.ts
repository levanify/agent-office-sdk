import { isRefusal, refuse, type Refusal } from '@office/core'
import { bytesOfText } from '@office/ooxml'
import { z } from 'zod'
import { fieldId } from '../model/contact.ts'
import { recordId, type TableReader } from '../model/records.ts'

function quote(value: string): string {
  return /[",\r\n]/.test(value) ? '"' + value.replaceAll('"', '""') + '"' : value
}
export function csv(table: TableReader, records: readonly string[], fields: readonly string[]): Uint8Array | Refusal {
  const ids = z.array(recordId).safeParse(records), keys = z.array(fieldId).min(1).safeParse(fields)
  if (!ids.success || !keys.success || new Set(records).size !== records.length || new Set(fields).size !== fields.length) {
    return refuse('invalid', 'Choose distinct records and at least one distinct field')
  }
  const columns = new Map(table.definition.fields.map(f => [f.id, f.label]))
  const header: string[] = []
  for (const key of keys.data) {
    const label = columns.get(key)
    if (label === undefined) return refuse('deleted', 'Choose existing fields')
    header.push(quote(label))
  }
  const lines = [header.join(',')]
  for (const id of ids.data) {
    const row = table.rows.get(id)
    if (row === undefined) return refuse('deleted', 'Choose existing records')
    const projected = table.schema.row(row.values)
    if (isRefusal(projected)) return projected
    const cells = new Map(projected.map(v => [v.field, v.display]))
    lines.push(keys.data.map(key => quote(cells.get(key) ?? '')).join(','))
  }
  return bytesOfText(lines.join('\r\n') + '\r\n')
}
