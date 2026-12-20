import { frozen, refuse } from '@office/core'
import type { Selection } from './selection.ts'

export function publicationData(snapshot: Selection, fields: readonly number[]) {
  const first = snapshot.rows[0]
  if (!first || fields.length === 0 || new Set(fields).size !== fields.length) return refuse('invalid', 'Select one or more distinct fields.')
  const headers: string[] = []
  for (const index of fields) {
    const cell = first[index]
    if (!Number.isInteger(index) || snapshot.hiddenColumns[index] !== false || snapshot.hiddenRows[0] !== false) return refuse('not_allowed', 'Choose visible fields only.')
    if (cell?.kind !== 'text' || cell.value.trim() === '' || headers.includes(cell.value)) return refuse('invalid', 'Choose unique text headings.')
    headers.push(cell.value)
  }
  const rows = []
  for (const [r, row] of snapshot.rows.entries()) {
    if (r === 0 || snapshot.hiddenRows[r] !== false) continue
    const values = []
    for (const column of fields) {
      const cell = row[column]
      if (!cell || cell.kind === 'error') return refuse('invalid', 'Resolve cell errors before publishing.')
      values.push({ value: cell.value, text: cell.text, format: cell.format })
    }
    rows.push(values)
  }
  if (rows.length === 0) return refuse('invalid', 'Include at least one visible data row.')
  return frozen({ headers, rows, calculation: 'unverified' })
}
