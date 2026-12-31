import { Schema } from 'effect'
import { taking } from '@office/core'

const stream = Schema.Literals(['main', 'sheets', 'charts', 'addins', 'documents', 'boards', 'platform'])
const assignment = taking({
  id: Schema.String.check(Schema.isMinLength(1)),
  primary: stream,
  contributors: Schema.Array(stream).check(Schema.isMinLength(1)),
})
const registry = taking({ original: Schema.Array(assignment), expanded: Schema.Array(assignment) })
function indexOf(rows: readonly (typeof assignment.Type)[], expected: readonly string[]) {
  const assignments = new Map(rows.map((row) => [row.id, row]))
  const missing = expected.filter((id) => !assignments.has(id))
  if (assignments.size !== rows.length || rows.length !== expected.length || missing.length > 0)
    throw new Error('Check duplicate, unknown or missing ownership IDs ' + missing.join(', '))
  for (const { id, primary, contributors } of rows) {
    if (new Set([primary, ...contributors]).size !== contributors.length + 1)
      throw new Error(id + ' needs distinct owners and contributors')
  }
  return assignments
}
export function ownership(raw: string, original: readonly string[], expanded: readonly string[]) {
  const rows = Schema.decodeUnknownSync(registry)(JSON.parse(raw))
  return { original: indexOf(rows.original, original), expanded: indexOf(rows.expanded, expanded) }
}
