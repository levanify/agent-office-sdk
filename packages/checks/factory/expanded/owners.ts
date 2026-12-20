import { z } from 'zod'

const stream = z.enum(['main', 'sheets', 'charts', 'addins', 'documents', 'boards', 'platform'])
const assignment = z.strictObject({ id: z.string().min(1), primary: stream, contributors: z.array(stream).nonempty() })
const registry = z.strictObject({ original: z.array(assignment), expanded: z.array(assignment) })
function indexOf(rows: readonly z.infer<typeof assignment>[], expected: readonly string[]) {
  const assignments = new Map(rows.map((row) => [row.id, row]))
  const missing = expected.filter((id) => !assignments.has(id))
  if (assignments.size !== rows.length || rows.length !== expected.length || missing.length > 0) throw new Error('Check duplicate, unknown or missing ownership IDs ' + missing.join(', '))
  for (const { id, primary, contributors } of rows) {
    if (new Set([primary, ...contributors]).size !== contributors.length + 1) throw new Error(id + ' needs distinct owners and contributors')
  }
  return assignments
}
export function ownership(raw: string, original: readonly string[], expanded: readonly string[]) {
  const rows = registry.parse(JSON.parse(raw))
  return { original: indexOf(rows.original, original), expanded: indexOf(rows.expanded, expanded) }
}
