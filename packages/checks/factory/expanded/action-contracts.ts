import { z } from 'zod'
import type { specification } from './catalog.ts'
const digest = z.string().regex(/^[a-f0-9]{64}$/)
const revision = z.strictObject({
  id: z.string().startsWith('ACTION-'),
  field: z.enum(['inputs', 'outputs']),
  prior: digest,
  current: digest,
})
type Specification = z.infer<typeof specification>
export function evolve(initial: readonly Specification[], changes: unknown): Specification[] {
  const entries = new Map(initial.map((row) => [row.id, row]))
  const list = z.array(revision)
  const revisions = typeof changes === 'string' ? list.parse(JSON.parse(changes)) : list.parse(changes)
  const seen = new Set<string>()
  if (entries.size !== initial.length) throw Error('Duplicate source specification')
  for (const { id, field, prior, current } of revisions) {
    const row = entries.get(id)
    if (row?.family !== 'Lifecycle' || !row[field].endsWith(' under schema ' + prior))
      throw Error(id + ' review the previous ' + field + ' contract before revising it')
    const prefix = id + ' ' + field + ' '
    seen.add(prefix + prior)
    if (seen.has(prefix + current)) throw Error(prefix + 'cannot replay a previous fingerprint')
    entries.set(id, { ...row, [field]: row[field].slice(0, -prior.length) + current })
  }
  return [...entries.values()]
}
