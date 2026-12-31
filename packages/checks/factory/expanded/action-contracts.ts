import { Schema } from 'effect'
import { taking } from '@office/core'
import type { specification } from './catalog.ts'
const digest = Schema.String.check(Schema.isPattern(/^[a-f0-9]{64}$/))
const revision = taking({
  id: Schema.String.check(Schema.isStartingWith('ACTION-')),
  field: Schema.Literals(['inputs', 'outputs']),
  prior: digest,
  current: digest,
  returns: Schema.optional(Schema.Trim.check(Schema.isMinLength(1))),
})
const editRevision = taking({
  ...revision.fields,
  id: Schema.String.check(Schema.isStartingWith('CMD-')),
  field: Schema.Literal('inputs'),
})
const description = Schema.String.check(
  Schema.isMinLength(1),
  Schema.makeFilter((value) => value.trim() === value),
)
const wordingChange = taking({
  id: Schema.Union([
    Schema.String.check(Schema.isStartingWith('CMD-')),
    Schema.Literal('ACTION-SESSION'),
    Schema.Literal('ACTION-DOWNLOAD'),
  ]),
  prior: description,
  current: description,
})
const parse = <T extends Schema.Codec<unknown, unknown>>(schema: T, value: unknown): T['Type'] =>
  typeof value === 'string'
    ? Schema.decodeUnknownSync(schema)(JSON.parse(value))
    : Schema.decodeUnknownSync(schema)(value)
type Specification = typeof specification.Type
export function evolve(
  initial: readonly Specification[],
  changes: unknown,
  edits: unknown = [],
  wording: unknown = [],
): Specification[] {
  const entries = new Map(initial.map((row) => [row.id, row]))
  const revisions = [
    ...parse(Schema.Array(revision), changes).map((change) => ({ ...change, family: 'Lifecycle' })),
    ...parse(Schema.Array(editRevision), edits).map((change) => ({ ...change, family: 'Command' })),
  ]
  const seen = new Set<string>()
  if (entries.size !== initial.length) throw Error('Duplicate source specification')
  for (const { id, field, prior, current, family, returns } of revisions) {
    const row = entries.get(id)
    if (row?.family !== family || !row[field].endsWith(' under schema ' + prior))
      throw Error(id + ' review the previous ' + field + ' contract before revising it')
    const prefix = id + ' ' + field + ' '
    seen.add(prefix + prior)
    if (seen.has(prefix + current) && returns === undefined)
      throw Error(prefix + 'cannot replay a previous fingerprint')
    entries.set(id, { ...row, [field]: row[field].slice(0, -prior.length) + current })
  }
  for (const { id, prior, current } of parse(Schema.Array(wordingChange), wording)) {
    const row = entries.get(id)
    const valid =
      id === 'ACTION-SESSION'
        ? row?.family === 'Lifecycle' &&
          row.route === 'session' &&
          row.operation === 'session' &&
          row.inputs.startsWith('editor request under schema ') &&
          row.outputs.startsWith('writes reply under schema ') &&
          revisions.some((r) => r.id === id && r.field === 'inputs') &&
          revisions.some((r) => r.id === id && r.field === 'outputs')
        : id === 'ACTION-DOWNLOAD'
          ? row?.family === 'Lifecycle' &&
            row.route === 'fetch' &&
            row.operation === 'download' &&
            row.inputs.startsWith('viewer request under schema ') &&
            row.outputs.startsWith('reads reply under schema ') &&
            revisions.some((r) => r.id === id && r.field === 'inputs')
          : row?.family === 'Command'
    if (!valid || row?.purpose !== prior) throw Error(id + ' review the previous edit description before revising it')
    const prefix = id + ' purpose '
    seen.add(prefix + prior)
    if (seen.has(prefix + current)) throw Error(id + ' cannot replay a previous edit description')
    entries.set(id, { ...row, purpose: current })
  }
  return [...entries.values()]
}
