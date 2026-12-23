import { reasons } from '@office/core'
import { z } from 'zod'
import type { specification } from './catalog.ts'
const digest = z.string().regex(/^[a-f0-9]{64}$/)
const revision = z.strictObject({
  id: z.string().startsWith('ACTION-'),
  field: z.enum(['inputs', 'outputs']),
  prior: digest,
  current: digest,
})
const editRevision = revision.extend({ id: z.string().startsWith('CMD-'), field: z.literal('inputs') })
const description = z
  .string()
  .min(1)
  .refine((value) => value.trim() === value)
const wordingChange = z.strictObject({
  id: z.union([z.string().startsWith('CMD-'), z.literal('ACTION-SESSION'), z.literal('ACTION-DOWNLOAD')]),
  prior: description,
  current: description,
})
const reviewedText = z.union([
  wordingChange,
  wordingChange.extend({ id: z.string().startsWith('CMD-'), field: z.literal('outputs') }),
])
const marker = 'Check refusals '
const codesOf = (outputs: string): readonly string[] => outputs.split(marker)[1]?.split(', ') ?? []
function addedRefusals(prior: string, current: string, registered: ReadonlySet<string>): boolean {
  const priorCodes = prior.split(marker)[1]
  if (priorCodes === undefined || !current.startsWith(prior + ', ')) return false
  const codes = current.slice(prior.length - priorCodes.length).split(', ')
  return new Set(codes).size === codes.length && codes.every((code) => registered.has(code))
}
const parse = <T extends z.ZodType>(schema: T, value: unknown): z.output<T> =>
  typeof value === 'string' ? schema.parse(JSON.parse(value)) : schema.parse(value)
type Specification = z.infer<typeof specification>
export function evolve(
  initial: readonly Specification[],
  changes: unknown,
  edits: unknown = [],
  wording: unknown = [],
): Specification[] {
  const entries = new Map(initial.map((row) => [row.id, row]))
  const revisions = [
    ...parse(z.array(revision), changes).map((change) => ({ ...change, family: 'Lifecycle' })),
    ...parse(z.array(editRevision), edits).map((change) => ({ ...change, family: 'Command' })),
  ]
  const seen = new Set<string>(),
    registered = new Set<string>([...reasons, ...initial.flatMap((row) => codesOf(row.outputs))])
  if (entries.size !== initial.length) throw Error('Duplicate source specification')
  for (const { id, field, prior, current, family } of revisions) {
    const row = entries.get(id)
    if (row?.family !== family || !row[field].endsWith(' under schema ' + prior))
      throw Error(id + ' review the previous ' + field + ' contract before revising it')
    const prefix = id + ' ' + field + ' '
    seen.add(prefix + prior)
    if (seen.has(prefix + current)) throw Error(prefix + 'cannot replay a previous fingerprint')
    entries.set(id, { ...row, [field]: row[field].slice(0, -prior.length) + current })
  }
  for (const change of parse(z.array(reviewedText), wording)) {
    const { id, prior, current } = change
    const row = entries.get(id)
    if ('field' in change) {
      if (row?.family !== 'Command' || row.outputs !== prior || !addedRefusals(prior, current, registered))
        throw Error(id + ' preserve the previous output and append distinct refusal codes')
      entries.set(id, { ...row, outputs: current })
      continue
    }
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
