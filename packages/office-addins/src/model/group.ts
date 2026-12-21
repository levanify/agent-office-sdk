import { isRefusal, refuse, type Refusal } from '@office/core'
import { z } from 'zod'
import { definition, identity, type Mapped } from './source.ts'
import { publicationData } from './publication.ts'

const destination = z.strictObject({ slide: identity, object: identity, kind: z.enum(['chart', 'table']) }).readonly()
const targets = z.array(destination).min(1).max(100).refine((items) =>
  new Set(items.map((item) => item.slide + ':' + item.object)).size === items.length).readonly()
const group = z.strictObject({ tenant: identity, deck: identity, group: identity, request: identity })
const revision = z.int().positive().max(Number.MAX_SAFE_INTEGER - 1)
const payload = group.extend({ source: definition, targets })
export const transaction = z.discriminatedUnion('operation', [
  payload.extend({ operation: z.literal('excel.publish'), revision: z.literal(0) }),
  payload.extend({ operation: z.literal('excel.refresh'), revision }),
  payload.extend({ operation: z.literal('excel.revert'), revision, previous: identity }),
])
export type GroupIntent = Readonly<z.infer<typeof transaction>>
const receipt = group.extend({ revision: z.int().positive(), paused: z.boolean() }).readonly()
export type GroupReceipt = z.infer<typeof receipt>

interface PublishedCell {
  readonly value: string | number | boolean | null
  readonly text: string
  readonly format: string | undefined
}

interface RoleData {
  readonly headers: readonly string[]
  readonly rows: readonly (readonly PublishedCell[])[]
  readonly calculation: 'settled'
}

type Revert = Extract<GroupIntent, { readonly operation: 'excel.revert' }>
type Identifiers = Pick<Revert['source'], 'instance' | 'sheet' | 'binding' | 'chart' | 'revision'>
export type GroupCommand = { readonly sourceRevision: number } & (
  | (Omit<Revert, 'source'> & { readonly source: Identifiers })
  | (Exclude<GroupIntent, Revert> & { readonly data: RoleData })
)

export function roleData(source: Mapped): RoleData | Refusal {
  const data = publicationData(source.snapshot, [source.keyColumn, ...source.valueColumns])
  if (isRefusal(data)) return data
  return { ...data, calculation: 'settled' }
}

export function verifyReceipt(intent: GroupIntent, answer: unknown): GroupReceipt | Refusal {
  const rejected = z.object({ refused: z.enum(['changed_since', 'not_allowed', 'host_unavailable']) }).safeParse(answer)
  if (rejected.success) return refuse(rejected.data.refused, 'Review the group and its permissions before continuing.')
  const parsed = receipt.safeParse(answer)
  if (parsed.success) {
    const result = parsed.data
    if (result.request === intent.request && intent.group === result.group && intent.tenant === result.tenant && intent.deck === result.deck
      && result.revision === intent.revision + 1 && (intent.operation !== 'excel.revert' || result.paused)) return result
  }
  return refuse('locked', 'Check the destination group before retrying this request.')
}
