import { oneBy, taking, readAs, isRefusal, refuse, type Refusal } from '@office/core'
import { Result, Schema } from 'effect'
import { definition, identity, type Mapped } from './source.ts'
import { publicationData } from './publication.ts'

const destination = taking({ slide: identity, object: identity, kind: Schema.Literals(['chart', 'table']) })
const targets = Schema.Array(destination).check(
  Schema.isMinLength(1),
  Schema.isMaxLength(100),
  Schema.makeFilter((items) => new Set(items.map((item) => item.slide + ':' + item.object)).size === items.length),
)
const group = taking({ tenant: identity, deck: identity, group: identity, request: identity })
const revision = Schema.Int.check(Schema.isGreaterThan(0), Schema.isLessThanOrEqualTo(Number.MAX_SAFE_INTEGER - 1))
const payload = taking({ ...group.fields, source: definition, targets })
export const transaction = oneBy('operation', [
  taking({ ...payload.fields, operation: Schema.Literal('excel.publish'), revision: Schema.Literal(0) }),
  taking({ ...payload.fields, operation: Schema.Literal('excel.refresh'), revision }),
  taking({ ...payload.fields, operation: Schema.Literal('excel.revert'), revision, previous: identity }),
])
export type GroupIntent = Readonly<typeof transaction.Type>
const receipt = taking({ ...group.fields, revision: Schema.Int.check(Schema.isGreaterThan(0)), paused: Schema.Boolean })
export type GroupReceipt = typeof receipt.Type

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
  const rejected = readAs(
    Schema.Struct({ refused: Schema.Literals(['changed_since', 'not_allowed', 'host_unavailable']) }),
    answer,
  )
  if (Result.isSuccess(rejected))
    return refuse(rejected.success.refused, 'Review the group and its permissions before continuing.')
  const parsed = readAs(receipt, answer)
  if (Result.isSuccess(parsed)) {
    const result = parsed.success
    if (
      result.request === intent.request &&
      intent.group === result.group &&
      intent.tenant === result.tenant &&
      intent.deck === result.deck &&
      result.revision === intent.revision + 1 &&
      (intent.operation !== 'excel.revert' || result.paused)
    )
      return result
  }
  return refuse('locked', 'Check the destination group before retrying this request.')
}
