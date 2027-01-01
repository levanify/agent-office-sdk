import { oneBy, taking, readAs, refuse, type Refusal } from '@office/core'
import { Result, Schema } from 'effect'
import { registered } from './native-chart.ts'
import { savedJson } from './saved-json.ts'
import { identity } from './source.ts'

const id = Schema.String.check(Schema.isMinLength(1), Schema.isMaxLength(96))
const address = taking({ instance: identity, sheet: id, id })
const title = Schema.String.check(
  Schema.isMinLength(1),
  Schema.isMaxLength(255),
  Schema.makeFilter((text) => text.trim().length > 0 && !text.trimStart().startsWith('=')),
)
const native = taking({
  ...address.fields,
  name: Schema.String.check(Schema.isMinLength(1), Schema.isMaxLength(255)),
  kind: registered,
  title,
})
const saved = taking({
  ...native.fields,
  schema: Schema.Literal(1),
  revision: Schema.Int.check(Schema.isGreaterThan(0)),
})
const inspected = taking({ ...address.fields, extensions: Schema.Literal(false), titleKind: Schema.Literal('plain') })
export const action = oneBy('operation', [
  taking({ operation: Schema.Literal('excel.adoptChart'), request: identity, expected: native }),
  taking({ operation: Schema.Literal('excel.applyChartEdit'), request: identity, expected: saved, title }),
])
export type ChartTarget = Readonly<typeof address.Type>
export type Change = typeof action.Type
type Version = Readonly<typeof saved.Type>
export interface ChartResult {
  readonly chart: Version
  readonly inverse?: { readonly operation: 'excel.applyChartEdit'; readonly expected: Version; readonly title: string }
}

export function compatible(expected: ChartTarget, evidence: unknown) {
  const parsed = readAs(inspected, evidence)
  return (
    Result.isSuccess(parsed) &&
    parsed.success.instance === expected.instance &&
    parsed.success.sheet === expected.sheet &&
    parsed.success.id === expected.id
  )
}

export const conflict = () => refuse('changed_since', 'Review the current native chart and title before editing.')

export function planTitle(change: Change, value: unknown, empty: boolean): ChartResult | Refusal {
  if (change.operation === 'excel.adoptChart') {
    if (!empty) return conflict()
    return { chart: { ...change.expected, schema: 1, revision: 1 } }
  }
  if (empty || typeof value !== 'string' || value.length > 8192) return conflict()
  const json = savedJson(value)
  if (Result.isFailure(json)) return refuse('changed_since', 'The saved chart revision cannot be read.')
  const parsed = readAs(saved, json.success)
  if (Result.isFailure(parsed) || JSON.stringify(parsed.success) !== JSON.stringify(change.expected)) return conflict()
  const { expected } = change
  if (expected.title === change.title || !Number.isSafeInteger(expected.revision + 1))
    return refuse('invalid', 'Choose a new title and a valid revision.')
  const chart = { ...expected, title: change.title, revision: expected.revision + 1 }
  return { chart, inverse: { operation: change.operation, expected: chart, title: expected.title } }
}
