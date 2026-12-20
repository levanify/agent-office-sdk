import { refuse, type Refusal } from '@office/core'
import { z } from 'zod'
import { registered } from './native-chart.ts'
import { identity } from './source.ts'

const id = z.string().min(1).max(96)
const address = z.strictObject({ instance: identity, sheet: id, id })
const title = z.string().min(1).max(255).refine((text) => text.trim().length > 0 && !text.trimStart().startsWith('='))
const native = address.extend({ name: z.string().min(1).max(255), kind: registered, title })
const saved = native.extend({ schema: z.literal(1), revision: z.int().positive() })
const inspected = address.extend({ extensions: z.literal(false), titleKind: z.literal('plain') })
export const action = z.discriminatedUnion('operation', [
  z.strictObject({ operation: z.literal('excel.adoptChart'), request: identity, expected: native }),
  z.strictObject({ operation: z.literal('excel.applyChartEdit'), request: identity, expected: saved, title }),
])
export type ChartTarget = Readonly<z.infer<typeof address>>
export type Change = z.infer<typeof action>
type Version = Readonly<z.infer<typeof saved>>
export interface ChartResult {
  readonly chart: Version
  readonly inverse?: { readonly operation: 'excel.applyChartEdit'; readonly expected: Version; readonly title: string }
}

export function compatible(expected: ChartTarget, evidence: unknown) {
  const parsed = inspected.safeParse(evidence)
  return parsed.success && parsed.data.instance === expected.instance && parsed.data.sheet === expected.sheet && parsed.data.id === expected.id
}

export const conflict = () => refuse('changed_since', 'Review the current native chart and title before editing.')

export function planTitle(change: Change, value: unknown, empty: boolean): ChartResult | Refusal {
  if (change.operation === 'excel.adoptChart') {
    if (!empty) return conflict()
    return { chart: { ...change.expected, schema: 1, revision: 1 } }
  }
  if (empty || typeof value !== 'string' || value.length > 8192) return conflict()
  try {
    const parsed = saved.safeParse(JSON.parse(value))
    if (!parsed.success || JSON.stringify(parsed.data) !== JSON.stringify(change.expected)) return conflict()
  } catch {
    return refuse('changed_since', 'The saved chart revision cannot be read.')
  }
  const { expected } = change
  if (expected.title === change.title || !Number.isSafeInteger(expected.revision + 1)) return refuse('invalid', 'Choose a new title and a valid revision.')
  const chart = { ...expected, title: change.title, revision: expected.revision + 1 }
  return { chart, inverse: { operation: change.operation, expected: chart, title: expected.title } }
}
