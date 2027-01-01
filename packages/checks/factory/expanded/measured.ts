import { isDeepStrictEqual } from 'node:util'
import { Schema } from 'effect'
import { oneBy, taking } from '@office/core'
import type { Claim } from './assess.ts'

type Reason =
  'duplicate' | 'mismatch' | 'reference' | 'missing' | 'samples' | 'budget' | 'unlinked' | 'wrong' | 'revision'
export class MeasurementError extends Error {
  readonly reason: Reason
  constructor(reason: Reason, message: string) {
    super(message)
    this.reason = reason
  }
}

const words = Schema.Trim.check(Schema.isMinLength(1))
const identity = { id: words, build: words, run: words, fixture: words }
const test = { file: words, title: words }
const transports = Schema.Literals(['sdk', 'http', 'mcp'])
const integration = taking({
  ...test,
  operation: words,
  surface: transports,
  expected: Schema.Json,
  actual: Schema.Json,
})
const series = taking({
  ...test,
  metric: Schema.Literals(['cellEditMs', 'fanOut50Ms', 'normalScrollDropped']),
  samples: Schema.Array(Schema.Finite.check(Schema.isGreaterThanOrEqualTo(0))).check(Schema.isMinLength(1)),
})
const observations = oneBy('kind', [
  taking({
    ...identity,
    kind: Schema.Literal('integration'),
    rows: Schema.Array(integration).check(Schema.isMinLength(1)),
  }),
  taking({ ...identity, kind: Schema.Literal('performance'), rows: Schema.Array(series).check(Schema.isMinLength(1)) }),
])

function parity(rows: readonly (typeof integration.Type)[]): void {
  const byOperation = new Map<string, Map<string, unknown>>()
  for (const { operation, surface, expected, actual } of rows) {
    const results = byOperation.get(operation) ?? new Map<string, unknown>()
    if (results.has(surface)) throw new MeasurementError('duplicate', operation + ' duplicate ' + surface)
    if (!isDeepStrictEqual(expected, actual))
      throw new MeasurementError('mismatch', operation + ' mismatch on ' + surface)
    results.set(surface, expected)
    byOperation.set(operation, results)
  }
  for (const [name, results] of byOperation) {
    for (const surface of transports.literals)
      if (!results.has(surface)) throw new MeasurementError('missing', name + ' missing ' + surface)
    for (const value of results.values())
      if (!isDeepStrictEqual(value, results.get('sdk')))
        throw new MeasurementError('reference', name + ' inconsistent reference')
  }
}

function budgets(rows: readonly (typeof series.Type)[]): void {
  const seen = new Set<string>()
  for (const { metric, samples } of rows) {
    if (seen.has(metric)) throw new MeasurementError('duplicate', metric + ' duplicate series')
    seen.add(metric)
    if (metric === 'normalScrollDropped') {
      if (samples.length !== 300) throw new MeasurementError('samples', metric + ' requires 300 samples')
      if (samples.some((n) => n !== 0)) throw new MeasurementError('budget', metric + ' exceeded budget')
    } else {
      if (samples.length < 100) throw new MeasurementError('samples', metric + ' requires at least 100 samples')
      const p95 = samples.toSorted((a, b) => a - b)[Math.ceil(samples.length * 0.95) - 1]
      if (p95 === undefined || p95 >= (metric === 'cellEditMs' ? 50 : 150))
        throw new MeasurementError('budget', metric + ' exceeded p95 budget')
    }
  }
}

interface Summary {
  readonly id: string
  readonly build: string
  readonly kind: string
  readonly fixture: string
  readonly run: string
  readonly expected: string
}
export function measuredTests(summary: Summary, body: string, tests: Claim['tests']): ReadonlyMap<string, string> {
  const result = Schema.decodeUnknownSync(observations)(JSON.parse(body))
  if (
    result.kind !== summary.kind ||
    result.id !== summary.id ||
    result.build !== summary.build ||
    result.fixture !== summary.fixture ||
    result.run !== summary.run ||
    summary.expected !== result.rows.length + ' matched'
  )
    throw new MeasurementError('wrong', summary.id + ' wrong observation set')
  const files = new Map<string, string>()
  for (const row of result.rows) {
    const target = 'surface' in row ? row.surface : 'performance'
    const linked = tests.find((one) => one.file === row.file && one.title === row.title && one.covers.includes(target))
    if (linked === undefined) throw new MeasurementError('unlinked', summary.id + ' unlinked ' + target + ' case')
    files.set(linked.file, linked.digest)
  }
  if (result.kind === 'integration') parity(result.rows)
  else budgets(result.rows)
  return files
}
