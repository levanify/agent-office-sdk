import { z } from 'zod'
import { fingerprint } from './catalog.ts'

const words = z.string().trim().min(1)
const digest = z.string().regex(/^[a-f0-9]{64}$/)
const scalar = z.union([z.string(), z.number(), z.boolean()])
const row = z.strictObject({ fixture: words, input: digest, saved: digest, at: words, operation: words, expected: scalar, actual: scalar })
const comparisons = z.strictObject({ id: words, build: words, rows: z.array(row).nonempty() })
const quotes = new Set([
  'FN-DOLLARDE', 'FN-DOLLARFR', 'FN-FVSCHEDULE', 'FN-PDURATION', 'FN-ISPMT', 'FN-ACCRINTM', 'FN-COUPDAYSNC',
  'FN-INTRATE', 'FN-RECEIVED', 'FN-PRICEDISC', 'FN-YIELDDISC', 'FN-AMORLINC', 'FN-TBILLEQ', 'FN-PRICEMAT', 'FN-YIELDMAT', 'FN-ODDFPRICE', 'FN-ODDFYIELD', 'FN-ODDLPRICE', 'FN-ODDLYIELD',
])

function matches(id: string, { expected, actual }: z.infer<typeof row>): boolean {
  if (expected === actual) return true
  if (!quotes.has(id) || typeof actual !== 'number' || typeof expected !== 'number' || Number.isInteger(expected)) return false
  return Math.abs(expected - actual) <= 1e-9 * Math.max(1, Math.abs(expected), Math.abs(actual))
}

export class NativeMismatch extends Error {
  readonly reason: 'set' | 'duplicate' | 'value' | 'lost'
  constructor(reason: NativeMismatch['reason'], message: string) {
    super(message)
    this.reason = reason
  }
}

interface Summary { readonly id: string; readonly build: string; readonly expected: string }
export function references(summary: Summary, content: string): string[] {
  const { id, build, rows } = comparisons.parse(JSON.parse(content))
  if (id !== summary.id || build !== summary.build || summary.expected !== rows.length + ' matched') throw new NativeMismatch('set', summary.id + ' wrong comparison set')
  const keys = new Set<string>()
  return rows.map((one) => {
    const key = JSON.stringify([one.fixture, one.at])
    if (keys.has(key)) throw new NativeMismatch('duplicate', id + ' duplicate comparison ' + key)
    keys.add(key)
    if (one.input === one.saved || !matches(id, one)) throw new NativeMismatch('value', id + ' failed native comparison ' + key)
    return fingerprint(JSON.stringify([id, one.fixture, one.input, one.at, one.operation, one.expected]))
  })
}
