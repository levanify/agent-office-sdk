import { taking, isRefusal, type Refusal } from '@office/core'
import { shelfContext } from '@office/draw'
import { workbooks } from '@office/sheet'
import { Schema } from 'effect'
import { fingerprint } from './catalog.ts'

const words = Schema.Trim.check(Schema.isMinLength(1))
const digest = Schema.String.check(Schema.isPattern(/^[a-f0-9]{64}$/))
const scalar = Schema.Union([Schema.String, Schema.Finite, Schema.Boolean])
const row = taking({
  fixture: words,
  input: digest,
  saved: digest,
  at: words,
  operation: words,
  expected: scalar,
  actual: scalar,
})
const comparisons = taking({ id: words, build: words, rows: Schema.Array(row).check(Schema.isMinLength(1)) })
const quotes = new Set([
  'FN-DOLLARDE',
  'FN-DOLLARFR',
  'FN-FVSCHEDULE',
  'FN-PDURATION',
  'FN-ISPMT',
  'FN-ACCRINTM',
  'FN-COUPDAYSNC',
  'FN-INTRATE',
  'FN-RECEIVED',
  'FN-PRICEDISC',
  'FN-YIELDDISC',
  'FN-AMORLINC',
  'FN-TBILLEQ',
  'FN-PRICEMAT',
  'FN-YIELDMAT',
  'FN-ODDFPRICE',
  'FN-ODDFYIELD',
  'FN-ODDLPRICE',
  'FN-ODDLYIELD',
])

function matches(id: string, { expected, actual }: typeof row.Type): boolean {
  if (expected === actual) return true
  if (!quotes.has(id) || typeof actual !== 'number' || typeof expected !== 'number' || Number.isInteger(expected))
    return false
  return Math.abs(expected - actual) <= 1e-9 * Math.max(1, Math.abs(expected), Math.abs(actual))
}

export class NativeMismatch extends Error {
  readonly reason: 'set' | 'duplicate' | 'value' | 'lost' | 'operation' | 'replay'
  constructor(reason: NativeMismatch['reason'], message: string) {
    super(message)
    this.reason = reason
  }
}

interface Summary {
  readonly id: string
  readonly build: string
  readonly expected: string
}
export function references(summary: Summary, content: string): string[] {
  const { id, build, rows } = Schema.decodeUnknownSync(comparisons)(JSON.parse(content))
  if (id !== summary.id || build !== summary.build || summary.expected !== rows.length + ' matched')
    throw new NativeMismatch('set', summary.id + ' wrong comparison set')
  const keys = new Set<string>()
  const identities = rows.map((one) => {
    const key = JSON.stringify([one.fixture, one.at])
    if (keys.has(key)) throw new NativeMismatch('duplicate', id + ' duplicate comparison ' + key)
    keys.add(key)
    if (one.input === one.saved || !matches(id, one))
      throw new NativeMismatch('value', id + ' failed native comparison ' + key)
    return fingerprint(JSON.stringify([id, one.fixture, one.input, one.at, one.operation, one.expected]))
  })
  if (id.startsWith('FN-')) replay(id, rows)
  return identities
}

function accepted<T>(result: T | Refusal): T {
  if (isRefusal(result)) throw new NativeMismatch('replay', result.message)
  return result
}

type Observation = typeof row.Type
function checkBook(id: string, rows: readonly Observation[], book: ReturnType<typeof workbooks.create>): void {
  const size = 100
  for (let start = 0; start < rows.length; start += size) {
    const batch = rows.slice(start, start + size)
    const range = accepted(book.range('Sheet1!A' + (start + 1) + ':A' + (start + batch.length)))
    const { cells } = accepted(range.read())
    for (const [index, one] of batch.entries()) {
      const cell = cells[index]?.[0],
        actual = cell?.error ?? cell?.value
      if (actual === undefined || actual === null || !matches(id, { ...one, actual }))
        throw new NativeMismatch('replay', id + ' differs at ' + one.fixture + ' ' + one.at)
    }
  }
}

function replay(id: string, rows: readonly Observation[]): void {
  const values = rows.map(({ operation }) => {
    const name = operation.slice(0, operation.indexOf('('))
    if (!operation.endsWith(')') || 'FN-' + name.replaceAll('.', '_') !== id)
      throw new NativeMismatch('operation', id + ' wrong formula')
    return ['=' + operation]
  })
  const host = { context: shelfContext },
    book = workbooks.create('Native formulas', host)
  try {
    accepted(book.edit([{ edit: 'setCells', at: 'Sheet1!A1', values }]))
    checkBook(id, rows, book)
    const copy = accepted(workbooks.importOffice(accepted(book.exportOffice()).bytes, 'Replay.xlsx', host))
    try {
      checkBook(id, rows, copy)
    } finally {
      copy.dispose()
    }
  } finally {
    book.dispose()
  }
}
