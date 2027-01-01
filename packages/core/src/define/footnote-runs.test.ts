import { Result, Schema } from 'effect'
import { it, expect } from 'vitest'
import { readAs } from './read-as.ts'
import { inspectedObjects } from './content-fields.ts'
it('T13 checks the optional script, strike and highlight of Word runs beside a footnote mark [cap:DO-44]', () => {
  const base = { from: 0, to: 1, font: 'Arial', size: 10, bold: false, italic: false }
  const entries = (extra: Readonly<Record<string, unknown>>) => [
    { id: 'k_123', place: 'paragraph 1', kind: 'paragraph', text: 'A', runs: [{ ...base, ...extra }] },
  ]
  for (const valid of [
    {},
    { raised: 'super' },
    { raised: 'sub', strike: true, highlight: '#ABCD00' },
    { raised: 'small' },
    { future: 3 },
  ]) {
    expect(Schema.decodeUnknownSync(inspectedObjects)(entries(valid))).toEqual(entries(valid))
  }
  for (const invalid of [{ raised: 1 }, { strike: 1 }, { highlight: true }]) {
    expect(Result.isSuccess(readAs(inspectedObjects, entries(invalid)))).toBe(false)
  }
})
