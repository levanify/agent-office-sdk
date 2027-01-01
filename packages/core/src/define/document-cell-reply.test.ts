import { Result, Schema } from 'effect'
import { expect, it } from 'vitest'
import { readAs } from './read-as.ts'
import { inspectedObjects } from './content-fields.ts'

it('T13 validates document cell span replies while accepting legacy inspection results [cap:DO-30]', () => {
  const entry = { id: 'k_1', place: 'table 1 B3', kind: 'table cell', text: 'North' }
  const span = { table: 'k_2', anchor: 'B3', rowSpan: 2, columnSpan: 3, future: true }
  const reply = [{ ...entry, documentCell: span }]
  expect(Schema.decodeUnknownSync(inspectedObjects)([entry])).toEqual([entry])
  expect(Schema.decodeUnknownSync(inspectedObjects)(reply)).toEqual(reply)
  for (const change of [
    { rowSpan: 0 },
    { columnSpan: -1 },
    { rowSpan: 1.5 },
    { table: '' },
    { anchor: 'B0' },
    { anchor: 'B2:C3' },
    { columnSpan: '1' },
  ]) {
    expect(Result.isSuccess(readAs(inspectedObjects, [{ ...entry, documentCell: { ...span, ...change } }]))).toBe(false)
  }
})
