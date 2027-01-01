import { Result } from 'effect'
import { expect, it } from 'vitest'
import { readAs } from './read-as.ts'
import { inspectedObjects } from './content-fields.ts'

it('T13 accepts a bounded document expression without allowing blank or unbounded instructions [cap:DO-35]', () => {
  const cell = { table: 'k_table', anchor: 'B4', rowSpan: 1, columnSpan: 1 }
  const accepted = (expression: string) =>
    Result.isSuccess(
      readAs(inspectedObjects, [
        { kind: 'table cell', id: 'k_total', place: 'table 1 B4', text: '5', documentCell: { ...cell, expression } },
      ]),
    )
  expect(accepted('=SUM(ABOVE)')).toBe(true)
  for (const value of ['', '=', 'not a field', '=' + '1'.repeat(256)]) expect(accepted(value)).toBe(false)
})
