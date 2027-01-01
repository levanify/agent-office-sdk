import { describe, expect, it } from 'vitest'
import { Result, Schema } from 'effect'
import { taking } from './action.ts'
import { readAs } from './read-as.ts'
import { problemWith } from './input-problem.ts'

const Edit = taking({
  rows: Schema.Union([Schema.String, Schema.Array(Schema.String)]),
  cell: Schema.String,
  look: Schema.optional(taking({ size: Schema.Finite })),
  to: Schema.optional(
    Schema.Union([Schema.String, taking({ kind: Schema.Literal('formula'), formula: Schema.String })]),
  ),
})
const said = (input: unknown): string | undefined => {
  const read = readAs(Edit, input)
  return Result.isSuccess(read) ? undefined : problemWith(read.failure)
}
describe('what an agent reads when its edit has a wrong form', () => {
  it('T20 names what is missing and what is not known, without any code', () => {
    expect(said({ at: 'A1' })).toBe('rows is missing. cell is missing. "at" is not known')
    expect(said({ rows: 5, cell: 'A1' })).toBe('rows has to be string or array')
    expect(said(null)).toBe('The input has to be object')
  })
  it('T20 names the field deep inside', () => {
    expect(said({ rows: 'A', cell: 'A1', look: { size: 'big', bold: true } })).toBe(
      'look.size has to be number. "bold" is not known in look',
    )
    expect(said({ rows: ['A', 3], cell: 'A1' })).toBe('rows[1] has to be string')
    expect(said({ rows: 'A', cell: 'A1', to: { kind: 'formula', formula: 5 } })).toBe('to.formula has to be string')
  })
})
