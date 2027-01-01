import { Result, Schema } from 'effect'
import { expect, it } from 'vitest'
import { taking } from './action.ts'
import { byDefault } from './by-default.ts'
import { named } from './exactly.ts'
import { address, isAddress } from './formats.ts'
import { issuesIn } from './input-problem.ts'
import { oneBy } from './one-by.ts'
import { readAs } from './read-as.ts'
import { fieldNames } from './schema-parts.ts'
import { madeFirst, turnedInto } from './turned-into.ts'

const read = <S extends Schema.ConstraintDecoder<unknown>>(schema: S, given: unknown): unknown =>
    Result.getOrElse(readAs(schema, given), () => 'refused'),
  Limit = taking({ limit: byDefault(Schema.Finite, 50) }),
  Shape = oneBy('kind', [
    taking({ kind: Schema.Literal('line'), length: Schema.Finite }),
    taking({ kind: Schema.Literal('box'), size: Schema.Finite }),
  ])

it('T20 fills in what a caller leaves out, and refuses what it writes wrongly [cap:WORK-K1]', () => {
  expect(read(Limit, {})).toEqual({ limit: 50 })
  expect(read(Limit, { limit: 3 })).toEqual({ limit: 3 })
  expect(read(Limit, { limit: 'many' })).toBe('refused')
  expect(fieldNames(Limit)).toEqual(['limit'])
  expect(fieldNames(Schema.String)).toEqual([])
})
it('T20 says every problem with its place, its message and the names that are not known [cap:WORK-K1]', () => {
  const problems = (given: unknown): unknown => {
    const result = readAs(Shape, given)
    return Result.isSuccess(result) ? [] : issuesIn(result.failure)
  }
  expect(problems({ kind: 'line', length: 2 })).toEqual([])
  expect(problems({ kind: 'line', length: 'a', wide: 1, high: 2 })).toEqual([
    { path: ['length'], message: 'Invalid input: expected number, received string' },
    { path: [], message: 'Unrecognized keys: "wide", "high"', unknown: ['wide', 'high'] },
  ])
  expect(problems({ kind: 'circle' })).toEqual([
    { path: ['kind'], message: "Invalid discriminator value. Expected 'line' | 'box'" },
  ])
})
it('T20 reads names of one form only, web addresses, and values that are made from others [cap:WORK-K1]', () => {
  const Sizes = named(Schema.String.check(Schema.isPattern(/^c_/)), Schema.Finite)
  expect(read(Sizes, { c_a: 1 })).toEqual({ c_a: 1 })
  expect(read(Sizes, { r_a: 1 })).toBe('refused')
  expect(read(address('https?'), ' https://example.com/a ')).toBe('https://example.com/a')
  for (const wrong of ['ftp://example.com', 'example.com', 'https:example.com'])
    expect(read(address('https?'), wrong)).toBe('refused')
  expect(read(Schema.String.check(isAddress('file')), 'file:///a')).toBe('file:///a')
  expect(read(Schema.String.check(isAddress('file')), 'https://example.com')).toBe('refused')
  expect(
    read(
      turnedInto(Schema.Array(Schema.Finite), (all) => Math.max(...all)),
      [1, 3, 2],
    ),
  ).toBe(3)
  expect(read(madeFirst(Number, Schema.Finite), '7')).toBe(7)
  expect(read(madeFirst(Number, Schema.Finite), 'seven')).toBe('refused')
})
