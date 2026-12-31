import { Schema } from 'effect'
import { Amount } from '@office/core'
import { expect, it } from 'vitest'
import { worked } from './worked-workbook.ts'

it('N05 wraps fresh random settlement to the first reproducible seed without touching stable sequences [cap:SH-40]', () => {
  const inputs = {
    A1: '=RANDARRAY(2,3,-10,40,TRUE)',
    E1: '=RANDARRAY(3,2)',
    H1: '=SEQUENCE(2,2,10,-1)',
  }
  const last = worked(inputs, { calculation: { random: Schema.decodeUnknownSync(Amount)(4294967295) } })
  const zero = worked(inputs, { calculation: { random: Schema.decodeUnknownSync(Amount)(0) } })
  const addresses = ['A1', 'B1', 'C1', 'A2', 'B2', 'C2', 'E1', 'F1', 'E2', 'F2', 'E3', 'F3']
  const before = last.values(...addresses)
  expect(before).not.toEqual(zero.values(...addresses))
  last.type({ X1: 4 })
  last.settle('day')
  expect(last.values(...addresses)).toEqual(before)
  last.settle('random')
  expect(last.book.calculation.random).toBe(0)
  expect(last.values(...addresses)).toEqual(zero.values(...addresses))
  expect(last.values('H1', 'I1', 'H2', 'I2')).toEqual([10, 9, 8, 7])
})
