import { Schema } from 'effect'
import { Amount } from '@office/core'
import { expect, it } from 'vitest'
import { worked } from './worked-workbook.ts'

const make = (seed: number) =>
  worked(
    {
      A1: { formula: 'RANDARRAY(2,3,-3,5,TRUE)', kind: 'dynamic' },
      E1: { formula: 'RANDARRAY(3,2)', kind: 'dynamic' },
      H1: '=SUM(A1#)',
      H2: '=SUM(E1#)',
    },
    { calculation: { random: Schema.decodeUnknownSync(Amount)(seed) } },
  )
const whole = ['A1', 'B1', 'C1', 'A2', 'B2', 'C2']
const fraction = ['E1', 'F1', 'E2', 'F2', 'E3', 'F3']
it('N05 repeats both generated matrices with the supplied seed and does not redraw on unrelated edits', () => {
  const file = make(42),
    addresses = [...whole, ...fraction, 'H1', 'H2']
  const before = file.values(...addresses)
  expect(before).toEqual(make(42).values(...addresses))
  expect(before).not.toEqual(make(43).values(...addresses))
  expect(file.values(...whole).every((n) => typeof n === 'number' && Number.isInteger(n) && n >= -3 && n <= 5)).toBe(
    true,
  )
  expect(file.values(...fraction).every((n) => typeof n === 'number' && n >= 0 && n < 1)).toBe(true)
  expect(file.value('H1')).toBe(file.values(...whole).reduce<number>((sum, n) => sum + Number(n), 0))
  expect(file.value('H2')).toBeCloseTo(
    file.values(...fraction).reduce<number>((sum, n) => sum + Number(n), 0),
    12,
  )
  file.type({ Z1: 34 })
  expect(file.values(...addresses)).toEqual(before)
})
it('N05 refuses dimensions outside the grid and recovers from a blocked generated matrix', () => {
  const file = worked({
    A1: { formula: 'RANDARRAY(2,2)', kind: 'dynamic' },
    B2: 42,
    E1: '=RANDARRAY(1048577)',
    E2: '=RANDARRAY(1,16385)',
    E3: '=RANDARRAY(1,1,4,3)',
  })
  expect(file.values('A1', 'B2', 'E1', 'E2', 'E3')).toEqual(['#SPILL!', 42, '#NUM!', '#NUM!', '#VALUE!'])
  file.type({ B2: undefined })
  expect(file.value('B2')).toEqual(expect.any(Number))
})
