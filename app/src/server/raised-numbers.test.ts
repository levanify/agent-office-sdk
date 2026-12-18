import { expect, it } from 'vitest'
import { raised } from './raised-numbers.ts'

const typed = (value: string | number | null) => ({ state: 'typed', value }), calculated = { state: 'calculated', value: 7 }
it('T22 the example agent raises typed numbers only, keeps every digit, and leaves text, formulas and empty cells alone', () => {
  expect(raised('Sheet1!Y2:AA4', [[typed(0.0123), typed('=1+3'), calculated], [typed(200), typed(null), typed(1)], [calculated, typed(-3), typed(10)]], 10)).toEqual([
    { edit: 'setCells', at: 'Sheet1!Y2', values: [[0.01353], [220]] }, { edit: 'setCells', at: 'Sheet1!Z4', values: [[-3.3]] }, { edit: 'setCells', at: 'Sheet1!AA3', values: [[1.1], [11]] }])
})
it('T22 the example agent changes nothing when there is no typed number, or no range to write to', () => {
  expect(raised('Sheet1!A1', [[typed('text')]], 10)).toEqual([])
  expect(raised(undefined, [[typed(1)]], 10)).toEqual([])
})
