import { expect, it } from 'vitest'
import { worked } from './worked-workbook.ts'

it('N05 distinguishes legacy and modern percent ranks on empty ranges [cap:FN-PERCENTRANK] [cap:FN-PERCENTRANK_INC] [cap:FN-PERCENTRANK_EXC]', () => {
  const book = worked({ B1: '=PERCENTRANK(A1:A3,3)', B2: '=PERCENTRANK.INC(A1:A3,3)', B3: '=PERCENTRANK.EXC(A1:A3,3)' })
  const ranks = () => book.values('B1', 'B2', 'B3')
  expect(ranks()).toEqual(['#N/A', '#NUM!', '#NUM!'])
  book.type({ A1: 2, A2: 3, A3: 4 })
  expect(ranks()).toEqual([0.5, 0.5, 0.5])
  book.type({ A1: undefined, A2: undefined, A3: undefined })
  expect(ranks()).toEqual(['#N/A', '#NUM!', '#NUM!'])
})
