import { Schema } from 'effect'
import { Amount } from '@office/core'
import { expect, it } from 'vitest'
import { worked } from './worked-workbook.ts'

const list = (formula: string): { readonly formula: string; readonly kind: 'dynamic' } => ({
  formula,
  kind: 'dynamic',
})
const sales = { A1: 'South', A2: 'North', A3: 'South', A4: 'East', B1: 5, B2: 2, B3: 1, B4: 9 }

it('S14 groups a table, follows its changes and puts the total last', () => {
  const made = worked({ ...sales, D1: list('=GROUPBY(A1:A4,B1:B4,SUM)') })
  expect(made.values('D1', 'E1', 'D2', 'E2', 'D3', 'E3', 'D4', 'E4')).toEqual([
    'East',
    9,
    'North',
    2,
    'South',
    6,
    'Total',
    17,
  ])
  made.type({ A4: 'North' })
  expect(made.values('D1', 'E1', 'D2', 'E2', 'D3', 'E3', 'D4')).toEqual(['North', 11, 'South', 6, 'Total', 17, null])
})
it('S14 groups with the largest group first, without a total, and with rows left out', () => {
  const made = worked({
    ...sales,
    D1: list('=GROUPBY(A1:A4,B1:B4,SUM,0,0,-2)'),
    G1: list('=GROUPBY(A1:A4,B1:B4,MAX,0,0,1,B1:B4>1)'),
    J1: list('=GROUPBY(A1:A4,B1:B4,LAMBDA(x,SUM(x)*10),0,0)'),
  })
  expect(made.values('D1', 'E1', 'D2', 'D3', 'E3', 'D4')).toEqual(['East', 9, 'South', 'North', 2, null])
  expect(made.values('G1', 'G2', 'G3', 'H3')).toEqual(['East', 'North', 'South', 5])
  expect(made.values('J1', 'K1', 'K3')).toEqual(['East', 90, 60])
})
it('S14 calculates a named function that calls itself, and again after its input changes', () => {
  const made = worked(
    { A1: 5, B1: '=SumTo(A1)', B2: '=SumTo(A1*10)+1', B3: list('=MAP(SEQUENCE(3),LAMBDA(n,SumTo(n)))') },
    { names: { SumTo: 'LAMBDA(n,IF(n<1,0,n+SumTo(n-1)))' } },
  )
  expect(made.values('B1', 'B2', 'B3', 'B5')).toEqual([15, 1276, 1, 6])
  made.type({ A1: 6 })
  expect(made.values('B1', 'B2')).toEqual([21, 1831])
})
it('S14 follows a changed input through a loop that stood still when the workbook opened', () => {
  const made = worked(
    {
      A1: 100,
      A2: 0.1,
      B1: { formula: '=A1+B2', saved: 111.111111111 },
      B2: { formula: '=B1*A2', saved: 11.1111111111 },
    },
    { calculation: { loops: true, loopChange: Schema.decodeUnknownSync(Amount)(0.000001) } },
  )
  expect(made.value('B1')).toBeCloseTo(111.111111, 4)
  made.type({ A1: 200 })
  expect(made.value('B1')).toBeCloseTo(222.222222, 4)
})
