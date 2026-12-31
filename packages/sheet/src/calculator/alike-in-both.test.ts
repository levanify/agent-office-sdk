import { Schema } from 'effect'
import { Amount } from '@office/core'
import { expect, it } from 'vitest'
import { worked } from './worked-workbook.ts'

const list = (formula: string): { readonly formula: string; readonly kind: 'dynamic' } => ({
  formula,
  kind: 'dynamic',
})

it('S14 keeps every long text of a new list', () => {
  const made = worked({ A1: list('=REPT("2024-01-31",{1,22,8,23,2})') })
  expect(made.values('A1', 'B1', 'C1', 'D1', 'E1')).toEqual([1, 22, 8, 23, 2].map((n) => '2024-01-31'.repeat(n)))
})
it('S14 follows a sum past the end of a shorter range of amounts', () => {
  const made = worked(
    {
      A1: 1,
      A2: 2,
      A3: 3,
      A4: 4,
      B1: 10,
      B2: 20,
      B3: 30,
      B4: 40,
      D1: '=SUMIF(A1:A4,">1",B1:B2)',
      D2: '=AVERAGEIF(A1:A4,">1",B1)',
      D3: '=SUMIF(A1:A4,">1",INDEX(B1:B4,1))',
      D4: '=SUMIF(Months,">1",Amounts)',
    },
    { names: { Months: '$A$1:$A$4', Amounts: '$B$1' } },
  )
  expect(made.values('D1', 'D2', 'D3', 'D4')).toEqual([90, 30, 90, 90])
  made.type({ B4: 100 })
  expect(made.values('D1', 'D2', 'D3', 'D4')).toEqual([150, 50, 150, 150])
})
it('S14 gives one error for an error before the first list, and a list for one inside it', () => {
  const made = worked({
    A1: 1,
    A2: 2,
    C1: list('=ROUND(#N/A,A1:A2)'),
    D1: list('=EOMONTH(NA(),A1:A2)'),
    E1: list('=ROUND(A1:A2,#N/A)'),
    F1: '=DATEDIF(-1,46225,#N/A)',
  })
  expect(made.values('C1', 'C2', 'D1', 'D2', 'E1', 'E2', 'F1')).toEqual([
    '#N/A',
    null,
    '#N/A',
    null,
    '#N/A',
    '#N/A',
    '#N/A',
  ])
})
it('S14 counts the blank cells below the used ones in a range of separators or sort columns', () => {
  const made = worked({
    A1: 2,
    A2: 1,
    B1: 'x',
    D1: list('=TEXTSPLIT("a",B1:B9)'),
    D3: list('=TEXTAFTER("ab",B1:B9)'),
    D4: list('=SORT(A1:A2,A8:A9)'),
  })
  expect(made.values('D1', 'D3', 'D4')).toEqual(['#VALUE!', 'ab', '#VALUE!'])
})
it('S14 keeps the shape of a list whose blank end works out to errors', () => {
  const made = worked({ A1: 1, C1: list('=TRIMRANGE(IPMT(0,2.9,1,-1,A1,A1:A7))'), E1: list('=XMATCH(5,A1:A3,A1:A9)') })
  expect(made.values('C1', 'C7')).toEqual(['#NUM!', '#NUM!'])
  expect(made.value('E9')).toEqual('#N/A')
})
it('S14 shows the last answer of Google Sheets where its file has a function that Excel does not know', () => {
  const made = worked({
    A1: '=IFERROR(__xludf.DUMMYFUNCTION("GOOGLEFINANCE(C2&""usd"")"),1.25)',
    A2: '=A1*2',
    A3: '=__xludf.DUMMYFUNCTION("""COMPUTED_VALUE""")',
    A4: { formula: '=IFERROR(__xludf.dummyfunction(1/0),"PILLOW")', saved: 'PILLOW' },
    A5: '=IFERROR(NOSUCHFUNCTION(1),7)',
  })
  expect(made.values('A1', 'A2', 'A3', 'A4')).toEqual([1.25, 2.5, '#NAME?', 'PILLOW'])
  expect(made.state('A5')).toEqual('missing')
})
it('S14 goes round a circle behind a list that grows in the same change', () => {
  const made = worked(
    { A1: 2, B1: list('=SEQUENCE(A1)'), D1: '=SUM(B1:B9)', D2: '=D1+D3/2', D3: '=D2/2' },
    { calculation: { loops: true, loopChange: Schema.decodeUnknownSync(Amount)(0.000001) } },
  )
  expect(made.value('D2')).toBeCloseTo(4, 5)
  made.type({ A1: 5 })
  expect(made.value('B5')).toBe(5)
  expect(made.value('D2')).toBeCloseTo(20, 5)
  made.type({ A1: 1 })
  expect(made.value('B2')).toBe(null)
  expect(made.value('D2')).toBeCloseTo(4 / 3, 5)
})
