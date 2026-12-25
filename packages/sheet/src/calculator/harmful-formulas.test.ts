import { expect, it } from 'vitest'
import { worked } from './worked-workbook.ts'

const isLeftOut = (formula: string): boolean => worked({ A1: 1, C1: formula }).state('C1') === 'missing'

it('T02 counts a list that a function makes, even when only its size is used', () => {
  expect(isLeftOut('=SUM(MAKEARRAY(1000,1000,LAMBDA(r,c,ROWS(SEQUENCE(1000000)))))')).toBe(true)
  expect(worked({ C1: '=SUM(MAKEARRAY(20,20,LAMBDA(r,c,ROWS(SEQUENCE(50)))))' }).value('C1')).toBe(20000)
})
it('T02 counts a long format each time that TEXT uses it', () => {
  expect(isLeftOut('=SUMPRODUCT(LEN(TEXT(SEQUENCE(300000),REPT("ab",16000))))')).toBe(true)
  expect(worked({ C1: '=TEXT(1234.5,"#,##0.00")' }).value('C1')).toBe('1,234.50')
})
it('T02 finds one of very many delimiters without trying each at every letter', () => {
  const book = worked({
    A1: '=TEXTBEFORE(REPT("ab",16000)&"7c",SEQUENCE(100000)&"c")',
    A2: '=TEXTAFTER("one--two; three",{"; ","--"},2)',
    A3: '=TEXTBEFORE("oneXtwo","x",1,1)',
  })
  expect(book.value('A1')).toHaveLength(32000)
  expect(book.values('A2', 'A3')).toEqual(['three', 'one'])
})
it('T06 answers many conditions over a long column with few values', () => {
  const book = worked({ A2: 3, A900000: 5, C1: '=SUM(SUMIF(A2:A1048576,SEQUENCE(20000)))' })
  expect(book.value('C1')).toBe(8)
  book.type({ A500: 7 })
  expect(book.value('C1')).toBe(15)
})
it('T06 counts the empty cells that a nearest match looks through', () => {
  const cells = { A2: 3, A900000: 5 }
  expect(worked({ ...cells, C1: '=SUM(MATCH(SEQUENCE(400000,,3,0),A2:A1048576))' }).state('C1')).toBe('missing')
  expect(worked({ ...cells, C1: '=MATCH(4,A2:A1048576)' }).value('C1')).toBe(1)
})
