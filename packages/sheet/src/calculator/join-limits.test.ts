import { expect, it } from 'vitest'
import { worked } from './worked-workbook.ts'

it('N05 counts TEXTJOIN separators between retained blank fields [cap:FN-TEXTJOIN]', () => {
  const book = worked({
    C1: '=LEN(TEXTJOIN(",",FALSE,A1:A32768))',
    C2: '=LEN(TEXTJOIN(",",FALSE,A1:A32769))',
    C3: '=LEN(TEXTJOIN(",",TRUE,A1:A32768))',
    D1: '=LEN(TEXTJOIN({"","|"},FALSE,A1:A65536))',
    D2: '=LEN(TEXTJOIN({"","|"},FALSE,A1:A65537))',
    D3: '=TEXTJOIN({"x","y"},FALSE,A1:A3,"end")',
    E1: '=TEXTJOIN(F1:F50000,TRUE,"a","b")',
    F1: '/',
  })
  expect(book.value('C1')).toBe(32767)
  expect(book.values('C2', 'C3', 'D1', 'D2', 'D3', 'E1')).toEqual(['#VALUE!', 0, 32767, '#VALUE!', 'xyxend', 'a/b'])
  book.type({ A1: 'z', F50000: '=NA()' })
  expect(book.values('C1', 'C3', 'D1', 'D3', 'E1')).toEqual(['#VALUE!', 1, '#VALUE!', 'zxyxend', '#N/A'])
})
