import { expect, it } from 'vitest'
import { worked } from './worked-workbook.ts'

it('N05 uses fifteen significant digits for parity but the actual dividend for the remainder and quotient', () => {
  const book = worked({ A1: 8.7, A2: 1.15, B1: '=A1*100', B2: '=A2*100', C1: '=ISEVEN(B1)', C2: '=ISEVEN(B2)', D1: '=ISODD(B1)', E1: '=QUOTIENT(B1,-0.1)', E2: '=QUOTIENT(B1,0.05)', F1: '=MOD(B1,3)', F2: '=MOD(B2,1)', F3: '=MOD(99999,0.05)', F4: '=MOD(1000,-0.1)' })
  expect.soft(book.values('C1', 'C2', 'D1')).toEqual([true, false, false])
  expect.soft(book.values('E1', 'E2')).toEqual([-8699, 17399])
  expect.soft(book.values('F1', 'F2', 'F3', 'F4')).toEqual([2.9999999999998863, 0.9999999999999858, 0.04999999999444894, -5.551115123125783e-14])
})
it('N05 caps overlarge days at 32767 and rounds fractional working days down', () => {
  const book = worked({ A1: '=DATE(2000,1,32768)', A2: '=DATE(2000,1,1)+32766', A3: '=DATE(2000,1,100000)', B1: '=WORKDAY(44197,-1.9)', B2: '=WORKDAY(44197,1.9)' })
  expect(book.values('A1', 'A2', 'A3', 'B1', 'B2')).toEqual([69292, 69292, 69292, 44195, 44200])
})
it('N05 resolves signed R1C1 offsets and rejects invalid modes before formatting', () => {
  const book = worked({ A1: '=ADDRESS(-1,26,4,FALSE,"Net income")', A2: '=ADDRESS(1048576,26,3,FALSE)', A3: '=ADDRESS(1,16384,0,FALSE)', A4: '=ADDRESS(0,0,0,0)', A5: '=ADDRESS(0,0,4,FALSE)', A6: '=ADDRESS(0,-1,4,FALSE)' })
  expect(book.values('A1', 'A2', 'A3', 'A4', 'A5', 'A6')).toEqual(["'Net income'!R[-1]C[26]", '#VALUE!', '#VALUE!', '#VALUE!', 'RC', 'RC[-1]'])
})
it('N05 an empty TEXT pattern suppresses numbers but preserves words and logical values', () => {
  const book = worked({ A1: '=TEXT("abc","")', A2: '=TEXT("12","")', A3: '=TEXT(TRUE,"")', A4: '=TEXT("2024-01-05","")' })
  expect(book.values('A1', 'A2', 'A3', 'A4')).toEqual(['abc', '', 'TRUE', ''])
})
