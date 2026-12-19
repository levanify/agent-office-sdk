import { expect, it } from 'vitest'
import { worked } from './worked-workbook.ts'

it('N05 uses fifteen significant digits for parity but the actual dividend for the remainder and quotient', () => {
  const book = worked({ A1: 8.7, A2: 1.15, B1: '=A1*100', B2: '=A2*100', C1: '=ISEVEN(B1)', C2: '=ISEVEN(B2)', D1: '=ISODD(B1)', E1: '=QUOTIENT(B1,-0.1)', E2: '=QUOTIENT(B1,0.05)', F1: '=MOD(B1,3)', F2: '=MOD(B2,1)', F3: '=MOD(99999,0.05)', F4: '=MOD(1000,-0.1)' })
  expect(book.values('C1', 'C2', 'D1')).toEqual([true, false, false])
  expect(book.values('E1', 'E2')).toEqual([-8699, 17399])
  expect(book.values('F1', 'F2', 'F3', 'F4')).toEqual([2.9999999999998863, 0.9999999999999858, 0.04999999999444894, -5.551115123125783e-14])
})
it('N05 caps overlarge days at 32767 and rounds fractional working days down', () => {
  const book = worked({ A1: '=DATE(2000,1,32768)', A2: '=DATE(2000,1,1)+32766', A3: '=DATE(2000,1,100000)', B1: '=WORKDAY(44197,-1.9)', B2: '=WORKDAY(44197,1.9)', B3: '=WORKDAY.INTL(44197,-1.1,1)' })
  expect(book.values('A1', 'A2', 'A3', 'B1', 'B2', 'B3')).toEqual([69292, 69292, 69292, 44195, 44200, 44195])
})
it('N05 resolves signed R1C1 offsets and rejects invalid modes before formatting', () => {
  const book = worked({ A1: '=ADDRESS(-1,26,4,FALSE,"Net income")', A2: '=ADDRESS(1048576,26,3,FALSE)', A3: '=ADDRESS(1,16384,0,FALSE)', A4: '=ADDRESS(0,0,0,0)', A5: '=ADDRESS(0,0,4,FALSE)', A6: '=ADDRESS(0,-1,4,FALSE)' })
  expect(book.values('A1', 'A2', 'A3', 'A4', 'A5', 'A6')).toEqual(["'Net income'!R[-1]C[26]", '#VALUE!', '#VALUE!', '#VALUE!', 'RC', 'RC[-1]'])
})
it('N05 an empty TEXT pattern suppresses numbers but preserves words and logical values', () => {
  const book = worked({ A1: '=TEXT("abc","")', A2: '=TEXT("12","")', A3: '=TEXT(TRUE,"")', A4: '=TEXT("2024-01-05","")' })
  expect(book.values('A1', 'A2', 'A3', 'A4')).toEqual(['abc', '', 'TRUE', ''])
})

it('N05 ignores nonlogical words when there is a logical value and still propagates errors', () => {
  const book = worked({ A1: '=AND("x",1)', A2: '=OR(FALSE,"x")', A3: '=XOR("true","x",1)', A4: '=OR("x",NA())', A5: '=AND("x")', A6: '=OR(0,"1")' })
  expect(book.values('A1', 'A2', 'A3', 'A4', 'A5', 'A6')).toEqual([true, false, false, '#N/A', '#VALUE!', false])
})
it('N05 checks the unrounded lower bound of a rank or quartile', () => {
  const book = worked({ A1: 3, A2: 5, A3: 9, B1: '=AGGREGATE(14,6,A1:A3,0.9)', B2: '=AGGREGATE(15,4,A1:A3,0.5)', B3: '=AGGREGATE(14,6,A1:A3,1.2)', C1: '=QUARTILE(A1:A3,-0.1)', C2: '=QUARTILE.INC(A1:A3,-0.1)' })
  expect(book.values('B1', 'B2', 'B3', 'C1', 'C2')).toEqual(['#NUM!', '#NUM!', 5, '#NUM!', '#NUM!'])
})
it('N05 reports missing samples for a harmonic mean and excludes words from modes', () => {
  const book = worked({ A1: '=HARMEAN(D5:D9)', A2: '=MODE(1,2,"3",TRUE)', A3: '=MODE(1,"x")', A4: '=MODE(2,2,"x")' })
  expect(book.values('A1', 'A2', 'A3', 'A4')).toEqual(['#N/A', '#N/A', '#N/A', 2])
})

it('N05 returns the lookup failure before considering an impossible result row or column', () => {
  const book = worked({ A1: 1, A2: 2, B1: 3, B2: 4, C1: '=HLOOKUP(5,A1:B2,8,FALSE)', C2: '=HLOOKUP(0,A1:B2,-1,TRUE)', C3: '=VLOOKUP(5,A1:B2,8,FALSE)', C4: '=HLOOKUP(1,A1:B2,8,FALSE)' })
  expect(book.values('C1', 'C2', 'C3', 'C4')).toEqual(['#N/A', '#N/A', '#N/A', '#REF!'])
})
it('N05 distinguishes a missing INDEX column from an explicit whole row or array', () => {
  const book = worked({ A1: 1, A2: 3, B1: 2, B2: 4, C1: '=SUM(INDEX(A1:B2,2))', C2: '=SUM(INDEX(A1:B2,2,))', C3: '=SUM(INDEX(A1:B2,2,0))', C4: '=SUM(INDEX({1,2;3,4},2))' })
  expect(book.values('C1', 'C2', 'C3', 'C4')).toEqual(['#REF!', 7, 7, 7])
})
it('N05 approximate matching orders numbers, text, logical values and blanks with stable tie direction', () => {
  const book = worked({ A1: 1, A2: 9, A5: 4, B1: 'ant', B2: 'lark', C1: '=XLOOKUP("4",A1:A2,B1:B2,,-1)', C2: '=XMATCH("a",A1:A5,1)', C3: '=XMATCH("a",A1:A5,1,-1)', C4: '=XMATCH(D1,A1:A2,-1)', C5: '=XMATCH(TRUE,A1:A5,-1)', C6: '=XMATCH(2,B1:B2,1)', C7: '=XMATCH("4",A1:A5,0)' })
  expect(book.values('C1', 'C2', 'C3', 'C4', 'C5', 'C6', 'C7')).toEqual(['lark', 3, 4, 2, 2, 1, '#N/A'])
})

it('N05 TEXT removes an automatic minus after rounding to zero but keeps an explicit negative pattern', () => {
  const book = worked({ A1: '=TEXT(-1,"#,##0.0,")', A2: '=TEXT(-0.004,"$0.00")', A3: '=TEXT(-0.01,"0.0;(0.0)")', A4: '=DOLLAR(-0.004)', A5: '=TEXT(1/3,"@")', A6: '=TEXT(1E-9,"@")' })
  expect(book.values('A1', 'A2', 'A3', 'A4', 'A5', 'A6')).toEqual(['0.0', '$0.00', '(0.0)', '($0.00)', '0.333333333', '0.000000001'])
})
it('N05 converts currency, accounting negatives and dates with the default separators', () => {
  const book = worked({ A1: '=NUMBERVALUE("$5")', A2: '=NUMBERVALUE("(3)")', A3: '=NUMBERVALUE("1/2/2024")', A4: '=NUMBERVALUE("2.500,27",",",".")' })
  expect(book.values('A1', 'A2', 'A3', 'A4')).toEqual([5, -3, 45293, 2500.27])
})
it('N05 fits up to twenty characters before converting a numeric argument to exponential notation', () => {
  const book = worked({ A1: '=CONCATENATE(1E19)', A2: '=CONCATENATE(1E20)', A3: '=CONCATENATE(1E-18)', A4: '=CONCATENATE(1E-19)', A5: '=CONCATENATE(1.23456789012345E-8)' })
  expect(book.values('A1', 'A2', 'A3', 'A4', 'A5')).toEqual(['10000000000000000000', '1E+20', '0.000000000000000001', '1E-19', '1.23456789012345E-08'])
})
it('N05 checks empty inputs, the last search position and external workbook qualifiers', () => {
  const book = worked({ A1: '=SEARCH("",D1)', A2: '=SEARCH("","a",2)', A3: '=SEARCH("","a")', A4: '=PERCENTRANK(D5:D8,3)', A5: '=ADDRESS(2,3,1,FALSE,"[Book1]Sheet1")', A6: '=ADDRESS(2,3,1,FALSE,"[Book 1]Sheet1")' })
  expect(book.values('A1', 'A2', 'A3', 'A4', 'A5', 'A6')).toEqual(['#VALUE!', '#VALUE!', 1, '#N/A', '[Book1]Sheet1!R2C3', "'[Book 1]Sheet1'!R2C3"])
})

it('N05 reports zero residual error for exact linear data without discarding a small real deviation', () => {
  const book = worked({ A1: 1, A2: 4, A3: 7, A4: 10, A5: 13, A6: 16, B1: 0, B2: 1.5, B3: 3, B4: 4.5, B5: 6, B6: 7.5, C1: '=INDEX(LINEST(A1:A6,B1:B6,TRUE,TRUE),2,2)', C2: '=INDEX(LINEST(A1:A6,B1:B6,TRUE,TRUE),3,2)', C3: '=INDEX(LINEST(A1:A6,B1:B6,TRUE,TRUE),4,1)' })
  expect(book.values('C1', 'C2', 'C3')).toEqual([0, 0, '#NUM!'])
  book.type({ A4: 10.000000000001 })
  expect(book.value('C2')).toBeGreaterThan(0)
})
it('N05 distinguishes a zero depreciation factor from an omitted last argument', () => {
  const book = worked({ A1: '=VDB(2400,300,10,0,1,,TRUE)', A2: '=VDB(2400,300,10,0,1)', A3: '=VDB(2400,300,10,0,1,0,TRUE)' })
  expect(book.values('A1', 'A2', 'A3')).toEqual([0, 480, 0])
})
it('N05 deducts the whole elapsed lifetime when switching between declining and straight line depreciation', () => {
  const book = worked({ A1: '=VDB(90000,300,10,2.9,5.4,1.5)', A2: '=VDB(90000,300,10,2.9,10,1.5)', A3: '=VDB(90000,300,10,0,2.9,1.5)' })
  expect(book.value('A1')).toBeCloseTo(20119.689959016396, 8)
  expect(book.value('A2')).toBeCloseTo(55946.625, 8)
  expect(book.value('A3')).toBeCloseTo(33753.375, 8)
})
