import { expect, it } from 'vitest'
import { resultOfFormula, worked } from './worked-workbook.ts'

const rounded = (value: unknown) => (typeof value === 'number' ? value.toPrecision(12) : value)

it('N05 keeps the absolute temperature origin through prefixes and unit aliases [cap:SH-43] [cap:FN-CONVERT]', () => {
  for (const date1904 of [false, true]) {
    const book = worked(
      {
        A1: 1e-20,
        B1: '=CONVERT(A1,"K","mK")',
        B2: '=CONVERT(A1,"mK","kel")',
        B3: '=CONVERT(A1,"fah","F")',
        B4: '=CONVERT(A1,"Rank","K")',
        B5: '=CONVERT(B1,"mK","Rank")',
        C1: '=CONVERT(32,"F","C")',
        C2: '=CONVERT(0,"C","mK")',
        C3: '=CONVERT(1,"Kg","g")',
        C4: '=CONVERT(A1,"K","m")',
        C5: '=CONVERT(1,"K","Kel")',
      },
      { calculation: { date1904 } },
    )
    for (const value of [1e-20, 0, 273.15, 1e40]) {
      book.type({ A1: value })
      expect(book.values('B1', 'B2', 'B3', 'B4', 'B5').map(rounded)).toEqual(
        [value * 1000, value / 1000, value, (value * 5) / 9, (value * 9) / 5].map(rounded),
      )
      expect(book.values('C1', 'C2', 'C3', 'C4', 'C5').map(rounded)).toEqual(
        [0, 273150, '#N/A', '#N/A', '#N/A'].map(rounded),
      )
    }
  }
})

it('N05 keeps finite real and imaginary quotients when intermediate sums overflow [cap:SH-43] [cap:FN-IMDIV]', () => {
  for (const date1904 of [false, true]) {
    const book = worked(
      {
        A1: '1E308+1E308j',
        B1: '=IMDIV(A1,"1+j")',
        B2: '=IMDIV(A1,"1-j")',
        B3: '=IMDIV("1E308","0.5+0.5j")',
        C1: '=IMDIV(A1,"0")',
        C2: '=IMDIV(A1,"1+i")',
        C3: '=IMDIV(A1,"0.1j")',
      },
      { calculation: { date1904 } },
    )
    expect(book.values('B1', 'B2', 'B3')).toEqual(['1E+308', '1E+308j', '1E+308-1E+308j'])
    expect(book.values('C1', 'C2', 'C3')).toEqual(['#NUM!', '#NUM!', '#NUM!'])
    book.type({ A1: '1E-300+1E-300j' })
    expect(book.values('B1', 'B2')).toEqual(['1E-300', '1E-300j'])
  }
})

it('N05 cancels reciprocal factors in complex products across both scale limits [cap:SH-43] [cap:FN-IMPRODUCT]', () => {
  for (const date1904 of [false, true]) {
    const book = worked(
      {
        A1: '1E200+1E200i',
        A2: '1E200',
        A3: 1e-200,
        B1: '=IMPRODUCT(A1:A3)',
        B2: '=IMPRODUCT(A1,A2,A3)',
        B3: '=IMPRODUCT(A1,A2)',
        B4: '=IMPRODUCT(A1,A2,0)',
        B5: '=IMPRODUCT(A1,A2,"j")',
      },
      { calculation: { date1904 } },
    )
    expect(book.values('B1', 'B2', 'B3', 'B4', 'B5')).toEqual([
      '1E+200+1E+200i',
      '1E+200+1E+200i',
      '#NUM!',
      '0',
      '#VALUE!',
    ])
    book.type({ A1: '1E-200-1E-200i', A2: '1E-200', A3: 1e200 })
    expect(book.values('B1', 'B2', 'B3', 'B4', 'B5')).toEqual(['1E-200-1E-200i', '1E-200-1E-200i', '0', '0', '#VALUE!'])
    book.type({ A1: '3+4i', A2: '3-4i', A3: 2 })
    expect(book.values('B1', 'B2', 'B3', 'B4', 'B5')).toEqual(['50', '50', '25', '0', '#VALUE!'])
  }
})

function components(formula: string, expected: readonly [number, number]) {
  for (const date1904 of [false, true]) {
    const book = worked(
      { A1: '1.4E308+1.4E308j', B1: '=' + formula, C1: '=IMREAL(B1)', C2: '=IMAGINARY(B1)', C3: '=IMABS(A1)' },
      { calculation: { date1904 } },
    )
    expect(book.values('C1', 'C2').map(rounded)).toEqual(expected.map(rounded))
    expect(book.value('B1')).toMatch(/j$/)
    expect(book.value('C3')).toBe('#NUM!')
    book.type({ A1: '1.4E308-1.4E308j' })
    expect(book.values('C1', 'C2').map(rounded)).toEqual([expected[0], -expected[1]].map(rounded))
    book.type({ A1: 'bad' })
    expect(book.value('B1')).toBe('#NUM!')
  }
}

it('N05 takes the principal root above the representable modulus [cap:SH-43] [cap:FN-IMSQRT]', () => {
  expect(resultOfFormula('IMSQRT("-4")')).toBe('1.22464679914735E-16+2i')
  components('IMSQRT(A1)', [1.299980574339927e154, 5.384695847131633e153])
})

it('N05 takes principal fractional powers above the representable modulus [cap:SH-43] [cap:FN-IMPOWER]', () => {
  expect(resultOfFormula('IMPOWER(0,-0.5)')).toBe('#NUM!')
  components('IMPOWER(A1,0.5)', [1.299980574339927e154, 5.384695847131633e153])
  components('IMPOWER(A1,-0.5)', [6.5658934251896085e-155, -2.7196821058098706e-155])
})

it('N05 takes the natural logarithm above the representable modulus [cap:SH-43] [cap:FN-IMLN]', () => {
  expect(resultOfFormula('IMLN(0)')).toBe('#NUM!')
  components('IMLN(A1)', [709.8792544690673, 0.7853981633974483])
})

it('N05 takes a base three logarithm above the representable modulus [cap:SH-43] [cap:FN-IMLOG]', () => {
  expect(resultOfFormula('IMLOG(2,1)')).toBe('#DIV/0!')
  components('IMLOG(A1,3)', [646.1599435863596, 0.7149002168450318])
})

it('N05 takes a binary logarithm above the representable modulus [cap:SH-43] [cap:FN-IMLOG2]', () => {
  expect(resultOfFormula('IMLOG2(0)')).toBe('#NUM!')
  components('IMLOG2(A1)', [1024.139280052478, 1.1330900354567985])
})

it('N05 takes a decimal logarithm above the representable modulus [cap:SH-43] [cap:FN-IMLOG10]', () => {
  expect(resultOfFormula('IMLOG10(0)')).toBe('#NUM!')
  components('IMLOG10(A1)', [308.29664303351024, 0.34109408846046035])
})
