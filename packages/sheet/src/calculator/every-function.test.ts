import { matrixExamples } from './matrix-examples.data.ts'
import { seriesExamples } from './series-examples.data.ts'
import { pairedExamples } from './paired-examples.data.ts'
import { integerExamples } from './integer-examples.data.ts'
import { circularExamples } from './circular-examples.data.ts'
import { hyperbolicExamples } from './hyperbolic-examples.data.ts'
import { angleExamples } from './angle-examples.data.ts'
import { roundingExamples } from './rounding-examples.data.ts'
import { productExamples } from './product-examples.data.ts'
import { selectionExamples } from './selection-examples.data.ts'
import { unicodeExamples } from './unicode-examples.data.ts'
import { financeExamples } from './finance-examples.data.ts'
import { describe, expect, it } from 'vitest'
import { datesCases } from './dates-cases.data.ts'
import { datesPublishedCases } from './dates-published-cases.data.ts'
import { everydayCases } from './everyday-cases.data.ts'
import { excelCases } from './excel-cases.data.ts'
import { financeCases } from './finance-cases.data.ts'
import { financeDocumentedCases } from './finance-documented-cases.data.ts'
import { financePublishedCases } from './finance-published-cases.data.ts'
import { informationCases } from './information-cases.data.ts'
import { logicCases } from './logic-cases.data.ts'
import { lookupCases } from './lookup-cases.data.ts'
import { mathsCases } from './maths-cases.data.ts'
import { statisticsCases } from './statistics-cases.data.ts'
import { statisticsPublishedCases } from './statistics-published-cases.data.ts'
import { textCases } from './text-cases.data.ts'
import { functionCells } from './function-cells.data.ts'
import { publishedCases } from './published-cases.data.ts'
import { worked } from './worked-workbook.ts'

const rounded = (value: string | number | boolean | null) => typeof value === 'number' ? Number(value.toPrecision(12)) : value
const result = (formula: string, kind: 'plain' | 'dynamic') => rounded(worked({ ...functionCells, Z400: { formula, kind } }).value('Z400'))
describe('functions against answers from outside', () => {
  for (const table of [logicCases, lookupCases, textCases, informationCases, mathsCases, datesCases, statisticsCases, financeExamples, financeCases, everydayCases]) for (const [name, list] of Object.entries(table)) it(`N05 works out ${name} in a file as LibreOffice does`, () => {
    expect(list.map(([formula]) => [formula, result(formula, 'plain')])).toEqual(list.map(([formula, answer]) => [formula, rounded(answer)]))
  })
  for (const table of [publishedCases, datesPublishedCases, statisticsPublishedCases, financePublishedCases, financeDocumentedCases]) for (const [name, list] of Object.entries(table)) it(`N05 works out ${name} as Excel does`, () => {
    expect(list.map(([formula]) => [formula, result(formula, 'dynamic')])).toEqual(list.map(([formula, answer]) => [formula, rounded(answer)]))
  })
  for (const [name, list] of Object.entries(excelCases)) it(`N05 works out ${name} as Excel did in the workbook that a person saved`, () => {
    expect(list.map(([formula]) => [formula, result(formula, 'plain')])).toEqual(list.map(([formula, answer]) => [formula, rounded(answer)]))
  })
  it('N05 TYPE intersects plain ranges at the formula cell but keeps arrays in dynamic formulas', () => {
    expect(result('TYPE(S1:S3)', 'dynamic')).toBe(64)
    expect(worked({ ...functionCells, Z2: { formula: 'TYPE(S1:S3)', kind: 'plain' } }).value('Z2')).toBe(1)
  })
  it('N05 finds the return on two cash flows even when the loss is almost total', () => {
    expect(result('IRR({-100,1})', 'dynamic')).toBe(-0.99)
  })
  it('N05 uses the actual final coupon period for a single payment on actual/360 and actual/365 bonds', () => {
    expect(result('YIELD(DATE(2019,4,17),DATE(2019,6,31),0.0612,84.18,95,2,2)', 'dynamic')).toBeCloseTo(0.678645411738193, 10)
    expect(result('YIELD(DATE(2017,11,25),DATE(2017,12,28),0.0542,102.05,100,4,3)', 'dynamic')).toBeCloseTo(-0.16705388603940127, 10)
  })
  it('N05 finds the true rate, or none, where XIRR of Excel gives almost 0 as the answer', () => {
    expect(['ROUND(XIRR({0,-100,110},{40000,40100,40465}),6)', 'XIRR({-100,90,-200},{40000,40100,40465})'].map((formula) => result(formula, 'dynamic'))).toEqual([0.1, '#NUM!'])
  })
})

it('N05 compares Unicode scalars with a Calc workbook [cap:FN-UNICHAR]', () => {
  for (const [formula, value] of unicodeExamples.UNICHAR) expect(result(formula, 'plain')).toBe(value)
})

it('N05 compares the leading code point with a Calc workbook [cap:FN-UNICODE]', () => {
  for (const [formula, value] of unicodeExamples.UNICODE) expect(result(formula, 'plain')).toBe(value)
})

it('N05 checks COMBIN against independent integer counts [cap:FN-COMBIN]', () => {
  for (const [formula, integerCount, excel = integerCount] of selectionExamples.COMBIN) expect(worked({ Z400: { formula, kind: 'plain' } }).value('Z400'), formula).toBe(excel)
})

it('N05 checks COMBINA against independent integer counts [cap:FN-COMBINA]', () => {
  for (const [formula, integerCount, excel = integerCount] of selectionExamples.COMBINA) expect(worked({ Z400: { formula, kind: 'plain' } }).value('Z400'), formula).toBe(excel)
})

it('N05 checks FACT against independent integer products [cap:FN-FACT]', () => {
  for (const [formula, integerCount, excel = integerCount] of productExamples.FACT) expect(worked({ Z400: { formula, kind: 'plain' } }).value('Z400'), formula).toBe(excel)
})

it('N05 checks FACTDOUBLE against independent integer products [cap:FN-FACTDOUBLE]', () => {
  for (const [formula, integerCount, excel = integerCount] of productExamples.FACTDOUBLE) expect(worked({ Z400: { formula, kind: 'plain' } }).value('Z400'), formula).toBe(excel)
})

it('N05 checks PERMUT against independent integer products [cap:FN-PERMUT]', () => {
  for (const [formula, integerCount, excel = integerCount] of productExamples.PERMUT) expect(worked({ Z400: { formula, kind: 'plain' } }).value('Z400'), formula).toBe(excel)
})

it('N05 checks PERMUTATIONA against independent integer products [cap:FN-PERMUTATIONA]', () => {
  for (const [formula, integerCount, excel = integerCount] of productExamples.PERMUTATIONA) expect(worked({ Z400: { formula, kind: 'plain' } }).value('Z400'), formula).toBe(excel)
})

it('N05 compares EVEN against independent numeric examples [cap:FN-EVEN]', () => {
  for (const [formula, answer] of roundingExamples['EVEN']) expect(worked({ Z400: { formula, kind: 'plain' } }).value('Z400'), formula).toBe(answer)
})

it('N05 compares ODD against independent numeric examples [cap:FN-ODD]', () => {
  for (const [formula, answer] of roundingExamples['ODD']) expect(worked({ Z400: { formula, kind: 'plain' } }).value('Z400'), formula).toBe(answer)
})

it('N05 compares CEILING.PRECISE against independent numeric examples [cap:FN-CEILING_PRECISE]', () => {
  for (const [formula, answer] of roundingExamples['CEILING.PRECISE']) expect(worked({ Z400: { formula, kind: 'plain' } }).value('Z400'), formula).toBe(answer)
})

it('N05 compares ISO.CEILING against independent numeric examples [cap:FN-ISO_CEILING]', () => {
  for (const [formula, answer] of roundingExamples['ISO.CEILING']) expect(worked({ Z400: { formula, kind: 'plain' } }).value('Z400'), formula).toBe(answer)
})

it('N05 compares FLOOR.PRECISE against independent numeric examples [cap:FN-FLOOR_PRECISE]', () => {
  for (const [formula, answer] of roundingExamples['FLOOR.PRECISE']) expect(worked({ Z400: { formula, kind: 'plain' } }).value('Z400'), formula).toBe(answer)
})

it('N05 compares DEGREES against independent numeric examples [cap:FN-DEGREES]', () => {
  for (const [formula, answer] of roundingExamples['DEGREES']) expect(result(formula, 'plain'), formula).toBe(rounded(answer))
})

it('N05 compares RADIANS against independent numeric examples [cap:FN-RADIANS]', () => {
  for (const [formula, answer] of roundingExamples['RADIANS']) expect(result(formula, 'plain'), formula).toBe(rounded(answer))
})

it('N05 compares SQRTPI against independent numeric examples [cap:FN-SQRTPI]', () => {
  for (const [formula, answer] of roundingExamples['SQRTPI']) expect(result(formula, 'plain'), formula).toBe(rounded(answer))
})

it('N05 compares ACOS with independent radian values [cap:FN-ACOS]', () => {
  for (const [formula, answer] of angleExamples.ACOS) expect(result(formula, 'plain'), formula).toBe(rounded(answer))
})

it('N05 compares ASIN with independent radian values [cap:FN-ASIN]', () => {
  for (const [formula, answer] of angleExamples.ASIN) expect(result(formula, 'plain'), formula).toBe(rounded(answer))
})

it('N05 compares ACOT with independent radian values [cap:FN-ACOT]', () => {
  for (const [formula, answer] of angleExamples.ACOT) expect(result(formula, 'plain'), formula).toBe(rounded(answer))
})

it('N05 compares ATAN with independent radian values [cap:FN-ATAN]', () => {
  for (const [formula, answer] of angleExamples.ATAN) expect(result(formula, 'plain'), formula).toBe(rounded(answer))
})

it('N05 compares ATAN2 with independent radian values [cap:FN-ATAN2]', () => {
  for (const [formula, answer] of angleExamples.ATAN2) expect(result(formula, 'plain'), formula).toBe(rounded(answer))
})

it('N05 checks SINH against independent hyperbolic values [cap:FN-SINH]', () => {
  for (const [formula, answer] of hyperbolicExamples.SINH) expect(result(formula, 'plain'), formula).toBe(rounded(answer))
})

it('N05 checks COSH against independent hyperbolic values [cap:FN-COSH]', () => {
  for (const [formula, answer] of hyperbolicExamples.COSH) expect(result(formula, 'plain'), formula).toBe(rounded(answer))
})

it('N05 checks TANH against independent hyperbolic values [cap:FN-TANH]', () => {
  for (const [formula, answer] of hyperbolicExamples.TANH) expect(result(formula, 'plain'), formula).toBe(rounded(answer))
})

it('N05 checks COTH against independent hyperbolic values [cap:FN-COTH]', () => {
  for (const [formula, answer] of hyperbolicExamples.COTH) expect(result(formula, 'plain'), formula).toBe(rounded(answer))
})

it('N05 checks CSCH against independent hyperbolic values [cap:FN-CSCH]', () => {
  for (const [formula, answer] of hyperbolicExamples.CSCH) expect(result(formula, 'plain'), formula).toBe(rounded(answer))
})

it('N05 checks SECH against independent hyperbolic values [cap:FN-SECH]', () => {
  for (const [formula, answer] of hyperbolicExamples.SECH) expect(result(formula, 'plain'), formula).toBe(rounded(answer))
})

it('N05 checks ASINH against independent hyperbolic values [cap:FN-ASINH]', () => {
  for (const [formula, answer] of hyperbolicExamples.ASINH) expect(result(formula, 'plain'), formula).toBe(rounded(answer))
})

it('N05 checks ACOSH against independent hyperbolic values [cap:FN-ACOSH]', () => {
  for (const [formula, answer] of hyperbolicExamples.ACOSH) expect(result(formula, 'plain'), formula).toBe(rounded(answer))
})

it('N05 checks ATANH against independent hyperbolic values [cap:FN-ATANH]', () => {
  for (const [formula, answer] of hyperbolicExamples.ATANH) expect(result(formula, 'plain'), formula).toBe(rounded(answer))
})

it('N05 checks ACOTH against independent hyperbolic values [cap:FN-ACOTH]', () => {
  for (const [formula, answer] of hyperbolicExamples.ACOTH) expect(result(formula, 'plain'), formula).toBe(rounded(answer))
})

it('N05 compares SIN at axes and large radian arguments [cap:FN-SIN]', () => {
  for (const [formula, answer] of circularExamples.SIN) expect(result(formula, 'plain'), formula).toBe(rounded(answer))
})

it('N05 compares COS at axes and large radian arguments [cap:FN-COS]', () => {
  for (const [formula, answer] of circularExamples.COS) expect(result(formula, 'plain'), formula).toBe(rounded(answer))
})

it('N05 compares TAN at axes and large radian arguments [cap:FN-TAN]', () => {
  for (const [formula, answer] of circularExamples.TAN) expect(result(formula, 'plain'), formula).toBe(rounded(answer))
})

it('N05 compares COT at axes and large radian arguments [cap:FN-COT]', () => {
  for (const [formula, answer] of circularExamples.COT) expect(result(formula, 'plain'), formula).toBe(rounded(answer))
})

it('N05 compares CSC at axes and large radian arguments [cap:FN-CSC]', () => {
  for (const [formula, answer] of circularExamples.CSC) expect(result(formula, 'plain'), formula).toBe(rounded(answer))
})

it('N05 compares SEC at axes and large radian arguments [cap:FN-SEC]', () => {
  for (const [formula, answer] of circularExamples.SEC) expect(result(formula, 'plain'), formula).toBe(rounded(answer))
})

it('N05 compares GCD with exact integer reference calculations [cap:FN-GCD]', () => {
  for (const [formula, answer] of integerExamples.GCD) expect(result(formula, 'plain'), formula).toBe(rounded(answer))
})

it('N05 compares LCM with exact integer reference calculations [cap:FN-LCM]', () => {
  for (const [formula, answer] of integerExamples.LCM) expect(result(formula, 'plain'), formula).toBe(rounded(answer))
})

it('N05 compares MULTINOMIAL with exact integer reference calculations [cap:FN-MULTINOMIAL]', () => {
  for (const [formula, answer] of integerExamples.MULTINOMIAL) expect(result(formula, 'plain'), formula).toBe(rounded(answer))
})

it('N05 compares SUMX2MY2 with independent sums of corresponding entries [cap:FN-SUMX2MY2]', () => {
  for (const [formula, answer] of pairedExamples.SUMX2MY2) expect(result(formula, 'plain'), formula).toBe(rounded(answer))
})

it('N05 compares SUMX2PY2 with independent sums of corresponding entries [cap:FN-SUMX2PY2]', () => {
  for (const [formula, answer] of pairedExamples.SUMX2PY2) expect(result(formula, 'plain'), formula).toBe(rounded(answer))
})

it('N05 compares SUMXMY2 with independent sums of corresponding entries [cap:FN-SUMXMY2]', () => {
  for (const [formula, answer] of pairedExamples.SUMXMY2) expect(result(formula, 'plain'), formula).toBe(rounded(answer))
})

it('N05 compares SERIESSUM with independent decimal power sums [cap:FN-SERIESSUM]', () => {
  for (const [formula, answer] of seriesExamples.SERIESSUM) expect(result(formula, 'plain'), formula).toBe(rounded(answer))
})

it('N05 compares MDETERM with independent matrix results [cap:FN-MDETERM]', () => {
  for (const [formula, answer] of matrixExamples.MDETERM) expect(result(formula, 'plain'), formula).toBe(rounded(answer))
})

it('N05 compares MUNIT with independent matrix results [cap:FN-MUNIT]', () => {
  for (const [formula, answer] of matrixExamples.MUNIT) expect(result(formula, 'plain'), formula).toBe(rounded(answer))
})
