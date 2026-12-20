import { expect, it } from 'vitest'
import { complexExamples } from './complex-examples.data.ts'
import { resultOfFormula, worked } from './worked-workbook.ts'

function components(formula: string, real: number, imaginary: number): void {
  const [x, y] = worked({ A1: '=' + formula, B1: '=IMREAL(A1)', C1: '=IMAGINARY(A1)' }).values('B1', 'C1')
  expect(typeof x, formula).toBe('number')
  expect(typeof y, formula).toBe('number')
  expect(Math.abs(Number(x) - real), formula).toBeLessThanOrEqual(1e-12 * Math.max(1, Math.abs(real)))
  expect(Math.abs(Number(y) - imaginary), formula).toBeLessThanOrEqual(1e-12 * Math.max(1, Math.abs(imaginary)))
}

it('N05 takes a principal complex logarithm in a real base [cap:FN-IMLOG]', () => {
  for (const [formula, x, y] of complexExamples.IMLOG) {
    expect(resultOfFormula(formula), formula).toBeTypeOf('string')
    components(formula, x, y)
  }
  expect(resultOfFormula('IMLOG("1+j",2)')).toBe(resultOfFormula('IMLOG2("1+j")'))
  expect(resultOfFormula('IMLOG(100,10)')).toBe('2')
})

it('N05 computes complex hyperbolic tangents through large magnitudes [cap:FN-IMTANH]', () => {
  for (const [formula, x, y] of complexExamples.IMTANH) {
    expect(resultOfFormula(formula), formula).toBeTypeOf('string')
    components(formula, x, y)
  }
  expect(resultOfFormula('IMTANH("j")')).toMatch(/j$/)
})

it('N05 computes complex hyperbolic cotangents through large magnitudes [cap:FN-IMCOTH]', () => {
  for (const [formula, x, y] of complexExamples.IMCOTH) {
    expect(resultOfFormula(formula), formula).toBeTypeOf('string')
    components(formula, x, y)
  }
  expect(resultOfFormula('IMCOTH("-j")')).toMatch(/j$/)
})

it('N05 checks complex extension boundaries [cap:FN-IMLOG] [cap:FN-IMCOTH] [cap:FN-IMTANH]', () => {
  for (const name of ['IMTANH', 'IMCOTH', 'IMLOG']) {
    const tail = name === 'IMLOG' ? ',2' : ''
    const result = (value: string) => resultOfFormula(name + '(' + value + tail + ')')
    expect(result('NA()')).toBe('#N/A')
    expect(result('TRUE')).toBe('#VALUE!')
    expect(result('"3+4k"')).toBe('#NUM!')
    expect(result('1,2')).toBe('#VALUE!')
    expect(resultOfFormula(name + '()')).toBe('#VALUE!')
  }
  for (const formula of ['IMCOTH(0)', 'IMLOG(0,2)', 'IMLOG(2,-1)', 'IMLOG(2,0)']) expect(resultOfFormula(formula)).toBe('#NUM!')
  expect(resultOfFormula('IMLOG(2,1)')).toBe('#DIV/0!')
  expect(resultOfFormula('IMLOG(2)')).toBe('#VALUE!')
  expect(resultOfFormula('IMTANH(A1)')).toBe('0')
})

it('N12 recalculates complex extension spills after a singular input changes [cap:FN-IMLOG] [cap:FN-IMCOTH] [cap:FN-IMTANH]', () => {
  const cells = worked({ A1: 0, A2: 1, B1: '=IMLOG(A1:A2,2)', C1: '=IMTANH(A1:A2)', D1: '=IMCOTH(A1:A2)' })
  expect(cells.values('B1', 'C1', 'D1')).toEqual(['#NUM!', '0', '#NUM!'])
  cells.type({ A1: 1 })
  expect(cells.values('B1', 'C1', 'D1')).toEqual(cells.values('B2', 'C2', 'D2'))
})
