import { expect, it } from 'vitest'
import { resultOfFormula } from './worked-workbook.ts'

type Answers = readonly (readonly [formula: string, answer: string | number])[]
const monthEnds: Answers = [
  ['EOMONTH(0,0)', 31],
  ['EOMONTH(0,1)', 59],
  ['EOMONTH(1,0)', 31],
  ['EOMONTH(1,1)', 59],
  ['EOMONTH(31,1)', 59],
  ['EOMONTH(32,0)', 59],
  ['EOMONTH(59,0)', 59],
  ['EOMONTH(60,0)', 59],
  ['EOMONTH(61,-1)', 59],
  ['EOMONTH(61,0)', 91],
  ['EOMONTH(366,-10)', 59],
  ['EOMONTH(366,-11)', 31],
  ['EDATE(A9,1)', 31],
  ['EDATE(0,2)', 60],
  ['EDATE(1,1)', 32],
  ['EDATE(29,1)', 59],
  ['EDATE(30,1)', 59],
  ['EDATE(31,1)', 59],
  ['EDATE(60,0)', 59],
  ['EDATE(60,1)', 89],
  ['EDATE(60,12)', 425],
  ['EDATE(91,-1)', 59],
  ['EDATE(90,-1)', 59],
  ['EDATE(89,-1)', 59],
]
const mixedUnits: Answers = [
  ['IMSUM("i","j")', '#VALUE!'],
  ['IMSUB("i","j")', '#NUM!'],
  ['IMPRODUCT("i","j")', '#VALUE!'],
  ['IMDIV("i","j")', '#NUM!'],
  ['IMSUM("1+i","2+j","x")', '#VALUE!'],
  ['IMSUM("x","1+i")', '#NUM!'],
]
const complexNumbers: Answers = [
  ['IMPOWER("i",2)', '-1+1.22464679914735E-16i'],
  ['IMPOWER("i",3)', '-1.83697019872103E-16-i'],
  ['IMPOWER("i",4)', '1-2.44929359829471E-16i'],
  ['IMPOWER("i",0)', '1'],
  ['IMPOWER("i",1)', '6.12323399573677E-17+i'],
  ['IMPOWER("-2",2)', '4-9.79717439317883E-16i'],
  ['IMPOWER("-2",3)', '-8+2.93915231795365E-15i'],
  ['IMPOWER(-2,2)', '4-9.79717439317883E-16i'],
  ['IMPOWER("2",3)', '8'],
  ['IMPOWER("2+3i",3)', '-46+9.00000000000001i'],
  ['IMPOWER("2+3i",2)', '-5+12i'],
  ['IMPOWER("1+j",3)', '-2+2j'],
  ['IMPOWER("1+i",-2)', '3.06161699786838E-17-0.5i'],
  ['IMPOWER("3-4i",0.5)', '2-i'],
  ['IMPOWER("2",-3)', '0.125'],
  ['IMPOWER("1.5+2.5i",7)', '1071.1875+1434.6875i'],
  ['IMPOWER("-4",0.5)', '1.22464679914735E-16+2i'],
  ['IMSQRT("-4")', '1.22464679914735E-16+2i'],
  ['IMSQRT("-9")', '1.83697019872103E-16+3i'],
  ['IMSQRT(-2)', '8.65956056235493E-17+1.4142135623731i'],
  ['IMSQRT("4")', '2'],
  ['IMSQRT("i")', '0.707106781186548+0.707106781186547i'],
  ['IMSQRT("-i")', '0.707106781186548-0.707106781186547i'],
  ['IMSQRT("1+i")', '1.09868411346781+0.455089860562227i'],
  ['IMSQRT("3-4j")', '2-j'],
  ['IMSQRT("-3+4i")', '1+2i'],
  ['IMSQRT("-2+0.5i")', '0.175432056376294+1.42505312406395i'],
  ['IMSQRT("0.001-7i")', '1.87096232878011-1.87069506753888i'],
  ['IMLN("-1")', '3.14159265358979i'],
  ['IMLN("i")', '1.5707963267949i'],
  ['IMLOG10("-10")', '1+1.36437635384184i'],
  ['IMEXP("3.14159265358979i")', '-1+3.23108914886517E-15i'],
  ['IMSIN("3.14159265358979")', '3.23108914886517E-15'],
  ['IMCOS("1+i")', '0.833730025131149-0.988897705762865i'],
  ['IMPRODUCT("2+3i","4-5i","i")', '-2+23i'],
  ['IMDIV("1+2i","3-4i")', '-0.2+0.4i'],
  ['IMDIV("-238+240i","10+24i")', '5+12i'],
  ['IMPRODUCT("j","j")', '-1'],
]
const lastDigit = [
  ['1-i', 10, 9.79717439317884e-15, -32],
  ['0.1+0.2i', 2.5, -0.0220115537204322, 0.00863183046563553],
] as const
const edges: Answers = [
  ['SIN(134217728)', '#NUM!'],
  ['COS(134217728)', '#NUM!'],
  ['TAN(134217728)', '#NUM!'],
  ['COS(-134217728)', '#NUM!'],
  ['SIN(1E+100)', '#NUM!'],
  ['SUMPRODUCT(SIN(1E+9))', '#NUM!'],
  ['ROUND(SIN(134217727),12)', -0.955993328773],
  ['ROUND(SIN(134217727.9),12)', -0.824074010867],
  ['SERIESSUM(0,-1,1,1)', '#NUM!'],
  ['LET(a,1)', 1],
  ['LET(a,1,b,2)', 2],
  ['LET(a,1,b,2,a)', 1],
  ['LAMBDA(1)()', 1],
  ['LAMBDA(x,x)()', '#VALUE!'],
  ['IMPRODUCT("1E200+1E200i","1E200","j")', '#VALUE!'],
  ['IMPRODUCT("3+4i","3-4i","j")', '#VALUE!'],
]
const worked = (list: Answers) => list.map(([formula]) => [formula, resultOfFormula(formula)])
it('N05 ends February 1900 on day 59 when months are added, as Excel for Mac 16.118 does [cap:SH-43] [cap:FN-EOMONTH] [cap:FN-EDATE]', () => {
  expect(worked(monthEnds)).toEqual(monthEnds)
})
it('N05 gives the error of Excel for Mac 16.118 when i and j meet in one calculation [cap:SH-43] [cap:FN-IMSUM] [cap:FN-IMPRODUCT]', () => {
  expect(worked(mixedUnits)).toEqual(mixedUnits)
})
it('N05 stops angles, powers of zero, LET and LAMBDA where Excel for Mac 16.118 does [cap:SH-43] [cap:FN-SIN] [cap:FN-COS] [cap:FN-TAN] [cap:FN-SERIESSUM]', () => {
  expect(worked(edges)).toEqual(edges)
})
it('N05 keeps the remainder of Excel for Mac 16.118 in powers and roots of complex numbers [cap:SH-43] [cap:FN-IMPOWER] [cap:FN-IMSQRT]', () => {
  expect(worked(complexNumbers)).toEqual(complexNumbers)
})
it('N05 agrees with Excel to fourteen digits where the last one differs [cap:SH-43] [cap:FN-IMPOWER]', () => {
  for (const [value, by, real, imaginary] of lastDigit) {
    const near = (part: string, wanted: number) =>
      expect(Number(resultOfFormula(`${part}(IMPOWER("${value}",${by}))`)) / wanted).toBeCloseTo(1, 13)
    near('IMREAL', real)
    near('IMAGINARY', imaginary)
  }
})
