import { renderExamples } from './render-examples.data.ts'
import { tabsExamples } from './tabs-examples.data.ts'
import { summariesExamples } from './summaries-examples.data.ts'
import { recordsExamples } from './records-examples.data.ts'
import { intervalExamples } from './interval-examples.data.ts'
import { weightedExamples } from './weighted-examples.data.ts'
import { probExamples } from './prob-examples.data.ts'
import { ttestExamples } from './ttest-examples.data.ts'
import { tquantileExamples } from './tquantile-examples.data.ts'
import { tcurveExamples } from './tcurve-examples.data.ts'
import { ftestExamples } from './ftest-examples.data.ts'
import { fquantileExamples } from './fquantile-examples.data.ts'
import { fcurveExamples } from './fcurve-examples.data.ts'
import { hypergeoExamples } from './hypergeo-examples.data.ts'
import { failuresExamples } from './failures-examples.data.ts'
import { binomqExamples } from './binomq-examples.data.ts'
import { binomialExamples } from './binomial-examples.data.ts'
import { betaqExamples } from './betaq-examples.data.ts'
import { betaExamples } from './beta-examples.data.ts'
import { fitExamples } from './fit-examples.data.ts'
import { zscoreExamples } from './zscore-examples.data.ts'
import { momentsExamples } from './moments-examples.data.ts'
import { quantileExamples } from './quantile-examples.data.ts'
import { chiExamples } from './chi-examples.data.ts'
import { arrivalExamples } from './arrival-examples.data.ts'
import { gammaExamples } from './gamma-examples.data.ts'
import { modesExamples } from './modes-examples.data.ts'
import { bivariateExamples } from './bivariate-examples.data.ts'
import { rankExamples } from './rank-examples.data.ts'
import { lifetimeExamples } from './lifetime-examples.data.ts'
import { transformsExamples } from './transforms-examples.data.ts'
import { spreadExamples } from './spread-examples.data.ts'
import { normalExamples } from './normal-examples.data.ts'
import { gaussianExamples } from './gaussian-examples.data.ts'
import { complexExamples } from './complex-examples.data.ts'
import { thresholdExamples } from './threshold-examples.data.ts'
import { bankExamples } from './bank-examples.data.ts'
import { numeralExamples } from './numeral-examples.data.ts'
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
import { queryCasesFromSqlite, queryCells } from './query-cases.data.ts'
import { describe, expect, it } from 'vitest'
import { datesCases } from './dates-cases.data.ts'
import { datesPublishedCases } from './dates-published-cases.data.ts'
import { financeCases } from './finance-cases.data.ts'
import { informationCases } from './information-cases.data.ts'
import { logicCases } from './logic-cases.data.ts'
import { lookupCases } from './lookup-cases.data.ts'
import { mathsCases } from './maths-cases.data.ts'
import { statisticsCases } from './statistics-cases.data.ts'
import { textCases } from './text-cases.data.ts'
import { functionNames, functionNamed } from './function-list.ts'
import { recentExamples } from './recent-examples.data.ts'
import { publishedCases } from './published-cases.data.ts'
import { resultOfFormula } from './worked-workbook.ts'

const cells = {
  A1: 1,
  A2: 2,
  A3: 3,
  A4: 'x',
  A5: true,
  B1: 10,
  B2: 20,
  B3: 30,
  B4: '4',
  C1: 'ann',
  C2: 'Bob',
  C3: 'Cy',
}
type Case = readonly [formula: string, result: string | number | boolean]
const cases: { readonly [name: string]: readonly Case[] } = {
  BITAND: [['BITAND(3,5)', 1]],
  BITOR: [['BITOR(3,5)', 7]],
  BITXOR: [['BITXOR(3,5)', 6]],
  BITLSHIFT: [['BITLSHIFT(3,5)', 96]],
  BITRSHIFT: [['BITRSHIFT(3,5)', 0]],
  BIN2OCT: [['BIN2OCT("111")', '7']],
  BIN2HEX: [['BIN2HEX("111")', '7']],
  BIN2DEC: [['BIN2DEC("111")', 7]],
  OCT2BIN: [['OCT2BIN("7")', '111']],
  OCT2HEX: [['OCT2HEX("7")', '7']],
  OCT2DEC: [['OCT2DEC("7")', 7]],
  HEX2BIN: [['HEX2BIN("7")', '111']],
  HEX2OCT: [['HEX2OCT("7")', '7']],
  HEX2DEC: [['HEX2DEC("7")', 7]],
  DEC2BIN: [['DEC2BIN(7)', '111']],
  DEC2OCT: [['DEC2OCT(7)', '7']],
  DEC2HEX: [['DEC2HEX(7)', '7']],
  BASE: [['BASE(15,2,10)', '0000001111']],
  DECIMAL: [['DECIMAL("111",2)', 7]],
  TIMEVALUE: [
    ['TIMEVALUE("2:24 AM")', 0.1],
    ['TIMEVALUE("22-Aug-2011 6:35 AM")', 395 / 1440],
  ],
  ODDFPRICE: [['ODDFPRICE(DATE(2024,2,15),DATE(2024,10,15),DATE(2024,1,15),DATE(2024,4,15),0.06,0,100,2,0)', 104]],
  ODDFYIELD: [['ODDFYIELD(DATE(2024,2,15),DATE(2024,10,15),DATE(2024,1,15),DATE(2024,4,15),0.06,104,100,2,0)', 0]],
  GETPIVOTDATA: [
    ['GETPIVOTDATA("Sales",A1)', '#REF!'],
    ['GETPIVOTDATA("Amount",A1:B2,"Team","West")', '#REF!'],
  ],
  CONVERT: [
    ['CONVERT(36,"km/h","m/s")', 10],
    ['CONVERT(5,"m/s","km/hr")', 18],
    ['CONVERT(3,"km^2","m2")', 3000000],
    ['CONVERT(2,"m3","L")', 2000],
    ['CONVERT(1,"Mibyte","bit")', 8388608],
    ['CONVERT(212,"F","C")', 100],
    ['CONVERT(32,"F","C")', 0],
    ['CONVERT(1,"kg","g")', 1000],
    ['CONVERT(1,"Kg","g")', '#N/A'],
    ['CONVERT(10,"m","s")', '#N/A'],
    ['CONVERT(1,"ft","m")', 0.3048],
    ['CONVERT(1,"","s")', '#N/A'],
  ],
  COMPLEX: [
    ['COMPLEX(0,-1)', '-i'],
    ['COMPLEX(2,1,"j")', '2+j'],
    ['COMPLEX(0,0)', '0'],
    ['COMPLEX(3,2,"I")', '#VALUE!'],
  ],
  IMABS: [
    ['IMABS("3-4j")', 5],
    ['IMABS("1+2I")', '#NUM!'],
    ['IMABS("1+-i")', '#NUM!'],
  ],
  IMREAL: [
    ['IMREAL("-2.5e+2-3e-2i")', -250],
    ['IMREAL("i")', 0],
    ['IMREAL(42)', 42],
  ],
  IMAGINARY: [
    ['IMAGINARY("-j")', -1],
    ['IMAGINARY("3.5-2e-2j")', -0.02],
    ['IMAGINARY("4")', 0],
  ],
  IMCONJUGATE: [
    ['IMCONJUGATE("-2-3j")', '-2+3j'],
    ['IMCONJUGATE("i")', '-i'],
  ],
  IMSUM: [
    ['IMSUM("i","-i")', '0'],
    ['IMSUM("2+j",3,"-4j")', '5-3j'],
    ['IMSUM(A1:A3,"i")', '6+i'],
    ['IMSUM("i","j")', '#VALUE!'],
  ],
  IMPRODUCT: [
    ['IMPRODUCT("3+4i",IMCONJUGATE("3+4i"))', '25'],
    ['IMPRODUCT("j","j")', '-1'],
    ['IMPRODUCT(2,"3-2i")', '6-4i'],
  ],
  IMSUB: [
    ['IMSUB("3+i","1-i")', '2+2i'],
    ['IMSUB("4","j")', '4-j'],
  ],
  IMDIV: [
    ['IMDIV("3+4i","i")', '4-3i'],
    ['IMDIV("1","0")', '#NUM!'],
    ['IMDIV("2+j","2+j")', '1'],
  ],
  IMSQRT: [
    ['IMSQRT("-4")', '1.22464679914735E-16+2i'],
    ['IMSQRT("3-4j")', '2-j'],
    ['IMSQRT(0)', '0'],
    ['IMSQRT("bad")', '#NUM!'],
  ],
  IMLN: [
    ['IMLN(1)', '0'],
    ['IMLN(0)', '#NUM!'],
    ['ROUND(IMAGINARY(IMLN("-1")),8)', 3.14159265],
  ],
  IMLOG10: [
    ['IMLOG10("100")', '2'],
    ['IMLOG10("bad")', '#NUM!'],
  ],
  IMLOG2: [
    ['IMLOG2("8")', '3'],
    ['IMLOG2("0")', '#NUM!'],
  ],
  IMPOWER: [
    ['IMPOWER("i",2)', '-1+1.22464679914735E-16i'],
    ['IMPOWER("1+j",3)', '-2+2j'],
    ['IMPOWER("3-4i",0.5)', '2-i'],
    ['IMPOWER("2",-3)', '0.125'],
    ['IMPOWER(0,-1)', '#NUM!'],
  ],
  IMEXP: [
    ['IMEXP(0)', '1'],
    ['ROUND(IMREAL(IMEXP("1+i")),8)', 1.46869394],
    ['ROUND(IMAGINARY(IMEXP("1+i")),8)', 2.28735529],
  ],
  IMSIN: [
    ['IMSIN(0)', '0'],
    ['ROUND(IMAGINARY(IMSIN("i")),8)', 1.17520119],
  ],
  IMCOS: [
    ['IMCOS(0)', '1'],
    ['ROUND(IMREAL(IMCOS("i")),8)', 1.54308063],
  ],
  IMSINH: [
    ['IMSINH(0)', '0'],
    ['ROUND(IMAGINARY(IMSINH("i")),8)', 0.84147098],
  ],
  IMCOSH: [
    ['IMCOSH(0)', '1'],
    ['ROUND(IMREAL(IMCOSH("i")),8)', 0.54030231],
  ],
  IMTAN: [
    ['IMTAN(0)', '0'],
    ['ROUND(IMAGINARY(IMTAN("i")),8)', 0.76159416],
  ],
  IMCOT: [
    ['IMCOT(0)', '#NUM!'],
    ['ROUND(IMAGINARY(IMCOT("i")),8)', -1.31303529],
  ],
  IMSEC: [
    ['IMSEC(0)', '1'],
    ['ROUND(IMREAL(IMSEC("i")),8)', 0.64805427],
  ],
  IMCSC: [
    ['IMCSC(0)', '#NUM!'],
    ['ROUND(IMAGINARY(IMCSC("i")),8)', -0.85091813],
  ],
  IMSECH: [
    ['IMSECH(0)', '1'],
    ['ROUND(IMREAL(IMSECH("i")),8)', 1.85081572],
  ],
  IMCSCH: [
    ['IMCSCH(0)', '#NUM!'],
    ['ROUND(IMAGINARY(IMCSCH("i")),8)', -1.18839511],
  ],
  IMARGUMENT: [
    ['IMARGUMENT("1")', 0],
    ['IMARGUMENT("0")', '#DIV/0!'],
  ],
  CHOOSECOLS: [
    ['SUM(CHOOSECOLS(A1:B3,-1,1,-1))', 126],
    ['CHOOSECOLS(A1:B3,3)', '#VALUE!'],
  ],
  CHOOSEROWS: [
    ['SUM(CHOOSEROWS(A1:B3,-1,1))', 44],
    ['CHOOSEROWS(A1:B3,0)', '#VALUE!'],
  ],
  EXPAND: [
    ['SUM(EXPAND(A1:B3,4,3,1))', 72],
    ['EXPAND(A1:B3,1)', '#VALUE!'],
  ],
  WRAPCOLS: [
    ['SUM(WRAPCOLS(A1:A3,2,1))', 7],
    ['WRAPCOLS(A1:B3,2)', '#VALUE!'],
  ],
  WRAPROWS: [
    ['SUM(WRAPROWS(A1:A3,2,1))', 7],
    ['WRAPROWS(A1:A3,0)', '#NUM!'],
  ],
  AREAS: [
    ['AREAS(A1:A3)', 1],
    ['AREAS((A1:B1,B2:B3))', 2],
  ],
  FORMULATEXT: [['FORMULATEXT(A1)', '#N/A']],
  ABS: [
    ['ABS(-2.5)', 2.5],
    ['ABS("-3")', 3],
    ['ABS(D1)', 0],
    ['ABS(A4)', '#VALUE!'],
    ['ABS(TRUE)', 1],
  ],
  AVERAGE: [
    ['AVERAGE(A1:A5)', 2],
    ['AVERAGE(1,"3")', 2],
    ['AVERAGE(D1:D3)', '#DIV/0!'],
    ['AVERAGE(TRUE,3)', 2],
  ],
  AVERAGEIF: [
    ['AVERAGEIF(A1:A3,">1")', 2.5],
    ['AVERAGEIF(A1:A3,">1",B1:B3)', 25],
    ['AVERAGEIF(A1:A3,">9")', '#DIV/0!'],
  ],
  AVERAGEIFS: [
    ['AVERAGEIFS(B1:B3,A1:A3,">1",C1:C3,"b*")', 20],
    ['AVERAGEIFS(B1:B3,A1:A3,9)', '#DIV/0!'],
  ],
  BYCOL: [['SUM(BYCOL(A1:B3,LAMBDA(c,MAX(c))))', 33]],
  BYROW: [['MAX(BYROW(A1:B3,LAMBDA(r,SUM(r))))', 33]],
  CELL: [
    ['CELL("row",B7)', 7],
    ['CELL("col",B7)', 2],
    ['CELL("contents",B2)', 20],
    ['CELL("address",B7)', '$B$7'],
  ],
  COLUMN: [
    ['COLUMN(C5)', 3],
    ['COLUMN()', 26],
    ['SUM(COLUMN(A1:C1))', 6],
  ],
  CONCATENATE: [
    ['CONCATENATE("a",1,TRUE,D1)', 'a1TRUE'],
    ['CONCATENATE(0.1+0.2)', '0.3'],
  ],
  COUNT: [
    ['COUNT(A1:C3)', 6],
    ['COUNT(A1:A5,"7")', 4],
    ['COUNT(1/0,1)', 1],
  ],
  COUNTA: [
    ['COUNTA(A1:D5)', 12],
    ['COUNTA(1/0)', 1],
  ],
  EXACT: [
    ['EXACT("a","A")', false],
    ['EXACT(C1,"ann")', true],
    ['EXACT(1,"1")', true],
  ],
  IF: [
    ['IF(A1>1,"y","n")', 'n'],
    ['IF(0,1)', false],
    ['IF("true",1,2)', 1],
    ['IF("x",1,2)', '#VALUE!'],
    ['IF(1,D1)', 0],
  ],
  IFERROR: [
    ['IFERROR(1/0,"none")', 'none'],
    ['IFERROR(5,1/0)', 5],
    ['IFERROR(D1,7)', 0],
  ],
  INDEX: [
    ['INDEX(A1:B3,2,2)', 20],
    ['INDEX(A1:A3,3)', 3],
    ['INDEX(A1:C1,3)', 'ann'],
    ['INDEX(A1:B3,4,1)', '#REF!'],
  ],
  ISERROR: [
    ['ISERROR(1/0)', true],
    ['ISERROR(A4)', false],
    ['ISERROR(D1)', false],
  ],
  ISNUMBER: [
    ['ISNUMBER(A1)', true],
    ['ISNUMBER(B4)', false],
    ['ISNUMBER(D1)', false],
    ['ISNUMBER(1/0)', false],
  ],
  LEFT: [
    ['LEFT("hello")', 'h'],
    ['LEFT("hello",99)', 'hello'],
    ['LEFT("hello",0)', ''],
    ['LEFT("hello",-1)', '#VALUE!'],
    ['LEFT(1234,2)', '12'],
  ],
  MAKEARRAY: [
    ['SUM(MAKEARRAY(2,3,LAMBDA(r,c,r*c)))', 18],
    ['MAKEARRAY(0,1,LAMBDA(r,c,1))', '#VALUE!'],
  ],
  MAP: [['SUM(MAP(A1:A3,B1:B3,LAMBDA(a,b,a*b)))', 140]],
  MATCH: [
    ['MATCH(2.5,A1:A3)', 2],
    ['MATCH("BOB",C1:C3,0)', 2],
    ['MATCH("?y",C1:C3,0)', 3],
    ['MATCH(0,A1:A3)', '#N/A'],
  ],
  MAX: [
    ['MAX(A1:B4)', 30],
    ['MAX(D1:D2)', 0],
    ['MAX(-1,"-0.5")', -0.5],
    ['MAX(A5)', 0],
  ],
  MONTH: [
    ['MONTH(60)', 2],
    ['MONTH("2024-12-31")', 12],
    ['MONTH(0)', 1],
    ['MONTH(-1)', '#NUM!'],
  ],
  MROUND: [
    ['MROUND(10,3)', 9],
    ['MROUND(-10,-3)', -9],
    ['MROUND(5,-2)', '#NUM!'],
    ['MROUND(7.5,5)', 10],
    ['MROUND(3,0)', 0],
    ['ROUND(MROUND(6.05,0.1),9)', 6],
    ['ROUND(MROUND(7.05,0.1),9)', 7.1],
  ],
  NOT: [
    ['NOT(0)', true],
    ['NOT("x")', '#VALUE!'],
    ['NOT(D1)', true],
  ],
  OFFSET: [
    ['OFFSET(A1,1,1)', 20],
    ['SUM(OFFSET(A1,0,0,3,2))', 66],
    ['SUM(OFFSET(A3,0,0,-3))', 6],
    ['OFFSET(A1,-1,0)', '#REF!'],
  ],
  RATE: [
    ['ROUND(RATE(12,-100,1000)*1000000,0)', 29229],
    ['RATE(1,0,-100,110)', 0.1],
  ],
  REDUCE: [['REDUCE(1,A1:A3,LAMBDA(a,x,a*x))', 6]],
  RIGHT: [
    ['RIGHT("hello",2)', 'lo'],
    ['RIGHT("hello",0)', ''],
    ['RIGHT("hello",99)', 'hello'],
    ['RIGHT("a",-1)', '#VALUE!'],
  ],
  ROUND: [
    ['ROUND(2.5,0)', 3],
    ['ROUND(-2.5,0)', -3],
    ['ROUND(1.005,2)', 1.01],
    ['ROUND(1234,-2)', 1200],
    ['ROUND(2.675,2)', 2.68],
  ],
  ROUNDDOWN: [
    ['ROUNDDOWN(-2.9,0)', -2],
    ['ROUNDDOWN(1299,-2)', 1200],
    ['ROUNDDOWN(8.7*100,0)', 870],
  ],
  ROW: [
    ['ROW()', 51],
    ['ROW(B7)', 7],
    ['SUM(ROW(A1:A4))', 10],
  ],
  XIRR: [
    ['ROUND(XIRR({-100,230,-132},{40000,40365,40730},0.1),9)', 0.1],
    ['ROUND(XIRR({-100,230,-132},{40000,40365,40730},0.18),9)', 0.2],
    ['ROUND(XIRR({-100,230,-132},{40000,40365,40730},0.11),9)', 0.1],
    ['XIRR({-100,210,-132},{40000,40365,40730})', '#NUM!'],
    ['ROUND(XIRR({100,-80},{40000,40365}),6)', -0.2],
  ],
  SCAN: [['SUM(SCAN(0,A1:A3,LAMBDA(a,x,a+x)))', 10]],
  SUM: [
    ['SUM(A1:A5)', 6],
    ['SUM("3",TRUE)', 4],
    ['SUM(B4)', 0],
    ['SUM("x")', '#VALUE!'],
    ['SUM(0.1,0.2)', 0.1 + 0.2],
  ],
  SUMIF: [
    ['SUMIF(A1:A3,"<>2",B1:B3)', 40],
    ['SUMIF(C1:C3,"ANN",B1:B3)', 10],
    ['SUMIF(A1:A3,">1",B1)', 50],
  ],
  SUMIFS: [
    ['SUMIFS(B1:B3,A1:A3,">=2",C1:C3,"?y")', 30],
    ['SUMIFS(B1:B3,A1:A3,9)', 0],
  ],
  SUMPRODUCT: [
    ['SUMPRODUCT(A1:A3,B1:B3)', 140],
    ['SUMPRODUCT(--(A1:A3>1),B1:B3)', 50],
    ['SUMPRODUCT(A1:A4,B1:B4)', 140],
  ],
  TODAY: [['TODAY()', 46_375]],
  TRANSPOSE: [['INDEX(TRANSPOSE(A1:B3),2,3)', 30]],
  VLOOKUP: [
    ['VLOOKUP(2,A1:C3,3,FALSE)', 'Bob'],
    ['VLOOKUP("b*",C1:C3,1,FALSE)', 'Bob'],
    ['VLOOKUP(0,A1:C3,3)', '#N/A'],
    ['VLOOKUP(1,A1:C3,0)', '#VALUE!'],
  ],
  YEAR: [
    ['YEAR(60)', 1900],
    ['YEAR("2024-02-29")', 2024],
    ['YEAR(2958466)', '#NUM!'],
  ],
}
const inputs = {
  number: '1',
  strict: '1',
  text: '"a"',
  truth: 'TRUE',
  value: '1',
  values: 'A1:A3',
  array: '{1,2}',
  arrays: '{1,2}',
  range: 'A1:A3',
  lambda: 'LAMBDA(x,x)',
  later: '1',
} as const

const queryCases: readonly Case[] = [
  [`QUERY(A1:C3,"select B where C = 'Bob'")`, 20],
  ['QUERY(A1:C3,"select Col2 where A > 1 order by B desc limit 1")', 30],
  ['QUERY(A1:C3,"select A where B > 40")', '#N/A'],
  ['QUERY(A1:C3,"select avg(B) where A > 1")', 25],
  ['QUERY(A1:C3,"select sum(B) where A >= 1 and B < 30")', 30],
  ['QUERY(A1:C3,"select B, sum(A)")', '#VALUE!'],
  ['QUERY(A1:C3,"select D")', '#REF!'],
  ['QUERY(A1:C3,"select A order by A limit -1")', '#VALUE!'],
  ['QUERY(A1:C3,"select sum(A) from Sheet2")', '#VALUE!'],
  ['QUERY(A1:C3,"select sum(A); select B")', '#VALUE!'],
  [`QUERY(A1:C3,"select A where C = 'Bob")`, '#VALUE!'],
  ['INDEX(QUERY(A1:B4,"select count(A),sum(B)"),1,2)', 60],
  ['INDEX(QUERY(A1:B4,"select min(B),max(B) where A is not null"),1,2)', 30],
  ['INDEX(QUERY(A1:C3,"select * order by B desc"),1,3)', 'Cy'],
  ['QUERY(A1:B4,"select A where A = TRUE")', '#N/A'],
  ['QUERY(A1:B4,"select A where A = 1",2)', '#VALUE!'],
]

const arrayExamples = {
  ARRAY_CONSTRAIN: [
    ['SUM(ARRAY_CONSTRAIN(A1:C3,2,2))', 33],
    ['INDEX(ARRAY_CONSTRAIN(A1:C3,2,3),2,3)', 'Bob'],
  ],
  FLATTEN: [
    ['INDEX(FLATTEN(A1:C3),6)', 'Bob'],
    ['INDEX(FLATTEN(A1:B3,"end"),7)', 'end'],
  ],
} satisfies Readonly<Record<string, readonly Case[]>>

it('N05 clips rows and columns before totals and lookups [cap:FN-ARRAY_CONSTRAIN]', () => {
  for (const [expression, value] of arrayExamples.ARRAY_CONSTRAIN)
    expect(resultOfFormula(expression, cells)).toBe(value)
})
it('N05 preserves argument order before lookups [cap:FN-FLATTEN]', () => {
  for (const [expression, value] of arrayExamples.FLATTEN) expect(resultOfFormula(expression, cells)).toBe(value)
})

const proven = new Set(
  [
    renderExamples,
    tabsExamples,
    summariesExamples,
    recordsExamples,
    intervalExamples,
    weightedExamples,
    probExamples,
    ttestExamples,
    tquantileExamples,
    tcurveExamples,
    ftestExamples,
    fquantileExamples,
    fcurveExamples,
    hypergeoExamples,
    failuresExamples,
    binomqExamples,
    binomialExamples,
    betaqExamples,
    betaExamples,
    fitExamples,
    zscoreExamples,
    momentsExamples,
    quantileExamples,
    chiExamples,
    arrivalExamples,
    gammaExamples,
    modesExamples,
    bivariateExamples,
    rankExamples,
    lifetimeExamples,
    transformsExamples,
    spreadExamples,
    normalExamples,
    gaussianExamples,
    complexExamples,
    thresholdExamples,
    bankExamples,
    numeralExamples,
    matrixExamples,
    seriesExamples,
    pairedExamples,
    integerExamples,
    circularExamples,
    hyperbolicExamples,
    angleExamples,
    roundingExamples,
    productExamples,
    selectionExamples,
    arrayExamples,
    recentExamples,
    { QUERY: queryCasesFromSqlite },
    unicodeExamples,
    cases,
    informationCases,
    logicCases,
    lookupCases,
    mathsCases,
    textCases,
    publishedCases,
    datesCases,
    datesPublishedCases,
    statisticsCases,
    financeExamples,
    financeCases,
  ].flatMap((table) => Object.keys(table)),
)

describe('functions', () => {
  for (const [name, list] of Object.entries(cases))
    it(`N05 works out ${name} as Excel does`, () => {
      expect(list.map(([formula]) => [formula, resultOfFormula(formula, cells)])).toEqual(list)
    })
  it('N05 has cases for every function in the list', () => {
    expect(functionNames().filter((name) => !proven.has(name) && name !== 'LET' && name !== 'LAMBDA')).toEqual([])
  })
  it('N09 passes an error on from every input, where a function says that it does', () => {
    const kept: string[] = []
    for (const name of functionNames()) {
      const made = functionNamed(name)
      if (made?.errors !== 'passed') continue
      made.takes.forEach((take, i) => {
        const kind = take.replace(/[?*]+$/, '')
        if (kind === 'later' || kind === 'range') return
        const given = made.takes
          .slice(0, Math.max(made.least, i + 1))
          .map((t, at) =>
            at === i ? '#NUM!' : (Object.entries(inputs).find(([k]) => k === t.replace(/[?*]+$/, ''))?.[1] ?? '1'),
          )
        const formula = `${name}(${given.join(',')})`,
          result = resultOfFormula(formula, cells)
        if (result !== '#NUM!') kept.push(`${formula} gives ${String(result)}`)
      })
    }
    expect(kept).toEqual([])
  })
  it('N05 gives no number when there are too few or too many inputs', () => {
    expect(['ABS()', 'ABS(1,2)', 'SUMIFS(A1:A3,A1:A3)', 'TODAY(1)'].map((f) => resultOfFormula(f, cells))).toEqual([
      '#VALUE!',
      '#VALUE!',
      '#VALUE!',
      '#VALUE!',
    ])
  })
})

it('N05 S02 queries only the supplied array with typed comparisons and explicit group keys', () => {
  expect(queryCases.map(([formula]) => [formula, resultOfFormula(formula, cells)])).toEqual(queryCases)
})

it('N22 N05 matches SQLite on filtered totals for the QUERY extension', () => {
  expect(new Set(queryCasesFromSqlite.map(([formula]) => formula)).size).toBeGreaterThanOrEqual(12)
  expect(queryCasesFromSqlite.map(([formula]) => [formula, resultOfFormula(formula, queryCells)])).toEqual(
    queryCasesFromSqlite,
  )
})
