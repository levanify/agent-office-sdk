import type { Tree } from '../calculator/formula-tree.ts'

export type Operand = 'reference' | 'value' | 'array'
export type Input = Operand | 'single' | 'answer' | 'listed'
interface Inputs {
  readonly first: Input
  readonly second?: Input
  readonly later?: Input
}
const summing: readonly string[] = [
  'COUNT',
  'SUM',
  'AVERAGE',
  'MIN',
  'MAX',
  'STDEV',
  'VAR',
  'AND',
  'OR',
  'COUNTA',
  'PRODUCT',
  'STDEVP',
  'VARP',
  'MEDIAN',
  'AVEDEV',
  'SUMSQ',
  'AVERAGEA',
  'MAXA',
  'MINA',
  'DEVSQ',
  'ROW',
  'COLUMN',
  'ROWS',
  'COLUMNS',
  'COUNTBLANK',
  'ISREF',
  'T',
  'N',
]
const records: readonly string[] = [
  'DGET',
  'DCOUNT',
  'DSUM',
  'DAVERAGE',
  'DMIN',
  'DMAX',
  'DSTDEV',
  'DVAR',
  'DPRODUCT',
  'DSTDEVP',
  'DVARP',
  'DCOUNTA',
]
const products: readonly string[] = ['SUMPRODUCT', 'SUMXMY2', 'SUMX2MY2', 'SUMX2PY2', 'INTERCEPT', 'SLOPE', 'MODE']
const ranked: readonly string[] = ['COUNTIF', 'IRR', 'MIRR', 'PERCENTILE', 'LARGE', 'SMALL']
const named = (names: readonly string[], inputs: Inputs) => names.map((name) => [name, inputs] as const)
const known: ReadonlyMap<string, Inputs> = new Map([
  ...named(summing, { first: 'reference', second: 'reference', later: 'reference' }),
  ...named(records, { first: 'reference', second: 'value', later: 'reference' }),
  ...named(products, { first: 'array', second: 'array', later: 'array' }),
  ...named(ranked, { first: 'reference' }),
  ...named(['NPV', 'SUBTOTAL'], { first: 'value', second: 'reference', later: 'reference' }),
  ...named(['MATCH', 'RANK'], { first: 'value', second: 'reference' }),
  ...named(['VLOOKUP', 'HLOOKUP'], { first: 'single', second: 'reference', later: 'single' }),
  ...named(['IF', 'CHOOSE'], { first: 'single', second: 'answer', later: 'answer' }),
  ['INDEX', { first: 'listed', second: 'single', later: 'single' }],
  ['LOOKUP', { first: 'value', second: 'listed', later: 'listed' }],
  ['SUMIF', { first: 'reference', second: 'value', later: 'reference' }],
])
export function inputOf(name: string, index: number): Input {
  const inputs = known.get(name)
  return (index === 0 ? inputs?.first : index === 1 ? inputs?.second : inputs?.later) ?? 'value'
}
export const givesRange: ReadonlySet<string> = new Set(['IF', 'CHOOSE', 'INDEX'])
export const takesLists: ReadonlySet<string> = new Set([
  'ABS',
  'LEN',
  'ROUND',
  'MOD',
  'LN',
  'MONTH',
  'ISNUMBER',
  'SEARCH',
  'LEFT',
  'COUNTIF',
  'SUMIF',
  'MATCH',
  'LARGE',
  'YEAR',
  'DAY',
  'WEEKDAY',
  'HOUR',
  'MINUTE',
  'SECOND',
  'DATE',
  'TIME',
  'INT',
  'TRUNC',
  'ROUNDUP',
  'ROUNDDOWN',
  'CEILING',
  'FLOOR',
  'SIGN',
  'SQRT',
  'EXP',
  'LOG',
  'LOG10',
  'POWER',
  'FACT',
  'SIN',
  'COS',
  'RIGHT',
  'MID',
  'FIND',
  'SUBSTITUTE',
  'REPLACE',
  'EXACT',
  'UPPER',
  'LOWER',
  'PROPER',
  'TRIM',
  'CLEAN',
  'VALUE',
  'TEXT',
  'REPT',
  'CHAR',
  'CODE',
  'CONCATENATE',
  'ISBLANK',
  'ISERROR',
  'ISERR',
  'ISNA',
  'ISTEXT',
  'ISNONTEXT',
  'ISLOGICAL',
  'NOT',
  'DAYS360',
  'DATEVALUE',
  'EVEN',
  'ODD',
  'COMBIN',
  'PMT',
  'RANK',
  'LOOKUP',
  'SMALL',
])
export const sumsLists: ReadonlySet<string> = new Set(['SUM', 'MAX'])
export const onlyReferences: ReadonlySet<string> = new Set([
  'COUNTIF',
  'SUMIF',
  'COUNTBLANK',
  'SUBTOTAL',
  'ROW',
  'COLUMN',
])
export const isDirect = (t: Tree): boolean =>
  t.kind === 'reference' || t.kind === 'name' || (t.kind === 'group' && isDirect(t.of))
export function givesReference(t: Tree): boolean {
  if (t.kind === 'group' || t.kind === 'plus') return givesReference(t.of)
  if (t.kind !== 'call') return isDirect(t)
  const name = t.name.toUpperCase()
  return (
    givesRange.has(name) && t.inputs.some((input, i) => (name === 'INDEX' ? i === 0 : i > 0) && givesReference(input))
  )
}
