import type { SheetFunction } from '../values/define-function.ts'
import { month } from '../formulas/dates/month.ts'
import { today } from '../formulas/dates/today.ts'
import { year } from '../formulas/dates/year.ts'
import { rate } from '../formulas/finance/rate.ts'
import { cell } from '../formulas/information/cell.ts'
import { iserror } from '../formulas/information/iserror.ts'
import { isnumber } from '../formulas/information/isnumber.ts'
import { bycol } from '../formulas/lambdas/bycol.ts'
import { byrow } from '../formulas/lambdas/byrow.ts'
import { makearray } from '../formulas/lambdas/makearray.ts'
import { map } from '../formulas/lambdas/map.ts'
import { reduce } from '../formulas/lambdas/reduce.ts'
import { scan } from '../formulas/lambdas/scan.ts'
import { if_ } from '../formulas/logic/if.ts'
import { iferror } from '../formulas/logic/iferror.ts'
import { not } from '../formulas/logic/not.ts'
import { column } from '../formulas/lookup/column.ts'
import { index } from '../formulas/lookup/index.ts'
import { match } from '../formulas/lookup/match.ts'
import { offset } from '../formulas/lookup/offset.ts'
import { row } from '../formulas/lookup/row.ts'
import { transpose } from '../formulas/lookup/transpose.ts'
import { vlookup } from '../formulas/lookup/vlookup.ts'
import { abs } from '../formulas/maths/abs.ts'
import { mround } from '../formulas/maths/mround.ts'
import { round } from '../formulas/maths/round.ts'
import { rounddown } from '../formulas/maths/rounddown.ts'
import { sum } from '../formulas/maths/sum.ts'
import { sumif } from '../formulas/maths/sumif.ts'
import { sumifs } from '../formulas/maths/sumifs.ts'
import { sumproduct } from '../formulas/maths/sumproduct.ts'
import { average } from '../formulas/statistics/average.ts'
import { averageif } from '../formulas/statistics/averageif.ts'
import { averageifs } from '../formulas/statistics/averageifs.ts'
import { count } from '../formulas/statistics/count.ts'
import { counta } from '../formulas/statistics/counta.ts'
import { max } from '../formulas/statistics/max.ts'
import { concatenate } from '../formulas/text/concatenate.ts'
import { exact } from '../formulas/text/exact.ts'
import { left } from '../formulas/text/left.ts'
import { right } from '../formulas/text/right.ts'

const functions: readonly SheetFunction[] = [
  month,
  today,
  year,
  rate,
  cell,
  iserror,
  isnumber,
  bycol,
  byrow,
  makearray,
  map,
  reduce,
  scan,
  if_,
  iferror,
  not,
  column,
  index,
  match,
  offset,
  row,
  transpose,
  vlookup,
  abs,
  mround,
  round,
  rounddown,
  sum,
  sumif,
  sumifs,
  sumproduct,
  average,
  averageif,
  averageifs,
  count,
  counta,
  max,
  concatenate,
  exact,
  left,
  right,
]
export const functionNamed = (name: string): SheetFunction | undefined => functions.find((f) => f.name === name)
export const functionNames = (): readonly string[] => [...functions.map((f) => f.name), 'LET', 'LAMBDA']
