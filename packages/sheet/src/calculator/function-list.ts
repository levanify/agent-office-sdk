import { databaseFunctions } from './database-functions.ts'
import { timevalue } from '../formulas/dates/timevalue.ts'
import { extensions } from './extensions.ts'
import { finance } from './finance.ts'
import { getpivotdata } from '../formulas/lookup/getpivotdata.ts'
import { query } from '../formulas/lookup/query.ts'
import { mathAggregates } from './math-aggregates.ts'
import { engineering } from './engineering.ts'
import type { SheetFunction } from '../values/define-function.ts'
import { month } from '../formulas/dates/month.ts'
import { today } from '../formulas/dates/today.ts'
import { year } from '../formulas/dates/year.ts'
import { date } from '../formulas/dates/date.ts'
import { datedif } from '../formulas/dates/datedif.ts'
import { datevalue } from '../formulas/dates/datevalue.ts'
import { day } from '../formulas/dates/day.ts'
import { days } from '../formulas/dates/days.ts'
import { days360 } from '../formulas/dates/days360.ts'
import { edate } from '../formulas/dates/edate.ts'
import { eomonth } from '../formulas/dates/eomonth.ts'
import { hour } from '../formulas/dates/hour.ts'
import { isoweeknum } from '../formulas/dates/isoweeknum.ts'
import { minute } from '../formulas/dates/minute.ts'
import { networkdaysIntl } from '../formulas/dates/networkdays-intl.ts'
import { networkdays } from '../formulas/dates/networkdays.ts'
import { now } from '../formulas/dates/now.ts'
import { second } from '../formulas/dates/second.ts'
import { time } from '../formulas/dates/time.ts'
import { weekday } from '../formulas/dates/weekday.ts'
import { weeknum } from '../formulas/dates/weeknum.ts'
import { workdayIntl } from '../formulas/dates/workday-intl.ts'
import { workday } from '../formulas/dates/workday.ts'
import { yearfrac } from '../formulas/dates/yearfrac.ts'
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
import { combin } from '../formulas/maths/combin.ts'
import { combina } from '../formulas/maths/combina.ts'
import { fact } from '../formulas/maths/fact.ts'
import { factdouble } from '../formulas/maths/factdouble.ts'
import { permut } from '../formulas/statistics/permut.ts'
import { permutationa } from '../formulas/statistics/permutationa.ts'
import { even } from '../formulas/maths/even.ts'
import { odd } from '../formulas/maths/odd.ts'
import { ceilingPrecise } from '../formulas/maths/ceiling-precise.ts'
import { isoCeiling } from '../formulas/maths/iso-ceiling.ts'
import { floorPrecise } from '../formulas/maths/floor-precise.ts'
import { radians } from '../formulas/maths/radians.ts'
import { degrees } from '../formulas/maths/degrees.ts'
import { sqrtpi } from '../formulas/maths/sqrtpi.ts'
import { acos } from '../formulas/maths/acos.ts'
import { asin } from '../formulas/maths/asin.ts'
import { acot } from '../formulas/maths/acot.ts'
import { atan } from '../formulas/maths/atan.ts'
import { atan2 } from '../formulas/maths/atan2.ts'
import { sinh } from '../formulas/maths/sinh.ts'
import { cosh } from '../formulas/maths/cosh.ts'
import { tanh } from '../formulas/maths/tanh.ts'
import { coth } from '../formulas/maths/coth.ts'
import { csch } from '../formulas/maths/csch.ts'
import { sech } from '../formulas/maths/sech.ts'
import { asinh } from '../formulas/maths/asinh.ts'
import { acosh } from '../formulas/maths/acosh.ts'
import { atanh } from '../formulas/maths/atanh.ts'
import { acoth } from '../formulas/maths/acoth.ts'
import { sin } from '../formulas/maths/sin.ts'
import { cos } from '../formulas/maths/cos.ts'
import { tan } from '../formulas/maths/tan.ts'
import { cot } from '../formulas/maths/cot.ts'
import { csc } from '../formulas/maths/csc.ts'
import { sec } from '../formulas/maths/sec.ts'
import { roman } from '../formulas/maths/roman.ts'
import { arabic } from '../formulas/maths/arabic.ts'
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
import { averagea } from '../formulas/statistics/averagea.ts'
import { covar } from '../formulas/statistics/covar.ts'
import { pearson } from '../formulas/statistics/pearson.ts'
import { steyx } from '../formulas/statistics/steyx.ts'
import { correl } from '../formulas/statistics/correl.ts'
import { countblank } from '../formulas/statistics/countblank.ts'
import { countif } from '../formulas/statistics/countif.ts'
import { countifs } from '../formulas/statistics/countifs.ts'
import { covarianceP } from '../formulas/statistics/covariance-p.ts'
import { covarianceS } from '../formulas/statistics/covariance-s.ts'
import { forecastLinear } from '../formulas/statistics/forecast-linear.ts'
import { forecast } from '../formulas/statistics/forecast.ts'
import { geomean } from '../formulas/statistics/geomean.ts'
import { growth } from '../formulas/statistics/growth.ts'
import { harmean } from '../formulas/statistics/harmean.ts'
import { intercept } from '../formulas/statistics/intercept.ts'
import { large } from '../formulas/statistics/large.ts'
import { linest } from '../formulas/statistics/linest.ts'
import { maxa } from '../formulas/statistics/maxa.ts'
import { maxifs } from '../formulas/statistics/maxifs.ts'
import { median } from '../formulas/statistics/median.ts'
import { min } from '../formulas/statistics/min.ts'
import { mina } from '../formulas/statistics/mina.ts'
import { minifs } from '../formulas/statistics/minifs.ts'
import { modeMult } from '../formulas/statistics/mode-mult.ts'
import { modeSngl } from '../formulas/statistics/mode-sngl.ts'
import { frequency } from '../formulas/statistics/frequency.ts'
import { trimmean } from '../formulas/statistics/trimmean.ts'
import { mode } from '../formulas/statistics/mode.ts'
import { dispersionFunctions } from './dispersion.ts'
import { lifetimeFunctions } from './lifetime-functions.ts'
import { countFunctions } from './count-functions.ts'
import { gammaFunctions } from './gamma-functions.ts'
import { normalFunctions } from './normal-functions.ts'
import { rankFunctions } from './rank-functions.ts'
import { rsq } from '../formulas/statistics/rsq.ts'
import { slope } from '../formulas/statistics/slope.ts'
import { small } from '../formulas/statistics/small.ts'
import { stdevP } from '../formulas/statistics/stdev-p.ts'
import { stdevS } from '../formulas/statistics/stdev-s.ts'
import { stdev } from '../formulas/statistics/stdev.ts'
import { stdevp } from '../formulas/statistics/stdevp.ts'
import { trend } from '../formulas/statistics/trend.ts'
import { varP } from '../formulas/statistics/var-p.ts'
import { varS } from '../formulas/statistics/var-s.ts'
import { var_ } from '../formulas/statistics/var.ts'
import { varp } from '../formulas/statistics/varp.ts'
import { concatenate } from '../formulas/text/concatenate.ts'
import { exact } from '../formulas/text/exact.ts'
import { left } from '../formulas/text/left.ts'
import { right } from '../formulas/text/right.ts'
import { and } from '../formulas/logic/and.ts'
import { or } from '../formulas/logic/or.ts'
import { xor } from '../formulas/logic/xor.ts'
import { ifs } from '../formulas/logic/ifs.ts'
import { switch_ } from '../formulas/logic/switch.ts'
import { ifna } from '../formulas/logic/ifna.ts'
import { true_ } from '../formulas/logic/true.ts'
import { false_ } from '../formulas/logic/false.ts'
import { choose } from '../formulas/lookup/choose.ts'
import { hlookup } from '../formulas/lookup/hlookup.ts'
import { lookup } from '../formulas/lookup/lookup.ts'
import { xlookup } from '../formulas/lookup/xlookup.ts'
import { xmatch } from '../formulas/lookup/xmatch.ts'
import { indirect } from '../formulas/lookup/indirect.ts'
import { address } from '../formulas/lookup/address.ts'
import { rows } from '../formulas/lookup/rows.ts'
import { columns } from '../formulas/lookup/columns.ts'
import { hyperlink } from '../formulas/lookup/hyperlink.ts'
import { filter } from '../formulas/lookup/filter.ts'
import { sort } from '../formulas/lookup/sort.ts'
import { sortby } from '../formulas/lookup/sortby.ts'
import { unique } from '../formulas/lookup/unique.ts'
import { sequence } from '../formulas/lookup/sequence.ts'
import { vstack } from '../formulas/lookup/vstack.ts'
import { hstack } from '../formulas/lookup/hstack.ts'
import { choosecols } from '../formulas/lookup/choosecols.ts'
import { chooserows } from '../formulas/lookup/chooserows.ts'
import { wrapcols } from '../formulas/lookup/wrapcols.ts'
import { wraprows } from '../formulas/lookup/wraprows.ts'
import { expand } from '../formulas/lookup/expand.ts'
import { areas } from '../formulas/lookup/areas.ts'
import { formulatext } from '../formulas/lookup/formulatext.ts'
import { take } from '../formulas/lookup/take.ts'
import { drop } from '../formulas/lookup/drop.ts'
import { tocol } from '../formulas/lookup/tocol.ts'
import { torow } from '../formulas/lookup/torow.ts'
import { mdeterm } from '../formulas/lookup/mdeterm.ts'
import { munit } from '../formulas/lookup/munit.ts'
import { mmult } from '../formulas/lookup/mmult.ts'
import { minverse } from '../formulas/lookup/minverse.ts'
import { subtotal } from '../formulas/lookup/subtotal.ts'
import { aggregate } from '../formulas/lookup/aggregate.ts'
import { product } from '../formulas/maths/product.ts'
import { sumsq } from '../formulas/maths/sumsq.ts'
import { roundup } from '../formulas/maths/roundup.ts'
import { ceiling } from '../formulas/maths/ceiling.ts'
import { ceilingMath } from '../formulas/maths/ceiling-math.ts'
import { floor } from '../formulas/maths/floor.ts'
import { floorMath } from '../formulas/maths/floor-math.ts'
import { int } from '../formulas/maths/int.ts'
import { trunc } from '../formulas/maths/trunc.ts'
import { mod } from '../formulas/maths/mod.ts'
import { quotient } from '../formulas/maths/quotient.ts'
import { sign } from '../formulas/maths/sign.ts'
import { sqrt } from '../formulas/maths/sqrt.ts'
import { power } from '../formulas/maths/power.ts'
import { exp } from '../formulas/maths/exp.ts'
import { ln } from '../formulas/maths/ln.ts'
import { log } from '../formulas/maths/log.ts'
import { log10 } from '../formulas/maths/log10.ts'
import { pi } from '../formulas/maths/pi.ts'
import { rand } from '../formulas/maths/rand.ts'
import { randarray } from '../formulas/maths/randarray.ts'
import { randbetween } from '../formulas/maths/randbetween.ts'
import { text } from '../formulas/text/text.ts'
import { value } from '../formulas/text/value.ts'
import { concat } from '../formulas/text/concat.ts'
import { textjoin } from '../formulas/text/textjoin.ts'
import { len } from '../formulas/text/len.ts'
import { mid } from '../formulas/text/mid.ts'
import { find } from '../formulas/text/find.ts'
import { search } from '../formulas/text/search.ts'
import { substitute } from '../formulas/text/substitute.ts'
import { replace } from '../formulas/text/replace.ts'
import { trim } from '../formulas/text/trim.ts'
import { clean } from '../formulas/text/clean.ts'
import { upper } from '../formulas/text/upper.ts'
import { lower } from '../formulas/text/lower.ts'
import { proper } from '../formulas/text/proper.ts'
import { rept } from '../formulas/text/rept.ts'
import { unichar } from '../formulas/text/unichar.ts'
import { unicode } from '../formulas/text/unicode.ts'
import { char } from '../formulas/text/char.ts'
import { code } from '../formulas/text/code.ts'
import { fixed } from '../formulas/text/fixed.ts'
import { dollar } from '../formulas/text/dollar.ts'
import { numbervalue } from '../formulas/text/numbervalue.ts'
import { textbefore } from '../formulas/text/textbefore.ts'
import { textafter } from '../formulas/text/textafter.ts'
import { textsplit } from '../formulas/text/textsplit.ts'
import { isblank } from '../formulas/information/isblank.ts'
import { iserr } from '../formulas/information/iserr.ts'
import { isna } from '../formulas/information/isna.ts'
import { istext } from '../formulas/information/istext.ts'
import { isnontext } from '../formulas/information/isnontext.ts'
import { islogical } from '../formulas/information/islogical.ts'
import { isref } from '../formulas/information/isref.ts'
import { iseven } from '../formulas/information/iseven.ts'
import { isodd } from '../formulas/information/isodd.ts'
import { isformula } from '../formulas/information/isformula.ts'
import { na } from '../formulas/information/na.ts'
import { n } from '../formulas/information/n.ts'
import { t } from '../formulas/information/t.ts'
import { type } from '../formulas/information/type.ts'
import { errorType } from '../formulas/information/error-type.ts'

const functions: readonly SheetFunction[] = [
  ...engineering,
  month, today, year, date, datedif, datevalue, timevalue, day, days, days360, edate, eomonth,
  hour, isoweeknum, minute, networkdaysIntl, networkdays, now, second, time,
  weekday,
  weeknum,
  workdayIntl,
  workday,
  yearfrac,
  ...finance,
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
  ...mathAggregates,
  combin,
  combina,
  fact,
  factdouble,
  permut,
  permutationa,
  even,
  odd,
  ceilingPrecise,
  isoCeiling,
  floorPrecise,
  radians,
  degrees,
  sqrtpi,
  acos,
  asin,
  acot,
  atan,
  atan2,
  sinh,
  cosh,
  tanh,
  coth,
  csch,
  sech,
  asinh,
  acosh,
  atanh,
  acoth,
  sin,
  cos,
  tan,
  cot,
  csc,
  sec,
  roman,
  arabic,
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
  averagea,
  correl,
  covar,
  pearson,
  steyx,
  countblank,
  countif,
  countifs,
  covarianceP,
  covarianceS,
  forecastLinear,
  forecast,
  geomean,
  growth,
  harmean,
  intercept,
  large,
  linest,
  maxa,
  maxifs,
  median,
  min,
  mina,
  minifs,
  mode,
  modeMult,
  modeSngl,
  frequency,
  trimmean,
  ...dispersionFunctions,
  ...lifetimeFunctions,
  ...databaseFunctions, ...countFunctions, ...gammaFunctions,
  ...normalFunctions,
  ...rankFunctions,
  rsq,
  slope,
  small,
  stdevP,
  stdevS,
  stdev,
  stdevp,
  trend,
  varP,
  varS,
  var_,
  varp,
  concatenate,
  exact,
  left,
  right,
  and, or, xor, ifs, switch_, ifna, true_, false_,
  areas, formulatext, choose, hlookup, lookup, xlookup, xmatch, indirect, address, rows, columns, hyperlink, filter, getpivotdata, query, ...extensions, sort, sortby, unique, sequence, vstack, hstack, choosecols, chooserows, wrapcols, wraprows, expand, take, drop, tocol, torow, mdeterm, munit, mmult, minverse, subtotal, aggregate,
  product, sumsq, roundup, ceiling, ceilingMath, floor, floorMath, int, trunc, mod, quotient, sign, sqrt, power, exp, ln, log, log10, pi, rand, randarray, randbetween,
  text, value, concat, textjoin, len, mid, find, search, substitute, replace, trim, clean, upper, lower, proper, rept, char, code, unichar, unicode, fixed, dollar, numbervalue, textbefore, textafter, textsplit,
  isblank, iserr, isna, istext, isnontext, islogical, isref, iseven, isodd, isformula, na, n, t, type, errorType,
]
export const functionNamed = (name: string): SheetFunction | undefined => functions.find((f) => f.name === name)
export const functionNames = (): readonly string[] => [...functions.map((f) => f.name), 'LET', 'LAMBDA']
