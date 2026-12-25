import { informationFunctions } from './information-functions.ts'
import { lookupFunctions } from './lookup-functions.ts'
import { statisticsFunctions } from './statistics-functions.ts'
import { textFunctions } from './text-functions.ts'
import { recentFunctions } from './recent-functions.ts'
import { databaseFunctions } from './database-functions.ts'
import { timevalue } from '../formulas/dates/timevalue.ts'
import { extensions } from './extensions.ts'
import { finance } from './finance.ts'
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
import { combin } from '../formulas/maths/combin.ts'
import { combina } from '../formulas/maths/combina.ts'
import { fact } from '../formulas/maths/fact.ts'
import { factdouble } from '../formulas/maths/factdouble.ts'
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
import { dispersionFunctions } from './dispersion.ts'
import { lifetimeFunctions } from './lifetime-functions.ts'
import { countFunctions } from './count-functions.ts'
import { gammaFunctions } from './gamma-functions.ts'
import { normalFunctions } from './normal-functions.ts'
import { rankFunctions } from './rank-functions.ts'
import { and } from '../formulas/logic/and.ts'
import { or } from '../formulas/logic/or.ts'
import { xor } from '../formulas/logic/xor.ts'
import { ifs } from '../formulas/logic/ifs.ts'
import { switch_ } from '../formulas/logic/switch.ts'
import { ifna } from '../formulas/logic/ifna.ts'
import { true_ } from '../formulas/logic/true.ts'
import { false_ } from '../formulas/logic/false.ts'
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

const functions: readonly SheetFunction[] = [
  ...engineering,
  month,
  today,
  year,
  date,
  datedif,
  datevalue,
  timevalue,
  day,
  days,
  days360,
  edate,
  eomonth,
  hour,
  isoweeknum,
  minute,
  networkdaysIntl,
  networkdays,
  now,
  second,
  time,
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
  ...mathAggregates,
  combin,
  combina,
  fact,
  factdouble,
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
  ...dispersionFunctions,
  ...lifetimeFunctions,
  ...databaseFunctions,
  ...countFunctions,
  ...gammaFunctions,
  ...normalFunctions,
  ...rankFunctions,
  and,
  or,
  xor,
  ifs,
  switch_,
  ifna,
  true_,
  false_,
  ...extensions,
  product,
  sumsq,
  roundup,
  ceiling,
  ceilingMath,
  floor,
  floorMath,
  int,
  trunc,
  mod,
  quotient,
  sign,
  sqrt,
  power,
  exp,
  ln,
  log,
  log10,
  pi,
  rand,
  randarray,
  randbetween,
  ...textFunctions,
  ...statisticsFunctions,
  ...lookupFunctions,
  ...informationFunctions,
  ...recentFunctions,
]
const byName: ReadonlyMap<string, SheetFunction> = new Map(functions.map((f) => [f.name, f]))
export const functionNamed = (name: string): SheetFunction | undefined => byName.get(name)
export const functionNames = (): readonly string[] => [...functions.map((f) => f.name), 'LET', 'LAMBDA']
