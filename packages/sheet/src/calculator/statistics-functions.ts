import { permut } from '../formulas/statistics/permut.ts'
import { permutationa } from '../formulas/statistics/permutationa.ts'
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

export const statisticsFunctions = [
  permut,
  permutationa,
  average,
  averageif,
  averageifs,
  count,
  counta,
  max,
  averagea,
  covar,
  pearson,
  steyx,
  correl,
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
  modeMult,
  modeSngl,
  frequency,
  trimmean,
  mode,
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
] as const
