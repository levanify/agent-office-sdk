import { exponDist } from '../formulas/statistics/expon-dist.ts'
import { expondist } from '../formulas/statistics/expondist.ts'
import { weibullDist } from '../formulas/statistics/weibull-dist.ts'
import { weibull } from '../formulas/statistics/weibull.ts'

export const lifetimeFunctions = [exponDist, expondist, weibullDist, weibull] as const
