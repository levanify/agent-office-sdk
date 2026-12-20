import { binomDist } from '../formulas/statistics/binom-dist.ts'
import { binomdist } from '../formulas/statistics/binomdist.ts'
import { binomDistRange } from '../formulas/statistics/binom-dist-range.ts'

export const countFunctions = [binomDist, binomdist, binomDistRange] as const
