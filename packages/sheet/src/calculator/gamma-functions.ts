import { poisson } from '../formulas/statistics/poisson.ts'
import { poissonDist } from '../formulas/statistics/poisson-dist.ts'
import { gammadist } from '../formulas/statistics/gammadist.ts'
import { gammaDist } from '../formulas/statistics/gamma-dist.ts'
import { gamma } from '../formulas/statistics/gamma.ts'
import { gammaln } from '../formulas/statistics/gammaln.ts'
import { gammalnPrecise } from '../formulas/statistics/gammaln-precise.ts'

export const gammaFunctions = [gamma, gammaln, gammalnPrecise, poisson, poissonDist, gammadist, gammaDist] as const
