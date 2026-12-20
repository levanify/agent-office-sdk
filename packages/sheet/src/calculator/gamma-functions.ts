import { gamma } from '../formulas/statistics/gamma.ts'
import { gammaln } from '../formulas/statistics/gammaln.ts'
import { gammalnPrecise } from '../formulas/statistics/gammaln-precise.ts'

export const gammaFunctions = [gamma, gammaln, gammalnPrecise] as const
