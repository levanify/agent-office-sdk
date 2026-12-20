import { prob } from '../formulas/statistics/prob.ts'
import { hypgeomdist } from '../formulas/statistics/hypgeomdist.ts'
import { hypgeomDist } from '../formulas/statistics/hypgeom-dist.ts'
import { negbinomdist } from '../formulas/statistics/negbinomdist.ts'
import { negbinomDist } from '../formulas/statistics/negbinom-dist.ts'
import { critbinom } from '../formulas/statistics/critbinom.ts'
import { binomInv } from '../formulas/statistics/binom-inv.ts'
import { binomDist } from '../formulas/statistics/binom-dist.ts'
import { binomdist } from '../formulas/statistics/binomdist.ts'
import { binomDistRange } from '../formulas/statistics/binom-dist-range.ts'

export const countFunctions = [prob, binomDist, binomdist, binomDistRange, binomInv, critbinom, negbinomDist, negbinomdist, hypgeomDist, hypgeomdist] as const
