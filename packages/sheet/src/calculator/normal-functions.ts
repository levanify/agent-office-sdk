import { normDist } from '../formulas/statistics/norm-dist.ts'
import { normInv } from '../formulas/statistics/norm-inv.ts'
import { normSDist } from '../formulas/statistics/norm-s-dist.ts'
import { normSInv } from '../formulas/statistics/norm-s-inv.ts'
import { normsdist } from '../formulas/statistics/normsdist.ts'
import { gauss } from '../formulas/statistics/gauss.ts'
import { phi } from '../formulas/statistics/phi.ts'
import { standardize } from '../formulas/statistics/standardize.ts'
import { normdist } from '../formulas/statistics/normdist.ts'
import { norminv } from '../formulas/statistics/norminv.ts'
import { normsinv } from '../formulas/statistics/normsinv.ts'

export const normalFunctions = [
  normDist,
  normInv,
  normSDist,
  normSInv,
  normsdist,
  gauss,
  phi,
  standardize,
  normdist,
  norminv,
  normsinv,
] as const
