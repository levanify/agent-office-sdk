import { percentileInc } from '../formulas/statistics/percentile-inc.ts'
import { percentile } from '../formulas/statistics/percentile.ts'
import { percentrank } from '../formulas/statistics/percentrank.ts'
import { quartileInc } from '../formulas/statistics/quartile-inc.ts'
import { quartile } from '../formulas/statistics/quartile.ts'
import { rankEq } from '../formulas/statistics/rank-eq.ts'
import { rank } from '../formulas/statistics/rank.ts'
import { percentileExc } from '../formulas/statistics/percentile-exc.ts'
import { quartileExc } from '../formulas/statistics/quartile-exc.ts'
import { percentrankInc } from '../formulas/statistics/percentrank-inc.ts'
import { percentrankExc } from '../formulas/statistics/percentrank-exc.ts'
import { rankAvg } from '../formulas/statistics/rank-avg.ts'

export const rankFunctions = [
  percentileInc,
  percentile,
  percentrank,
  quartileInc,
  quartile,
  rankEq,
  rank,
  percentileExc,
  quartileExc,
  percentrankInc,
  percentrankExc,
  rankAvg,
] as const
