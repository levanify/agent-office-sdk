import { seriessum } from '../formulas/maths/seriessum.ts'
import { sumxmy2 } from '../formulas/maths/sumxmy2.ts'
import { sumx2py2 } from '../formulas/maths/sumx2py2.ts'
import { sumx2my2 } from '../formulas/maths/sumx2my2.ts'
import { multinomial } from '../formulas/maths/multinomial.ts'
import { lcm } from '../formulas/maths/lcm.ts'
import { gcd } from '../formulas/maths/gcd.ts'

export const mathAggregates = [
  gcd,
  lcm,
  multinomial,
  sumx2my2,
  sumx2py2,
  sumxmy2,
  seriessum,
] as const
