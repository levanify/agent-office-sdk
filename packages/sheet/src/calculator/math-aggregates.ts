import { multinomial } from '../formulas/maths/multinomial.ts'
import { lcm } from '../formulas/maths/lcm.ts'
import { gcd } from '../formulas/maths/gcd.ts'

export const mathAggregates = [
  gcd,
  lcm,
  multinomial,
] as const
