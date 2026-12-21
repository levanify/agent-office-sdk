import { kurt } from '../formulas/statistics/kurt.ts'
import { skewP } from '../formulas/statistics/skew-p.ts'
import { skew } from '../formulas/statistics/skew.ts'
import { avedev } from '../formulas/statistics/avedev.ts'
import { devsq } from '../formulas/statistics/devsq.ts'
import { vara } from '../formulas/statistics/vara.ts'
import { varpa } from '../formulas/statistics/varpa.ts'
import { stdeva } from '../formulas/statistics/stdeva.ts'
import { stdevpa } from '../formulas/statistics/stdevpa.ts'

export const dispersionFunctions = [avedev, kurt, skewP, skew, devsq, vara, varpa, stdeva, stdevpa] as const
