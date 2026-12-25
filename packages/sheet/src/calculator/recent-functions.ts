import { isomitted } from '../formulas/information/isomitted.ts'
import { groupby } from '../formulas/lambdas/groupby.ts'
import { pivotby } from '../formulas/lambdas/pivotby.ts'
import { trimrange } from '../formulas/lookup/trimrange.ts'
import { percentof } from '../formulas/maths/percentof.ts'
import { regexextract } from '../formulas/text/regexextract.ts'
import { regexreplace } from '../formulas/text/regexreplace.ts'
import { regextest } from '../formulas/text/regextest.ts'

export const recentFunctions = [
  isomitted,
  groupby,
  pivotby,
  trimrange,
  percentof,
  regexextract,
  regexreplace,
  regextest,
] as const
