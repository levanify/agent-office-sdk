import { isbetween } from '../formulas/extensions/isbetween.ts'
import { marginoferror } from '../formulas/extensions/marginoferror.ts'
import { averageWeighted } from '../formulas/statistics/average-weighted.ts'
import { imcoth } from '../formulas/extensions/imcoth.ts'
import { imlog } from '../formulas/extensions/imlog.ts'
import { imtanh } from '../formulas/extensions/imtanh.ts'
import { arrayConstrain } from '../formulas/extensions/array-constrain.ts'
import { flatten } from '../formulas/extensions/flatten.ts'
import { roundbank } from '../formulas/extensions/roundbank.ts'

export const extensions = [isbetween, marginoferror, averageWeighted, arrayConstrain, flatten, roundbank, imcoth, imlog, imtanh] as const
