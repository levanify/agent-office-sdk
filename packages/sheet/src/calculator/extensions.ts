import { arrayConstrain } from '../formulas/extensions/array-constrain.ts'
import { flatten } from '../formulas/extensions/flatten.ts'
import { roundbank } from '../formulas/extensions/roundbank.ts'

export const extensions = [arrayConstrain, flatten, roundbank] as const
