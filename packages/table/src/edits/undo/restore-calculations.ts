import { defineInverse, undoWith, type Inverse } from '@office/core'
import { applyCalculations, calculationTouches, checkCalculations, replacement, type Replacement } from '../../model/calculations.ts'
import type { Base, BaseReader } from '../../model/records.ts'

export const calculationsChange = Object.freeze({
  version: 1, check: checkCalculations, touches: calculationTouches, refuses: ['invalid', 'deleted', 'changed_since'] as const,
  apply: (state: Base, change: Replacement) => undoWith(restoreCalculations, applyCalculations(state, change)),
})
export const restoreCalculations: Inverse<BaseReader, Base, 'restoreCalculations', Replacement> = defineInverse<BaseReader, Base>()({
  ...calculationsChange, name: 'restoreCalculations', stored: replacement,
})
