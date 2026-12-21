import { defineFunction } from '../../values/define-function.ts'
import { normalConfidence } from '../../values/normal.ts'

export const confidenceNorm = defineFunction({
  name: 'CONFIDENCE.NORM', takes: ['number', 'number', 'number'], errors: 'passed',
  calculate: (_, alpha, deviation, size) => normalConfidence(alpha, deviation, size),
})
