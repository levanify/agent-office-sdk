import { defineFunction } from '../../values/define-function.ts'
import { normalConfidence } from '../../values/normal.ts'

export const confidence = defineFunction({
  name: 'CONFIDENCE', takes: ['number', 'number', 'number'], errors: 'passed',
  calculate: (_, alpha, deviation, size) => normalConfidence(alpha, deviation, size),
})
