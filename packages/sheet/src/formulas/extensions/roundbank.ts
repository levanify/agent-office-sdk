import { defineFunction } from '../../values/define-function.ts'
import { roundTo } from '../../values/rounding.ts'

function nearestEven(size: number): number {
  const lower = Math.floor(size)
  return size - lower === 0.5 && lower % 2 === 0 ? lower : Math.round(size)
}

export const roundbank = defineFunction({
  name: 'ROUNDBANK', takes: ['number', 'number'], errors: 'passed',
  calculate: (_, number, digits) => Math.trunc(digits) < -308 ? 0 : roundTo(number, digits, nearestEven),
})
