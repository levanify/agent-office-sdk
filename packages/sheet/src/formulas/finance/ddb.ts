import { defineFunction } from '../../values/define-function.ts'
import { declineIn } from '../../values/depreciation.ts'
import { failures } from '../../values/value.ts'

export const ddb = defineFunction({
  name: 'DDB', takes: ['number', 'number', 'number', 'number', 'number?'], errors: 'passed',
  calculate: (_, cost, salvage, life, period, factor = 2) => (cost < 0 || salvage < 0 || life <= 0 || period <= 0 || period > life || factor <= 0 ? failures.number : declineIn({ cost, salvage, life }, Math.max(period, 1), factor)),
})
