import { defineFunction } from '../../values/define-function.ts'
import { declineBetween } from '../../values/depreciation.ts'
import { failures } from '../../values/value.ts'

export const vdb = defineFunction({
  name: 'VDB', takes: ['number', 'number', 'number', 'number', 'number', 'number??', 'truth?'], errors: 'passed',
  calculate: (desk, cost, salvage, life, from, to, factor = 2, onlyDecline = false) => {
    if (cost < 0 || salvage < 0 || life < 0 || from < 0 || to > life || from > to || factor < 0) return failures.number
    desk.spend(Math.min(to, life))
    return life === 0 ? failures.zero : declineBetween({ cost, salvage, life }, from, to, factor, onlyDecline ? 'only decline' : 'switch to straight line')
  },
})
