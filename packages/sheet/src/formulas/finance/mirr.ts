import { defineFunction } from '../../values/define-function.ts'
import { numbersIn } from '../../values/samples.ts'
import { failures } from '../../values/value.ts'
import { power } from '@office/core'

export const mirr = defineFunction({
  name: 'MIRR', takes: ['values', 'number', 'number'], errors: 'passed',
  calculate: (desk, flows, borrowing, investing) => {
    const found = numbersIn(desk, [flows])
    if ('error' in found) return found
    let paid = 0, earned = 0
    for (const [i, flow] of found.entries()) { if (flow < 0) paid += flow / power(1 + borrowing, i); else earned += flow * power(1 + investing, found.length - 1 - i) }
    if (found.length < 2 || paid === 0 || investing === -1 || !Number.isFinite(paid)) return failures.zero
    const rate = power(-earned / paid, 1 / (found.length - 1)) - 1
    return Number.isFinite(rate) ? rate : failures.number
  },
})
