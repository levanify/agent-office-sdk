import { defineFunction } from '../../values/define-function.ts'
import { digits15 } from '../../values/rounding.ts'
import { failures } from '../../values/value.ts'

const surelyWorks = 1_125_900_000_000, tooLarge = 1_125_899_906_842_624
export const mod = defineFunction({
  name: 'MOD', takes: ['number', 'number'], errors: 'passed',
  calculate: (desk, x, by) => {
    if (by === 0) return failures.zero
    const times = x / by, whole = Math.floor(times)
    if (Math.abs(times) >= tooLarge) return failures.number
    if (Math.abs(times) >= surelyWorks || whole !== Math.floor(digits15(times))) return desk.onlyExcelKnows()
    return x - by * whole
  },
})
