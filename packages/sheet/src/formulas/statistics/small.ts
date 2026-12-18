import { defineFunction } from '../../values/define-function.ts'
import { ascending, numbersIn } from '../../values/samples.ts'
import { failures } from '../../values/value.ts'

export const small = defineFunction({
  name: 'SMALL', takes: ['values', 'number'], errors: 'passed',
  calculate: (desk, among, position) => {
    const found = numbersIn(desk, [among]), place = Math.ceil(position)
    return 'error' in found ? found : place < 1 ? failures.number : ascending(found)[place - 1] ?? failures.number
  },
})
