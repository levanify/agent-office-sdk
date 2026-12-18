import { defineFunction } from '../../values/define-function.ts'
import { textsIn } from '../../values/joining.ts'
import { fitting } from '../../values/text-length.ts'

export const concat = defineFunction({
  name: 'CONCAT', takes: ['arrays*'], least: 1, errors: 'passed',
  calculate: (desk, inputs) => { const found = textsIn(desk, inputs, 'left out'); return 'error' in found ? found : fitting(found.map((f) => f.texts.join('')).join('')) },
})
