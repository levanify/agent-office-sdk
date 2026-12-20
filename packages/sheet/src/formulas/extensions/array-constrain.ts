import { part } from '../../values/block-parts.ts'
import { defineFunction } from '../../values/define-function.ts'
import { failures } from '../../values/value.ts'

export const arrayConstrain = defineFunction({
  name: 'ARRAY_CONSTRAIN', takes: ['array', 'number', 'number'], gives: 'block', errors: 'swallowed',
  calculate: (_, from, down, across) => {
    const rows = Math.min(from.rows, Math.trunc(down)), columns = Math.min(from.columns, Math.trunc(across))
    return rows < 1 || columns < 1 ? failures.value : part(from, 0, 0, rows, columns)
  },
})
