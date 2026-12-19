import { mostColumns, mostRows } from '../../model/ids.ts'
import { made } from '../../values/block-parts.ts'
import { defineFunction } from '../../values/define-function.ts'
import { failures } from '../../values/value.ts'

export const expand = defineFunction({
  name: 'EXPAND', takes: ['array', 'number??', 'number??', 'value??'], least: 2, gives: 'block', errors: 'swallowed',
  calculate: (desk, from, down, across, padding = failures.missing) => {
    const rows = Math.trunc(down ?? from.rows), columns = Math.trunc(across ?? from.columns)
    if (rows < from.rows || columns < from.columns) return failures.value
    if (rows > mostRows || columns > mostColumns) return failures.number
    return made(desk, rows, columns, (r, c) => r < from.rows && c < from.columns ? from.at(r, c) ?? 0 : padding)
  },
})
