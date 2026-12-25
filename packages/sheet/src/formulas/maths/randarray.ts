import { mostColumns, mostRows } from '../../model/ids.ts'
import { made } from '../../values/block-parts.ts'
import { defineFunction } from '../../values/define-function.ts'
import { failures } from '../../values/value.ts'

export const randarray = defineFunction({
  name: 'RANDARRAY',
  takes: ['number??', 'number??', 'number??', 'number??', 'truth??'],
  least: 0,
  gives: 'block',
  errors: 'passed',
  asks: ['draws'],
  calculate: (desk, down = 1, across = 1, from = 0, to = 1, whole = false) => {
    const rows = Math.trunc(down),
      columns = Math.trunc(across)
    if (rows > mostRows || columns > mostColumns) return failures.number
    const low = whole ? Math.ceil(from) : from,
      high = whole ? Math.floor(to) : to
    if (rows < 0 || columns < 0 || low > high) return failures.value
    if (rows === 0 || columns === 0) return failures.calculation
    if (!Number.isFinite(high - low)) return failures.number
    desk.spend(rows * columns)
    return made(desk, rows, columns, () =>
      whole ? low + Math.floor(desk.random() * (high - low + 1)) : low + desk.random() * (high - low),
    )
  },
})
