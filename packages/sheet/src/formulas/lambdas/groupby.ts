import type { Scalar } from '../../model/cell.ts'
import { defineFunction } from '../../values/define-function.ts'
import { headedBy, headingsOf, linesOf, measuresOf, ordersIn, placesKept, worthOf } from '../../values/grouping.ts'
import { Block, LeftOut, failures } from '../../values/value.ts'

export const groupby = defineFunction({
  name: 'GROUPBY',
  takes: ['array', 'array', 'lambda', 'number??', 'number??', 'arrays?', 'arrays?', 'number??'],
  least: 3,
  gives: 'block',
  errors: 'swallowed',
  calculate: (desk, fields, values, run, headers, depth = 1, sorting, filter, relation = 0) => {
    if (fields.rows !== values.rows) return failures.value
    const headed = headedBy(headers, values, fields.columns > 1),
      measures = measuresOf(run, values.columns),
      orders = ordersIn(
        sorting === undefined || sorting instanceof LeftOut ? undefined : desk.block(sorting),
        fields.columns + measures.length,
      ),
      flat = Math.trunc(relation) === 1,
      wanted = Math.trunc(depth)
    if (headed === undefined || (flat && Math.abs(wanted) > 1) || Math.abs(wanted) > fields.columns)
      return failures.value
    const places = placesKept(
      fields.rows,
      headed.from,
      filter === undefined || filter instanceof LeftOut ? undefined : desk.block(filter),
    )
    if ('error' in orders) return orders
    if ('error' in places) return places
    if (places.length === 0) return failures.calculation
    const worth = worthOf(desk, values, measures, () => places),
      lines = linesOf({ fields, places, orders, depth: wanted, flat, worth }),
      rows: (readonly Scalar[])[] = []
    if (headed.shown) {
      const names = headingsOf(values, headed, 'Value')
      rows.push([...headingsOf(fields, headed, 'Row Field'), ...measures.map((m) => names[m.column] ?? '')])
    }
    if (run.several !== undefined)
      rows.push([...Array.from({ length: fields.columns }, () => ''), ...measures.map((m) => m.called)])
    for (const line of lines) rows.push([...line.labels, ...measures.map((_, i) => worth(line.places, i))])
    return new Block(rows.length, fields.columns + measures.length, rows.flat())
  },
})
