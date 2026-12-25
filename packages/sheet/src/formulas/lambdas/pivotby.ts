import type { Scalar } from '../../model/cell.ts'
import { defineFunction } from '../../values/define-function.ts'
import { headedBy, headingsOf, linesOf, measuresOf, ordersIn, placesKept, worthOf } from '../../values/grouping.ts'
import { Block, LeftOut, failures, type Value } from '../../values/value.ts'

const mostCells = 4_000_000
export const pivotby = defineFunction({
  name: 'PIVOTBY',
  takes: [
    'array',
    'array',
    'array',
    'lambda',
    'number??',
    'number??',
    'arrays?',
    'number??',
    'arrays?',
    'arrays?',
    'number??',
  ],
  least: 4,
  gives: 'block',
  errors: 'swallowed',
  calculate: (
    desk,
    down,
    across,
    values,
    run,
    headers,
    downDepth = 1,
    downSort,
    acrossDepth = 1,
    acrossSort,
    filter,
    relative = 0,
  ) => {
    if (down.rows !== values.rows || across.rows !== values.rows) return failures.value
    const said = (value: Value | undefined): Block | undefined =>
        value === undefined || value instanceof LeftOut ? undefined : desk.block(value),
      headed = headedBy(headers, values, down.columns > 1 || across.columns > 1),
      measures = measuresOf(run, values.columns),
      downOrders = ordersIn(said(downSort), down.columns + measures.length),
      acrossOrders = ordersIn(said(acrossSort), across.columns + measures.length),
      by = Math.trunc(relative)
    if (headed === undefined || by < 0 || by > 2) return failures.value
    if (Math.abs(Math.trunc(downDepth)) > down.columns || Math.abs(Math.trunc(acrossDepth)) > across.columns)
      return failures.value
    const places = placesKept(down.rows, headed.from, said(filter))
    if ('error' in downOrders) return downOrders
    if ('error' in acrossOrders) return acrossOrders
    if ('error' in places) return places
    if (places.length === 0) return failures.calculation
    let compared: readonly number[] = places
    const worth = worthOf(desk, values, measures, () => compared),
      rowLines = linesOf({
        fields: down,
        places,
        orders: downOrders,
        depth: Math.trunc(downDepth),
        flat: false,
        worth,
      }),
      columnLines = linesOf({
        fields: across,
        places,
        orders: acrossOrders,
        depth: Math.trunc(acrossDepth),
        flat: false,
        worth,
      }),
      wide = down.columns + columnLines.length * measures.length
    if (rowLines.length * wide > mostCells) return desk.onlyExcelKnows()
    const rows: (readonly Scalar[])[] = [],
      blanks = Array.from({ length: down.columns }, () => ''),
      names = headingsOf(values, headed, 'Value')
    for (let c = 0; c < across.columns; c++)
      rows.push([...blanks, ...columnLines.flatMap((line) => measures.map(() => line.labels[c] ?? ''))])
    if (measures.length > 1 || headed.shown)
      rows.push([
        ...(headed.shown ? headingsOf(down, headed, 'Row Field') : blanks),
        ...columnLines.flatMap(() =>
          measures.map((m) =>
            run.several === undefined || run.several.length === values.columns ? (names[m.column] ?? '') : m.called,
          ),
        ),
      ])
    const inColumn = columnLines.map((line) => new Set(line.places))
    for (const line of rowLines) {
      const cells = columnLines.flatMap((column, i) => {
        const shared = line.places.filter((place) => inColumn[i]?.has(place) === true)
        compared = by === 0 ? column.places : by === 1 ? line.places : places
        return measures.map((_, m) => (shared.length === 0 ? '' : worth(shared, m)))
      })
      desk.spend(line.places.length * columnLines.length)
      rows.push([...line.labels, ...cells])
    }
    return new Block(rows.length, wide, rows.flat())
  },
})
