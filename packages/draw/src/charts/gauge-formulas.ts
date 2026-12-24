import { rowsMissing, type DataCell } from './data-cells.ts'
import { isBand, limitAngles, limitsWrong, upperHalf, type GaugePart } from './gauge-values.ts'

export interface DialCells {
  readonly count: number
  readonly left: string
  readonly inOrder: string
  readonly dial: (row: number) => string
  readonly format: (row: number) => string | undefined
}
const holds = ({ left, inOrder }: DialCells): string => `AND(${left}=0,MIN(${inOrder})=1)`
const shown = ({ count, dial }: DialCells): string => `MAX(${dial(1)},MIN(${dial(count - 1)},${dial(0)}))`

export function orderCell({ count, dial }: DialCells, row: number): DataCell {
  const here = dial(row),
    before = dial(row - 1)
  if (row === 0) return { value: count < 3 ? 0 : 1 }
  return {
    formula:
      row === 1
        ? `IF(ISNUMBER(${here}),1,0)`
        : `IF(ISNUMBER(${here}),IF(ISNUMBER(${before}),IF(${here}>${before},1,0),0),0)`,
  }
}
export function dialText(cells: DialCells, row: number): DataCell {
  const { left, dial, format } = cells
  return row === 0
    ? {
        format: format(0),
        formula: `IF(${left}<>0,"${rowsMissing}",IF(${holds(cells)},IF(ISNUMBER(${dial(0)}),${dial(0)},""),"${limitsWrong}"))`,
      }
    : {}
}
export function limitText(cells: DialCells, row: number): DataCell {
  const last = cells.count - 1,
    from = row === 1 ? last : row === last ? 1 : undefined
  return from === undefined || cells.count < 3
    ? {}
    : { format: cells.format(from), formula: `IF(${holds(cells)},${cells.dial(from)},"")` }
}
export function gaugeCell(part: GaugePart, cells: DialCells, row: number): DataCell {
  const { count, dial, format } = cells,
    last = count - 1,
    when = (value: string): DataCell =>
      count < 3 ? { value: 0 } : { format: format(1), formula: `IF(${holds(cells)},${value},0)` },
    least = dial(1),
    most = dial(last)
  switch (part) {
    case 'text':
      return { value: row === 0 || row === last ? upperHalf : 0 }
    case 'limits':
      return {
        value: row === 0 ? limitAngles.gap : row === 1 ? limitAngles.most : row === last ? limitAngles.least : 0,
      }
    case 'bands':
      return row === last
        ? when(`${most}-${least}`)
        : isBand(row, count)
          ? when(`${dial(row + 1)}-${dial(row)}`)
          : { value: 0 }
    case 'value':
      return row === last
        ? when(`${most}-${least}`)
        : row === 0
          ? when(`IF(ISNUMBER(${dial(0)}),${shown(cells)}-${least},0)`)
          : row === 1
            ? when(`${most}-IF(ISNUMBER(${dial(0)}),${shown(cells)},${least})`)
            : { value: 0 }
  }
}
