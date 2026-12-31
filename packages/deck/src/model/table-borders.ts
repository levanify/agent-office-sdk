import { child, element, withChild, type Element } from '@office/ooxml'
import { order } from './order.data.ts'
import { withLine, type LineInput } from './style-input.ts'
import { mapCells, type CellRange } from './table-cells.ts'
import { cellSides, type SideName } from './table-look.ts'
import { ownersOf } from './table-shape.ts'

type Line = typeof LineInput.Type
export type Borders = { readonly [side in SideName | 'all']?: Line | undefined }
const beyond = { left: [0, -1, 'right'], right: [0, 1, 'left'], top: [-1, 0, 'bottom'], bottom: [1, 0, 'top'] } as const

function withBorder(cell: Element, side: SideName, line: Line): Element {
  const settings = child(cell, 'a:tcPr') ?? element('a:tcPr'),
    name = cellSides[side]
  return withChild(
    cell,
    withChild(
      settings,
      withLine(child(settings, name), line === 'none' ? line : { colour: { theme: 'dark1' }, width: 1, ...line }, name),
      order.cellSettings,
    ),
    order.cell,
  )
}
export function withBorders(table: Element, range: CellRange, borders: Borders): Element {
  const owners = ownersOf(table),
    within = (row: number, column: number): boolean =>
      row >= range.top && row <= range.bottom && column >= range.left && column <= range.right
  const asked = (row: number, column: number, side: SideName): Line | undefined => {
    const owner = owners[row]?.[column]
    return owner !== undefined && (within(row, column) || within(owner.row, owner.column))
      ? (borders[side] ?? borders.all)
      : undefined
  }
  return mapCells(table, (cell, row, column) =>
    (['left', 'right', 'top', 'bottom'] as const).reduce((now, side) => {
      const [down, across, facing] = beyond[side],
        mine = owners[row]?.[column],
        next = owners[row + down]?.[column + across],
        isInside = mine !== undefined && mine === next
      const own = asked(row, column, side),
        theirs = asked(row + down, column + across, facing),
        line = side === 'left' || side === 'top' ? (theirs ?? own) : (own ?? theirs)
      return line === undefined || isInside ? now : withBorder(now, side, line)
    }, cell),
  )
}
