import { attribute, child, type Element } from '@office/ooxml'
import type { CellLook } from '../../layout/table-look.ts'
import type { Seat } from '../../model/table-grid.ts'
import { lengthOf, switchOf, twips, valueOf, wholeOf } from '../../model/tree.ts'
import { paragraph, table } from '../codes.data.ts'
import { code, codeWord, four, two, type Codes } from './bytes.ts'
import { newLine, oldLine, shadeCodes } from './line-codes.ts'

export interface PlacedCell {
  readonly seat: Seat
  readonly look: CellLook
  readonly from: number
  readonly to: number
}
export interface RowPlace {
  readonly row: Element
  readonly table: Element
  readonly cells: readonly PlacedCell[]
  readonly depth: number
}
const verticals: readonly string[] = ['top', 'center', 'bottom'],
  aligns: ReadonlyMap<string, number> = new Map([
    ['center', 1],
    ['right', 2],
    ['end', 2],
  ]),
  sides = ['top', 'left', 'bottom', 'right'] as const,
  directions: ReadonlyMap<string, number> = new Map([
    ['tbRl', 1],
    ['btLr', 3],
  ])
function cellFlags({ seat, look }: PlacedCell): number {
  const own = child(seat.cell, 'w:tcPr'),
    merge = seat.merge === 'none' ? 0 : seat.merge === 'start' ? 0x60 : 0x20
  return (
    ((directions.get(valueOf(own, 'w:textDirection') ?? '') ?? 0) << 2) |
    merge |
    (Math.max(0, verticals.indexOf(look.vertical)) << 7) |
    (3 << 9) |
    (switchOf(own, 'w:noWrap') === true ? 0x2000 : 0)
  )
}
export function rowEndCodes({ row, table: whole, cells, depth }: RowPlace): Codes {
  const own = child(row, 'w:trPr'),
    settings = child(whole, 'w:tblPr'),
    height = child(own, 'w:trHeight'),
    tall = twips(lengthOf(attribute(height, 'w:val')) ?? 0),
    align = aligns.get(valueOf(settings, 'w:jc') ?? 'left') ?? 0,
    first = cells[0]?.look.margin,
    gap = Math.round((twips(first?.left ?? 5.4) + twips(first?.right ?? 5.4)) / 2),
    edges = [cells[0]?.from ?? 0, ...cells.map(({ to }) => to)],
    shape = [
      cells.length,
      ...edges.flatMap((edge) => two(edge)),
      ...cells.flatMap((cell) => [
        ...two(cellFlags(cell)),
        ...two(cell.to - cell.from),
        ...sides.flatMap((side) => oldLine(cell.look.lines[side])),
      ]),
    ],
    on = (name: string): boolean => switchOf(own, name) === true,
    shades = cells.map(({ look }) => shadeCodes(look.fill)),
    out: number[] = [
      ...(depth > 1 ? code(paragraph.innerRowEnd, 1) : []),
      ...code(paragraph.rowEnd, 1),
      ...codeWord(table.oldAlign, align),
      ...codeWord(table.align, align),
      ...codeWord(table.gapHalf, gap),
      ...(tall > 0 ? codeWord(table.height, attribute(height, 'w:hRule') === 'exact' ? -tall : tall) : []),
      ...(on('w:cantSplit') ? [...code(table.oldWhole, 1), ...code(table.whole, 1)] : []),
      ...(on('w:tblHeader') ? code(table.heading, 1) : []),
      ...(switchOf(settings, 'w:bidiVisual') === true ? codeWord(table.rightToLeft, 1) : []),
      ...two(table.shape),
      ...two(shape.length + 1),
      ...shape,
    ]
  if (cells.some(({ look }) => look.fill !== undefined)) {
    out.push(...code(table.oldShade, ...shades.flatMap(({ old }) => old)))
    for (const [number, from] of [
      [table.shade, 0],
      [table.moreShade, 22],
      [table.lastShade, 44],
    ] as const) {
      const some = shades.slice(from, from + 22)
      if (some.length > 0) out.push(...code(number, ...some.flatMap(({ now }) => now)))
    }
  }
  cells.forEach(({ look, seat }, i) => {
    sides.forEach((side, bit) => {
      if (look.lines[side] !== undefined)
        out.push(...code(table.oneCell, i, i + 1, 1 << bit, ...newLine(look.lines[side])))
    })
    const margins = child(child(seat.cell, 'w:tcPr'), 'w:tcMar')
    sides.forEach((side, bit) => {
      if (margins !== undefined || side === 'top' || side === 'bottom')
        if (look.margin[side] > 0 || margins !== undefined)
          out.push(...code(table.padding, i, i + 1, 1 << bit, 3, ...two(twips(look.margin[side]))))
    })
  })
  return out
}
export const mostCells = 63
export const rowsDown = (seats: readonly (readonly Seat[])[], seat: Seat): number => {
  let deep = 1
  while (seats[seat.row + deep]?.some((one) => one.column === seat.column && one.merge === 'goes-on') === true) deep++
  return deep
}
export const spanOf = (row: Element, name: 'w:gridBefore' | 'w:gridAfter'): number =>
  wholeOf(valueOf(child(row, 'w:trPr'), name)) ?? 0
export const innerCellCodes = (depth: number): Codes => (depth > 1 ? code(paragraph.innerCell, 1) : [])
export const depthCodes = (depth: number): Codes => [
  ...code(paragraph.inTable, 1),
  ...code(paragraph.depth, ...four(depth)),
]
