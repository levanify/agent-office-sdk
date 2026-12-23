import { refuse, type Context, type Refusal } from '@office/core'
import { emptied, joinedCell, unjoined } from './span-paragraphs.ts'
import { numberAt, withAttributes, withChildren, type Element } from '@office/ooxml'
import {
  acrossOf,
  bareCell,
  cellsOf,
  downOf,
  gridOf,
  isCovered,
  newColumn,
  newRow,
  rowsOf,
  span,
  withGrid,
  withRows,
  type CellRange,
} from './table-cells.ts'

interface Owner {
  readonly row: number
  readonly column: number
  readonly across: number
  readonly down: number
}
export function ownersOf(table: Element): readonly (readonly Owner[])[] {
  const rows = rowsOf(table),
    columns = gridOf(table).length,
    owners = rows.map(() => Array.from<Owner | undefined>({ length: columns }))
  rows.forEach((r, row) => {
    cellsOf(r).forEach((cell, column) => {
      if (isCovered(cell)) return
      const owner = { row, column, across: acrossOf(cell), down: downOf(cell) }
      for (let y = row; y < Math.min(rows.length, row + owner.down); y++)
        for (let x = column; x < Math.min(columns, column + owner.across); x++) {
          const line = owners[y]
          if (line !== undefined) line[x] = owner
        }
    })
  })
  return owners.map((line, row) => line.map((owner, column) => owner ?? { row, column, across: 1, down: 1 }))
}
const blank: Element = { name: 'a:tc', attributes: {}, children: [] } as const
export function restated(
  rows: readonly (readonly { readonly cell: Element; readonly owner: string }[])[],
): readonly (readonly Element[])[] {
  return rows.map((line, y) =>
    line.map(({ cell, owner }, x) => {
      const left = line[x - 1]?.owner === owner,
        above = rows[y - 1]?.[x]?.owner === owner
      let across = 1,
        down = 1
      if (!left) while (line[x + across]?.owner === owner) across++
      if (!above) while (rows[y + down]?.[x]?.owner === owner) down++
      return span(cell, across, down, { across: left, down: above })
    }),
  )
}
const key = (o: Owner): string => `${o.row}/${o.column}`
interface Placed {
  readonly cell: Element
  readonly owner: string
}
const placedRows = (table: Element): readonly (readonly Placed[])[] => {
  const owners = ownersOf(table),
    columns = gridOf(table).length
  return rowsOf(table).map((r, y) =>
    Array.from({ length: columns }, (_, x) => ({
      cell: cellsOf(r)[x] ?? blank,
      owner: key(owners[y]?.[x] ?? { row: y, column: x, across: 1, down: 1 }),
    })),
  )
}
function rebuilt(table: Element, frames: readonly Element[], lines: readonly (readonly Placed[])[]): Element {
  const cells = restated(lines)
  return withRows(
    table,
    frames.map((frame, y) =>
      withChildren(frame, [
        ...(cells[y] ?? []),
        ...frame.children.filter((c) => typeof c !== 'string' && c.name !== 'a:tc'),
      ]),
    ),
  )
}

export function withInsertedRows(
  table: Element,
  before: number,
  count: number,
  context: Pick<Context, 'ids'>,
): Element {
  const rows = rowsOf(table),
    lines = placedRows(table),
    like = rows[before > 0 ? before - 1 : 0],
    likeLine = lines[before > 0 ? before - 1 : 0] ?? []
  const height = numberAt(like, 'h') ?? 370_840,
    added = Array.from({ length: count }, () => newRow(height, [], context))
  const line = (n: number): readonly Placed[] =>
    likeLine.map((p, x) => {
      const below = lines[before]?.[x],
        above = lines[before - 1]?.[x]
      const inside = below !== undefined && above !== undefined && below.owner === above.owner
      return {
        cell: bareCell(ownerCell(table, p.owner) ?? p.cell),
        owner: inside ? below.owner : `new${n}/${p.owner.split('/')[1] ?? x}`,
      }
    })
  return rebuilt(
    table,
    [...rows.slice(0, before), ...added, ...rows.slice(before)],
    [...lines.slice(0, before), ...added.map((_, n) => line(n)), ...lines.slice(before)],
  )
}
const ownerCell = (table: Element, owner: string): Element | undefined => {
  const [row, column] = owner.split('/').map(Number),
    line = rowsOf(table)[row ?? 0]
  return line === undefined ? undefined : cellsOf(line)[column ?? 0]
}

export function withInsertedColumns(
  table: Element,
  before: number,
  count: number,
  widths: 'squeeze' | 'grow',
  context: Pick<Context, 'ids'>,
): Element {
  const grid = gridOf(table),
    lines = placedRows(table),
    from = before > 0 ? before - 1 : 0,
    width = numberAt(grid[from], 'w') ?? 914_400,
    total = grid.reduce((sum, g) => sum + (numberAt(g, 'w') ?? 0), 0)
  const by = widths === 'squeeze' && total > 0 ? total / (total + width * count) : 1,
    scaled = (w: number): number => Math.round(w * by)
  const columns = [
    ...grid.slice(0, before),
    ...Array.from({ length: count }, () => newColumn(width, context)),
    ...grid.slice(before),
  ].map((g) => withAttributes(g, { w: scaled(numberAt(g, 'w') ?? 0) }))
  const next = lines.map((line) => {
    const like = line[from],
      left = line[before - 1],
      right = line[before],
      inside = left !== undefined && right !== undefined && left.owner === right.owner
    const added = Array.from({ length: count }, (_, n): Placed => ({
      cell: bareCell(like === undefined ? undefined : (ownerCell(table, like.owner) ?? like.cell)),
      owner: inside ? right.owner : `${like?.owner.split('/')[0] ?? 0}/new${n}`,
    }))
    return [...line.slice(0, before), ...added, ...line.slice(before)]
  })
  return rebuilt(withGrid(table, columns), rowsOf(table), next)
}
function moveOwners(table: Element, lines: readonly (readonly Placed[])[]): readonly (readonly Placed[])[] {
  const seen = new Set<string>()
  return lines.map((line) =>
    line.map((p) => {
      if (seen.has(p.owner)) return p
      seen.add(p.owner)
      return { ...p, cell: isCovered(p.cell) ? (ownerCell(table, p.owner) ?? p.cell) : p.cell }
    }),
  )
}
export function withoutRows(table: Element, gone: ReadonlySet<number>): Element {
  const stays = (_: unknown, row: number): boolean => !gone.has(row)
  return rebuilt(table, rowsOf(table).filter(stays), moveOwners(table, placedRows(table).filter(stays)))
}
export function withoutColumns(table: Element, gone: ReadonlySet<number>): Element {
  const stays = (_: unknown, column: number): boolean => !gone.has(column)
  return rebuilt(
    withGrid(table, gridOf(table).filter(stays)),
    rowsOf(table),
    moveOwners(
      table,
      placedRows(table).map((line) => line.filter(stays)),
    ),
  )
}
export function mergedCells(table: Element, range: CellRange): Element | Refusal<'invalid'> {
  const lines = placedRows(table),
    chosen = lines.slice(range.top, range.bottom + 1).flatMap((line) => line.slice(range.left, range.right + 1)),
    owners = new Set(chosen.map((p) => p.owner))
  if (range.top === range.bottom && range.left === range.right)
    return refuse('invalid', 'Name at least two cells, such as A1:B1')
  const crosses = lines.some((line, y) =>
    line.some(
      (p, x) => owners.has(p.owner) && (y < range.top || y > range.bottom || x < range.left || x > range.right),
    ),
  )
  if (crosses)
    return refuse('invalid', 'A cell that is already merged reaches outside those cells. They do not make a rectangle')
  const first = chosen[0]
  if (first === undefined) return refuse('invalid', 'There are no cells there')
  const joined = joinedCell(
    table,
    first.cell,
    chosen.map((p) => p.cell),
    range.top,
    range.left,
    range.right - range.left + 1,
  )
  return rebuilt(
    table,
    rowsOf(table),
    lines.map((line, y) =>
      line.map((p, x) =>
        y < range.top || y > range.bottom || x < range.left || x > range.right
          ? p
          : { owner: 'joined', cell: y === range.top && x === range.left ? joined : emptied(p.cell) },
      ),
    ),
  )
}
export function splitCells(table: Element, range: CellRange): Element | Refusal<'invalid'> {
  const lines = placedRows(table),
    inside = (y: number, x: number): boolean =>
      y >= range.top && y <= range.bottom && x >= range.left && x <= range.right
  const owners = new Set(lines.flatMap((line, y) => line.filter((_, x) => inside(y, x)).map((p) => p.owner))),
    all = lines.flat().filter((p) => owners.has(p.owner)).length
  if (all === owners.size) return refuse('invalid', 'None of those cells is merged')
  return rebuilt(table, rowsOf(table), unjoined(table, lines, owners))
}
