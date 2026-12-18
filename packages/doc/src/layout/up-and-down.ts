import type { CellSeat, SeatedText } from './draw-strips.ts'

interface Unit<Line> { readonly left: number; readonly right: number; readonly top: number; readonly bottom: number; readonly line: Line; readonly cell: CellSeat | undefined }
export function cellsAround(cell: CellSeat | undefined): readonly CellSeat[] { const out: CellSeat[] = []; for (let c = cell; c !== undefined; c = c.outer) out.push(c); return out }
export const isIn = (line: Pick<SeatedText, 'cell'>, cell: CellSeat): boolean => cellsAround(line.cell).includes(cell)

function unitOf<Line extends SeatedText>(line: Line, container: CellSeat | undefined): Unit<Line> {
  const around = cellsAround(line.cell), at = container === undefined ? around.length : around.indexOf(container), cell = around[at - 1]
  if (cell !== undefined) return { left: cell.x, right: cell.x + cell.width, top: cell.y, bottom: cell.y + cell.height, line, cell }
  return { left: line.x, right: line.x + (line.strip.laid.lines[line.strip.line]?.width ?? 0), top: line.y, bottom: line.y + line.strip.height, line, cell }
}
export function firstLine<Line extends SeatedText>(lines: readonly Line[], container: CellSeat | undefined, x: number, by: 1 | -1): Line | undefined {
  const units = lines.map((l) => unitOf(l, container)), edge = by > 0 ? Math.min(...units.map((u) => u.top)) : Math.max(...units.map((u) => u.bottom)), row = units.filter((u) => Math.abs((by > 0 ? u.top : u.bottom) - edge) < 0.5)
  let best: Unit<Line> | undefined, least = Number.POSITIVE_INFINITY
  for (const u of row) { const far = x < u.left ? u.left - x : x > u.right ? x - u.right : 0; if (far < least) { least = far; best = u } }
  if (best?.cell === undefined) return best?.line
  const { cell } = best
  return firstLine(lines.filter((l) => isIn(l, cell)), cell, x, by)
}
