import { addAll } from '../model/extremes.ts'
import { rectangle, type Frame, type Instruction } from '@office/draw'
import { columnLetters, type Box } from '../model/address.ts'
import type { Cell } from '../model/cell.ts'
import type { ColumnKey, RowKey } from '../model/ids.ts'
import type { Borders, Fill } from '../model/style.ts'
import type { BorderStep, RowPicture } from './row-pictures.ts'
import { diagonals, stronger } from './borders.ts'
import { isBlank } from './cell-content.ts'
import type { CellPicture } from './cell-text.ts'
import { drawBar } from './data-bars.ts'
import type { Dressed } from './dress.ts'
import { drawFill, isFilled } from './fills.ts'
import { drawIcon, iconSize } from './icons.ts'
import type { SheetMetrics } from './sheet-metrics.ts'

export interface Shown {
  readonly rows: readonly number[]
  readonly columns: readonly number[]
}
const iconPlace = (across: string): 'left' | 'center' | 'right' =>
  across === 'left' || across === 'right' ? across : 'center'
export interface CellLayers {
  readonly grid: string
  readonly fills: readonly Instruction[]
  readonly borders: readonly Instruction[]
  readonly texts: readonly Instruction[]
}
export interface Spot {
  readonly row: number
  readonly column: number
  readonly rowKey: RowKey
  readonly columnKey: ColumnKey
  readonly cell: Cell | undefined
  readonly merge: Box | undefined
  readonly dressed: Dressed
  readonly left: number
  readonly right: number
  readonly top: number
  readonly bottom: number
}
interface FillRun {
  readonly fill: Fill
  readonly frame: Frame
}
const pixel = 0.75,
  farthest = 400

export function drawCells(metrics: SheetMetrics, shown: Shown): CellLayers {
  const seen = new Set<string>()
  const firstMerge = (merge: Box): boolean => {
    const key = `${merge.fromRow},${merge.fromColumn}`
    if (seen.has(key)) return false
    seen.add(key)
    return true
  }
  const keys = shown.columns.map((c) => metrics.sheet.columns.keyAt(c))
  return metrics.rowPictures.draw(metrics, shown, (row, above) =>
    new RowDrawing(metrics, shown.columns, keys, firstMerge, above).draw(row),
  )
}
class RowDrawing {
  readonly #metrics: SheetMetrics
  readonly #columns: readonly number[]
  readonly #borders: BorderStep[] = []
  readonly #fills: FillRun[] = []
  readonly #bars: Instruction[] = []
  readonly #slants: Instruction[] = []
  readonly #texts: Instruction[] = []
  readonly #firstMerge: (merge: Box) => boolean
  readonly #columnKeys: readonly (ColumnKey | undefined)[]
  #grid = ''
  readonly #crossed = new Set<number>()
  readonly #above: readonly (Spot | undefined)[]
  constructor(
    metrics: SheetMetrics,
    columns: readonly number[],
    keys: readonly (ColumnKey | undefined)[],
    firstMerge: (merge: Box) => boolean,
    above: readonly (Spot | undefined)[],
  ) {
    this.#metrics = metrics
    this.#columns = columns
    this.#columnKeys = keys
    this.#firstMerge = firstMerge
    this.#above = above
  }
  #spot(
    row: number,
    column: number,
    rowKey: RowKey,
    columnKey: ColumnKey,
    cells: ReadonlyMap<ColumnKey, Cell> | undefined,
    top: number,
    bottom: number,
  ): Spot {
    const { columns, merges, dress } = this.#metrics,
      cell = cells?.get(columnKey),
      left = columns.start(column)
    return {
      row,
      column,
      rowKey,
      columnKey,
      cell,
      merge: merges.at(row, column),
      dressed: dress.at(row, column, cell),
      left,
      right: left + columns.size(column),
      top,
      bottom,
    }
  }
  draw(row: number): RowPicture | undefined {
    const { sheet, rows } = this.#metrics,
      key = sheet.rows.keyAt(row)
    if (key === undefined) return undefined
    const cells = sheet.cellsIn(key),
      top = rows.start(row),
      bottom = top + rows.size(row),
      spots = this.#columns.map((column, i) => {
        const c = this.#columnKeys[i]
        return c === undefined ? undefined : this.#spot(row, column, key, c, cells, top, bottom)
      })
    for (const spot of spots) if (spot !== undefined) this.#fill(spot)
    for (const spot of spots) if (spot !== undefined) this.#text(spot)
    this.#fromOutside(row, cells, spots)
    this.#edges(spots)
    return {
      spots,
      grid: this.#grid,
      borders: this.#borders,
      slants: this.#slants,
      fills: this.#fills.flatMap((run) => drawFill(run.fill, run.frame, this.#metrics.looks)),
      bars: this.#bars,
      texts: this.#texts,
    }
  }
  #fill(spot: Spot): void {
    const { merge, row, column } = spot
    if (merge !== undefined && !this.#firstMerge(merge)) return
    if (merge !== undefined && (row !== merge.fromRow || column !== merge.fromColumn)) {
      const first = this.#metrics.cellAt(merge.fromRow, merge.fromColumn),
        dressed = this.#metrics.dress.at(merge.fromRow, merge.fromColumn, first)
      this.#paint(dressed, this.#metrics.frameOf(merge))
      if (first !== undefined)
        this.#write(first, dressed, this.#metrics.frameOf(merge), merge.fromRow, merge.fromColumn, true)
      return
    }
    this.#paint(
      spot.dressed,
      merge === undefined
        ? { x: spot.left, y: spot.top, width: spot.right - spot.left, height: spot.bottom - spot.top }
        : this.#metrics.frameOf(merge),
    )
  }
  #paint({ look, rule }: Dressed, frame: Frame): void {
    const { fill } = look.style
    if (isFilled(fill)) {
      const { x, y, width, height } = frame,
        last = this.#fills.at(-1)
      if (
        last !== undefined &&
        last.fill === fill &&
        last.frame.y === y - pixel &&
        last.frame.height === height + pixel &&
        Math.abs(last.frame.x + last.frame.width - x) < 0.01 &&
        fill.pattern === 'solid'
      )
        this.#fills[this.#fills.length - 1] = { fill, frame: { ...last.frame, width: last.frame.width + width } }
      else
        this.#fills.push({ fill, frame: { x: x - pixel, y: y - pixel, width: width + pixel, height: height + pixel } })
    }
    if (rule?.bar !== undefined) addAll(this.#bars, drawBar(rule.bar, frame))
    addAll(this.#slants, diagonals(look.style.borders, frame, this.#metrics.looks))
  }
  #text(spot: Spot): void {
    const { merge, row, column, cell } = spot
    if (cell === undefined || (merge !== undefined && (row !== merge.fromRow || column !== merge.fromColumn))) return
    const frame =
      merge === undefined
        ? { x: spot.left, y: spot.top, width: spot.right - spot.left, height: spot.bottom - spot.top }
        : this.#metrics.frameOf(merge)
    this.#write(cell, spot.dressed, frame, row, column, merge !== undefined)
  }
  #write(cell: Cell, { look, rule }: Dressed, frame: Frame, row: number, column: number, merged: boolean): void {
    if (rule?.icon !== undefined)
      addAll(
        this.#texts,
        drawIcon(rule.icon, frame, rule.valueHidden ? iconPlace(look.style.alignment.across) : 'left'),
      )
    const across =
      !merged && look.style.alignment.across === 'centerContinuous' ? this.#continued(row, column, frame) : frame
    const picture = this.#metrics.pictures.of(this.#metrics.formulas.inPlace(cell, row, column), look, across, {
      hidden: rule?.valueHidden === true,
      inset: rule?.icon === undefined ? 0 : iconSize,
      of: `${columnLetters(column)}${row}`,
      roomLeft: (need) => (merged ? 0 : this.#room(row, column, -1, need)),
      roomRight: (need) => (merged ? 0 : this.#room(row, column, 1, need)),
    })
    addAll(this.#texts, picture.instructions)
    if (!merged) this.#cross(picture, across, frame)
  }
  #cross(picture: CellPicture, across: Frame, frame: Frame): void {
    const left = Math.min(picture.left, across.x),
      right = Math.max(picture.right, across.x + across.width)
    if (left >= frame.x && right <= frame.x + frame.width) return
    const { columns } = this.#metrics
    for (const column of this.#columns) {
      const end = columns.end(column)
      if (end > left + 0.5 && end < right - 0.5) this.#crossed.add(column)
    }
  }
  #continued(row: number, column: number, frame: Frame): Frame {
    const { columns, dress } = this.#metrics
    let width = frame.width
    for (let next = column + 1; next <= columns.length && next - column < farthest; next++) {
      const cell = this.#metrics.cellAt(row, next)
      if (!isBlank(cell) || dress.at(row, next, cell).look.style.alignment.across !== 'centerContinuous') break
      width += columns.size(next)
    }
    return { ...frame, width }
  }
  #room(row: number, column: number, step: 1 | -1, need: number): number {
    const { columns, merges, sheet } = this.#metrics,
      key = sheet.rows.keyAt(row),
      cells = key === undefined ? undefined : sheet.cellsIn(key)
    let room = 0
    for (
      let next = column + step;
      next >= 1 && next <= columns.length && room < need && Math.abs(next - column) < farthest;
      next += step
    ) {
      const at = sheet.columns.keyAt(next)
      if (at === undefined || !isBlank(cells?.get(at)) || merges.at(row, next) !== undefined) break
      room += columns.size(next)
    }
    return room
  }
  #fromOutside(
    row: number,
    cells: ReadonlyMap<ColumnKey, Cell> | undefined,
    spots: readonly (Spot | undefined)[],
  ): void {
    const first = this.#columns[0],
      last = this.#columns.at(-1)
    if (cells === undefined || first === undefined || last === undefined) return
    const { columns, rows, sheet, dress, merges } = this.#metrics,
      look = (from: number, step: 1 | -1, edge: Spot | undefined): void => {
        if (edge === undefined || !isBlank(edge.cell) || edge.merge !== undefined) {
          if (!(edge?.dressed.look.style.alignment.across === 'centerContinuous' && isBlank(edge.cell))) return
        }
        for (let next = from; next >= 1 && next <= columns.length && Math.abs(next - from) < farthest; next += step) {
          const at = sheet.columns.keyAt(next),
            cell = at === undefined ? undefined : cells.get(at)
          if (isBlank(cell)) continue
          if (cell !== undefined && merges.at(row, next) === undefined && columns.size(next) > 0)
            this.#write(
              cell,
              dress.at(row, next, cell),
              { x: columns.start(next), y: rows.start(row), width: columns.size(next), height: rows.size(row) },
              row,
              next,
              false,
            )
          return
        }
      }
    look(first - 1, -1, spots[0])
    look(last + 1, 1, spots.at(-1))
  }
  #edges(spots: readonly (Spot | undefined)[]): void {
    spots.forEach((spot, i) => {
      if (spot === undefined) return
      const { merge, row, column, left, right, top, bottom } = spot,
        { borders, fill } = spot.dressed.look.style,
        next = spots[i + 1],
        above = this.#above[i]
      const inside = {
        right: merge !== undefined && column < merge.toColumn,
        bottom: merge !== undefined && row < merge.toRow,
        left: merge !== undefined && column > merge.fromColumn,
        top: merge !== undefined && row > merge.fromRow,
      }
      if (i === 0 && !inside.left)
        this.#borders.push(['down', left, top, bottom, stronger(this.#before(spot)?.right, borders.left)])
      if (!inside.right) {
        const line = stronger(
          borders.right,
          next === undefined ? this.#after(spot)?.left : next.dressed.look.style.borders.left,
        )
        this.#borders.push(['down', right, top, bottom, this.#crossed.has(column) ? undefined : line])
        if (
          line === undefined &&
          !this.#crossed.has(column) &&
          !isFilled(fill) &&
          !(next !== undefined && isFilled(next.dressed.look.style.fill))
        )
          this.#grid += rectangle(right - pixel, top, pixel, bottom - top)
      }
      if (!inside.top)
        this.#borders.push([
          'across',
          top,
          left,
          right,
          stronger(
            above === undefined ? this.#over(spot)?.bottom : above.dressed.look.style.borders.bottom,
            borders.top,
          ),
        ])
      if (!inside.bottom && !isFilled(fill)) {
        const below = this.#metrics.rows.shownFrom(row + 1),
          next_ = this.#metrics.dress.at(below, column, this.#metrics.cellAt(below, column)).look.style
        if (!isFilled(next_.fill)) this.#grid += rectangle(left, bottom - pixel, right - left, pixel)
      }
    })
  }
  #before({ row, column }: Spot): Borders | undefined {
    return column <= 1
      ? undefined
      : this.#metrics.dress.at(row, column - 1, this.#metrics.cellAt(row, column - 1)).look.style.borders
  }
  #after({ row, column }: Spot): Borders | undefined {
    return this.#metrics.dress.at(row, column + 1, this.#metrics.cellAt(row, column + 1)).look.style.borders
  }
  #over({ row, column }: Spot): Borders | undefined {
    return row <= 1
      ? undefined
      : this.#metrics.dress.at(row - 1, column, this.#metrics.cellAt(row - 1, column)).look.style.borders
  }
}
