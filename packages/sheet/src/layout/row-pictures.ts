import type { Instruction } from '@office/draw'
import { addAll } from '../model/extremes.ts'
import type { Line } from '../model/style.ts'
import { BorderRuns, stronger } from './borders.ts'
import type { CellLayers, Shown, Spot } from './draw-cells.ts'
import type { SheetMetrics } from './sheet-metrics.ts'

type Spots = readonly (Spot | undefined)[]
export type BorderStep = readonly ['across' | 'down', number, number, number, Line | undefined]
export interface RowPicture {
  readonly spots: Spots
  readonly grid: string
  readonly borders: readonly BorderStep[]
  readonly fills: readonly Instruction[]
  readonly bars: readonly Instruction[]
  readonly slants: readonly Instruction[]
  readonly texts: readonly Instruction[]
}
type Paint = (row: number, above: Spots) => RowPicture | undefined
interface Kept {
  readonly above: number | undefined
  readonly picture: RowPicture
}
interface Pane {
  readonly columns: readonly number[]
  readonly rows: ReadonlyMap<number, Kept>
}

export class RowPictures {
  readonly #panes = new Map<number, Pane>()
  readonly changed = (): void => {
    this.#panes.clear()
  }
  readonly draw = (metrics: SheetMetrics, { rows, columns }: Shown, paint: Paint): CellLayers => {
    const { frozenRows, frozenColumns } = metrics.sheet.parts.view
    const pane = ((rows[0] ?? 0) <= frozenRows ? 2 : 0) + ((columns[0] ?? 0) <= frozenColumns ? 1 : 0)
    const prior = this.#panes.get(pane)
    const before =
      prior?.columns.length === columns.length && columns.every((c, i) => c === prior.columns[i])
        ? prior.rows
        : undefined
    const next = metrics.merges.all.length === 0 ? new Map<number, Kept>() : undefined
    const borders = new BorderRuns(metrics.looks),
      fills: Instruction[] = [],
      bars: Instruction[] = [],
      slants: Instruction[] = [],
      texts: Instruction[] = []
    let above: number | undefined,
      spots: Spots = [],
      grid = ''
    for (const row of rows) {
      const known = before?.get(row)
      const picture = known !== undefined && known.above === above ? known.picture : paint(row, spots)
      if (picture === undefined) continue
      next?.set(row, { above, picture })
      grid += picture.grid
      for (const [side, at, from, to, line] of picture.borders) borders[side](at, from, to, line)
      addAll(fills, picture.fills)
      addAll(bars, picture.bars)
      addAll(slants, picture.slants)
      addAll(texts, picture.texts)
      above = row
      spots = picture.spots
    }
    if (next !== undefined) this.#panes.set(pane, { columns, rows: next })
    for (const spot of spots) {
      if (spot === undefined || (spot.merge !== undefined && spot.row < spot.merge.toRow)) continue
      const { row, column, left, right, bottom } = spot,
        under = metrics.cellAt(row + 1, column)
      borders.across(
        bottom,
        left,
        right,
        stronger(
          spot.dressed.look.style.borders.bottom,
          metrics.dress.at(row + 1, column, under).look.style.borders.top,
        ),
      )
    }
    return { grid, fills: [...fills, ...bars], borders: [...borders.drawn(), ...slants], texts }
  }
}
