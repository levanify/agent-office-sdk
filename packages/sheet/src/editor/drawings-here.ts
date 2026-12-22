import type { RawEdit } from '@office/core'
import type { Frame } from '@office/draw'
import { chartFacts, type ChartFacts, type ChartInk } from '@office/draw/editor'
import { shownReference } from '../calculator/chart-cells.ts'
import { chartsRead } from '../changing/book-charts.ts'
import type { SheetMetrics } from '../layout/sheet-metrics.ts'
import type { Box } from '../model/address.ts'
import type { SheetId } from '../model/ids.ts'
import type { Drawing } from '../model/sheet-parts.ts'
import { addressOfBox } from './command-edits.ts'
import { copyChart, deleteShapes, placeOnSheet } from './raw-edits.ts'
import type { SheetView } from './sheet-view.ts'
import type { Spot } from './states/choosing.ts'

interface Known {
  readonly version: number
  readonly id: string
  readonly facts: ChartFacts | undefined
}
interface Taken {
  readonly clip: string
  readonly id: string
  readonly sheet: SheetId
  readonly cut: boolean
}
const inChart = [
  'light1',
  'dark1',
  'light2',
  'dark2',
  'accent1',
  'accent2',
  'accent3',
  'accent4',
  'accent5',
  'accent6',
] as const
export function cellsUnder(metrics: SheetMetrics, { x, y, width, height }: Frame): Box {
  const from = metrics.spotAt(x, y),
    to = metrics.spotAt(x + width, y + height)
  return { fromRow: from.row, fromColumn: from.column, toRow: to.row, toColumn: to.column }
}
export class DrawingsHere {
  readonly #view: SheetView
  #known: Known | undefined
  #taken: Taken | undefined
  constructor(view: SheetView) {
    this.#view = view
  }
  get chosen(): { readonly drawing: Drawing; readonly frame: Frame } | undefined {
    const { drawing } = this.#view
    return drawing === undefined
      ? undefined
      : this.#view.measured().marks.drawings.find((d) => d.drawing.id === drawing)
  }
  get facts(): ChartFacts | undefined {
    const id = this.#view.drawing,
      { version } = this.#view.host.view()
    if (id === undefined) return undefined
    if (this.#known?.version === version && this.#known.id === id) return this.#known.facts
    const { book } = this.#view,
      facts =
        this.chosen?.drawing.kind === 'chart'
          ? chartFacts(
              chartsRead(book),
              id,
              (text) => shownReference(text, book).replaceAll(/(?<=!|:|^)\$?([A-Z]{1,3})\$?(\d+)/g, '$1$2'),
              (text) => shownReference(text, book),
            )
          : undefined
    this.#known = { version, id, facts }
    return facts
  }
  get theme(): readonly ChartInk[] {
    const { colours } = this.#view.book.theme
    return inChart.flatMap((name, i) => {
      const colour = colours[i]
      return colour === undefined ? [] : [{ name, colour }]
    })
  }
  readonly place = (id: string, { x, y, width, height }: Frame, says: string, since = this.#view.begun.since): void => {
    const { metrics } = this.#view.measured(),
      { row, column } = metrics.spotAt(x, y)
    this.#view.edit(
      [
        placeOnSheet(id, {
          at: addressOfBox(this.#view, { fromRow: row, toRow: row, fromColumn: column, toColumn: column }),
          right: x - metrics.columns.start(column),
          down: y - metrics.rows.start(row),
          width,
          height,
        }),
      ],
      says,
      { since },
    )
  }
  readonly nudge = (right: number, down: number): void => {
    const { chosen } = this
    if (chosen !== undefined)
      this.place(
        chosen.drawing.id,
        { ...chosen.frame, x: Math.max(0, chosen.frame.x + right), y: Math.max(0, chosen.frame.y + down) },
        'Move a drawing',
      )
  }
  readonly remove = (): void => {
    const { drawing, sheet } = this.#view
    if (drawing !== undefined && this.#view.edit([deleteShapes(sheet.name, [drawing])], 'Delete a drawing'))
      this.#view.chooseDrawing(undefined)
  }
  readonly duplicate = (): void => {
    const { chosen } = this
    if (chosen?.drawing.kind !== 'chart') {
      this.#view.say('Only a chart can be copied here')
      return
    }
    const { metrics } = this.#view.measured(),
      { row, column } = metrics.spotAt(chosen.frame.x, chosen.frame.y + chosen.frame.height)
    this.#copy(chosen.drawing.id, { row: row + 1, column }, [])
  }
  readonly making = (edits: readonly RawEdit[], says: string): boolean => {
    const before = new Set(this.#view.sheet.parts.drawings.map((d) => d.id)),
      done = this.#view.edit(edits, says)
    if (done) {
      this.#view.chooseDrawing(this.#view.sheet.parts.drawings.find((d) => !before.has(d.id))?.id)
      this.#view.revealInNextFrame()
    }
    return done
  }
  get box(): Box | undefined {
    const { chosen } = this
    return chosen === undefined ? undefined : cellsUnder(this.#view.measured().metrics, chosen.frame)
  }
  #copy(id: string, { row, column }: Spot, also: readonly RawEdit[]): void {
    this.making(
      [
        copyChart(id, addressOfBox(this.#view, { fromRow: row, toRow: row, fromColumn: column, toColumn: column })),
        ...also,
      ],
      'Copy a chart',
    )
  }
  readonly take = (cut: boolean): Taken | undefined => {
    const { chosen } = this
    if (chosen === undefined) return undefined
    if (chosen.drawing.kind !== 'chart' && !cut) {
      this.#view.say('Only a chart can be copied here')
      return undefined
    }
    return (this.#taken = { clip: crypto.randomUUID(), id: chosen.drawing.id, sheet: this.#view.sheet.id, cut })
  }
  readonly put = (clip: string | undefined): boolean => {
    const taken = this.#taken,
      from = taken === undefined ? undefined : this.#view.book.sheet(taken.sheet),
      drawing = from?.parts.drawings.find((d) => d.id === taken?.id),
      { active } = this.#view.state.choice
    if (taken === undefined || clip !== taken.clip) return false
    if (from === undefined || drawing === undefined) {
      this.#view.say('The drawing you copied is gone')
      return true
    }
    if (!taken.cut) this.#copy(drawing.id, active, [])
    else if (from.id === this.#view.sheet.id) {
      if (
        this.#view.edit(
          [
            placeOnSheet(drawing.id, {
              at: this.#view.addressOf({ from: active, to: active, whole: 'cells' }),
              right: 0,
              down: 0,
            }),
          ],
          'Move a drawing',
        )
      )
        this.#view.chooseDrawing(drawing.id)
    } else if (drawing.kind === 'chart') this.#copy(drawing.id, active, [deleteShapes(from.name, [drawing.id])])
    else this.#view.say('Only a chart can move to another sheet here')
    return true
  }
}
