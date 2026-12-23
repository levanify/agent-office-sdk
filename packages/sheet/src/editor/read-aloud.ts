import type { Lifetime, Stop } from '@office/draw/editor'
import { columnLetters } from '../model/address.ts'
import { pictureIn, shownValue } from '../model/cell.ts'
import { wordsSeen } from './cell-words.ts'
import { reasonsAt } from './explaining.ts'
import type { SheetView } from './sheet-view.ts'
import { boxOfPick, currentPick, isInside } from './states/choosing.ts'
import { fieldOf } from './states/sheet-editor.ts'

export interface ReadRow {
  readonly row: number
  readonly cells: readonly { readonly column: number; readonly text: string; readonly chosen: boolean }[]
}
export interface Read {
  readonly sheet: string
  readonly rows: readonly ReadRow[]
  readonly columns: readonly number[]
  readonly says: string
  readonly rowCount: number
  readonly columnCount: number
}
export function shownText(view: SheetView, row: number, column: number): string {
  const { metrics, ground } = view.measured(),
    cell = ground.cellAt(row, column),
    value = shownValue(cell),
    picture = pictureIn(cell)
  if (picture !== undefined) return picture.about === '' ? 'Picture' : `Picture: ${picture.about}`
  return value === null
    ? ''
    : typeof value === 'object'
      ? value.error
      : metrics.looks.formats.show(
          value,
          metrics.looks.look(metrics.looks.styleOf(row, column, cell)).style.numberFormat,
        ).text
}
const readText = (view: SheetView, row: number, column: number): string =>
  view.measured().metrics.formulas.textAt(view.ground.cellAt(row, column), row, column) ?? shownText(view, row, column)
function saysChoice(view: SheetView): string {
  if (fieldOf(view.state) !== undefined) return ''
  const { active } = view.state.choice,
    box = boxOfPick(currentPick(view.state.choice)),
    text = shownText(view, active.row, active.column),
    formula = wordsSeen(view.book, view.sheet, active) ?? '',
    size = `${box.toRow - box.fromRow + 1} rows and ${box.toColumn - box.fromColumn + 1} columns chosen. `
  return `${box.fromRow === box.toRow && box.fromColumn === box.toColumn ? '' : size}${columnLetters(active.column)}${active.row} ${text === '' ? 'empty' : text}${formula.startsWith('=') ? `, formula ${formula}` : ''}${reasonsAt(
    view,
    active,
  )
    .map((r) => `. ${r}`)
    .join('')}`
}
export class ReadAloud {
  readonly #view: SheetView
  #now: Read = { sheet: '', rows: [], columns: [], says: '', rowCount: 0, columnCount: 0 }
  #next: Stop | undefined
  constructor(view: SheetView) {
    this.#view = view
  }
  get now(): Read {
    return this.#now
  }
  readonly begin = (lifetime: Lifetime): void => {
    const again = (): void => {
      this.#next?.()
      this.#next = lifetime.after(120, this.#read)
    }
    for (const part of ['state', 'frame'] as const)
      lifetime.follow((go) => this.#view.followers.follow(part, go), again)
    again()
  }
  readonly #read = (): void => {
    const view = this.#view,
      { panes, ground } = view
    if (panes === undefined) return
    const { active, picks } = view.state.choice,
      still = Array.from({ length: Math.min(30, panes.still.rows) }, (_, i) => i + 1),
      stillColumns = Array.from({ length: Math.min(20, panes.still.columns) }, (_, i) => i + 1),
      seen = panes.list.find((p) => !p.stillRows && !p.stillColumns)?.seen,
      rows = new Set([...still, active.row]),
      columns = new Set([...stillColumns, active.column])
    if (seen !== undefined) {
      for (let row = seen.fromRow; row <= seen.toRow && rows.size < 90; row++) if (ground.shownRow(row)) rows.add(row)
      for (let column = seen.fromColumn; column <= seen.toColumn && columns.size < 50; column++)
        if (ground.shownColumn(column)) columns.add(column)
    }
    const across = [...columns].sort((a, b) => a - b),
      boxes = picks.map(boxOfPick)
    this.#now = {
      sheet: view.sheet.name,
      columns: across,
      says: saysChoice(view),
      rowCount: ground.rows,
      columnCount: ground.columns,
      rows: [...rows]
        .sort((a, b) => a - b)
        .map((row) => ({
          row,
          cells: across.map((column) => ({
            column,
            text: readText(view, row, column),
            chosen: boxes.some((box) => isInside(box, { row, column })),
          })),
        })),
    }
    view.followers.tell('read')
  }
}
