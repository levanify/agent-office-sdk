import type { ColumnKey, RowKey } from '../model/ids.ts'
import type { SheetReader, WorkbookReader } from '../model/workbook.ts'
import { whySelection } from './selection-rules.ts'
import type { SheetView } from './sheet-view.ts'
import { oneCell, type Choice, type Spot } from './states/choosing.ts'
import { questionShown } from './states/sheet-editor.ts'

function firstPermitted(book: WorkbookReader, sheet: SheetReader, locked: boolean): Spot | undefined {
  const visible: ColumnKey[] = []
  const inherited: ColumnKey[] = []
  for (let c = 1; c <= sheet.columns.length; c++) {
    const key = sheet.columns.keyAt(c)
    if (key === undefined) continue
    const size = sheet.columnSizes.get(key)
    if (size?.hidden === true) continue
    visible.push(key)
    if (book.style(size?.style ?? 0).locked === locked) inherited.push(key)
  }
  if (visible.length === 0) return undefined
  const inRow = (key: RowKey): number | undefined => {
    const size = sheet.rowSizes.get(key)
    if (size?.hidden === true) return undefined
    const cells = sheet.cellsIn(key)
    const implicit = size?.style === undefined ? inherited : book.style(size.style).locked === locked ? visible : []
    const blank = implicit.find((column) => !cells?.has(column))
    let best = blank === undefined ? undefined : sheet.columns.positionOf(blank)
    if (cells !== undefined)
      for (const [column, cell] of cells) {
        if (book.style(cell.style).locked !== locked || sheet.columnSizes.get(column)?.hidden === true) continue
        const at = sheet.columns.positionOf(column)
        if (at !== undefined && (best === undefined || at < best)) best = at
      }
    return best
  }
  if (inherited.length > 0) {
    for (let row = 1; row <= sheet.rows.length; row++) {
      const key = sheet.rows.keyAt(row)
      const column = key === undefined ? undefined : inRow(key)
      if (column !== undefined) return { row, column }
    }
    return undefined
  }
  let first: Spot | undefined
  const check = (key: RowKey): void => {
    const row = sheet.rows.positionOf(key)
    if (row === undefined || (first !== undefined && row >= first.row)) return
    const column = inRow(key)
    if (column !== undefined) first = { row, column }
  }
  for (const key of sheet.rowSizes.keys()) check(key)
  for (const key of sheet.filledRows.keys()) check(key)
  return first
}
export function followSelection(view: SheetView): void {
  let checked: { readonly version: number; readonly sheet: SheetReader; readonly choice: Choice } | undefined
  const update = (): void => {
    const state = view.state
    if (state.doing.kind !== 'looking' || questionShown(state) !== undefined) return
    const { choice } = state
    const { sheet, version } = view
    if (checked?.sheet === sheet && checked.version === version && checked.choice === choice) return
    checked = { sheet, version, choice }
    const permissions = sheet.parts.protection?.allowed
    if (permissions === undefined) return
    const locked = permissions.includes('selectLockedCells')
    if (locked === permissions.includes('selectUnlockedCells') || whySelection(view.book, sheet, choice) === undefined)
      return
    const next = firstPermitted(view.book, sheet, locked)
    if (next === undefined) return
    view.send({ kind: 'choose', with: { kind: 'replace', choice: oneCell(next) } })
    view.revealInNextFrame()
  }
  view.lifetime.until(view.followers.follow('state', update))
  update()
}
