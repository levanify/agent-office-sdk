import { namedIn } from '../calculator/named-in.ts'
import { readSpot } from '../model/address.ts'
import type { SheetView } from './sheet-view.ts'
import { currentPick } from './states/choosing.ts'
import { fixedAddressOf } from './named-cells.ts'
import { setName } from './raw-edits.ts'

export function findPlace(view: SheetView, typed: string): string | undefined {
  const text = typed.trim(),
    { book } = view
  if (text === '') return undefined
  const name = namedIn(book, { name: text, sheet: undefined }, view.sheet.id)
  if (name === 'no such sheet') return 'The active sheet is no longer available'
  const named = name === undefined ? undefined : view.names.boxOf(name)
  if (named !== undefined) {
    view.goTo(named.sheet, {
      from: { row: named.box.fromRow, column: named.box.fromColumn },
      to: { row: named.box.toRow, column: named.box.toColumn },
      whole: 'cells',
    })
    return undefined
  }
  if (name !== undefined) return `${name.name} does not name cells`
  const found = readSpot(text.replace(/^=/, '')),
    { rows, columns } = view.ground
  if (found?.box === undefined) {
    if (!/^[A-Za-z_\\][\w.\\]*$/.test(text)) return `"${text}" is not a cell or a name`
    if (view.canEdit)
      view.edit(
        [setName(text, `=${fixedAddressOf(view.sheet, currentPick(view.state.choice))}`)],
        `Name these cells ${text}`,
      )
    return view.canEdit ? undefined : `Nothing is named ${text}`
  }
  const sheet = found.sheet === undefined ? view.sheet : book.sheetNamed(found.sheet),
    { box } = found
  if (sheet === undefined) return `There is no sheet named ${found.sheet ?? ''}`
  if (box.fromRow > rows || box.fromColumn > columns) return `${text} is outside the sheet`
  view.goTo(sheet.id, {
    from: { row: box.fromRow, column: box.fromColumn },
    to: { row: Math.min(rows, box.toRow), column: Math.min(columns, box.toColumn) },
    whole:
      box.toColumn - box.fromColumn + 1 >= columns ? 'rows' : box.toRow - box.fromRow + 1 >= rows ? 'columns' : 'cells',
  })
  return undefined
}
