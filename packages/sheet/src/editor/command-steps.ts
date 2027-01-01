import { asked, beginWith } from '@office/draw/editor/effect'
import { typedIsHidden, wordsSeen } from './cell-words.ts'
import { clearCells, mergeCells, setReferences } from './raw-edits.ts'
import { addressesOf, quickTotals, sumHere, restyle } from './command-edits.ts'
import { regionAround } from './moves.ts'
import type { SheetView } from './sheet-view.ts'
import { boxOfPick, currentPick } from './states/choosing.ts'

export const wholeSheet = (view: SheetView): void => {
  const box = boxOfPick(currentPick(view.state.choice)),
    region = regionAround(view.ground, view.state.choice.active),
    inside = region.fromRow < region.toRow || region.fromColumn < region.toColumn,
    same =
      box.fromRow === region.fromRow &&
      box.toRow === region.toRow &&
      box.fromColumn === region.fromColumn &&
      box.toColumn === region.toColumn
  if (inside && !same && currentPick(view.state.choice).whole === 'cells') {
    view.send({
      kind: 'choose',
      with: {
        kind: 'replace',
        choice: {
          active: view.state.choice.active,
          picks: [
            {
              from: { row: region.fromRow, column: region.fromColumn },
              to: { row: region.toRow, column: region.toColumn },
              whole: 'cells',
            },
          ],
          current: 0,
        },
      },
    })
    return
  }
  selectAll(view)
}
export const selectAll = (view: SheetView): void => {
  view.choose(
    { from: { row: 1, column: 1 }, to: { row: view.ground.rows, column: view.ground.columns }, whole: 'sheet' },
    { reveal: false },
  )
}
export const beside = (view: SheetView, by: 1 | -1): void => {
  const seen = view.book.sheets.filter((s) => s.visibility === 'visible'),
    next = seen[seen.findIndex((s) => s.id === view.sheet.id) + by]
  if (next !== undefined) view.showSheet(next.id)
}
export const stamp = (view: SheetView, what: 'day' | 'time'): void => {
  const now = new Date()
  view.typing.typeIn(
    what === 'day'
      ? new Intl.DateTimeFormat().format(now)
      : `${now.getHours()}:${String(now.getMinutes()).padStart(2, '0')}`,
    'cell',
  )
}
export const total = (view: SheetView): void => {
  const edits = quickTotals(view)
  if (edits.length > 0) {
    view.edit(edits, 'Add totals')
    return
  }
  const text = sumHere(view) ?? '=SUM()'
  view.typing.typeIn(text, 'cell', text.length - (text === '=SUM()' ? 1 : 0))
}
export const above = (view: SheetView): void => {
  const { active } = view.state.choice
  if (active.row === 1) return
  const text = wordsSeen(view.book, view.sheet, { row: active.row - 1, column: active.column })
  if (text === undefined) view.say(typedIsHidden)
  else view.typing.typeIn(text, 'cell')
}
export const undoRedo = (view: SheetView, way: 'undo' | 'redo'): void => {
  const report = (): void => {
    view.say(way === 'undo' ? 'That could not be undone' : 'That could not be done again')
  }
  beginWith(
    asked(() => view.host[way]()),
    () => undefined,
    report,
  )
}

export function alignAcross(view: SheetView, across: 'left' | 'centre' | 'right'): void {
  const matches = view.look.style.alignment.across === (across === 'centre' ? 'center' : across)
  restyle(view, { alignment: { across: matches ? 'general' : across } }, 'Align ' + across)
}
export const mergeOrSplit = (v: SheetView) => {
  if (v.ground.mergeAt(v.state.choice.active) !== undefined)
    v.edit(
      addressesOf(v).map((range) => mergeCells(range, 'split')),
      'Split cells',
    )
  else v.send({ kind: 'ask', question: { kind: 'merge', message: 'Keep the first filled cell in each merged area.' } })
}
export const askForReport = (v: SheetView): void => {
  v.send({
    kind: 'ask',
    question: {
      kind: 'report',
      message:
        'Checking changes nothing in the file. Running writes the inputs and calculates again as one change that you can undo.',
    },
  })
}
export const clearAs = (view: SheetView, what: Parameters<typeof clearCells>[1], says: string): void => {
  view.edit(
    addressesOf(view).map((range) => clearCells(range, what)),
    says,
  )
}
export const holdReferences = (view: SheetView, fixed: 'all' | 'none', says: string): void => {
  view.edit(
    addressesOf(view).map((range) => setReferences(range, fixed)),
    says,
  )
}
