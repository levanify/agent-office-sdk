import { NumberFormats } from '@office/draw'
import { rememberCopy, tableInHtml, type Clip } from '@office/draw/editor'
import { putOnClipboard, readClipboard, asked, beginWith } from '@office/draw/editor/effect'
import { namesInShort } from '@office/core'
import { columnLetters, quotedSheet, writeBox, type Box } from '../model/address.ts'
import { doubtWords, shownValue, type Cell, type Doubt } from '../model/cell.ts'
import { sameWork } from './held-words.ts'
import { choiceOfKeys, keysOfChoice } from './choice-keys.ts'
import { clipIn, tableOfCells, textOfRows, type ClipCell } from './clipboard-text.ts'
import { addressOfBox } from './command-edits.ts'
import { wholeMerges, withinUsed, type Ground } from './ground.ts'
import { cssOfStyle } from './clipboard-styles.ts'
import { comingInTable, comingInText, landingOf } from './pasting.ts'
import { copyCells, moveCells, type PasteHow } from './raw-edits.ts'
import { boxOfPick, currentPick, oneCell, sameChoice, type Choice } from './states/choosing.ts'
import type { SheetView } from './sheet-view.ts'
import { hidesFormula } from '../model/hidden-formula.ts'
import { readingAt } from './cell-words.ts'

const mostCells = 400_000
function clipOf(view: SheetView, box: Box, id: string): { readonly text: string; readonly html: string } {
  const { ground, book } = view,
    { metrics } = view.measured(),
    formats = new NumberFormats({ date1904: book.calculation.date1904 }),
    rows: (ClipCell | undefined)[][] = [],
    texts: string[][] = [],
    shown: number[] = []
  const waits = (r: number, c: number): boolean => {
    const row = view.sheet.rows.keyAt(r),
      column = view.sheet.columns.keyAt(c)
    return row !== undefined && column !== undefined && view.waiting.mayWait(view.sheet.id, row, column)
  }
  for (let row = box.fromRow; row <= box.toRow; row++) {
    if (!ground.shownRow(row)) continue
    const cells: (ClipCell | undefined)[] = [],
      line: string[] = []
    for (let column = box.fromColumn; column <= box.toColumn; column++) {
      if (!ground.shownColumn(column)) continue
      const merge = ground.mergeAt({ row, column }),
        cell = ground.cellAt(row, column),
        { style } = metrics.looks.look(metrics.looks.styleOf(row, column, cell)),
        value = shownValue(cell),
        state =
          doubtOf(cell) ??
          (cell !== undefined && (cell.formula !== undefined || cell.spilledFrom !== undefined) && waits(row, column)
            ? 'out_of_date'
            : undefined),
        plain =
          value === null ? '' : typeof value === 'object' ? value.error : formats.show(value, style.numberFormat).text,
        text = state === undefined ? plain : state === 'missing' ? '#N/A' : `${plain.trim()} (${doubtWords[state]})`
      line.push(text)
      cells.push(
        merge !== undefined && (merge.fromRow !== row || merge.fromColumn !== column)
          ? undefined
          : {
              text,
              css: cssOfStyle(style, metrics.looks.colour),
              value: value === null || typeof value === 'object' ? undefined : value,
              format: style.numberFormat,
              state,
              rows: merge === undefined ? 1 : Math.min(merge.toRow, box.toRow) - row + 1,
              columns: merge === undefined ? 1 : Math.min(merge.toColumn, box.toColumn) - column + 1,
            },
      )
    }
    rows.push(cells)
    texts.push(line)
    shown.push(row)
  }
  const columns = Array.from({ length: box.toColumn - box.fromColumn + 1 }, (_, i) => box.fromColumn + i)
    .filter(ground.shownColumn)
    .map(columnLetters)
  return {
    text: textOfRows(texts),
    html: tableOfCells(id, rows, {
      file: view.host.view().id,
      sheet: quotedSheet(view.sheet.name),
      rows: shown,
      columns,
    }),
  }
}
const doubtOf = (cell: Cell | undefined): Doubt | undefined =>
  cell?.result === undefined || cell.result.state === 'calculated' || cell.result.state === 'saved'
    ? undefined
    : cell.result.state
function cellsIn(ground: Ground, box: Box): readonly (Cell | undefined)[] {
  const cells: (Cell | undefined)[] = []
  for (let row = box.fromRow; row <= box.toRow; row++)
    for (let column = box.fromColumn; column <= box.toColumn; column++) cells.push(ground.cellAt(row, column))
  return cells
}
export function takeCopy(view: SheetView, cut: boolean): { readonly text: string; readonly html: string } | undefined {
  if (view.drawing !== undefined) {
    const taken = view.drawings.take(cut),
      name = view.drawings.chosen?.drawing.name ?? ''
    return taken === undefined
      ? undefined
      : {
          text: name,
          html: tableOfCells(taken.clip, [
            [{ text: name, css: '', value: undefined, format: 'General', rows: 1, columns: 1 }],
          ]),
        }
  }
  const { choice } = view.state
  if (choice.picks.length > 1) {
    view.say('Select one block of cells to copy')
    return undefined
  }
  const box = withinUsed(view.ground, wholeMerges(view.ground, boxOfPick(currentPick(choice))))
  if ((box.toRow - box.fromRow + 1) * (box.toColumn - box.fromColumn + 1) > mostCells) {
    view.say('That is too much to copy at once. Select fewer cells')
    return undefined
  }
  const id = crypto.randomUUID()
  rememberCopy(id)
  view.keepCopied({
    id,
    sheet: view.sheet.id,
    keys: keysOfChoice(view.sheet, choice),
    cut,
    cells: cellsIn(view.ground, box),
  })
  return clipOf(view, box, id)
}
export function copyFrom(view: SheetView, cut: boolean): void {
  const clip = takeCopy(view, cut),
    report = (): void => {
      view.say('Your browser does not let this page use the clipboard. Press the keys for copying instead')
    }
  if (clip !== undefined) beginWith(putOnClipboard(clip), view.takeKeys, report)
}
export function copyText(view: SheetView, text: string, done: () => void): void {
  const report = (): void => {
    view.say('Your browser does not let this page use the clipboard. Select the text and copy it with the keys')
  }
  beginWith(
    asked(() => navigator.clipboard.writeText(text)),
    done,
    report,
  )
}
export function pasteHere(view: SheetView, how: PasteHow, since = view.begun.since): void {
  const { sheet, keys } = view,
    report = (): void => {
      view.say('Your browser does not let this page use the clipboard. Press the keys for pasting instead')
    }
  const isSame = (): boolean =>
    view.sheet.id === sheet.id &&
    sameChoice(view.state.choice, choiceOfKeys(view.sheet, keys)) &&
    view.state.doing.kind === 'looking'
  beginWith(
    readClipboard(),
    (clip) => {
      if (isSame()) pasteClip(view, clip, how, since)
      else view.say('You went on to other cells, so nothing was pasted. Paste again')
    },
    report,
  )
}
const address = (sheet: string, box: Box, whole: 'cells' | 'rows' | 'columns' | 'sheet'): string =>
  `${quotedSheet(sheet)}!${writeBox(box, whole === 'sheet' ? 'rows' : whole)}`
function landsOn(view: SheetView, from: Box, rows: number, columns: number): Choice {
  const at = { row: from.fromRow, column: from.fromColumn },
    to = {
      row: Math.min(view.ground.rows, from.fromRow + rows - 1),
      column: Math.min(view.ground.columns, from.fromColumn + columns - 1),
    }
  return { ...oneCell(at), picks: [{ from: at, to, whole: 'cells' }] }
}
export function pasteClip(view: SheetView, clip: Clip, how: PasteHow, since = view.begun.since): void {
  if (!view.canEdit) {
    view.say('You can look at this file, and not change it')
    return
  }
  if (view.drawings.put(clipIn(clip.html))) return
  const { copied } = view,
    pick = currentPick(view.state.choice),
    target = boxOfPick(pick),
    from = copied !== undefined && clipIn(clip.html) === copied.id ? view.book.sheet(copied.sheet) : undefined
  if (copied === undefined || from === undefined) {
    pasteOutside(view, clip, target, how, since)
    return
  }
  const hides = (cell: Cell | undefined): boolean =>
    cell?.formula !== undefined && hidesFormula(view.book, from, cell.style)
  if (!copied.cut && how.what !== 'formats' && copied.cells.some(hides)) {
    pasteOutside(view, clip, target, { ...how, what: 'values' }, since)
    return
  }
  const source = currentPick(choiceOfKeys(from, copied.keys)),
    box = wholeMerges(view.measured(from).ground, boxOfPick(source)),
    rows = box.toRow - box.fromRow + 1,
    columns = box.toColumn - box.fromColumn + 1,
    here = { ...target, toRow: target.fromRow, toColumn: target.fromColumn }
  const { ground } = view.measured(from),
    now = cellsIn(ground, withinUsed(ground, box)),
    changed = now.length !== copied.cells.length || now.some((cell, i) => !sameWork(cell, copied.cells[i]))
  if (changed && copied.cut) {
    view.keepCopied(undefined)
    view.say(
      'Somebody changed the cells you cut, so nothing was moved. Cut them again, or paste once more to put in what you cut',
    )
    return
  }
  if (changed) {
    if (copied.cells.some((cell) => cell?.formula !== undefined))
      view.say('The cells you copied have changed since. Copy them again')
    else pasteOutside(view, clip, target, how, since)
    return
  }
  if (copied.cut) {
    const whole = source.whole === 'rows' || source.whole === 'columns' ? source.whole : 'cells'
    if (
      view.edit(
        [
          moveCells(
            address(from.name, box, source.whole),
            addressOfBox(
              view,
              whole === 'rows'
                ? { ...here, toColumn: view.ground.columns, fromColumn: 1 }
                : whole === 'columns'
                  ? { ...here, fromRow: 1, toRow: view.ground.rows }
                  : here,
              whole,
            ),
          ),
        ],
        'Move cells',
        { since, lands: landsOn(view, target, rows, columns) },
      )
    )
      view.keepCopied(undefined)
    return
  }
  const turned = how.swap === true,
    high = turned ? columns : rows,
    wide = turned ? rows : columns,
    tall = target.toRow - target.fromRow + 1,
    across = target.toColumn - target.fromColumn + 1,
    many = pick.whole === 'cells' && tall % high === 0 && across % wide === 0
  const lines = source.whole === 'rows' || source.whole === 'columns' ? source.whole : undefined,
    to =
      lines !== undefined
        ? addressOfBox(view, lines === 'rows' ? { ...here, fromColumn: 1 } : { ...here, fromRow: 1 }, 'cells')
        : addressOfBox(view, many ? target : here),
    hidden = anyHidden(view, from.id, box)
  view.edit(
    [
      copyCells(
        address(from.name, lines === undefined ? box : withinUsed(view.measured(from).ground, box), 'cells'),
        to,
        { ...how, ...(hidden ? { visibleOnly: true } : {}) },
        view.sheet.parts.inputRules.length > 0,
      ),
    ],
    pasteSays(how),
    { since, lands: landsOn(view, target, many ? tall : high, many ? across : wide) },
  )
}
const pasteSays = ({ what, swap }: PasteHow): string =>
  swap === true
    ? 'Paste with rows and columns swapped'
    : what === 'values'
      ? 'Paste values'
      : what === 'formats'
        ? 'Paste formats'
        : what === 'formulas'
          ? 'Paste formulas'
          : 'Paste'
function anyHidden(view: SheetView, id: string, box: Box): boolean {
  const { ground, sheet } = view.measured(view.sheetOf(id))
  if (
    (sheet.parts.filter === null && sheet.parts.tables.every((t) => t.filter === undefined)) ||
    box.toRow - box.fromRow > 100_000
  )
    return false
  for (let row = box.fromRow; row <= box.toRow; row++) if (!ground.shownRow(row)) return true
  return false
}
function pasteOutside(view: SheetView, clip: Clip, target: Box, how: PasteHow, since: number): void {
  const { book, sheet } = view,
    table = clip.html === '' ? undefined : tableInHtml(clip.html, { onlyShown: how.visibleOnly === true }),
    reading = { ...readingAt(book, sheet, { row: target.fromRow, column: target.fromColumn }), format: 'General' }
  const coming = table === undefined ? comingInText(clip.text, reading, how) : comingInTable(table, reading, how),
    one = coming.length === 1 && coming[0]?.length === 1,
    made = landingOf(book, sheet, one ? withinUsed(view.ground, target) : target, coming, how)
  if (made === undefined || (clip.text === '' && table === undefined)) {
    view.say('There is nothing on the clipboard to paste')
    return
  }
  if (made.missing > 0) {
    view.refuse(
      pasteSays(how),
      `${made.missing === 1 ? 'One of these cells has' : `${made.missing} of these cells have`} no result yet, so there is no number to paste. Nothing was changed. Wait until it is calculated, and copy again`,
    )
    return
  }
  const sending = { since, lands: landsOn(view, target, made.rows, made.columns) }
  if (made.old.length > 0)
    view.confirm({
      says: pasteSays(how),
      yes: 'Paste anyway',
      message: `${made.old.length === 1 ? 'One of these numbers is' : `${made.old.length} of these numbers are`} not up to date: ${namesInShort(made.old)}. After the paste nothing would show that`,
      edits: made.edits,
      ...sending,
    })
  else if (view.edit(made.edits, pasteSays(how), sending) && table === undefined && how.visibleOnly === true)
    view.say('The clipboard holds only text, which does not say what was hidden. Everything was pasted')
}
