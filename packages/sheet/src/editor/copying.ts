import { addAll } from '../model/extremes.ts'
import { NumberFormats } from '@office/draw'
import { putOnClipboard, readClipboard, rememberCopy, tableInHtml, type Clip, type HtmlCell } from '@office/draw/editor'
import type { RawEdit } from '@office/core'
import { quotedSheet, writeBox, type Box } from '../model/address.ts'
import { compact } from '../model/boxes.ts'
import { shownValue, type Cell } from '../model/cell.ts'
import { sameWork } from './held-words.ts'
import { choiceOfKeys, keysOfChoice } from './choice-keys.ts'
import { clipIn, rowsOfText, tableOfCells, textOfRows, type ClipCell } from './clipboard-text.ts'
import { addressOfBox } from './command-edits.ts'
import { wholeMerges, withinUsed, type Ground } from './ground.ts'
import { changeOfCss, cssOfStyle } from './clipboard-styles.ts'
import { copyCells, moveCells, setCells, setStyle, type PasteHow } from './raw-edits.ts'
import { boxOfPick, currentPick, oneCell, sameChoice, type Choice } from './states/choosing.ts'
import type { SheetView } from './sheet-view.ts'
import { readTyped, type Typed } from '../changing/typed-text.ts'
import { readingAt } from './cell-words.ts'

const mostCells = 400_000
function clipOf(view: SheetView, box: Box, id: string): { readonly text: string; readonly html: string } {
  const { ground, book } = view, { metrics } = view.measured(), formats = new NumberFormats({ date1904: book.calculation.date1904 }), rows: (ClipCell | undefined)[][] = [], texts: string[][] = []
  for (let row = box.fromRow; row <= box.toRow; row++) {
    if (!ground.shownRow(row)) continue
    const cells: (ClipCell | undefined)[] = [], line: string[] = []
    for (let column = box.fromColumn; column <= box.toColumn; column++) {
      if (!ground.shownColumn(column)) continue
      const merge = ground.mergeAt({ row, column }), cell = ground.cellAt(row, column), { style } = metrics.looks.look(metrics.looks.styleOf(row, column, cell)), value = shownValue(cell), text = value === null ? '' : typeof value === 'object' ? value.error : formats.show(value, style.numberFormat).text
      line.push(text)
      cells.push(merge !== undefined && (merge.fromRow !== row || merge.fromColumn !== column) ? undefined : { text, css: cssOfStyle(style, metrics.looks.colour), value: value === null || typeof value === 'object' ? undefined : value, format: style.numberFormat, rows: merge === undefined ? 1 : Math.min(merge.toRow, box.toRow) - row + 1, columns: merge === undefined ? 1 : Math.min(merge.toColumn, box.toColumn) - column + 1 })
    }
    rows.push(cells)
    texts.push(line)
  }
  return { text: textOfRows(texts), html: tableOfCells(id, rows) }
}
function cellsIn(ground: Ground, box: Box): readonly (Cell | undefined)[] {
  const cells: (Cell | undefined)[] = []
  for (let row = box.fromRow; row <= box.toRow; row++) for (let column = box.fromColumn; column <= box.toColumn; column++) cells.push(ground.cellAt(row, column))
  return cells
}
export function takeCopy(view: SheetView, cut: boolean): { readonly text: string; readonly html: string } | undefined {
  if (view.drawing !== undefined) { const taken = view.drawings.take(cut), name = view.drawings.chosen?.drawing.name ?? ''; return taken === undefined ? undefined : { text: name, html: tableOfCells(taken.clip, [[{ text: name, css: '', value: undefined, format: 'General', rows: 1, columns: 1 }]]) } }
  const { choice } = view.state
  if (choice.picks.length > 1) { view.say('Select one block of cells to copy'); return undefined }
  const box = withinUsed(view.ground, wholeMerges(view.ground, boxOfPick(currentPick(choice))))
  if ((box.toRow - box.fromRow + 1) * (box.toColumn - box.fromColumn + 1) > mostCells) { view.say('That is too much to copy at once. Select fewer cells'); return undefined }
  const id = crypto.randomUUID()
  rememberCopy(id)
  view.keepCopied({ id, sheet: view.sheet.id, keys: keysOfChoice(view.sheet, choice), cut, cells: cellsIn(view.ground, box) })
  return clipOf(view, box, id)
}
export function copyFrom(view: SheetView, cut: boolean): void {
  const clip = takeCopy(view, cut), report = (): void => { view.say('Your browser does not let this page use the clipboard. Press the keys for copying instead') }
  if (clip !== undefined) putOnClipboard(clip).then(view.takeKeys, report)
}
export function copyText(view: SheetView, text: string, done: () => void): void {
  const report = (): void => { view.say('Your browser does not let this page use the clipboard. Select the text and copy it with the keys') }
  navigator.clipboard.writeText(text).then(done, report)
}
export function pasteHere(view: SheetView, how: PasteHow, since = view.begun.since): void {
  const { sheet, keys } = view, report = (): void => { view.say('Your browser does not let this page use the clipboard. Press the keys for pasting instead') }
  const isSame = (): boolean => view.sheet.id === sheet.id && sameChoice(view.state.choice, choiceOfKeys(view.sheet, keys)) && view.state.doing.kind === 'looking'
  readClipboard().then((clip) => { if (isSame()) pasteClip(view, clip, how, since); else view.say('You went on to other cells, so nothing was pasted. Paste again') }, report)
}
const address = (sheet: string, box: Box, whole: 'cells' | 'rows' | 'columns' | 'sheet'): string => `${quotedSheet(sheet)}!${writeBox(box, whole === 'sheet' ? 'rows' : whole)}`
function select(view: SheetView, from: Box, rows: number, columns: number): void {
  const at = { row: from.fromRow, column: from.fromColumn }, to = { row: Math.min(view.ground.rows, from.fromRow + rows - 1), column: Math.min(view.ground.columns, from.fromColumn + columns - 1) }, choice: Choice = { ...oneCell(at), picks: [{ from: at, to, whole: 'cells' }] }
  view.send({ kind: 'choose', with: { kind: 'replace', choice } })
}
export function pasteClip(view: SheetView, clip: Clip, how: PasteHow, since = view.begun.since): void {
  if (!view.canEdit) { view.say('You can look at this file, and not change it'); return }
  if (view.drawings.put(clipIn(clip.html))) return
  const { copied } = view, pick = currentPick(view.state.choice), target = boxOfPick(pick), from = copied !== undefined && clipIn(clip.html) === copied.id ? view.book.sheet(copied.sheet) : undefined
  if (copied === undefined || from === undefined) { pasteOutside(view, clip, target, how, since); return }
  const source = currentPick(choiceOfKeys(from, copied.keys)), box = wholeMerges(view.measured(from).ground, boxOfPick(source)), rows = box.toRow - box.fromRow + 1, columns = box.toColumn - box.fromColumn + 1, here = { ...target, toRow: target.fromRow, toColumn: target.fromColumn }
  const { ground } = view.measured(from), now = cellsIn(ground, withinUsed(ground, box)), changed = now.length !== copied.cells.length || now.some((cell, i) => !sameWork(cell, copied.cells[i]))
  if (changed && copied.cut) { view.keepCopied(undefined); view.say('Somebody changed the cells you cut, so nothing was moved. Cut them again, or paste once more to put in what you cut'); return }
  if (changed) {
    if (copied.cells.some((cell) => cell?.formula !== undefined)) view.say('The cells you copied have changed since. Copy them again')
    else pasteOutside(view, clip, target, how, since)
    return
  }
  if (copied.cut) {
    const whole = source.whole === 'rows' || source.whole === 'columns' ? source.whole : 'cells'
    if (view.edit([moveCells(address(from.name, box, source.whole), addressOfBox(view, whole === 'rows' ? { ...here, toColumn: view.ground.columns, fromColumn: 1 } : whole === 'columns' ? { ...here, fromRow: 1, toRow: view.ground.rows } : here, whole))], 'Move cells', { since })) { view.keepCopied(undefined); select(view, target, rows, columns) }
    return
  }
  const turned = how.swap === true, high = turned ? columns : rows, wide = turned ? rows : columns, tall = target.toRow - target.fromRow + 1, across = target.toColumn - target.fromColumn + 1, many = pick.whole === 'cells' && tall % high === 0 && across % wide === 0
  const lines = source.whole === 'rows' || source.whole === 'columns' ? source.whole : undefined, to = lines !== undefined ? addressOfBox(view, lines === 'rows' ? { ...here, fromColumn: 1 } : { ...here, fromRow: 1 }, 'cells') : addressOfBox(view, many ? target : here), hidden = anyHidden(view, from.id, box)
  if (view.edit([copyCells(address(from.name, lines === undefined ? box : withinUsed(view.measured(from).ground, box), 'cells'), to, { ...how, ...(hidden ? { visibleOnly: true } : {}) })], pasteSays(how), { since })) select(view, target, many ? tall : high, many ? across : wide)
}
const pasteSays = ({ what, swap }: PasteHow): string => (swap === true ? 'Paste with rows and columns swapped' : what === 'values' ? 'Paste values' : what === 'formats' ? 'Paste formats' : what === 'formulas' ? 'Paste formulas' : 'Paste')
function anyHidden(view: SheetView, id: string, box: Box): boolean {
  const { ground, sheet } = view.measured(view.sheetOf(id))
  if (sheet.parts.filter === null && sheet.parts.tables.every((t) => t.filter === undefined) || box.toRow - box.fromRow > 100_000) return false
  for (let row = box.fromRow; row <= box.toRow; row++) if (!ground.shownRow(row)) return true
  return false
}
interface Coming { readonly value: Typed['value'] | { readonly kind: 'skip' }; readonly style: Readonly<Record<string, unknown>> | undefined }
function comingFrom(cell: HtmlCell | undefined, typed: (text: string) => Typed): Coming {
  if (cell === undefined) return { value: { kind: 'skip' }, style: undefined }
  const known = cell.kept?.value, own = cell.kept?.format, { value, format } = typed(cell.text), change = changeOfCss(cell.style), code = own ?? change['numberFormat'] ?? format
  const shown = typeof known === 'string' ? (readsAsMore(known) ? { kind: 'text' as const, text: known } : known) : known ?? value
  return { value: shown, style: code === undefined ? change : { ...change, numberFormat: code } }
}
const readsAsMore = (text: string): boolean => /^[='+-]/.test(text)
function pasteOutside(view: SheetView, clip: Clip, target: Box, { what = 'everything', swap }: PasteHow, since: number): void {
  const table = clip.html === '' ? undefined : tableInHtml(clip.html), reading = { ...readingAt(view.book, view.sheet, { row: target.fromRow, column: target.fromColumn }), format: 'General' }, typed = (text: string): Typed => { const read = readTyped(text, reading); return what === 'values' && typeof read.value === 'string' && read.value.startsWith('=') ? { value: { kind: 'text', text } } : read }
  const plain = table === undefined ? rowsOfText(clip.text).map((row) => row.map((text): Coming => { const { value, format } = typed(text); return { value, style: format === undefined ? undefined : { numberFormat: format } } })) : table.map((row) => Array.from(row, (cell) => comingFrom(cell, typed)))
  const width = plain.reduce((n, row) => Math.max(n, row.length), 0), skip: Coming = { value: { kind: 'skip' }, style: undefined }, square = plain.map((row) => Array.from({ length: width }, (_, i) => row[i] ?? skip)), cells = swap === true ? Array.from({ length: width }, (_, c) => square.map((row) => row[c] ?? skip)) : square, first = cells[0]
  if (first === undefined || width === 0 || clip.text === '' && table === undefined) { view.say('There is nothing on the clipboard to paste'); return }
  const one = cells.length === 1 && first.length === 1, box = one ? withinUsed(view.ground, target) : { ...target, toRow: target.fromRow + cells.length - 1, toColumn: target.fromColumn + first.length - 1 }, at = addressOfBox(view, { ...box, toRow: box.fromRow, toColumn: box.fromColumn }), edits: RawEdit[] = []
  const filled = one ? Array.from({ length: box.toRow - box.fromRow + 1 }, () => Array.from({ length: box.toColumn - box.fromColumn + 1 }, () => first[0] ?? skip)) : cells
  if (what !== 'formats') edits.push(setCells(at, filled.map((row) => row.map((cell) => cell.value))))
  if (what === 'everything' || what === 'formats') addAll(edits, stylesOf(filled, box, (b) => addressOfBox(view, b)))
  if (view.edit(edits, 'Paste', { since })) select(view, box, filled.length, filled[0]?.length ?? 1)
}
function stylesOf(cells: readonly (readonly Coming[])[], at: Box, name: (box: Box) => string): readonly RawEdit[] {
  const styles = new Map<string, Readonly<Record<string, unknown>>>(), boxes = new Map<string, Box[]>()
  for (const [r, row] of cells.entries()) for (const [c, { style }] of row.entries()) {
    if (style === undefined || Object.keys(style).length === 0) continue
    const key = JSON.stringify(style), spot = { fromRow: at.fromRow + r, toRow: at.fromRow + r, fromColumn: at.fromColumn + c, toColumn: at.fromColumn + c }, known = boxes.get(key)
    if (known === undefined) { styles.set(key, style); boxes.set(key, [spot]) } else known.push(spot)
  }
  return [...styles].flatMap(([key, style]) => compact(boxes.get(key) ?? []).map((box) => setStyle(name(box), style)))
}
