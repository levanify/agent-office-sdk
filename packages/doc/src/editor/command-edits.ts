import type { RawEdit } from '@office/core'
import { putOnClipboard, readClipboard, beginWith } from '@office/draw/editor/effect'
import type { TextStyleInput } from '../model/style-input.ts'
import type { DocView } from './doc-view.ts'
import type { TextLook } from './look.ts'
import {
  deleteBlocks,
  deleteTableColumns,
  deleteTableRows,
  insertBreak,
  insertTableColumns,
  insertTableRows,
  mergeTableCells,
  moveBlocks,
  setList,
  setParagraphStyle,
  setText,
  setTextStyle,
  splitParagraph,
  type Beside,
} from './raw-edits.ts'
import { pictureSpot } from './pictures-on-page.ts'
import { childrenBeside, reached, textIn } from './stretch-edits.ts'

const refused = 'Your browser does not let this page use the clipboard'
export type Switch = 'bold' | 'italic' | 'underline' | 'strike'
export function turn(view: DocView, name: Switch, says: string): void {
  const on = !view.look.text[name]
  view.writing.restyle({ [name]: on }, { [name]: on }, says)
}
export function raise(view: DocView, to: 'super' | 'sub', says: string): void {
  const next = view.look.text.raised === to ? undefined : to
  view.writing.restyle({ raised: next ?? null }, { raised: next }, says)
}
export function capitals(view: DocView, to: 'all' | 'small', says: string): void {
  const next = view.look.text.capitals === to ? undefined : to
  view.writing.restyle({ capitals: next ?? null }, { capitals: next }, says)
}
export function size(view: DocView, by: 1 | -1): void {
  const now = view.look.text.size,
    next = Math.max(1, Math.min(400, now + by * (now < 12 ? 1 : now < 28 ? 2 : now < 48 ? 4 : 8)))
  view.writing.restyle({ size: next }, { size: next }, 'Change the font size')
}
export function restyle(view: DocView, style: TextStyleInput, look: Partial<TextLook>, says: string): void {
  view.writing.restyle(style, look, says)
}
export function makeList(
  view: DocView,
  list: 'bullet' | Readonly<Record<string, unknown>>,
  kind: 'bullet' | 'numbers',
  again: boolean,
): void {
  const off = again && view.look.paragraph.list === kind
  view.edit(
    [setList(view.chosenParagraphs, { list: off ? 'none' : list })],
    off ? 'Remove the list' : kind === 'bullet' ? 'Bullets' : 'Numbers',
  )
}
export function numberFrom(view: DocView, how: 'again' | 'on'): void {
  const [first] = view.chosenParagraphs,
    flow = view.flowOf(view.over.from.block),
    at = flow?.at.get(first ?? '') ?? 0,
    before = flow?.ids.slice(0, at).findLast((id) => view.numbered(id))
  if (first === undefined) return
  if (how === 'again') {
    view.edit([setList([first], { restartAt: 1 })], 'Begin the numbers again')
    return
  }
  if (before === undefined) {
    view.say('There is no list above to go on with')
    return
  }
  view.edit([setList(view.chosenParagraphs, { continues: before })], 'Go on with the numbers above')
}
export function plain(view: DocView): void {
  const { over, doc } = view,
    flow = view.flowOf(over.from.block)
  if (flow === undefined) return
  const clear: TextStyleInput = {
      font: null,
      size: null,
      colour: null,
      bold: null,
      italic: null,
      underline: null,
      strike: null,
      raised: null,
      highlight: null,
      spacing: null,
      capitals: null,
    },
    whole = view.writing.writer.nothingChosen
  const edits: readonly RawEdit[] = whole
    ? [
        ...(textIn(doc, over.from.block) === '' ? [] : [setTextStyle(over.from.block, clear)]),
        setParagraphStyle([over.from.block], { clear: true }),
      ]
    : reached(doc, flow, over).flatMap((r) =>
        r.to === r.from ? [] : [setTextStyle(r.block, clear, r.whole ? undefined : { from: r.from, to: r.to })],
      )
  view.edit(edits, 'Clear the look')
}
export function breakHere(view: DocView, kind: 'page' | 'column' | 'section', starts?: string): void {
  const { over, doc } = view,
    { block, at } = over.from,
    long = textIn(doc, block).length,
    split = at > 0 && at < long,
    where: Beside = at === 0 && long > 0 ? { before: block } : { after: block }
  const says = kind === 'page' ? 'Page break' : kind === 'column' ? 'Column break' : 'Section break'
  view.edit(
    [...(split ? [splitParagraph(block, at)] : []), insertBreak(where, kind, starts)],
    says,
    split ? { block, by: 1, at: 0 } : at === 0 && long > 0 ? { block, by: 0, at: 0 } : { block, by: 1, at: 0 },
  )
}
export function lines(view: DocView, of: 'rows' | 'columns', how: 'before' | 'after' | 'delete'): void {
  const { table } = view.look
  if (table === undefined) return
  const [from, to, all] =
      of === 'rows' ? [table.fromRow, table.toRow, table.rows] : [table.fromColumn, table.toColumn, table.columns],
    count = to - from + 1
  if (how === 'delete') {
    if (count === all) {
      view.edit([deleteBlocks([table.table])], 'Delete a table')
      return
    }
    const list = Array.from({ length: count }, (_, i) => from + i + 1)
    view.edit(
      [of === 'rows' ? deleteTableRows(table.table, list) : deleteTableColumns(table.table, list)],
      of === 'rows' ? (count > 1 ? 'Delete rows' : 'Delete a row') : count > 1 ? 'Delete columns' : 'Delete a column',
    )
    return
  }
  const before = how === 'before' ? from + 1 : to + 2
  view.edit(
    [of === 'rows' ? insertTableRows(table.table, before, count) : insertTableColumns(table.table, before, count)],
    of === 'rows' ? 'Insert rows' : 'Insert columns',
  )
}
export function merge(view: DocView): void {
  const { table } = view.look
  if (table !== undefined)
    view.edit([mergeTableCells(table.table, table.address, table.many)], table.many ? 'Merge cells' : 'Split cells')
}
export function moveParagraphs(view: DocView, by: 1 | -1): void {
  const beside = childrenBeside(view.doc, view.over.from.block),
    chosen = view.chosenParagraphs.filter((id) => beside.includes(id)),
    first = beside.indexOf(chosen[0] ?? ''),
    last = beside.indexOf(chosen.at(-1) ?? ''),
    next = beside[by > 0 ? last + 1 : first - 1]
  if (first < 0 || next === undefined) return
  if (
    view.edit(
      [moveBlocks(beside.slice(first, last + 1), by > 0 ? { after: next } : { before: next })],
      by > 0 ? 'Move down' : 'Move up',
    )
  )
    view.reveal(view.writing.writer.state.head)
}
export function copyByMenu(view: DocView, cut: boolean): void {
  const { writer } = view.writing,
    report = (): void => {
      view.say(refused)
    },
    taken = writer.taken()
  if (taken !== undefined)
    beginWith(
      putOnClipboard(taken.clip),
      () => {
        if (cut && !taken.erase()) view.say('The words are copied and not cut, because the text has changed since')
      },
      report,
    )
}
export function pasteByMenu(view: DocView, plainOnly: boolean): void {
  const report = (): void => {
      view.say(refused)
    },
    put = view.writing.writer.pasteLater()
  beginWith(
    readClipboard(),
    (clip) => {
      if (!put(plainOnly ? { text: clip.text, html: '' } : clip))
        view.say('The text there has changed since. Paste again')
      view.takeKeys()
    },
    report,
  )
}
export function deletePicture(view: DocView, picture: string): void {
  const spot = pictureSpot(view.doc, picture)
  if (spot === undefined) {
    view.say('That picture is not in the file any more')
    return
  }
  view.send({ kind: 'choosePicture', picture: undefined })
  view.edit([setText(spot.block, '', { from: spot.at, to: spot.at + 1 })], 'Delete a picture', {
    block: spot.block,
    by: 0,
    at: spot.at,
  })
}
export function deleteChosen(view: DocView): void {
  const { picture } = view.state
  if (picture !== undefined) {
    deletePicture(view, picture)
    return
  }
  view.writing.writer.erase('letterAfter')
}
