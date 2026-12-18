import type { RawEdit } from '@office/core'
import { putOnClipboard, readClipboard, tableInHtml, type Clip } from '@office/draw/editor'
import { findPlace } from '../model/address.ts'
import { ownedBy } from '../model/carry.ts'
import { bodyText } from '../model/text-body.ts'
import { addressOfCells, tableSize } from './chosen-cells.ts'
import { cellBox } from './command-edits.ts'
import type { DeckView } from './deck-view.ts'
import type { ShapeSpot } from './page-drawings.ts'
import { sameChoice } from './states/choosing.ts'
import { addShape, addTable, copyShapes, deleteShapes, setTableCells } from './raw-edits.ts'

interface Marked { readonly artifact: string; readonly revision: number; readonly slide: string; readonly shapes: readonly string[] }
const refused = 'Your browser does not let this page use the clipboard', mark = 'data-ao-shapes'
const escaped = (text: string): string => text.replace(/&/g, '&amp;').replace(/</g, '&lt;').replace(/>/g, '&gt;').replace(/"/g, '&quot;')
function wordsOf(spot: ShapeSpot, all: readonly ShapeSpot[]): string {
  const { drawn } = spot
  if (drawn?.cells !== undefined) { const rows = new Map<number, string[]>(); for (const c of drawn.cells) { const row = rows.get(c.row) ?? []; row.push(...Array.from({ length: c.column - row.length }, () => ''), bodyText(c.text.body).replace(/[\n\v\t]/g, ' ')); rows.set(c.row, row) } return [...rows.values()].map((r) => r.join('\t')).join('\n') }
  if (spot.kind === 'group') return all.filter((s) => s.groups.at(-1) === spot.id).map((s) => wordsOf(s, all)).filter((t) => t !== '').join('\n')
  return drawn?.text === undefined ? '' : bodyText(drawn.text.body).replace(/\v/g, '\n')
}
export function clipOf(view: DeckView): Clip | undefined {
  const { chosen, choice, host } = view, { id, revision } = host.view()
  if (chosen.length === 0) return undefined
  const text = chosen.map((s) => wordsOf(s, view.page?.spots ?? [])).filter((t) => t !== '').join('\n')
  return { text: text === '' ? chosen.map((s) => s.name).join('\n') : text, html: `<div ${mark}="${escaped([id, revision, choice.slide, ...choice.shapes].join(' '))}">${text.split('\n').map((l) => `<p>${escaped(l)}</p>`).join('')}</div>` }
}
function contentOf({ deck }: DeckView, slide: string, shapes: readonly string[]): string {
  return JSON.stringify(shapes.map((id) => { const shape = findPlace(deck, `${slide}/${id}`)?.shape?.shown; return shape === undefined ? [] : [shape, ...ownedBy(shape).map(deck.tree)] }))
}
export function copy(view: DeckView, cut: boolean): Clip | undefined {
  const clip = clipOf(view)
  if (clip !== undefined) { const { slide, shapes } = view.choice; view.keepCopied({ slide, shapes, cut: cut && view.canEdit ? contentOf(view, slide, shapes) : undefined }) }
  return clip
}
export function copyByMenu(view: DeckView, cut: boolean): void {
  const { writing } = view, report = (): void => { view.say(refused) }
  if (writing !== undefined) { const taken = writing.writer.taken(); if (taken !== undefined) putOnClipboard(taken.clip).then(() => { if (cut && !taken.erase()) view.say('The words are copied and not cut, because the text has changed since') }, report); return }
  const clip = copy(view, cut)
  if (clip !== undefined) putOnClipboard(clip).catch(() => { view.keepCopied(undefined); report() })
}
function markedIn(html: string): Marked | undefined {
  const said = new DOMParser().parseFromString(html, 'text/html').querySelector(`[${mark}]`)?.getAttribute(mark)
  if (said === null || said === undefined) return undefined
  const [artifact = '', revision = '', slide = '', ...shapes] = said.split(' ')
  return shapes.length === 0 ? undefined : { artifact, revision: Number(revision), slide, shapes }
}
function pasteShapes(view: DeckView, marked: Marked): void {
  const { slide } = view.choice, { copied } = view, at = marked.shapes.map((s) => `${marked.slide}/${s}`), here = marked.artifact === view.host.view().id, moves = here && copied?.cut !== undefined && copied.slide === marked.slide && copied.shapes.join() === marked.shapes.join()
  if (moves && copied.cut !== contentOf(view, marked.slide, marked.shapes)) { view.keepCopied(undefined); view.say('What you cut has changed since, so it stays where it is. Cut it again'); return }
  const there = moves && marked.slide === slide ? { moveX: 0, moveY: 0 } : undefined
  const edits: readonly RawEdit[] = here ? [copyShapes(at, slide, there), ...(moves ? [deleteShapes(at)] : [])] : [{ ...copyShapes(at, slide), from: { artifact: marked.artifact, revision: marked.revision } }]
  if (view.editNew(edits, moves ? 'Move to another place' : 'Paste') && moves) view.keepCopied(undefined)
}
export function paste(view: DeckView, clip: Clip, files: readonly File[], plain = false): void {
  if (!view.canEdit) { view.say('You can look at this file, and not change it'); return }
  if (view.choice.slide === '') { view.say('Add a slide first, then paste'); return }
  const marked = plain ? undefined : markedIn(clip.html), { slide } = view.choice, { size } = view.deck
  if (marked !== undefined) { pasteShapes(view, marked); return }
  if (files.length > 0 && clip.text.trim() === '') { view.putFiles(files); return }
  const table = plain ? undefined : tableInHtml(clip.html)
  if (table !== undefined && table.length > 0) {
    const columns = Math.max(...table.map((r) => r.length)), rows = table.map((r) => Array.from({ length: columns }, (_, i) => r[i]?.text ?? '')), [cell] = view.choice.shapes
    if (view.choice.cells !== undefined && cell !== undefined) { pasteCells(view, cell, rows); return }
    const width = Math.min(size.width * 0.86, columns * 110), height = rows.length * 28
    view.editNew([{ ...addTable(slide, { x: (size.width - width) / 2, y: Math.max(20, (size.height - height) / 2), width, height }, rows.length, columns), content: rows }], 'Paste a table')
    return
  }
  const text = clip.text.replace(/\r\n?/g, '\n').replace(/(?<!\n)\n+$/, '')
  if (text === '') { view.say('There is nothing to paste here'); return }
  if (view.choice.cells !== undefined && view.choice.shapes[0] !== undefined) { pasteCells(view, view.choice.shapes[0], text.split('\n').map((l) => l.split('\t'))); return }
  const width = Math.min(size.width * 0.7, 480)
  view.editNew([addShape(slide, 'text', { x: (size.width - width) / 2, y: size.height / 3, width, height: 36 }, { text })], 'Paste text')
}
function pasteCells(view: DeckView, table: string, rows: readonly (readonly string[])[]): void {
  const box = cellBox(view), size = tableSize(view.elementOf(table))
  if (box === undefined) return
  const content = rows.slice(0, size.rows - box.fromRow).map((r) => r.slice(0, size.columns - box.fromColumn)), wide = Math.max(1, ...content.map((r) => r.length)), fits = content.length === rows.length && rows.every((r) => r.length <= size.columns - box.fromColumn)
  const done = view.edit([setTableCells(view.addressOf(table), addressOfCells({ ...box, toRow: box.fromRow + content.length - 1, toColumn: box.fromColumn + wide - 1 }), { content })], 'Paste into the table')
  if (done && !fits) view.say('The table was too small for everything that was copied')
}
export function pasteByMenu(view: DeckView, plain: boolean): void {
  const { writing, choice } = view, report = (): void => { view.say(`${refused}. Use the keys for paste`) }, pasteHere = (clip: Clip): void => { if (view.writing === undefined && sameChoice(view.choice, choice)) paste(view, clip, [], plain); else view.say('Nothing was pasted, because something else was chosen meanwhile. Paste again') }
  const put = writing?.writer.pasteLater()
  readClipboard().then((clip) => { if (put === undefined) pasteHere(clip); else if (!put(clip)) view.say('The text there has changed since. Paste again') }, report)
}
