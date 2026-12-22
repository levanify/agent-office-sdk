import { skippedSlide } from '../model/slide-visibility.ts'
import { addressOfCells } from './chosen-cells.ts'
import { cellBox, lineUp, reparagraph, restyle } from './command-edits.ts'
import type { DeckView } from './deck-view.ts'
import type { Look } from './look.ts'
import { arrangeShapes, deleteShapes, duplicateSlide, mergeTableCells, setTableCells, type Align } from './raw-edits.ts'
function turn(view: DeckView, name: 'bold' | 'italic' | 'underline' | 'strike', says: string): void {
  const on = view.look.text?.[name] !== true
  restyle(view, { [name]: on }, { [name]: on }, says)
}
function raise(view: DeckView, to: 'super' | 'sub', says: string): void {
  const next = view.look.text?.raised === to ? 'none' : to
  restyle(view, { raised: next === 'none' ? null : next }, { raised: next }, says)
}
function align(view: DeckView, to: 'left' | 'centre' | 'right' | 'justified'): void {
  reparagraph(view, { align: to }, 'Align text')
}
export function size(view: DeckView, by: 1 | -1): void {
  const now = view.look.text?.size ?? 18,
    next = Math.max(1, Math.min(4000, now + by * (now < 12 ? 1 : now < 28 ? 2 : now < 48 ? 4 : 6)))
  restyle(view, { size: next }, { size: next }, 'Change the font size')
}
export function order(view: DeckView, to: 'front' | 'forward' | 'backward' | 'back', says: string): void {
  view.edit([arrangeShapes(view.addresses, { order: to })], says)
}
export function toEdge(view: DeckView, to: Align): void {
  lineUp(view, to)
}
export const hidden = (view: DeckView): boolean =>
  view.entry !== undefined && skippedSlide(view.deck.tree(view.entry.path))
function bullets(view: DeckView, kind: 'sign' | 'numbers'): void {
  const now = view.look.text?.bullet,
    numbered = now !== undefined && /^[\w(]+[.)]$/.test(now),
    on = kind === 'sign' ? now !== undefined && !numbered : numbered
  reparagraph(
    view,
    on
      ? { bullet: 'none', indent: 0, hanging: 0 }
      : {
          bullet: kind === 'sign' ? { sign: '\u2022' } : { numbers: '1.' },
          ...(now === undefined ? { indent: 18, hanging: 18 } : {}),
        },
    kind === 'sign' ? 'Bullets' : 'Numbers',
  )
}
export function deleteChosen(view: DeckView): void {
  const {
      writing,
      choice: {
        cells,
        shapes: [only],
      },
    } = view,
    box = cellBox(view)
  if (writing !== undefined) {
    writing.writer.eraseChosen()
    return
  }
  if (cells !== undefined && only !== undefined && box !== undefined) {
    const content = Array.from({ length: box.toRow - box.fromRow + 1 }, () =>
      Array.from({ length: box.toColumn - box.fromColumn + 1 }, () => ''),
    )
    if (box.fromRow !== box.toRow || box.fromColumn !== box.toColumn || view.look.text !== undefined) {
      view.edit([setTableCells(view.addressOf(only), addressOfCells(box), { content })], 'Clear cells')
      return
    }
  }
  view.edit([deleteShapes(view.addresses)], view.addresses.length > 1 ? 'Delete shapes' : 'Delete a shape')
}
export const selectAll = (view: DeckView): void => {
  if (view.writing !== undefined) {
    view.writing.writer.chooseAll()
    return
  }
  view.choose(view.page?.spots.filter((s) => s.groups.length === 0).map((s) => s.id) ?? [])
}
export const merge = (view: DeckView): void => {
  const box = cellBox(view),
    [id] = view.choice.shapes
  if (box === undefined || id === undefined) return
  const joined = box.fromRow !== box.toRow || box.fromColumn !== box.toColumn,
    whole =
      joined &&
      view.chosen[0]?.drawn?.cells?.some(
        (c) =>
          c.row === box.fromRow &&
          c.column === box.fromColumn &&
          c.row + c.rows > box.toRow &&
          c.column + c.columns > box.toColumn,
      ) === true
  view.edit(
    [mergeTableCells(view.addressOf(id), addressOfCells(box), joined && !whole)],
    joined && !whole ? 'Merge cells' : 'Split cells',
  )
}
export const copySlides = (view: DeckView): void => {
  const { slides } = view.deck,
    chosen = slides.filter((s) => view.choice.slides.includes(s.id)),
    last = chosen.at(-1)
  if (last !== undefined)
    view.editNew(
      [...chosen].reverse().map((s) => duplicateSlide(s.id, { after: last.id })),
      chosen.length > 1 ? 'Duplicate slides' : 'Duplicate a slide',
    )
}
export const isBold = (look: Look): boolean => look.text?.bold === true
export const setBold = (view: DeckView): void => {
  turn(view, 'bold', 'Bold')
}
export const isItalic = (look: Look): boolean => look.text?.italic === true
export const setItalic = (view: DeckView): void => {
  turn(view, 'italic', 'Italic')
}
export const isUnderline = (look: Look): boolean => look.text?.underline === true
export const setUnderline = (view: DeckView): void => {
  turn(view, 'underline', 'Underline')
}
export const isStrike = (look: Look): boolean => look.text?.strike === true
export const setStrike = (view: DeckView): void => {
  turn(view, 'strike', 'Strike through')
}
export const isAbove = (look: Look): boolean => look.text?.raised === 'super'
export const setAbove = (view: DeckView): void => {
  raise(view, 'super', 'Above the line')
}
export const isBelow = (look: Look): boolean => look.text?.raised === 'sub'
export const setBelow = (view: DeckView): void => {
  raise(view, 'sub', 'Below the line')
}
export const isLeft = (look: Look): boolean => look.text?.align === 'left'
export const setLeft = (view: DeckView): void => {
  align(view, 'left')
}
export const isCentre = (look: Look): boolean => look.text?.align === 'center'
export const setCentre = (view: DeckView): void => {
  align(view, 'centre')
}
export const isRight = (look: Look): boolean => look.text?.align === 'right'
export const setRight = (view: DeckView): void => {
  align(view, 'right')
}
export const isJustify = (look: Look): boolean => look.text?.align === 'justify'
export const setJustify = (view: DeckView): void => {
  align(view, 'justified')
}
export const isBullets = (look: Look): boolean =>
  look.text?.bullet !== undefined && !/^[\w(]+[.)]$/.test(look.text.bullet)
export const setBullets = (view: DeckView): void => {
  bullets(view, 'sign')
}
export const isNumbers = (look: Look): boolean =>
  look.text?.bullet !== undefined && /^[\w(]+[.)]$/.test(look.text.bullet)
export const setNumbers = (view: DeckView): void => {
  bullets(view, 'numbers')
}
