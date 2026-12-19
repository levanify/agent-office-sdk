import { placeFrom, type NonEmpty, type Refusal, type Touch } from '@office/core'
import type { WorkbookReader } from '../model/workbook.ts'
import { usesTaken, whyNotTaken } from './became-values.ts'
import { heldOn, whyNoRoom } from './kept-apart.ts'
import type { Pasted } from './paste.ts'
import { saysNo } from './refusing.ts'
import { coming, Touches } from './touching.ts'
import { whyNotWrite, type WriteReason } from './writing.ts'

export function pasteCheck(book: WorkbookReader, { sheet, writes, looks, linksMayGo, linksStay, taken }: Pasted, oldIsFine = false): Refusal<WriteReason | 'in_the_way' | 'missing_number' | 'unconfirmed'> | undefined {
  const here = book.sheet(sheet)
  return saysNo(whyNotTaken(book, taken, oldIsFine) ?? (here === undefined ? undefined : whyNoRoom(here, writes, [], () => heldOn(here))) ?? whyNotWrite(book, sheet, writes, { linksMayGo: linksStay === true ? true : linksMayGo }) ?? whyNotWrite(book, sheet, looks?.cells ?? [], { linksMayGo: true }))
}
export function pasteTouches(book: WorkbookReader, { sheet, writes, looks, taken }: Pasted): NonEmpty<Touch> {
  const touches = new Touches(book), here = book.sheet(sheet)
  touches.contents(sheet, writes.map((w) => coming(w.row, w.column, w.content)), 'may grow')
  if (here !== undefined) touches.looks(here, looks)
  usesTaken(touches, book, taken)
  return touches.done({ uses: placeFrom(sheet), what: 'existence' })
}
