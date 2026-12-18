import type { FontBook } from '@office/draw'
import type { OpenerOf, Openers } from '../connection/connection.ts'
import type { Wire } from '../connection/wire.ts'
import { openerOf } from './opening.tsx'
import { SimpleView } from './simple-view.tsx'

export function openersFor(wire: Wire): Openers {
  let book: Promise<FontBook> | undefined
  const fonts = (): Promise<FontBook> => {
    book ??= import('@office/draw').then(({ loadFonts }) => loadFonts(wire.font, [])).catch((error: unknown) => { book = undefined; throw error })
    return book
  }
  const spreadsheet = async (): Promise<OpenerOf> => { const [{ sheet }, { SpreadsheetEditor }, loaded] = await Promise.all([import('@office/sheet'), import('@office/sheet/editor'), fonts()]); return openerOf(sheet, SpreadsheetEditor, loaded) }
  const deck = async (): Promise<OpenerOf> => { const [its, loaded] = await Promise.all([import('@office/deck'), fonts()]); return openerOf(its.deck, SimpleView, loaded) }
  const writing = async (): Promise<OpenerOf> => { const [{ doc }, loaded] = await Promise.all([import('@office/doc'), fonts()]); return openerOf(doc, SimpleView, loaded) }
  return { spreadsheet, deck, document: writing }
}
