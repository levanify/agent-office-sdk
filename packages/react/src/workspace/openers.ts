import { createElement, useState, type ComponentProps } from 'react'
import type { Extension } from '../connection/library.ts'
import type { FontBook } from '@office/draw'
import type { OpenerOf, Openers } from '../connection/connection.ts'
import { partOf } from './part-of.ts'
import type { Wire } from '../connection/wire.ts'

function editors<E extends Extension>(wire: Wire) {
  let book: Promise<FontBook> | undefined
  const fonts = (): Promise<FontBook> => {
    book ??= partOf(import('@office/draw'))
      .then(({ fontsAsNeeded }) => fontsAsNeeded(wire.font))
      .catch((error: unknown) => {
        book = undefined
        throw error
      })
    return book
  }
  const opening = () => partOf(import('./opening.ts')),
    faces = () => partOf(import('./first-faces.ts'))
  const spreadsheet = async (): Promise<OpenerOf<E>> => {
    const [{ sheet }, { SpreadsheetEditor }, loaded, { openerOf }, { sheetFaces }] = await Promise.all([
      partOf(import('@office/sheet')),
      partOf(import('@office/sheet/editor')),
      fonts(),
      opening(),
      faces(),
    ])
    return openerOf(sheet, SpreadsheetEditor, loaded, sheetFaces)
  }
  const deck = async (): Promise<OpenerOf<E>> => {
    const [its, { DeckEditor, PresentationSession }, { LiveSheet }, loaded, { openerOf }, { deckFaces }] =
      await Promise.all([
        partOf(import('@office/deck')),
        partOf(import('@office/deck/editor')),
        partOf(import('./slide-sheet.tsx')),
        fonts(),
        opening(),
        faces(),
      ])
    function Connected(input: ComponentProps<typeof DeckEditor>) {
      const [presentation] = useState(() => {
        const id = input.host.view().id
        return new PresentationSession({
          write: (command) => wire.calls.act('session', { id, command }),
          poll: async (session) =>
            (await wire.calls.act('fetch', { id, what: 'presentation', place: session })).presentation,
        })
      })
      return createElement(DeckEditor, { ...input, presentation, sheet: LiveSheet })
    }
    return openerOf(its.deck, Connected, loaded, deckFaces)
  }
  const writing = async (): Promise<OpenerOf<E>> => {
    const [{ doc }, { DocumentEditor }, { LiveSheet }, loaded, { openerOf }, { documentFaces }] = await Promise.all([
      partOf(import('@office/doc')),
      partOf(import('@office/doc/editor')),
      partOf(import('./slide-sheet.tsx')),
      fonts(),
      opening(),
      faces(),
    ])
    function Connected(input: ComponentProps<typeof DocumentEditor>) {
      return createElement(DocumentEditor, { ...input, sheet: LiveSheet })
    }
    return openerOf(doc, Connected, loaded, documentFaces)
  }
  return { openers: { spreadsheet, deck, document: writing }, fonts }
}
export const openersFor = (wire: Wire): Openers => editors<never>(wire).openers
export function withExtensions(wire: Wire): Openers<Extension> {
  const { openers, fonts } = editors<Extension>(wire),
    more = async () => (await partOf(import('./extension-openers.ts'))).extensionOpeners(wire, fonts)
  return {
    ...openers,
    board: async () => (await more()).board(),
    records: async () => (await more()).records(),
    pdf: async () => (await more()).pdf(),
  }
}
