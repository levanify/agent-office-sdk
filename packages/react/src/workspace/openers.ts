import { createElement, useState, type ComponentProps } from 'react'
import type { FontBook } from '@office/draw'
import type { OpenerOf, Openers } from '../connection/connection.ts'
import { oldPage } from '../connection/failure.ts'
import type { Wire } from '../connection/wire.ts'
import { deckFaces, documentFaces, sheetFaces } from './first-faces.ts'
import { openerOf } from './opening.ts'

const partOf = <T>(part: Promise<T>): Promise<T> =>
  part.catch(() => {
    throw oldPage()
  })

export function openersFor(wire: Wire): Required<Openers> {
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
  const spreadsheet = async (): Promise<OpenerOf> => {
    const [{ sheet }, { SpreadsheetEditor }, loaded] = await Promise.all([
      partOf(import('@office/sheet')),
      partOf(import('@office/sheet/editor')),
      fonts(),
    ])
    return openerOf(sheet, SpreadsheetEditor, loaded, sheetFaces)
  }
  const deck = async (): Promise<OpenerOf> => {
    const [its, { DeckEditor, PresentationSession }, loaded] = await Promise.all([
      partOf(import('@office/deck')),
      partOf(import('@office/deck/editor')),
      fonts(),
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
      return createElement(DeckEditor, { ...input, presentation })
    }
    return openerOf(its.deck, Connected, loaded, deckFaces)
  }
  const writing = async (): Promise<OpenerOf> => {
    const [{ doc }, { DocumentEditor }, loaded] = await Promise.all([
      partOf(import('@office/doc')),
      partOf(import('@office/doc/editor')),
      fonts(),
    ])
    return openerOf(doc, DocumentEditor, loaded, documentFaces)
  }
  const board = async (): Promise<OpenerOf> => {
    const [{ frameEngine }, { BoardEditor }, loaded] = await Promise.all([
      partOf(import('@office/board')),
      partOf(import('@office/board/editor')),
      fonts(),
    ])
    return openerOf(frameEngine, BoardEditor, loaded, () => [])
  }
  return { spreadsheet, deck, document: writing, board }
}
