import { Effect } from 'effect'
import { onceUntilItFails } from '@office/draw/editor/effect'
import { createElement, useState, type ComponentProps } from 'react'
import type { Extension } from '../connection/library.ts'
import type { FontBook } from '@office/draw'
import type { OpenerOf, Openers } from '../connection/connection.ts'
import { fromPromise, promised, type Work } from '../connection/page-runner.ts'
import { asPromise } from '../connection/published-lists.ts'
import { partOf, together } from './part-of.ts'
import type { Wire } from '../connection/wire.ts'

function editors<E extends Extension>(wire: Wire) {
  const fonts: Work<FontBook> = onceUntilItFails(
    Effect.flatMap(
      partOf(() => import('@office/draw')),
      ({ fontsAsNeeded }) => fromPromise(() => fontsAsNeeded((file) => promised(wire.font(file)))),
    ),
  )
  const parts = partOf(() => import('./when-a-file-opens.ts'))
  const spreadsheet: Work<OpenerOf<E>> = Effect.gen(function* () {
    const [{ sheet }, { SpreadsheetEditor }, loaded, { openerOf, sheetFaces }] = yield* Effect.all(
      [partOf(() => import('@office/sheet')), partOf(() => import('@office/sheet/editor')), fonts, parts],
      together,
    )
    return openerOf(sheet, SpreadsheetEditor, loaded, sheetFaces)
  })
  const deck: Work<OpenerOf<E>> = Effect.gen(function* () {
    const [its, { DeckEditor, PresentationSession }, loaded, { LiveSheet, openerOf, deckFaces }] = yield* Effect.all(
      [partOf(() => import('@office/deck')), partOf(() => import('@office/deck/editor')), fonts, parts],
      together,
    )
    function Connected(input: ComponentProps<typeof DeckEditor>) {
      const [presentation] = useState(() => {
        const id = input.host.view().id
        return new PresentationSession({
          write: asPromise((command) => wire.calls.act('session', { id, command })),
          poll: asPromise((session) =>
            Effect.map(
              wire.calls.act('fetch', { id, what: 'presentation', place: session }),
              ({ presentation }) => presentation,
            ),
          ),
        })
      })
      return createElement(DeckEditor, { ...input, presentation, sheet: LiveSheet })
    }
    return openerOf(its.deck, Connected, loaded, deckFaces)
  })
  const writing: Work<OpenerOf<E>> = Effect.gen(function* () {
    const [{ doc }, { DocumentEditor }, loaded, { LiveSheet, openerOf, documentFaces }] = yield* Effect.all(
      [partOf(() => import('@office/doc')), partOf(() => import('@office/doc/editor')), fonts, parts],
      together,
    )
    function Connected(input: ComponentProps<typeof DocumentEditor>) {
      return createElement(DocumentEditor, { ...input, sheet: LiveSheet })
    }
    return openerOf(doc, Connected, loaded, documentFaces)
  })
  return { openers: { spreadsheet, deck, document: writing }, fonts }
}
export const openersFor = (wire: Wire): Openers => editors<never>(wire).openers
export function withExtensions(wire: Wire): Openers<Extension> {
  const { openers, fonts } = editors<Extension>(wire)
  return {
    ...openers,
    pdf: Effect.flatMap(
      partOf(() => import('./extension-openers.ts')),
      ({ pdfOpener }) => pdfOpener(fonts),
    ),
  }
}
