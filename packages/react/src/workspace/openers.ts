import { boardPageEdits } from '@office/core'
import { BoardImportPages } from '../review/board-import-pages.tsx'
import { BoardBreakout } from '../review/board-breakout.tsx'
import { BoardBrainstorm } from '../review/board-brainstorm.tsx'
import { createElement, Fragment, useState, type ComponentProps } from 'react'
import type { Extension } from '../connection/library.ts'
import type { FontBook } from '@office/draw'
import type { OpenerOf, Openers } from '../connection/connection.ts'
import { oldPage } from '../connection/failure.ts'
import type { Wire } from '../connection/wire.ts'
import { deckFaces, documentFaces, sheetFaces } from './first-faces.ts'
import { LiveSheet } from './slide-sheet.tsx'
import { BoardRecords } from '../review/board-records.tsx'
import { BoardTemplate } from '../review/board-template.tsx'
import { BoardDownload } from '../review/board-download.tsx'
import { openerOf } from './opening.ts'

const partOf = <T>(part: Promise<T>): Promise<T> =>
  part.catch(() => {
    throw oldPage()
  })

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
  const spreadsheet = async (): Promise<OpenerOf<E>> => {
    const [{ sheet }, { SpreadsheetEditor }, loaded] = await Promise.all([
      partOf(import('@office/sheet')),
      partOf(import('@office/sheet/editor')),
      fonts(),
    ])
    return openerOf(sheet, SpreadsheetEditor, loaded, sheetFaces)
  }
  const deck = async (): Promise<OpenerOf<E>> => {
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
      return createElement(DeckEditor, { ...input, presentation, sheet: LiveSheet })
    }
    return openerOf(its.deck, Connected, loaded, deckFaces)
  }
  const writing = async (): Promise<OpenerOf<E>> => {
    const [{ doc }, { DocumentEditor }, loaded] = await Promise.all([
      partOf(import('@office/doc')),
      partOf(import('@office/doc/editor')),
      fonts(),
    ])
    function Connected(input: ComponentProps<typeof DocumentEditor>) {
      return createElement(DocumentEditor, { ...input, sheet: LiveSheet })
    }
    return openerOf(doc, Connected, loaded, documentFaces)
  }
  const board = async (): Promise<OpenerOf<E>> => {
    const [{ frameEngineFor, boardPowerPoint }, { BoardEditor }, loaded] = await Promise.all([
      partOf(import('@office/board')),
      partOf(import('@office/board/editor')),
      fonts(),
    ])
    function Connected({ host, fonts }: ComponentProps<typeof BoardEditor>) {
      return createElement(BoardEditor, {
        host,
        fonts,
        sessions: (center, revision, active) =>
          createElement(
            Fragment,
            null,
            ...(boardPageEdits.every((edit) => host.canDo?.(edit) === true)
              ? [createElement(BoardImportPages, { wire })]
              : []),
            createElement(BoardBrainstorm, { center, revision, id: host.view().id, calls: wire.calls }),
            createElement(BoardBreakout, {
              active,
              owner: host.view().role === 'owner',
              revision,
              id: host.view().id,
              calls: wire.calls,
            }),
          ),
        records: (options) =>
          createElement(BoardRecords, {
            key: options.frame + '/' + options.revision,
            ...options,
            id: host.view().id,
            calls: wire.calls,
          }),
        template: (labels) =>
          createElement(BoardTemplate, {
            id: host.view().id,
            tags: labels,
            create: (title, tags) =>
              wire.calls.act('create', {
                type: 'board',
                title,
                from: host.view().id,
                ...(tags === undefined ? {} : { boardTemplate: { tags: [...tags] } }),
              }),
          }),
        download: (roots, current, revision) =>
          createElement(BoardDownload, { roots, current, revision, id: host.view().id, address: boardPowerPoint }),
      })
    }
    return openerOf(
      frameEngineFor(() => true),
      Connected,
      loaded,
      () =>
        [false, true].flatMap((bold) =>
          [false, true].map((italic) => ({ key: { family: 'Arial', bold, italic }, letters: '0 ' })),
        ),
    )
  }
  const records = async (): Promise<OpenerOf<E>> => {
    const [{ outlineEngine }, { ContactEditor, offersScalars }, loaded] = await Promise.all([
      partOf(import('@office/table')),
      partOf(import('@office/table/editor')),
      fonts(),
    ])
    return async (parts) => {
      const listing =
        parts.serverDoes?.has('createTable') === true
          ? await wire.calls.act('fetch', { id: parts.id, what: 'capabilities', place: 'records.createTable' })
          : undefined
      const operation = listing?.operations?.find((item) => item.id === 'records.createTable')
      const scalarFields = operation?.permission === 'allowed' && offersScalars(operation.schema)
      return openerOf(
        outlineEngine,
        (props) => createElement(ContactEditor, { ...props, scalarFields }),
        loaded,
        () => [],
      )(parts)
    }
  }
  const pdf = async (): Promise<OpenerOf<E>> => {
    const [{ pdfEngine }, { PdfEditor }, loaded] = await Promise.all([
      partOf(import('@office/pdf')),
      partOf(import('@office/pdf/editor')),
      fonts(),
    ])
    return openerOf(pdfEngine, PdfEditor, loaded, () => [])
  }
  return { spreadsheet, deck, document: writing, board, records, pdf }
}
export function openersFor(wire: Wire): Openers {
  const defaults = editors<never>(wire)
  return { spreadsheet: defaults.spreadsheet, deck: defaults.deck, document: defaults.document }
}
export function withExtensions(wire: Wire): Openers<Extension> {
  return editors<Extension>(wire)
}
