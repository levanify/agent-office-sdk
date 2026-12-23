import { boardPageEdits } from '@office/core'
import { createElement, Fragment, type ComponentProps } from 'react'
import type { FontBook } from '@office/draw'
import type { OpenerOf } from '../connection/connection.ts'
import type { Extension } from '../connection/library.ts'
import type { Wire } from '../connection/wire.ts'
import { BoardImportPages } from '../review/board-import-pages.tsx'
import { BoardBreakout } from '../review/board-breakout.tsx'
import { BoardBrainstorm } from '../review/board-brainstorm.tsx'
import { BoardRecords } from '../review/board-records.tsx'
import { BoardTemplate } from '../review/board-template.tsx'
import { BoardDownload } from '../review/board-download.tsx'
import { openerOf } from './opening.ts'
import { partOf } from './part-of.ts'

export function extensionOpeners(wire: Wire, fonts: () => Promise<FontBook>) {
  const board = async (): Promise<OpenerOf<Extension>> => {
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
  const records = async (): Promise<OpenerOf<Extension>> => {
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
  const pdf = async (): Promise<OpenerOf<Extension>> => {
    const [{ pdfEngine }, { PdfEditor }, loaded] = await Promise.all([
      partOf(import('@office/pdf')),
      partOf(import('@office/pdf/editor')),
      fonts(),
    ])
    return openerOf(pdfEngine, PdfEditor, loaded, () => [])
  }
  return { board, records, pdf }
}
