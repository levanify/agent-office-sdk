import type { ReactNode } from 'react'
import { SheetPreview } from '@office/draw/editor'
import type { DeckView } from './deck-view.ts'
import { newTable } from './pasted-cells.ts'

export function InsertLiveSheet({ view, file }: { readonly view: DeckView; readonly file: string }): ReactNode {
  return (
    <SheetPreview
      ask={view.host.ask}
      file={file}
      columns={75}
      onInsert={(range, sample) => {
        const edit = newTable(view, view.choice.slide, sample.rows, {
          artifact: file,
          range,
          sourceRevision: sample.revision,
        })
        view.openDialog(undefined)
        view.editNew([edit], 'Insert live sheet')
      }}
    />
  )
}
