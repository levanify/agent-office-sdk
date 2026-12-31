import { Effect } from 'effect'
import { createElement, type ComponentType } from 'react'
import type { ArtifactType, FileHost } from '@office/core'
import type { FontBook, HasMargin, TextToShow } from '@office/draw'
import type { Extension } from '../connection/library.ts'
import type { Opened, OpenParts } from '../connection/connection.ts'
import { FileConnection } from '../connection/file-connection.ts'
import { fromPromise, type Work } from '../connection/page-runner.ts'

export interface EditorProps<Reader> {
  readonly host: FileHost<Reader>
  readonly fonts: FontBook
}
export const openerOf =
  <Reader extends HasMargin, Writer extends Reader>(
    type: ArtifactType<string, Reader, Writer>,
    Editor: ComponentType<EditorProps<Reader>>,
    fonts: FontBook,
    textsOf: (reader: Reader) => readonly TextToShow[],
  ) =>
  <E extends Extension>(parts: OpenParts<E>): Work<Opened<E>> =>
    Effect.suspend(() => {
      const host = new FileConnection<Reader, Writer, OpenParts<E>['kind']>({ ...parts, type })
      return Effect.as(
        Effect.onError(
          fromPromise(() => fonts.wantFor(textsOf(host.view().reader))),
          () => Effect.sync(host.close),
        ),
        { host, editor: () => createElement(Editor, { host, fonts }) },
      )
    })
