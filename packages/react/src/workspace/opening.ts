import { createElement, type ComponentType } from 'react'
import type { ArtifactType, FileHost } from '@office/core'
import type { FontBook, HasMargin, TextToShow } from '@office/draw'
import type { Opened, OpenParts } from '../connection/connection.ts'
import { FileConnection } from '../connection/file-connection.ts'

export interface EditorProps<Reader> { readonly host: FileHost<Reader>; readonly fonts: FontBook }
export const openerOf = <Reader extends HasMargin, Writer extends Reader>(type: ArtifactType<string, Reader, Writer>, Editor: ComponentType<EditorProps<Reader>>, fonts: FontBook, textsOf: (reader: Reader) => readonly TextToShow[]) => async (parts: OpenParts): Promise<Opened> => {
  const host = new FileConnection<Reader, Writer>({ ...parts, type })
  await fonts.wantFor(textsOf(host.view().reader))
  return { host, editor: () => createElement(Editor, { host, fonts }) }
}
