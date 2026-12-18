import type { ComponentType, ReactNode } from 'react'
import type { ArtifactType, FileHost } from '@office/core'
import type { FontBook, HasMargin } from '@office/draw'
import type { Opened, OpenParts } from '../connection/connection.ts'
import { FileConnection } from '../connection/file-connection.ts'

export interface EditorProps<Reader> { readonly host: FileHost<Reader>; readonly fonts: FontBook }
export const openerOf = <Reader extends HasMargin, Writer extends Reader>(type: ArtifactType<string, Reader, Writer>, Editor: ComponentType<EditorProps<Reader>>, fonts: FontBook) => (parts: OpenParts): Opened => {
  const host = new FileConnection<Reader, Writer>({ ...parts, type })
  return { host, editor: (): ReactNode => <Editor host={host} fonts={fonts} /> }
}
