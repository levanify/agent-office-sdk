import { fileFormats } from '@office/core'
import type { ReactNode } from 'react'
import { Icon, type IconName } from '@office/draw/editor'
import type { EntryKind } from '../connection/library.ts'

export const icons: Readonly<Record<EntryKind, IconName>> = {
  spreadsheet: fileFormats.spreadsheet.icon,
  deck: fileFormats.deck.icon,
  document: fileFormats.document.icon,
  board: 'shape',
  records: 'table',
  pdf: 'file',
  folder: 'folder',
  workspace: 'people',
}
export function KindIcon({ kind }: { readonly kind: EntryKind }): ReactNode {
  return (
    <span className="ao-kind" data-kind={kind}>
      <Icon name={icons[kind]} />
    </span>
  )
}
