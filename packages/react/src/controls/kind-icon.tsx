import { fileFormats } from '@office/core'
import type { ReactNode } from 'react'
import { Icon, type IconName } from '@office/draw/editor'
import type { EntryKind } from '../connection/library.ts'

const icons: Readonly<Record<EntryKind, IconName>> = { spreadsheet: fileFormats.spreadsheet.icon, deck: fileFormats.deck.icon, document: fileFormats.document.icon, folder: 'folder', workspace: 'people' }
export const kindNames: Readonly<Record<EntryKind, string>> = { spreadsheet: fileFormats.spreadsheet.title, deck: fileFormats.deck.title, document: fileFormats.document.title, folder: 'Folder', workspace: 'Workspace' }
export function KindIcon({ kind }: { readonly kind: EntryKind }): ReactNode { return <span className="ao-kind" data-kind={kind}><Icon name={icons[kind]} /></span> }
