import { fileFormats } from '@office/core'
import type { EntryKind } from '../connection/library.ts'

export const kindNames: Readonly<Record<EntryKind, string>> = {
  spreadsheet: fileFormats.spreadsheet.title,
  deck: fileFormats.deck.title,
  document: fileFormats.document.title,
  board: 'Board',
  records: 'Contact tables',
  pdf: 'PDF',
  folder: 'Folder',
  workspace: 'Workspace',
}
