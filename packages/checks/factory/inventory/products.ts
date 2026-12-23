import { deck } from '@office/deck'
import { doc } from '@office/doc'
import { sheet } from '@office/sheet'
import { workbooks } from '@office/sheet'
import { decks } from './decks.data.ts'
import { documents } from './documents.data.ts'
import type { Product } from './entry.ts'
import { sheets } from './sheets.data.ts'

export const products: readonly Product[] = [
  {
    name: 'Sheets',
    entries: sheets,
    edits: sheet.edits.map((e) => e.name),
    functions: workbooks.formulas().map((f) => f.name),
  },
  { name: 'Decks', entries: decks, edits: deck.edits.map((e) => e.name), functions: [] },
  { name: 'Documents', entries: documents, edits: doc.edits.map((e) => e.name), functions: [] },
]
