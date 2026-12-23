import { deckFacts } from './deck-facts.ts'
import { documentFacts } from './document-facts.ts'
import type { Facts } from './parts.ts'
import type { Program } from './programs.data.ts'
import { workbookFacts } from './workbook-facts.ts'

export const factsIn: Readonly<Record<Program, (bytes: Uint8Array) => Facts>> = {
  Excel: workbookFacts,
  PowerPoint: deckFacts,
  Word: documentFacts,
}
