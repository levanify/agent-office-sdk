import { readFile } from 'node:fs/promises'
import { isRefusal, PersonId, type Refusal, type SessionHost } from '@office/core'
import { loadFonts, shelfContext } from '@office/draw'
import { decks, type DeckEdit } from '@office/deck'
import { doc, documentPages, documents, writeDocument, type DocumentEdit } from '@office/doc'
import { workbooks, type WorkbookEdit } from '@office/sheet'
import type { Scalar } from './parts.ts'
import type { Program } from './programs.data.ts'

export interface Claim {
  readonly line: string
  readonly caps?: readonly string[]
  readonly did: string
  readonly file?: Readonly<Record<string, Scalar>>
  readonly live?: Readonly<Record<string, Scalar>>
  readonly printed?: Readonly<Record<string, Scalar>>
}
export interface Specimen {
  readonly name: string
  readonly program: Program
  readonly make: () => Uint8Array
  readonly claims: readonly Claim[]
  readonly trap?: 'damaged file' | 'wrong expectation' | 'false saved result'
}
export class Unmade extends Error {
  readonly refusal: Refusal
  constructor(refusal: Refusal) {
    super(refusal.refused + ': ' + refusal.message)
    this.refusal = refusal
  }
}
export function good<T>(value: T | Refusal): T {
  if (isRefusal(value)) throw new Unmade(value)
  return value
}
const picture = new Uint8Array(
  Buffer.from(
    'iVBORw0KGgoAAAANSUhEUgAAAAgAAAAECAIAAAA8r+mnAAAAFUlEQVR4nGNQ8I/HihgGu4RC/H9sCAD6W0HxCqz0nwAAAABJRU5ErkJggg==',
    'base64',
  ),
)
export function host(): SessionHost {
  const context = { ...shelfContext(), upload: (id: string) => (id === 'u_picture' ? picture : undefined) },
    owner = { person: PersonId.parse('u_1'), role: 'owner', via: 'person', member: () => true } as const
  return { context: () => context, guard: { principal: owner } }
}

export function workbook(...steps: readonly (readonly WorkbookEdit[])[]): Uint8Array {
  const book = workbooks.create('Specimen', host())
  try {
    for (const edits of steps) good(book.edit(edits))
    return good(book.exportOffice()).bytes
  } finally {
    book.dispose()
  }
}
export function document(...steps: readonly (readonly DocumentEdit[])[]): Uint8Array {
  const written = documents.create('Specimen', host())
  try {
    for (const edits of steps) good(written.edit(edits))
    return good(written.exportOffice()).bytes
  } finally {
    written.dispose()
  }
}
const fonts = await loadFonts((name) => readFile(new URL('../../../draw/fonts/' + name, import.meta.url)))
export function pagedDocument(...steps: readonly (readonly DocumentEdit[])[]): Uint8Array {
  const written = documents.create('Specimen', host())
  try {
    for (const edits of steps) good(written.edit(edits))
    const file = doc.open(good(written.save())),
      pages = documentPages(file, fonts)
    return writeDocument(file, {
      copy: 'full',
      pageOf: (block) => pages.numberOf(block),
      countersAt: (block) => pages.countersAt(block),
      pageCount: () => pages.count,
    }).bytes
  } finally {
    written.dispose()
  }
}
export function deck(...steps: readonly (readonly DeckEdit[])[]): Uint8Array {
  const shown = decks.create('Specimen', host())
  try {
    for (const edits of steps) good(shown.edit(edits))
    return good(shown.exportOffice()).bytes
  } finally {
    shown.dispose()
  }
}
export function reopened(program: Program, bytes: Uint8Array): Uint8Array {
  const factory = { Excel: workbooks, PowerPoint: decks, Word: documents }[program],
    session = good(factory.importOffice(bytes, 'Saved by Office', host()))
  try {
    return good(session.exportOffice()).bytes
  } finally {
    session.dispose()
  }
}
export const shownIn = (specimen: Specimen): readonly string[] =>
  specimen.claims.flatMap((claim) =>
    Object.keys(claim.live ?? {}).flatMap((key) => (key.endsWith(' shown') ? [key.slice(0, -6)] : [])),
  )
