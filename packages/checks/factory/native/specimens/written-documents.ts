import type { DocumentEdit } from '@office/doc'
import { type Claim, document, pagedDocument, type Specimen } from '../specimen.ts'

type Expected = Readonly<Record<string, string | number | boolean>>
export const add = (...blocks: Extract<DocumentEdit, { readonly edit: 'insertBlocks' }>['blocks']): DocumentEdit => ({
  edit: 'insertBlocks',
  where: 'end',
  blocks,
})
export const lines = (...all: readonly string[]): DocumentEdit => add(...all.map((paragraph) => ({ paragraph })))
interface Made {
  readonly name: string
  readonly line: string
  readonly did: string
  readonly paged?: true
  readonly edits: readonly (readonly DocumentEdit[])[]
  readonly file: Expected
  readonly live?: Expected
  readonly printed?: Expected
  readonly caps?: readonly string[]
  readonly also?: readonly Claim[]
}
export const one = ({ name, line, did, edits, paged, also = [], ...facts }: Made): Specimen => ({
  name,
  program: 'Word',
  make: () => (paged === true ? pagedDocument(...edits) : document(...edits)),
  claims: [{ line, did, ...facts }, ...also],
})
