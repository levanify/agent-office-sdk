import { defineType, OpenArtifact, refuse, type Context, type Refusal } from '@office/core'
import type { FontBook } from '@office/draw'
import { documentPages } from '../layout/document-pages.ts'
import { pagesNote } from '../file/office-file.ts'
import { populate } from '../edits/fields/populate.ts'
import { putBack } from '../edits/undo/put-back.ts'
import { emptyDocument } from '../file/empty-document.ts'
import { openSnapshot, saveSnapshot } from '../file/snapshot.ts'
import { writeDocument, type WriteChoice } from '../file/write-document.ts'
import type { Doc, DocReader } from '../model/doc.ts'
import { overlapping } from '../model/places.ts'
import type { Values } from '../model/template-fill.ts'
import { templateIn } from '../model/template-slots.ts'

export interface Recipient {
  readonly values: Values
}
export type RecipientCopy =
  | { readonly row: number; readonly file: Uint8Array; readonly notes?: readonly string[] }
  | { readonly row: number; readonly refusal: Refusal }

const most = 500
const now = '1970-01-01T00:00:00.000Z'
const filling = defineType<DocReader, Doc>()({
  name: 'document',
  inverses: [putBack],
  edits: [populate],
  empty: (title) => saveSnapshot(emptyDocument(title)),
  open: openSnapshot,
  save: saveSnapshot,
  overlaps: overlapping,
  settle: (state) => state.settle(),
  putResults: () => undefined,
})
export function mergeProblem(template: Uint8Array): Refusal | undefined {
  const { slots, sections } = templateIn(openSnapshot(template)),
    held = slots.find((s) => s.filled !== undefined)?.slot.name ?? sections.find((s) => s.rows !== undefined)?.name
  if (held !== undefined)
    return refuse('invalid', `"${held}" already holds a value in this template. Use one whose slots are all empty`)
  return slots.length === 0 && sections.length === 0
    ? refuse('invalid', 'This document has no slots to fill')
    : undefined
}
function counted(reader: DocReader, fonts: FontBook | undefined): Omit<WriteChoice, 'copy'> {
  if (fonts === undefined) return {}
  const pages = documentPages(reader, fonts)
  return {
    pageOf: (block) => pages.numberOf(block),
    countersAt: (block) => pages.countersAt(block),
    pageCount: () => pages.count,
  }
}
export function recipientCopies(
  template: Uint8Array,
  recipients: readonly Recipient[],
  { ids }: Pick<Context, 'ids'>,
  fonts?: FontBook,
): readonly RecipientCopy[] | Refusal {
  if (recipients.length === 0 || recipients.length > most) return refuse('invalid', `Give 1 to ${most} recipients`)
  const problem = mergeProblem(template)
  if (problem !== undefined) return problem
  const context: Context = {
    ids,
    author: 'merge',
    now,
    upload: () => undefined,
    linked: () => undefined,
  }
  return recipients.map(({ values }, i): RecipientCopy => {
    const row = i + 1,
      copy = new OpenArtifact(filling, template),
      made = copy.request([{ edit: 'populate', values, requireAll: true }], context, { now, fresh: 'no' })
    if ('refusal' in made) return { row, refusal: made.refusal }
    const { bytes, unknownPages } = writeDocument(copy.reader, { copy: 'clean', ...counted(copy.reader, fonts) })
    return { row, file: bytes, ...(unknownPages ? { notes: [pagesNote] } : {}) }
  })
}
