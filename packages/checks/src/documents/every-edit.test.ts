import type { RawEdit } from '@office/core'
import { doc } from '@office/doc'
import { describe, expect, it } from 'vitest'
import { z } from 'zod'
import { runEdits } from './run-edits.ts'
import { contextFrom, sampleDocument } from './sample-document.ts'
import { trackedDocument } from './tracked-document.ts'

const Fields = z.record(z.string(), z.unknown())
const comment = { edit: 'addComment', at: 'Summary, paragraph 1 "18.4%"', text: 'Is this before tax?' } as const, source = { edit: 'citeSource', at: 'Summary', web: 'https://example.com/report' } as const
const ours: ReadonlyMap<string, readonly RawEdit[]> = new Map<string, readonly RawEdit[]>([
  ['removeLink', [{ edit: 'removeLink', at: 'Outlook, paragraph 1' }]], ['joinParagraphs', [{ edit: 'joinParagraphs', first: 'Results, paragraph 2' }]], ['addComment', [comment]], ['citeSource', [source]], ['removeSource', [source, { edit: 'removeSource', at: 'Summary' }]],
  ['replyToComment', [comment, { edit: 'replyToComment', comment: 'm_e00001', text: 'Yes' }]], ['editComment', [comment, { edit: 'editComment', comment: 'm_e00001', text: 'Is this after tax?' }]],
  ['resolveComment', [comment, { edit: 'resolveComment', comment: 'm_e00001' }]], ['deleteComment', [comment, { edit: 'deleteComment', comment: 'm_e00001' }]],
])
describe('every edit of a document', () => {
  const start = sampleDocument(), tracked = trackedDocument()
  it.each(doc.edits.map((e) => [e.name, e] as const))('W01 %s happens, is undone to the same file, happens again, and is the same on another copy', (name, edit) => {
    const ran = runEdits(name === 'reviewChanges' ? tracked : start, ours.get(name) ?? [{ ...Fields.parse(edit.example), edit: name }], contextFrom('e'))
    expect(ran).toMatchObject({ wrong: undefined })
  })
})
