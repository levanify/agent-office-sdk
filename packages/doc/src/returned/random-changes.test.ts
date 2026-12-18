import { OpenArtifact, type RawEdit } from '@office/core'
import { describe, expect, it } from 'vitest'
import { readDocument } from '../file/read-document.ts'
import { saveSnapshot } from '../file/snapshot.ts'
import { writeDocument } from '../file/write-document.ts'
import { doc } from '../public.ts'
import { accepted, compared, contextOf, givenOut, madeDocument, report, taken } from './made-documents.ts'
import { numbersFrom, randomEdit } from './random-edits.ts'
import { seen } from './seen-document.ts'

const mine = madeDocument(doc, report), settling = { now: '2026-12-18T10:00:00.000Z', fresh: 'no' } as const
function worked(seed: number): { readonly gave: (bytes: Uint8Array) => Uint8Array; readonly done: readonly RawEdit[] } {
  const next = numbersFrom(seed * 7919 + 13), many = 1 + Math.floor(next() * 6), done: RawEdit[] = []
  return { done, gave: (bytes) => {
    const file = new OpenArtifact(doc, saveSnapshot(readDocument(bytes, 'Sample').doc)), context = contextOf('w')
    for (let i = 0; i < many; i++) { const edit = randomEdit(next, file.reader); if (!('refusal' in file.request([edit], context, settling))) done.push(edit) }
    return writeDocument(file.reader).bytes
  } }
}
describe('F11 a document that was worked on in Word', () => {
  it.each(Array.from({ length: 48 }, (_, seed) => seed))('F11 shows here what the uploaded file shows, after several changes at once (%i)', (seed) => {
    const { gave, done } = worked(seed), { told, file, came } = taken(doc, mine, gave, { controls: seed % 2 === 0, ownParts: seed % 3 !== 0, names: seed % 5 !== 0 }), given = JSON.stringify(done)
    expect(seen(file.reader), given).toBe(seen(readDocument(came, 'Sample').doc))
    expect(told.notes, given).toEqual([])
    expect(compared({ mine: file.save(), gave: writeDocument(file.reader).bytes, came, start: 'q' }).edits, given).toEqual([])
    expect(accepted(doc, mine, told.edits).save(), given).toEqual(file.save())
  })
  it.each(Array.from({ length: 24 }, (_, seed) => seed + 300))('F11 shows the same when the person was given a clean copy, and keeps every comment that the copy left out (%i)', (seed) => {
    const talked = madeDocument(doc, [...report, { edit: 'addComment', at: 'Summary', text: 'Only for us' }]), { gave, done } = worked(seed), { told, file, came } = taken(doc, talked, gave, { controls: seed % 2 === 0 }, 'clean'), given = JSON.stringify(done)
    const body = (bytes: Uint8Array): string => seen(readDocument(bytes, 'Sample').doc).replaceAll(/^comment .*$/gm, '').trim()
    expect(body(givenOut(file.save(), 'clean')), given).toBe(body(came))
    expect(told.notes, given).toEqual([])
    expect(file.reader.margin.comments.some((c) => c.text === 'Only for us') || told.asks.length > 0, given).toBe(true)
  })
})
