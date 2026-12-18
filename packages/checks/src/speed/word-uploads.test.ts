import { OpenArtifact, type Context, type RawEdit } from '@office/core'
import { cameBack, doc, openSnapshot, readDocument, saveSnapshot, writeDocument } from '@office/doc'
import { describe, expect, it } from 'vitest'

const now = '2026-12-19T00:00:00Z', half = 3000
const idsFrom = (start: string): Context['ids'] => { let made = 0; return { next: () => `${start}${(++made).toString(36)}` } }
const after = (snapshot: Uint8Array, start: string, edits: readonly RawEdit[]): Uint8Array => {
  const file = new OpenArtifact(doc, snapshot), done = file.request(edits, { ids: idsFrom(start), author: 'u_me', now, linked: () => undefined, upload: () => undefined }, { now, fresh: 'no' })
  if ('refusal' in done) throw new Error(done.refusal.message)
  return file.save()
}
const officeFile = (snapshot: Uint8Array): Uint8Array => writeDocument(openSnapshot(snapshot)).bytes
const lines = (from: number): readonly unknown[] => Array.from({ length: half }, (_, i) => ({ paragraph: `Sentence number ${from + i} about the ${i % 7} regions` }))
describe('how long an uploaded document takes to compare', () => {
  it('F11 finds four changes among 6,000 paragraphs and 1,000 rows within 10 seconds', () => {
    const table = { content: Array.from({ length: 1000 }, (_, i) => [`Row ${i}`, `${i}.5`, `${i % 13}`]) }, first = after(doc.empty('Long'), 's', [{ edit: 'insertBlocks', where: 'start', blocks: [...lines(0), { table }] }]), mine = after(first, 't', [{ edit: 'insertBlocks', where: 'end', blocks: lines(half) }]), gave = officeFile(mine)
    const came = officeFile(after(saveSnapshot(readDocument(gave, 'Long').doc), 'w', [{ edit: 'setText', at: 'paragraph 1500', text: 'Changed in Word' }, { edit: 'deleteBlocks', blocks: ['paragraph 20'] }, { edit: 'deleteTableRows', table: 'table 1', rows: [500] }, { edit: 'setTableCells', table: 'table 1', cells: 'B900', content: [['77']] }]))
    const from = performance.now(), told = cameBack({ mine, gave, came, name: 'Long.docx', now, ids: idsFrom('r') }), took = performance.now() - from
    process.stdout.write(`an upload of ${came.length} bytes was compared in ${took.toFixed(0)} ms\n`)
    expect(told).toMatchObject({ edits: { length: 4 }, notes: [] })
    expect(took).toBeLessThan(10_000)
  }, 120_000)
})
