import { readFile } from 'node:fs/promises'
import { isRefusal, OpenArtifact, type Context, type RawEdit } from '@office/core'
import { loadFonts } from '@office/draw'
import { describe, expect, it } from 'vitest'
import type { Doc, DocReader } from '../model/doc.ts'
import { doc } from '../public.ts'
import { PageSource } from './page-source.ts'
import { insertBlocks } from './raw-edits.ts'

const folder = new URL('../../../draw/fonts/', import.meta.url), fonts = await loadFonts((file) => readFile(new URL(file, folder)))
let made = 0
const context: Context = { ids: { next: () => `h${(++made).toString(36).padStart(8, '0')}` }, author: 'u_me', authorName: 'Ada', now: '2026-12-19T00:00:00.000Z', linked: () => undefined, upload: () => undefined }
const changed = (file: OpenArtifact<DocReader, Doc>, ...edits: readonly RawEdit[]): void => { const done = file.request(edits, context, { now: context.now, fresh: 'no' }); if ('refusal' in done) throw new Error(isRefusal(done.refusal) ? done.refusal.message : 'refused') }
const written = (count: number): OpenArtifact<DocReader, Doc> => { const file = new OpenArtifact<DocReader, Doc>(doc, doc.empty('Plan')); changed(file, insertBlocks('end', Array.from({ length: count }, (_, i) => ({ paragraph: `Line ${i} of the plan` })))); return new OpenArtifact<DocReader, Doc>(doc, file.save()) }
const last = ({ reader }: OpenArtifact<DocReader, Doc>): string => reader.body.blocks.flatMap((b) => reader.paragraphsOf(b)).at(-1)?.attributes['k'] ?? ''
describe('the pages of the document that is open', () => {
  it('W08 lays out the new document when the file is opened again at the same version', () => {
    const source = new PageSource(fonts), short = written(3), long = written(400)
    expect(short.reader.version).toBe(long.reader.version)
    const before = source.pages(short.reader, undefined, 0)
    source.whole()
    expect(before.count).toBe(1)
    const after = source.pages(long.reader, undefined, 0)
    source.whole()
    expect(after.count).toBeGreaterThan(5)
  })
  it('W08 goes to a far paragraph in short steps, and says when it is there', () => {
    const source = new PageSource(fonts), file = written(4_500), far = last(file)
    source.pages(file.reader, undefined, 0)
    expect(source.reaches(far)).toBe(false)
    let steps = 0
    while (!source.reaches(far) && steps < 1_000) { source.more(0); steps++ }
    expect(steps).toBeGreaterThan(40)
    expect(steps).toBeLessThan(1_000)
  })
})
