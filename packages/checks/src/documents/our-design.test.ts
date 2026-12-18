import { readFile } from 'node:fs/promises'
import { OpenArtifact, type RawEdit } from '@office/core'
import { doc, documentPages, read, type Doc, type DocReader, type DocumentPages } from '@office/doc'
import { loadFonts, type FontBook, type Instruction } from '@office/draw'
import { beforeAll, describe, expect, it } from 'vitest'
import { contextFrom, did, type OpenDocument } from './sample-document.ts'

const fontFolder = new URL('../../../draw/fonts/', import.meta.url), flat = (all: readonly Instruction[]): readonly Instruction[] => all.flatMap((i) => ('inside' in i ? [i, ...flat(i.inside)] : [i]))
const footer: RawEdit = { edit: 'setHeaderFooter', section: 'all', kind: 'footer', pages: 'all', content: [{ paragraph: [{ text: 'Memo\tMiddle\tPage ' }, { field: 'page' }, { text: ' of ' }, { field: 'pages' }] }] }

describe('what our own design looks like', () => {
  let fonts: FontBook
  beforeAll(async () => { fonts = await loadFonts((file) => readFile(new URL(file, fontFolder))) })
  const made = (...edits: readonly RawEdit[]): OpenDocument => { const file = new OpenArtifact<DocReader, Doc>(doc, doc.empty('Memo')); did(file, edits, contextFrom('o')); return file }
  const lineWith = (all: DocumentPages, page: number, part: 'body' | 'footer', number = 0) => { const line = all.linesOn(page).filter((l) => l.part === part)[number]; if (line === undefined) throw new Error('There is no such line'); return line }
  const rightEdge = (all: DocumentPages, page: number, text: string): number => Math.max(...flat(all.page(page)?.instructions ?? []).flatMap((i) => (i.kind === 'glyphs' && i.text.includes(text) ? i.glyphs.map((g) => g.x) : [])))

  it('W03 leaves as much air under a table as between two paragraphs, and none more between those', () => {
    const all = documentPages(made({ edit: 'insertBlocks', where: 'start', blocks: [{ paragraph: 'One' }, { paragraph: 'Two' }, { table: { content: [['a', 'b'], ['c', 'd']] } }, { paragraph: 'Under it' }] }).reader, fonts)
    const one = lineWith(all, 0, 'body', 0), two = lineWith(all, 0, 'body', 1), under = all.linesOn(0).filter((l) => l.part === 'body').findLast((l) => l.to > l.from), cells = all.cellsOn(0), bottom = Math.max(...cells.map((c) => c.frame.y + c.frame.height)), between = two.top - one.top - one.height
    expect(between).toBeGreaterThan(5)
    expect((under?.top ?? 0) - bottom).toBeGreaterThan(between - 2)
    expect((under?.top ?? 0) - bottom).toBeLessThan(between + 4)
  })
  it.each([['other margins', { margins: { left: 120, right: 40 } }], ['paper on its side', { direction: 'landscape' }]])('W05 keeps the page number at the right margin and the middle in the middle, with %s', (_what, change) => {
    const file = made({ edit: 'insertBlocks', where: 'start', blocks: [{ paragraph: 'One' }, { paragraph: 'Two' }] }, { edit: 'insertBreak', where: { before: 'paragraph 2' }, kind: 'section' }, footer), edge = (all: DocumentPages, page: number): number => { const size = all.sizeOf(page)?.width ?? 0; return size - rightEdge(all, page, '2') }
    const before = documentPages(file.reader, fonts), first = edge(before, 0)
    expect([before.count, Math.round(first) < 80]).toEqual([2, true])
    did(file, [{ edit: 'setSection', section: 'section 2', ...change }], contextFrom('s'))
    const after = documentPages(file.reader, fonts), right = 'margins' in change ? 40 : 72
    expect(edge(after, 0)).toBeCloseTo(first, 3)
    expect(edge(after, 1) - right).toBeCloseTo(first - 72, 3)
  })
  it('W05 says how many pages there are, where the footer says so', () => {
    const file = made({ edit: 'insertBlocks', where: 'start', blocks: [{ paragraph: 'One' }, { paragraph: 'Two' }, { paragraph: 'Three' }] }, { edit: 'insertBreak', where: { before: 'paragraph 3' }, kind: 'page' }, { edit: 'insertBreak', where: { before: 'paragraph 2' }, kind: 'page' }, footer)
    const all = documentPages(file.reader, fonts), said = read(file.reader, { what: 'content', place: undefined, after: undefined, limit: 100, role: 'editor' }, all)
    expect('refused' in said ? said.message : said.text?.filter((t) => t.kind === 'footer').map((t) => t.text)).toEqual(['Memo\tMiddle\tPage 1 of 3'])
  })
})
