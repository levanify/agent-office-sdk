import { readFile } from 'node:fs/promises'
import { OpenArtifact } from '@office/core'
import { doc, documentPages, readDocument, type Doc, type DocReader, type DocumentPages } from '@office/doc'
import { loadFonts, type FontBook, type Instruction } from '@office/draw'
import { beforeAll, describe, expect, it } from 'vitest'
import { contextFrom, did } from './sample-document.ts'
import { runPages, whatDiffers } from './same-pages.ts'
import { documentWith } from './tracked-document.ts'
import { startWith } from './two-authors.ts'

const fontFolder = new URL('../../../draw/fonts/', import.meta.url), flat = (all: readonly Instruction[]): readonly Instruction[] => all.flatMap((i) => ('inside' in i ? [i, ...flat(i.inside)] : [i]))
const long = (name: string, count: number): string => Array.from({ length: count }, (_, i) => `${name}${i}.`).join('\n'), p = (text: string): string => `<w:p><w:r><w:t>${text}</w:t></w:r></w:p>`
const filler = (name: string, count: number): readonly { readonly paragraph: string }[] => Array.from({ length: count }, (_, i) => ({ paragraph: `${name}${i}.` }))
interface Line { readonly text: string; readonly y: number }

describe('footnotes that go on to the next page', () => {
  let fonts: FontBook
  beforeAll(async () => { fonts = await loadFonts((file) => readFile(new URL(file, fontFolder))) })
  const opened = (blocks: readonly { readonly paragraph: string }[], notes: readonly (readonly [string, string])[], body = ''): OpenArtifact<DocReader, Doc> => {
    const file = new OpenArtifact<DocReader, Doc>(doc, body === '' ? startWith([{ edit: 'insertBlocks', where: 'start', blocks: [...blocks] }]) : doc.save(readDocument(documentWith(body), 'Notes').doc))
    notes.forEach(([place, text], i) => { did(file, [{ edit: 'addFootnote', at: place, text }], contextFrom(`n${i}`)) })
    return file
  }
  const linesOn = (all: DocumentPages, page: number): readonly Line[] => flat(all.page(page)?.instructions ?? []).flatMap((i) => (i.kind === 'glyphs' ? [{ text: i.text, y: i.glyphs[0]?.y ?? 0 }] : []))
  const laid = (file: OpenArtifact<DocReader, Doc>): { readonly all: DocumentPages; readonly pages: readonly (readonly Line[])[] } => { const all = documentPages(file.reader, fonts); return { all, pages: Array.from({ length: all.count }, (_, i) => linesOn(all, i)) } }
  const namesIn = (pages: readonly (readonly Line[])[], name: string): readonly (readonly number[])[] => pages.map((lines) => [...lines.map((l) => l.text).join(' ').matchAll(new RegExp(`\\b${name}(\\d+)\\.`, 'g'))].map((m) => Number(m[1])))
  const everyOnce = (pages: readonly (readonly Line[])[], name: string, count: number): void => { expect(namesIn(pages, name).flat()).toEqual(Array.from({ length: count }, (_, i) => i)) }
  const inside = (all: DocumentPages, pages: readonly (readonly Line[])[]): void => { for (const [i, lines] of pages.entries()) for (const { y } of lines) { expect(y).toBeGreaterThan(20); expect(y).toBeLessThan((all.sizeOf(i)?.height ?? 0) - 20) } }
  const rulesOn = (all: DocumentPages, page: number): number => flat(all.page(page)?.instructions ?? []).filter((i) => i.kind === 'path').length

  it('W05 carries a footnote that is longer than the page on to the next pages, under a line of its own', () => {
    const { all, pages } = laid(opened([{ paragraph: 'Main' }], [['paragraph 1', long('N', 100)]]))
    expect(pages.length).toBeGreaterThan(1)
    inside(all, pages)
    everyOnce(pages, 'N', 100)
    expect(pages[0]?.some((l) => l.text.includes('Main'))).toBe(true)
    for (let i = 0; i < pages.length; i++) expect(rulesOn(all, i)).toBe(1)
  })
  it('W05 puts the rest of a footnote before the notes of the next page, and keeps the text above it', () => {
    const { all, pages } = laid(opened(filler('T', 60), [['paragraph 25', long('A', 14)], ['paragraph 32', long('B', 3)]])), a = namesIn(pages, 'A'), b = namesIn(pages, 'B')
    inside(all, pages)
    everyOnce(pages, 'T', 60)
    everyOnce(pages, 'A', 14)
    everyOnce(pages, 'B', 3)
    expect([a[0]?.includes(0), a[1]?.includes(13)]).toEqual([true, true])
    const text = (pages[1] ?? []).map((l) => l.text).join(' ')
    expect(text.indexOf('A13.')).toBeLessThan(text.indexOf('B0.'))
    expect(text.indexOf('T')).toBeLessThan(text.indexOf('A13.'))
    expect(b[0]).toEqual([])
  })
  it('W05 carries the rest of a footnote over a break between sections, and ends in pages of notes only when the text has ended', () => {
    const file = opened([...filler('T', 3)], [['paragraph 2', long('N', 70)]])
    did(file, [{ edit: 'insertBreak', where: { after: 'paragraph 2' }, kind: 'section' }], contextFrom('s'))
    const { all, pages } = laid(file)
    inside(all, pages)
    everyOnce(pages, 'N', 70)
    everyOnce(pages, 'T', 3)
    expect(namesIn(pages, 'T')[1]).toEqual([2])
    expect(namesIn(pages, 'N')[1]?.length).toBeGreaterThan(5)
  })
  it('W05 carries a footnote on from column to column', () => {
    const columns = `${Array.from({ length: 6 }, (_, i) => p(`T${i}.`)).join('')}<w:sectPr><w:pgSz w:w="12240" w:h="15840"/><w:pgMar w:top="1440" w:right="1440" w:bottom="1440" w:left="1440" w:header="720" w:footer="720" w:gutter="0"/><w:cols w:num="2" w:space="720"/></w:sectPr>`, { all, pages } = laid(opened([], [['paragraph 2', long('N', 120)]], columns))
    inside(all, pages)
    everyOnce(pages, 'N', 120)
    everyOnce(pages, 'T', 6)
    expect(new Set((pages[0] ?? []).filter((l) => l.text.includes('N')).map((l) => l.y)).size).toBeLessThan((pages[0] ?? []).filter((l) => l.text.includes('N')).length)
  })
  it('W05 finds the caret in every part of a footnote that stands on several pages', () => {
    const words = 'The quick brown fox jumps over the lazy dog and runs on to the river. '.repeat(250), file = opened([{ paragraph: 'Main' }], [['paragraph 1', words]]), { all } = laid(file), block = all.linesOn(0).find((l) => l.part === 'notes')?.block
    if (block === undefined) throw new Error('The note has no paragraph')
    const on = Array.from({ length: all.count }, (_, page) => all.linesOn(page).filter((l) => l.block === block))
    expect([all.count > 2, on.every((l) => l.length > 0)]).toEqual([true, true])
    for (const [page, lines] of on.entries()) for (const l of [lines[0], lines.at(-1)]) expect(all.caretAt({ block, offset: (l?.from ?? 0) + 1 })?.page).toBe(page)
    const [last] = on[0]?.slice(-1) ?? []
    expect(all.pageOf(block)).toBe(0)
    const down = all.upright({ block, offset: (last?.from ?? 0) + 1 }, last?.x ?? 0, 1)
    expect(down?.offset).toBeGreaterThanOrEqual(on[1]?.[0]?.from ?? Number.POSITIVE_INFINITY)
    expect(new Set(all.framesOf({ block, offset: 0 }, { block, offset: on.at(-1)?.at(-1)?.to ?? 0 }).map((f) => f.page)).size).toBe(all.count)
  })
  it('W05 draws the same pages after an edit as from the start, while long footnotes go over them', () => {
    const start = opened(filler('T', 70), [['paragraph 3', long('A', 60)], ['paragraph 40', long('B', 90)], ['paragraph 41', 'Short']])
    const before = documentPages(start.reader, fonts)
    did(start, [{ edit: 'insertBlocks', where: 'start', blocks: [...filler('S', 2)] }], contextFrom('e'))
    expect(whatDiffers(documentPages(start.reader, fonts, before), documentPages(start.reader, fonts))).toBe(undefined)
    for (let seed = 0; seed < 4; seed++) expect(runPages(seed, 12, start.save(), fonts).wrong).toBe(undefined)
  }, 60_000)
})
