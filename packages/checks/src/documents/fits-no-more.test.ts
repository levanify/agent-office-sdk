import { OpenArtifact, type RawEdit } from '@office/core'
import { doc, documentPages, fitsNoMore, readDocument, searchEntries, type Doc, type DocReader } from '@office/doc'
import { loadFonts, type FontBook } from '@office/draw'
import { readFile } from 'node:fs/promises'
import { beforeAll, describe, expect, it } from 'vitest'
import { contextFrom, did } from './sample-document.ts'
import { documentWith } from './tracked-document.ts'
import { startWith } from './two-authors.ts'

describe('what an edit of a document tells about', () => {
  let fonts: FontBook
  beforeAll(async () => { const folder = new URL('../../../draw/fonts/', import.meta.url); fonts = await loadFonts((file) => readFile(new URL(file, folder))) })
  const table: RawEdit = { edit: 'addTable', where: 'start', content: [['Retail', '48.2'], ['Wholesale', '39.5']] }, long = 'A long remark about the year. '.repeat(30)
  const told = (before: readonly RawEdit[], edits: readonly RawEdit[]): readonly (readonly [string, string])[] => {
    const file = new OpenArtifact<DocReader, Doc>(doc, startWith(before)), recorded = did(file, edits, contextFrom('t')), saved = file.save()
    const found = fitsNoMore(file.reader, recorded, fonts, () => documentPages(file.reader, fonts))
    expect(file.save()).toEqual(saved)
    return found.map((f) => [f.place, f.error])
  }
  it.each<readonly [string, readonly RawEdit[], readonly RawEdit[], readonly (readonly [string, string])[]]>([
    ['a table that is wider than the page now', [table], [{ edit: 'setTableLayout', table: 'table 1', columnWidths: [400, 400], mayBeWider: true }], [['table 1', 'Wider than the page']]],
    ['a table that the new paper is too narrow for', [{ edit: 'setSection', section: 'all', direction: 'landscape' }, table, { edit: 'setTableLayout', table: 'table 1', columnWidths: [300, 300] }], [{ edit: 'setSection', section: 'all', direction: 'portrait' }], [['table 1', 'Wider than the page']]],
    ['a picture that is larger than the page', [{ edit: 'addPicture', where: 'start', upload: 'u_logo', description: 'Logo' }], [{ edit: 'setPosition', shapes: ['picture 1'], width: 900, height: 450 }], [['picture 1', 'Cut off at the edge of the page']]],
    ['nothing when all fits', [table], [{ edit: 'setTableCells', table: 'table 1', cells: 'B1', content: [[long]] }], []],
    ['nothing about a table that was too wide before', [table, { edit: 'setTableLayout', table: 'table 1', columnWidths: [400, 400], mayBeWider: true }], [{ edit: 'setTableCells', table: 'table 1', cells: 'B1', content: [['1']] }], []],
    ['nothing about another table', [table, { edit: 'setTableLayout', table: 'table 1', columnWidths: [400, 400], mayBeWider: true }], [{ edit: 'insertBlocks', where: 'end', blocks: [{ paragraph: 'Text' }] }], []],
  ])('W03 tells about %s', (_what, before, edits, expected) => { expect(told(before, edits)).toEqual(expected) })
  it('W03 tells about text that is higher than its row in an uploaded file, and only when an edit made it so', () => {
    const cell = (inside: string): string => `<w:tc><w:tcPr><w:tcW w:w="3000" w:type="dxa"/></w:tcPr><w:p><w:r><w:t>${inside}</w:t></w:r></w:p></w:tc>`, row = (inside: string): string => `<w:tr><w:trPr><w:trHeight w:val="600" w:hRule="exact"/></w:trPr>${cell(inside)}</w:tr>`
    const file = new OpenArtifact<DocReader, Doc>(doc, doc.save(readDocument(documentWith(`<w:tbl><w:tblPr/><w:tblGrid><w:gridCol w:w="3000"/></w:tblGrid>${row('Short')}${row(long)}</w:tbl><w:p/>`), 'Rows').doc))
    const tell = (content: string): readonly (readonly [string, string])[] => { const recorded = did(file, [{ edit: 'setTableCells', table: 'table 1', cells: 'A1', content: [[content]] }], contextFrom(`r${content.length}x`)); return fitsNoMore(file.reader, recorded, fonts, () => documentPages(file.reader, fonts)).map((f) => [f.place, f.error]) }
    expect([tell('Other'), tell(long), tell(`${long} more`)]).toEqual([[], [['table 1 A1', 'Text does not fit its height']], []])
  })
  it('R05 finds words far behind the beginning of a long paragraph and of a long comment', () => {
    const words = `${'word '.repeat(2_000)}covenant`, file = new OpenArtifact<DocReader, Doc>(doc, startWith([{ edit: 'insertBlocks', where: 'start', blocks: [{ paragraph: words }] }, { edit: 'addComment', at: 'paragraph 1', text: `${'again '.repeat(800)}remark` }]))
    const all = searchEntries(file.reader), holding = (word: string): readonly string[] => all.filter((e) => e.text.includes(word)).map((e) => e.shownAt)
    expect([holding('covenant'), holding('remark')]).toEqual([['paragraph 1'], ['paragraph 1']])
    expect(new Set(all.map((e) => e.place)).size).toBe(all.length)
    expect(all.every((e) => e.text.length <= 4_000)).toBe(true)
  })
})
