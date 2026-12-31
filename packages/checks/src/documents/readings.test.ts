import { Schema } from 'effect'
import { ArtifactId, OpenArtifact, type RawEdit, type Recorded, type Role } from '@office/core'
import {
  changed,
  changeFor,
  copy,
  differences,
  doc,
  guarded,
  markOf,
  openSnapshot,
  placeOf,
  read,
  readDocument,
  saveSnapshot,
  searchEntries,
  shownAt,
  snapshotFor,
  valueAt,
  wordChanges,
  type Doc,
  type DocReader,
} from '@office/doc'
import { describe, expect, it } from 'vitest'
import { contextFrom, did, sampleDocument } from './sample-document.ts'
import { documentWith, trackedBody } from './tracked-document.ts'

type Open = OpenArtifact<DocReader, Doc>
const sample = (): Open => new OpenArtifact<DocReader, Doc>(doc, sampleDocument()),
  from = (body: string): Open =>
    new OpenArtifact<DocReader, Doc>(doc, saveSnapshot(readDocument(documentWith(body), 'Read').doc))
const run = (text: string, look = ''): string => `<w:r>${look}<w:t xml:space="preserve">${text}</w:t></w:r>`
const content = (reader: DocReader, place?: string, role: Role = 'editor') =>
  read(reader, { what: 'content', place, after: undefined, limit: 500, role })
const does = (file: Open, ...edits: readonly RawEdit[]): Recorded => did(file, edits, contextFrom('r'))
const place = (reader: DocReader, address: string) => {
  const at = placeOf(reader, address)
  if (at === undefined) throw new Error(`Nothing at ${address}`)
  return at
}
describe('reading a document', () => {
  it('T01 reads what is under a heading, one paragraph, or one cell, with names that find it again', () => {
    const { reader } = sample(),
      under = content(reader, 'Results'),
      texts = 'text' in under ? under.text.map((t) => [t.place, t.kind, t.text]) : under
    expect(texts).toEqual([
      ['paragraph 9', 'heading 1', 'Results'],
      ['paragraph 10', 'heading 2', 'By segment'],
      [
        'table 1',
        'table',
        'USD million | 2025 | 2026\nRetail | 48.2 | 56.9\nWholesale | 39.5 | 41.1\nTotal | 87.7 | 98.0',
      ],
      ['paragraph 11', 'list item 1.', 'First step'],
      ['paragraph 12', 'list item 2.', 'Second step'],
      ['picture 1', 'picture', 'Logo'],
      ['paragraph 14', 'paragraph', 'Figure 1: The logo'],
    ])
    expect(content(reader, 'table 1 C2')).toMatchObject({ cells: [[{ state: 'typed', value: '56.9' }]] })
    expect(content(reader, 'footnote 1')).toMatchObject({ text: [{ kind: 'footnote', text: 'Before one-off items' }] })
  })
  it('T01 gives a long document in pieces that fit together', () => {
    const { reader } = sample(),
      whole = content(reader),
      pieces: unknown[] = []
    for (let after: string | undefined = '0'; after !== undefined;) {
      const part = read(reader, { what: 'content', place: undefined, after, limit: 4, role: 'editor' })
      if ('refused' in part) throw new Error(part.message)
      pieces.push(...(part.text ?? []))
      after = part.next
    }
    expect('text' in whole ? whole.text : whole).toEqual(pieces)
  })
  it('T03 marks a place as changed when its words or its row change, and not when something else does', () => {
    const file = sample(),
      cell = place(file.reader, 'table 1 C2'),
      outlook = place(file.reader, 'Outlook, paragraph 1'),
      marks = () => [markOf(file.reader, cell), markOf(file.reader, outlook)],
      first = marks()
    does(file, { edit: 'setTableCells', table: 'table 1', cells: 'A2', content: [['Shops']] })
    const second = marks()
    does(file, { edit: 'insertBlocks', where: 'start', blocks: [{ paragraph: 'New' }] })
    expect([
      first[0] === second[0],
      first[1] === second[1],
      marks()[1] === second[1],
      shownAt(file.reader, outlook),
    ]).toEqual([false, true, true, 'paragraph 17'])
  })
  it('L01 gives other files the number in a sentence and the numbers of a table', () => {
    const { reader } = sample()
    expect(valueAt(reader, 'Summary, paragraph 1 "18.4%"')).toMatchObject({
      at: 'paragraph 8 "18.4%"',
      shown: [['18.4%']],
    })
    expect(valueAt(reader, 'table 1 B2')).toMatchObject({
      at: 'table 1 B2',
      rows: [[{ kind: 'number', number: 48.2 }]],
    })
    expect(valueAt(reader, 'table 1/B2')).toMatchObject({ at: 'table 1 B2' })
    expect(valueAt(reader, 'table 1')?.rows.length).toBe(4)
  })
  it('E07 says which words came and went', () => {
    expect(wordChanges('Revenue grew 10% in the year.', 'Revenue grew almost 12% in the year.')).toEqual([
      { kind: 'same', text: 'Revenue grew ' },
      { kind: 'removed', text: '10% ' },
      { kind: 'added', text: 'almost 12% ' },
      { kind: 'same', text: 'in the year.' },
    ])
  })
  it('E07 says what moved, what was added, and where only the look changed', () => {
    const file = sample(),
      before = openSnapshot(file.save())
    does(
      file,
      { edit: 'moveBlocks', blocks: ['Outlook, paragraph 1'], where: 'start' },
      { edit: 'setTextStyle', at: 'paragraph 2', style: { bold: true } },
      { edit: 'setTableCells', table: 'table 1', cells: 'B2', content: [['50.0']] },
      { edit: 'setParagraphStyle', at: 'paragraph 12', named: 'Heading 2' },
    )
    expect(differences(before, file.reader)).toEqual(
      expect.arrayContaining([
        { place: 'paragraph 1', textBefore: 'Was paragraph 16', textAfter: 'Moved here: Net debt is 48.2 million.' },
        { place: 'paragraph 2', textAfter: 'Looks different' },
        { place: 'table 1 B2', textBefore: '48.2', textAfter: '50.0' },
        { place: 'paragraph 7', textAfter: '1.\tFirst step\t?' },
        { place: 'paragraph 13', textBefore: 'Style List Paragraph', textAfter: 'Style Heading 2' },
      ]),
    )
    expect(differences(before, before)).toEqual([])
  })
  it('T02 says when new text takes the place of a picture', () => {
    const file = sample(),
      tell = (edit: RawEdit): readonly string[] =>
        changed(file.reader, does(file, edit), { read: new Set(), most: 20 }).notes
    does(
      file,
      { edit: 'insertBlocks', where: 'start', blocks: [{ paragraph: 'Beside' }] },
      { edit: 'addPicture', where: { in: 'paragraph 1' }, upload: 'u_logo', description: 'Logo' },
    )
    expect(tell({ edit: 'setText', at: 'paragraph 1', text: 'New' })).toHaveLength(1)
    expect(tell({ edit: 'setText', at: 'paragraph 1', text: 'Newer' })).toEqual([])
  })
  it('T02 answers an edit with the places it changed and their new words', () => {
    const file = sample(),
      recorded = does(
        file,
        { edit: 'setText', at: 'Outlook, paragraph 1', text: 'Growth slows.', linksMayGo: true },
        { edit: 'insertBlocks', where: 'end', blocks: [{ paragraph: 'Added' }] },
      )
    expect(
      changed(file.reader, recorded, { read: new Set(), most: 40 }).places.map(({ shownAt: at, text }) => [at, text]),
    ).toEqual([
      ['paragraph 16', 'Growth slows.'],
      ['paragraph 17', 'Added'],
    ])
  })
})
describe('what a viewer gets', () => {
  const hidden = `<w:p>${run('Open.')}${run(' secret', '<w:rPr><w:vanish/></w:rPr>')}</w:p>${trackedBody}`
  it('P11 sends no hidden text, no deleted words, no names of authors and no comments', () => {
    const file = from(hidden)
    does(file, { edit: 'addComment', at: 'paragraph 1', text: 'Why?' })
    const seen = new TextDecoder().decode(snapshotFor(file.reader, 'viewer')),
      viewer = openSnapshot(snapshotFor(file.reader, 'viewer')),
      all = [seen, ...viewer.paths.map((path) => JSON.stringify(viewer.tree(path) ?? ''))].join('\n')
    expect(['secret', '10%', 'Ann', 'Why?'].filter((x) => all.includes(x))).toEqual([])
    expect(openSnapshot(snapshotFor(file.reader, 'commenter')).margin.comments.map((c) => c.text)).toEqual(['Why?'])
    expect(
      searchEntries(file.reader)
        .filter((e) => e.text.includes('secret'))
        .map((e) => e.role),
    ).toEqual(['editor'])
  })
  it('P11 sends a viewer what changed in the words that are shown, and nothing else', () => {
    const file = from(hidden),
      open = sample()
    expect(
      changeFor(does(open, { edit: 'setText', at: 'paragraph 8', text: 'Plain' }), 'viewer', open.reader),
    ).toMatchObject({ undo: [] })
    const styled = JSON.stringify(
      changeFor(does(file, { edit: 'setTextStyle', at: 'paragraph 1', style: { bold: true } }), 'viewer', file.reader),
    )
    expect(styled).toContain('w:b')
    expect(['secret', '10%', 'Ann'].filter((x) => styled.includes(x))).toEqual([])
    expect(
      changeFor(does(open, { edit: 'addComment', at: 'paragraph 4', text: 'Only for some' }), 'viewer', open.reader),
    ).toMatchObject({ edits: [] })
  })
  it('P10 remembers which document a comment was first written in, and leaves it out of a copy by a viewer', () => {
    const file = sample(),
      where = Schema.decodeUnknownSync(ArtifactId)('a_first')
    does(file, { edit: 'addComment', at: 'paragraph 4', text: 'Between us' })
    expect(guarded(openSnapshot(copy(file.reader, { role: 'editor', from: where })))).toEqual([
      { place: 'paragraph 4', what: 'comment', role: 'commenter', from: where },
    ])
    expect(guarded(openSnapshot(copy(file.reader, { role: 'viewer', from: where })))).toEqual([])
  })
})
