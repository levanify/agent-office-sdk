import type { DocumentEdit } from '@office/doc'
import { type Claim, document, type Specimen } from '../specimen.ts'

type Expected = Readonly<Record<string, string | number | boolean>>
const add = (...blocks: Extract<DocumentEdit, { readonly edit: 'insertBlocks' }>['blocks']): DocumentEdit => ({
  edit: 'insertBlocks',
  where: 'end',
  blocks,
})
const lines = (...all: readonly string[]): DocumentEdit => add(...all.map((paragraph) => ({ paragraph })))
interface Made {
  readonly name: string
  readonly line: string
  readonly did: string
  readonly edits: readonly (readonly DocumentEdit[])[]
  readonly file: Expected
  readonly live?: Expected
  readonly printed?: Expected
  readonly also?: readonly Claim[]
}
const one = ({ name, line, did, edits, also = [], ...facts }: Made): Specimen => ({
  name,
  program: 'Word',
  make: () => document(...edits),
  claims: [{ line, did, ...facts }, ...also],
})

export const moreDocuments: readonly Specimen[] = [
  one({
    name: 'written-and-styled',
    line: 'W01',
    did: 'text is written, styled by hand and by name, and replaced',
    edits: [
      [
        add(
          { paragraph: 'Harbour review', named: 'Heading 1' },
          { paragraph: 'The north berth is long.' },
          { paragraph: 'The south berth is short.' },
        ),
      ],
      [
        { edit: 'setTextStyle', at: 'paragraph 2', style: { bold: true, size: 14, colour: '#C00000' } },
        {
          edit: 'setParagraphStyle',
          at: 'paragraph 3',
          style: { align: 'centre', spaceAfter: 12, keepWithNext: true },
        },
        { edit: 'replaceText', find: 'berth', replacement: 'quay' },
      ],
    ],
    file: {
      'paragraph 1 style': 'heading 1',
      'paragraph 2 text': 'The north quay is long.',
      'paragraph 2 bold': true,
      'paragraph 2 size': 14,
      'paragraph 2 colour': 'C00000',
      'paragraph 3 text': 'The south quay is short.',
      'paragraph 3 align': 'center',
      'paragraph 3 space after': 12,
      'paragraph 3 with next': true,
    },
    live: { revisions: 0 },
  }),
  one({
    name: 'merged-table',
    line: 'W03',
    did: 'a table gets a row and a merged heading',
    edits: [
      [
        add(
          {
            table: {
              content: [
                ['Berth', 'Length'],
                ['North', '120'],
              ],
              headingRows: 1,
              totalRow: false,
            },
          },
          { paragraph: 'After' },
        ),
      ],
      [{ edit: 'insertTableRows', table: 'table 1', before: 3, content: [['South', '80']] }],
      [{ edit: 'mergeTableCells', table: 'table 1', cells: 'A1:B1', merge: true }],
    ],
    file: {
      'table 1 rows': 3,
      'table 1 columns': 2,
      'table 1 A1 spans': 2,
      'table 1 A3 text': 'South',
      'table 1 B3 text': '80',
      'table 1 heading rows': 1,
    },
  }),
  one({
    name: 'sections-and-headers',
    line: 'W05',
    did: 'two sections get a header and page numbers',
    edits: [
      [lines('First page', 'Second page', 'Wide page')],
      [{ edit: 'insertBreak', where: { before: 'paragraph 2' }, kind: 'page' }],
      [{ edit: 'insertBreak', where: { before: 'paragraph 4' }, kind: 'section', starts: 'next page' }],
      [
        { edit: 'setSection', section: 'all', paper: 'A4', margins: { left: 72, right: 72, top: 72, bottom: 72 } },
        {
          edit: 'setHeaderFooter',
          section: 'all',
          kind: 'header',
          pages: 'all',
          content: [{ paragraph: 'Harbour board' }],
        },
        {
          edit: 'setHeaderFooter',
          section: 'all',
          kind: 'footer',
          pages: 'all',
          content: [{ paragraph: [{ text: 'Page ' }, { field: 'page' }] }],
        },
      ],
    ],
    file: { sections: 2, 'section 1 left margin': 72, 'section 1 header default': 'Harbour board' },
    printed: {
      'page 1 says Harbour board': true,
      'page 3 says Harbour board': true,
      'page 2 says Page 2': true,
      'page 3 says Page 3': true,
    },
    also: [
      {
        line: 'W04',
        did: 'a page break and a section on a new page start new pages',
        live: { pages: 3 },
        printed: {
          pages: 3,
          'page 1 says First page': true,
          'page 1 says Second page': false,
          'page 2 says Second page': true,
          'page 3 says Wide page': true,
        },
      },
    ],
  }),
  one({
    name: 'contents',
    line: 'W06',
    did: 'a table of contents is made from two headings',
    edits: [
      [
        add(
          { paragraph: 'Quays', named: 'Heading 1' },
          { paragraph: 'The north quay is long.' },
          { paragraph: 'Fees', named: 'Heading 1' },
          { paragraph: 'Fees rose.' },
        ),
      ],
      [{ edit: 'insertContents', where: 'start', from: 1, to: 2, title: 'Contents' }],
    ],
    file: { 'paragraph 1 text': 'Contents', fields: 'PAGEREF PAGEREF TOC' },
    live: { 'paragraph 2 text': 'Quays\t1', 'paragraph 3 text': 'Fees\t1' },
    printed: { 'page 1 says Contents': true },
  }),
  one({
    name: 'numbered',
    line: 'W02',
    did: 'numbers on two levels go on after an inner item',
    edits: [
      [lines('First', 'Inner', 'Second', 'After')],
      [{ edit: 'setList', paragraphs: ['paragraph 1', 'paragraph 2', 'paragraph 3'], list: { numbers: '1.1.1' } }],
      [{ edit: 'setList', paragraphs: ['paragraph 2'], level: 2 }],
    ],
    file: { 'paragraph 1 in a list': true, 'paragraph 2 list level': 1, 'paragraph 3 in a list': true },
    live: { 'paragraph 1 number': '1.', 'paragraph 2 number': '1.1', 'paragraph 3 number': '2.' },
  }),
  one({
    name: 'suggested',
    line: 'W07',
    did: 'three suggested changes are made, one is accepted, one refused and one stays',
    edits: [
      [lines('Fees are low.', 'Ships are late.', 'Berths are full.')],
      [
        { edit: 'setText', at: 'paragraph 1', text: 'Fees are high.', tracked: true },
        { edit: 'setText', at: 'paragraph 2', text: 'Ships are early.', tracked: true },
        { edit: 'setText', at: 'paragraph 3', text: 'Berths are empty.', tracked: true },
      ],
      [{ edit: 'reviewChanges', changes: ['paragraph 1'], accept: true }],
      [{ edit: 'reviewChanges', changes: ['paragraph 2'], accept: false }],
    ],
    file: {
      'paragraph 1 text': 'Fees are high.',
      'paragraph 2 text': 'Ships are late.',
      'paragraph 3 text': 'Berths are empty.',
      insertions: 1,
      deletions: 1,
    },
    live: { revisions: 2 },
  }),
  one({
    name: 'captions',
    line: 'W09',
    did: 'two tables get captions, and a reference points at the second',
    edits: [
      [
        add(
          { paragraph: 'See ' },
          { table: { content: [['A']], headingRows: 0, totalRow: false } },
          { paragraph: 'Between' },
          { table: { content: [['B']], headingRows: 0, totalRow: false } },
          { paragraph: 'End' },
        ),
      ],
      [{ edit: 'addCaption', at: 'table 2', text: 'Fees' }],
      [{ edit: 'addCaption', at: 'table 1', text: 'Quays' }],
      [{ edit: 'addReference', at: 'paragraph 1', to: 'table 2', show: 'number' }],
    ],
    file: { fields: 'REF SEQ SEQ' },
    printed: { 'page 1 says See Table 2': true, 'page 1 says Table 1': true },
  }),
]
