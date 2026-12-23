import type { DocumentEdit } from '@office/doc'
import type { Specimen } from '../specimen.ts'
import { add, lines, one } from './written-documents.ts'

const source = '{\n\t"rate": 3,\n    "paid": true\n}'
const long = 'Internationalization misunderstanding characteristics '.repeat(12).trim()
const narrow = { edit: 'setSection', section: 'all', margins: { left: 200, right: 200 } } as const

const numbered = [
  [
    add(
      { paragraph: 'See ' },
      { paragraph: 'Opening', named: 'Heading 1' },
      { paragraph: 'Middle' },
      { paragraph: 'Closing', named: 'Heading 1' },
      { table: { content: [['Fees']], headingRows: 0, totalRow: false } },
      { paragraph: 'End' },
    ),
  ],
  [{ edit: 'addCaption', at: 'table 1', text: 'Fees' }],
  [{ edit: 'insertBreak', kind: 'section', where: { before: 'Closing' } }],
  [{ edit: 'insertBreak', kind: 'page', where: { before: 'paragraph 3' } }],
  [
    { edit: 'addReference', at: 'paragraph 1', to: 'Closing', show: 'page' },
    {
      edit: 'setHeaderFooter',
      section: 'all',
      kind: 'footer',
      pages: 'all',
      content: [{ paragraph: [{ text: 'Leaf ' }, { field: 'page' }, { text: ' of ' }, { field: 'pages' }] }],
    },
  ],
  [{ edit: 'insertContents', where: { before: 'Opening' }, label: 'Table', from: 1, to: 3, title: 'Contents' }],
] satisfies readonly (readonly DocumentEdit[])[]
const pagesTold = {
  file: { fields: 'PAGEREF PAGEREF SEQ TOC' },
  live: { 'paragraph 1 text': 'See 3' },
  printed: { pages: 3, 'page 1 says See 3': true, 'page 1 says Leaf 1 of 3': true, 'page 3 says Leaf 3 of 3': true },
}

export const featureDocuments: readonly Specimen[] = [
  one({
    name: 'code-sample',
    line: 'W08',
    caps: ['DO-10'],
    did: 'a code sample is pasted as plain text and then coloured as JSON, with its tab and spaces',
    edits: [
      [lines('Before')],
      [{ edit: 'setText', at: 'paragraph 1', text: { source, language: 'plain', theme: 'light' } }],
      [{ edit: 'setText', at: 'paragraph 1', text: { source, language: 'json', theme: 'light' } }],
    ],
    file: {
      'paragraph 1 text': source,
      'paragraph 1 fonts': 'Liberation Mono',
      'paragraph 1 colours': '20262D | 074C92 | 7739A4 | A43300',
    },
    live: { 'paragraph 1 text': source.replaceAll('\n', '\v') },
  }),
  one({
    name: 'tasks-reordered',
    line: 'W02',
    caps: ['DO-13'],
    did: 'a done task keeps its tick and its level when its parent moves',
    edits: [
      [lines('Other', 'Parent', 'Child')],
      [{ edit: 'setList', paragraphs: ['paragraph 1', 'paragraph 2', 'paragraph 3'], list: 'bullet' }],
      [{ edit: 'setList', paragraphs: ['paragraph 3'], level: 2 }],
      [
        { edit: 'setList', paragraphs: ['paragraph 3'], checked: true },
        { edit: 'setList', paragraphs: ['paragraph 1'], checked: false },
      ],
      [{ edit: 'moveBlocks', blocks: ['paragraph 2', 'paragraph 3'], where: 'start' }],
    ],
    file: {
      'paragraph 1 text': 'Parent',
      'paragraph 2 list level': 1,
      'control 1 ticked': true,
      'control 2 ticked': false,
      'control 1 text': '☒',
      'control 2 text': '☐',
    },
    live: { 'paragraph 2 text': '☒Child', 'paragraph 3 text': '☐Other' },
  }),
  one({
    name: 'subtree-moved',
    line: 'W08',
    caps: ['DO-15'],
    did: 'a heading moves with all that stands under it, and headings with the same words stay apart. Word did not rebuild the contents',
    edits: [
      [
        add(
          { paragraph: 'Results', named: 'Heading 1' },
          { paragraph: 'First year' },
          { paragraph: 'Detail', named: 'Heading 2' },
          { paragraph: 'Deep text' },
          { paragraph: 'Results', named: 'Heading 1' },
          { paragraph: 'Second year' },
        ),
      ],
      [
        {
          edit: 'moveBlocks',
          blocks: ['paragraph 1', 'paragraph 2', 'paragraph 3', 'paragraph 4'],
          where: 'end',
        },
      ],
      [{ edit: 'insertBreak', kind: 'page', where: { before: 'paragraph 3' } }],
      [{ edit: 'insertContents', where: 'start', from: 1, to: 2, title: 'Contents' }],
    ],
    file: {
      'paragraph 6 text': 'Second year',
      'paragraph 8 style': 'heading 1',
      'paragraph 9 text': 'First year',
      'paragraph 10 style': 'heading 2',
      'paragraph 11 text': 'Deep text',
    },
    live: {
      'paragraph 2 text': 'Results\t1',
      'paragraph 3 text': 'Results\t2',
      'paragraph 4 text': 'Detail\t2',
      'paragraph 11 page': 2,
    },
  }),
  one({
    name: 'words-broken',
    line: 'W04',
    caps: ['DO-26'],
    did: 'words are broken at the ends of narrow lines',
    edits: [[lines(long)], [{ ...narrow, hyphenation: { language: 'en-US', zone: 18, exceptions: [] } }]],
    file: { 'words are broken': true },
    printed: { 'page 1 breaks a word': true },
  }),
  one({
    name: 'words-whole',
    line: 'W04',
    caps: ['DO-26'],
    did: 'no word is broken after breaking was switched off',
    edits: [
      [lines(long)],
      [{ ...narrow, hyphenation: { language: 'en-US', zone: 18, exceptions: [] } }],
      [{ edit: 'setSection', section: 'all', hyphenation: null }],
    ],
    file: { 'words are broken': false },
    printed: { 'page 1 breaks a word': false },
  }),
  one({
    name: 'text-behind-the-page',
    line: 'W05',
    caps: ['DO-27'],
    did: 'a half transparent word stands behind the text',
    edits: [
      [lines('Body text')],
      [
        {
          edit: 'setHeaderFooter',
          section: 'all',
          kind: 'header',
          pages: 'all',
          content: { watermark: { kind: 'text', text: 'DRAFT', opacity: 0.5 } },
        },
      ],
    ],
    file: { 'section 1 header default drawing behind': true, 'section 1 header default drawing text alpha': 50000 },
    printed: { 'page 1 says Body text': true, 'page 1 says DRAFT': true },
  }),
  one({
    name: 'picture-behind-the-page',
    line: 'W05',
    caps: ['DO-27'],
    did: 'a pale picture stands behind the text',
    edits: [
      [lines('Body text')],
      [
        {
          edit: 'setHeaderFooter',
          section: 'all',
          kind: 'header',
          pages: 'all',
          content: { watermark: { kind: 'image', description: 'Tint', upload: 'u_picture', opacity: 0.4 } },
        },
      ],
    ],
    file: {
      'section 1 header default drawing behind': true,
      'section 1 header default drawing alpha': 40000,
      'section 1 header default drawing description': 'Tint',
    },
  }),
  one({
    name: 'framed-facing-pages',
    line: 'W05',
    caps: ['DO-28', 'DO-28-EXT'],
    did: 'a triple border stands on the later pages of a bound booklet, behind the text',
    edits: [
      [lines('One', 'Two', 'Three')],
      [
        { edit: 'insertBreak', kind: 'page', where: { after: 'paragraph 1' } },
        {
          edit: 'setSection',
          section: 'all',
          mirror: true,
          gutter: 15,
          gutterSide: 'right',
          border: {
            edge: 'all',
            line: { colour: '#C00000', width: 3, dash: 'triple' },
            display: 'notFirstPage',
            zOrder: 'back',
            space: 12,
            offsetFrom: 'page',
          },
        },
      ],
    ],
    file: {
      'facing pages mirror': true,
      'section 1 gutter': 15,
      'section 1 gutter on the right': true,
      'section 1 border on': 'notFirstPage',
      'section 1 border depth': 'back',
      'section 1 border from': 'page',
      'section 1 top border': 'triple 3 C00000 12',
      'section 1 left border': 'triple 3 C00000 12',
      'section 1 bottom border': 'triple 3 C00000 12',
      'section 1 right border': 'triple 3 C00000 12',
    },
    printed: { pages: 2 },
  }),
  one({
    name: 'index-after-a-move',
    line: 'W06',
    caps: ['DO-50'],
    did: 'a marked paragraph moves into the next section, and the index follows it. Word did not rebuild the index',
    paged: true,
    edits: [
      [lines('Sales.', 'Costs.', 'Later.')],
      [
        { edit: 'setSubjectIndex', at: 'paragraph 1', levels: ['Sales', 'North'] },
        { edit: 'setSubjectIndex', at: 'paragraph 2', levels: ['Costs'] },
      ],
      [{ edit: 'insertBreak', kind: 'section', where: { before: 'paragraph 3' } }],
      [{ edit: 'setSubjectIndex' }],
      [{ edit: 'moveBlocks', blocks: ['paragraph 1'], where: { after: 'paragraph 3' } }],
      [{ edit: 'setSubjectIndex' }],
    ],
    file: { 'subject marks': 'Costs | Sales:North', 'paragraph 3 text': 'Sales.' },
    live: { 'paragraph 5 text': 'Costs  1', 'paragraph 6 text': 'Sales › North  2', 'paragraph 3 page': 2 },
  }),
  one({
    name: 'index-term-on-two-pages',
    line: 'W06',
    caps: ['DO-50'],
    did: 'a term that is marked on two pages is listed once, with both pages. Word did not rebuild the index',
    paged: true,
    edits: [
      [lines('Sales here.', 'Sales there.')],
      [{ edit: 'insertBreak', kind: 'section', where: { before: 'paragraph 2' } }],
      [
        { edit: 'setSubjectIndex', at: 'paragraph 1', levels: ['Sales'] },
        { edit: 'setSubjectIndex', at: 'paragraph 2', levels: ['Sales'] },
      ],
      [{ edit: 'setSubjectIndex' }],
    ],
    file: { 'subject marks': 'Sales | Sales' },
    live: { 'paragraph 4 text': 'Sales  1, 2' },
    printed: { 'page 2 says Sales 1, 2': true },
  }),
  one({
    name: 'filled-form',
    line: 'P10',
    caps: ['DO-54'],
    did: 'a locked form is filled in, and an unbound list stays as it was',
    edits: [
      [lines('Decision: ', 'Other: ')],
      (['paragraph 1', 'paragraph 2'] as const).map((at) => ({
        edit: 'control' as const,
        at,
        options: [
          { value: 'new', label: 'Waiting' },
          { value: 'ok', label: 'Approved' },
        ],
        selected: 'new',
      })),
      [{ edit: 'form', lockMode: 'forms', fields: [{ at: 'paragraph 1', binding: 'decision' }] }],
      [{ edit: 'control', at: 'paragraph 1', selected: 'ok' }],
    ],
    file: {
      'locked for': 'forms',
      'control 1 text': 'Approved',
      'control 1 choices': 'Waiting | Approved',
      'control 2 text': 'Waiting',
    },
    live: { 'paragraph 1 text': 'Decision: Approved', 'paragraph 2 text': 'Other: Waiting' },
  }),
  one({
    name: 'pages-we-know',
    line: 'W06',
    caps: ['DO-24', 'DO-47', 'DO-48', 'DO-51'],
    did: 'page references, page counts and a table of figures leave with their numbers',
    paged: true,
    edits: numbered,
    ...pagesTold,
  }),
  one({
    name: 'pages-word-counts',
    line: 'W06',
    caps: ['DO-24', 'DO-48'],
    did: 'without a layout a page reference stays a question mark on screen, and Word fills it in when it prints',
    edits: numbered,
    ...pagesTold,
    live: { 'paragraph 1 text': 'See ?' },
  }),
]
