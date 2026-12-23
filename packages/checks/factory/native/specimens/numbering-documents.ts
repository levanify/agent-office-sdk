import type { DocumentEdit } from '@office/doc'
import type { Specimen } from '../specimen.ts'
import { add, one } from './written-documents.ts'

const edge = (
  kind: 'header' | 'footer',
  section: string,
  pages: 'first' | 'even' | 'others',
  text: string,
): DocumentEdit => ({ edit: 'setHeaderFooter', section, kind, pages, content: [{ paragraph: text }] })
const foot = (section: string): DocumentEdit => ({
  edit: 'setHeaderFooter',
  section,
  kind: 'footer',
  pages: 'all',
  content: [{ paragraph: [{ text: 'Leaf ' }, { field: 'page' }, { text: ' of ' }, { field: 'pages' }] }],
})
export const numberingDocuments: readonly Specimen[] = [
  one({
    name: 'numbered-sections',
    line: 'W05',
    caps: ['DO-24'],
    did: 'the first pages have roman numbers and the numbers start again in the next section. Word did not rebuild the contents',
    paged: true,
    edits: [
      [
        add(
          { paragraph: 'Harbour handbook' },
          { paragraph: 'Quays', named: 'Heading 1' },
          { paragraph: 'North is long.' },
          { paragraph: 'Fees', named: 'Heading 1' },
          { paragraph: 'Fees rose.' },
          { paragraph: 'Staff', named: 'Heading 1' },
          { paragraph: 'Twelve people.' },
          { paragraph: 'Left side' },
          { paragraph: 'Right side' },
        ),
      ],
      [{ edit: 'insertBreak', where: { before: 'paragraph 9' }, kind: 'column' }],
      [{ edit: 'insertBreak', where: { before: 'paragraph 8' }, kind: 'section', starts: 'next page' }],
      [{ edit: 'insertBreak', where: { before: 'paragraph 6' }, kind: 'page' }],
      [{ edit: 'insertBreak', where: { before: 'paragraph 4' }, kind: 'page' }],
      [{ edit: 'insertBreak', where: { before: 'paragraph 2' }, kind: 'section', starts: 'next page' }],
      [
        { edit: 'setPageNumbers', section: 'section 1', look: 'i', start: 1 },
        { edit: 'setPageNumbers', section: 'section 2', look: '1', start: 1 },
        { edit: 'setSection', section: 'section 2', lineNumbers: { step: 1, start: 501, restart: 'page' } },
        { edit: 'setSection', section: 'section 3', columns: 2, between: 24 },
      ],
      [
        foot('section 1'),
        foot('section 2'),
        foot('section 3'),
        edge('header', 'section 2', 'first', 'Opening head'),
        edge('header', 'section 2', 'even', 'Even head'),
        edge('header', 'section 2', 'others', 'Odd head'),
      ],
      [{ edit: 'insertContents', where: 'start', from: 1, to: 1, title: 'Contents' }],
    ],
    file: { sections: 3 },
    live: { pages: 6 },
    printed: {
      pages: 6,
      'page 1 says Leaf i of 6': true,
      'page 3 says Leaf 1 of 6': true,
      'page 4 says Leaf 2 of 6': true,
      'page 5 says Leaf 3 of 6': true,
      'page 6 says Leaf 4 of 6': true,
    },
    also: [
      {
        line: 'W06',
        caps: ['DO-15'],
        did: 'the contents show the number that each heading has after the numbers start again',
        live: { 'paragraph 2 text': 'Quays\t1', 'paragraph 3 text': 'Fees\t2', 'paragraph 4 text': 'Staff\t3' },
      },
      {
        line: 'W05',
        did: 'the first, even and odd pages of a section have their own header',
        printed: {
          'page 1 says head': false,
          'page 3 says Opening head': true,
          'page 4 says Even head': true,
          'page 5 says Odd head': true,
        },
      },
      {
        line: 'W04',
        caps: ['DO-25'],
        did: 'the lines of one section are numbered and start again on each page',
        printed: {
          'page 1 says 501': false,
          'page 3 says 501': true,
          'page 3 says 502': true,
          'page 3 says 503': true,
          'page 4 says 501': true,
          'page 5 says 502': true,
          'page 5 says 503': false,
          'page 6 says 501': false,
        },
      },
      {
        line: 'W04',
        did: 'a column break moves text to the next column of the same page',
        printed: { 'page 6 says Left side': true, 'page 6 says Right side': true },
      },
    ],
  }),
]
