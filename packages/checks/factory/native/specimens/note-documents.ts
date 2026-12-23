import type { DocumentEdit } from '@office/doc'
import type { Specimen } from '../specimen.ts'
import { lines, one } from './written-documents.ts'

const longNote = Array.from({ length: 400 }, (_, n) => 'Clause ' + (n + 1) + ' covers one quay.').join(' ')
const movedSection = (placement: 'section' | 'document'): readonly (readonly DocumentEdit[])[] => [
  [lines('First', '', 'Second', '', 'Last')],
  [{ edit: 'insertBreak', where: { after: 'paragraph 2' }, kind: 'section' }],
  [{ edit: 'insertBreak', where: { after: 'paragraph 4' }, kind: 'section' }],
  [{ edit: 'endnote', at: 'paragraph 5', text: 'Omega note' }],
  [{ edit: 'endnote', at: 'paragraph 1', text: 'Alpha note' }],
  [{ edit: 'endnote', at: 'paragraph 3', text: 'Beta note' }],
  [
    {
      edit: 'setSection',
      section: 'all',
      endnoteNumbers: { format: 'decimal', start: 1, restart: 'continuous', placement },
    },
  ],
  [{ edit: 'moveBlocks', blocks: ['paragraph 3', 'paragraph 4'], where: 'start' }],
]
const marks = { pages: 3, 'page 1 says Second1': true, 'page 2 says First2': true, 'page 3 says Last3': true }

export const noteDocuments: readonly Specimen[] = [
  one({
    name: 'footnotes-renumbered',
    line: 'W09',
    caps: ['DO-44'],
    did: 'a footnote is added before two others and one is deleted, and Word numbers the rest and prints each at the foot of its page',
    edits: [
      [lines('Fees rose', 'Ships came', 'Staff left')],
      [{ edit: 'addFootnote', at: 'paragraph 3', behind: 'left', text: 'Staff note' }],
      [{ edit: 'addFootnote', at: 'paragraph 2', behind: 'came', text: 'Ships note' }],
      [{ edit: 'addFootnote', at: 'paragraph 1', behind: 'rose', text: 'Fees note' }],
      [{ edit: 'insertBreak', kind: 'page', where: { before: 'paragraph 3' } }],
      [{ edit: 'setFootnote', footnote: 'footnote 2', text: null }],
    ],
    file: { footnotes: 2 },
    printed: {
      pages: 2,
      'page 1 says Fees rose1': true,
      'page 1 says 1 Fees note': true,
      'page 1 says Ships note': false,
      'page 1 says Staff note': false,
      'page 2 says Staff left2': true,
      'page 2 says 2 Staff note': true,
    },
  }),
  one({
    name: 'footnote-over-two-pages',
    line: 'W09',
    caps: ['DO-44'],
    did: 'a footnote that is longer than a page goes on at the foot of the next page. The line where it breaks is not compared',
    edits: [[lines('Rules apply')], [{ edit: 'addFootnote', at: 'paragraph 1', behind: 'apply', text: longNote }]],
    file: { footnotes: 1, 'footnote 1 text': longNote },
    printed: {
      'page 1 says Rules apply1': true,
      'page 1 says Clause 1 covers one quay.': true,
      'page 1 says Clause 400 covers one quay.': false,
      'page 2 says Clause 1 covers one quay.': false,
      'page 2 says covers one quay.': true,
    },
  }),
  one({
    name: 'endnotes-at-the-end',
    line: 'W09',
    caps: ['DO-45'],
    did: 'a section moves to the front with its endnote, and all endnotes stand at the end of the document in the new order',
    edits: movedSection('document'),
    file: { sections: 3, endnotes: 3 },
    printed: {
      ...marks,
      'page 1 says note': false,
      'page 2 says note': false,
      'page 3 says 1 Beta note 2 Alpha note 3 Omega note': true,
    },
  }),
  one({
    name: 'endnotes-of-each-section',
    line: 'W09',
    caps: ['DO-45'],
    did: 'a section moves to the front, and each endnote stands at the end of its own section',
    edits: movedSection('section'),
    file: { sections: 3, endnotes: 3 },
    printed: {
      ...marks,
      'page 1 says 1 Beta note': true,
      'page 2 says 2 Alpha note': true,
      'page 3 says 3 Omega note': true,
      'page 3 says Beta note': false,
    },
  }),
]
