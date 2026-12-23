import type { DocumentEdit } from '@office/doc'
import { convertedDocument, type Specimen } from '../specimen.ts'
import { add } from './written-documents.ts'

const numbers = { bullet: { numbers: '1.' } } as const
const minutes: readonly DocumentEdit[] = [
  add(
    { paragraph: 'Harbour minutes', named: 'Heading 1' },
    {
      paragraph: [
        { text: 'Traffic ' },
        { text: 'grew', style: { bold: true } },
        { text: ' in Caf\u00E9 \u6771\u4EAC.' },
      ],
    },
    { paragraph: 'First step', style: numbers },
    { paragraph: 'Second step', style: numbers },
    {
      table: {
        content: [
          ['Quay', 'Ships'],
          ['North', '12'],
          ['South', '30'],
        ],
        headingRows: 1,
        totalRow: false,
      },
    },
    { paragraph: 'End' },
  ),
]
export const readDocuments: readonly Specimen[] = (
  [
    ['doc', 'DO-68', 'Heading 1', '. Word names the style Heading 1 in this format'],
    ['odt', 'DO-70', 'heading 1', ''],
  ] as const
).map(([ending, cap, heading, more]): Specimen => ({
  name: 'saved-by-word-as-' + ending,
  program: 'Word',
  ending,
  savesInPlace: true,
  make: () => convertedDocument(ending, minutes),
  claims: [
    {
      line: 'F01',
      caps: [cap],
      did: 'Word opens a document, saves it itself as ' + ending.toUpperCase() + ', and we read what Word saved' + more,
      file: {
        'paragraph 1 text': 'Harbour minutes',
        'paragraph 1 style': heading,
        'paragraph 2 text': 'Traffic grew in Caf\u00E9 \u6771\u4EAC.',
        'paragraph 3 in a list': true,
        'paragraph 4 in a list': true,
        'paragraph 4 text': 'Second step',
        'table 1 rows': 3,
        'table 1 columns': 2,
        'table 1 A3 text': 'South',
        'table 1 B3 text': '30',
      },
    },
  ],
}))
