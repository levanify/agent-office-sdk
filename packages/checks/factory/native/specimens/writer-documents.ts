import { recipientCopies, type DocumentEdit } from '@office/doc'
import type { OtherEnding } from '../programs.data.ts'
import {
  cleanDocument,
  convertedDocument,
  documentSnapshot,
  fonts,
  good,
  host,
  keyed,
  lockedDocument,
  pagedDocument,
  type Specimen,
} from '../specimen.ts'
import { add } from './written-documents.ts'

const numbers = { bullet: { numbers: '1.' } } as const
const report: readonly (readonly DocumentEdit[])[] = [
  [
    add(
      { paragraph: 'Harbour report for {{reader}}' },
      { paragraph: 'Summary', named: 'Heading 1' },
      {
        paragraph: [
          { text: 'Traffic ' },
          { text: 'grew', style: { bold: true, colour: '#C00000' } },
          { text: ' fast.' },
        ],
      },
      { paragraph: 'First step', style: numbers },
      { paragraph: 'Second step', style: numbers },
      { paragraph: 'Details', named: 'Heading 1' },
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
      { picture: { upload: 'u_picture', description: 'Crane' } },
      { paragraph: 'Turn to page ' },
    ),
  ],
  [{ edit: 'insertBreak', kind: 'page', where: { before: 'Details' } }],
  [
    { edit: 'addFootnote', at: 'paragraph 3', behind: 'grew', text: 'Since last year' },
    { edit: 'addCaption', at: 'table 1', text: 'Ships at each quay' },
    {
      edit: 'setHeaderFooter',
      section: 'all',
      kind: 'header',
      pages: 'all',
      content: [{ paragraph: 'Harbour office' }],
    },
    {
      edit: 'setHeaderFooter',
      section: 'all',
      kind: 'footer',
      pages: 'all',
      content: [{ paragraph: [{ text: 'Leaf ' }, { field: 'page' }] }],
    },
  ],
  [{ edit: 'addReference', at: 'paragraph 10', to: 'Details', show: 'page' }],
]
const filled: readonly (readonly DocumentEdit[])[] = [
  ...report,
  [{ edit: 'populate', values: { reader: 'Ada' }, requireAll: true }],
]
const printed = {
  'page 1 says Harbour report for Ada': true,
  'page 1 says Traffic grew': true,
  'page 1 says fast': true,
  'page 1 says 2. Second step': true,
  'page 1 says Since last year': true,
  'page 1 says Harbour office': true,
  'page 1 says Leaf 1': true,
  'page 2 says Table 1: Ships at each quay': true,
  'page 2 says South 30': true,
  'page 2 says Turn to page 2': true,
  'page 2 says Leaf 2': true,
}
interface Written {
  readonly name: string
  readonly cap?: string
  readonly did: string
  readonly make: () => Uint8Array
  readonly ending?: OtherEnding
  readonly password?: string
}
const written = ({ did, cap, ...rest }: Written): Specimen => ({
  ...rest,
  program: 'Word',
  claims: [{ line: 'F01', caps: cap === undefined ? [] : [cap], did, printed }],
})
const limits = {
  doc: '. Formatting and warnings are not compared',
  odt: '. Only our writing is compared, not our reading',
  rtf: '. HTML and links are not compared',
} as const
const secret = 'Zürich 東京 7!',
  locked = await lockedDocument(keyed('Report.docx', secret), ...filled)
function toAda(): Uint8Array {
  const [copy] = good(
    recipientCopies(documentSnapshot(...report), [{ values: { reader: 'Ada' } }], host().context(), fonts),
  )
  if (copy === undefined || !('file' in copy)) throw new Error('Ada got no copy')
  return copy.file
}

export const writerDocuments: readonly Specimen[] = [
  written({
    name: 'report-full',
    cap: 'DO-67',
    did: 'a report is given out in full',
    make: () => pagedDocument(...filled),
  }),
  written({ name: 'report-clean', did: 'a clean copy of a report', make: () => cleanDocument(...filled) }),
  written({ name: 'report-for-ada', did: 'a report is filled in for one recipient', make: toAda }),
  written({
    name: 'report-locked',
    did: 'a report with a password. It is not handed to Word, because nobody gives a password to Office',
    password: secret,
    make: () => locked,
  }),
  ...(
    [
      ['doc', 'DO-69'],
      ['odt', 'DO-70'],
      ['rtf', 'DO-71'],
    ] as const
  ).map(([ending, cap]) =>
    written({
      name: 'report-as-' + ending,
      cap,
      did: 'a report is given out as ' + ending.toUpperCase() + limits[ending],
      ending,
      make: () => convertedDocument(ending, ...filled),
    }),
  ),
]
