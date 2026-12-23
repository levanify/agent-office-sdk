import { documents } from '@office/doc'
import { document, good, host, type Specimen } from '../specimen.ts'
import { changed } from './changed-part.ts'
import { add, lines, one } from './written-documents.ts'

const mark = (kind: 'begin' | 'separate' | 'end'): string => '<w:r><w:fldChar w:fldCharType="' + kind + '"/></w:r>'
const code = (text: string): string => '<w:r><w:instrText xml:space="preserve">' + text + '</w:instrText></w:r>'
const field = (codes: string, result: string): string =>
  mark('begin') + codes + mark('separate') + '<w:r><w:t>' + result + '</w:t></w:r>' + mark('end')
const condition = field(code(' IF ') + field(code(' REF Quays '), '9') + code(' &gt; 10 "many" "few" '), 'few')
function withCondition(): Uint8Array {
  const plain = document(
      [
        lines('Quays in use', '12', 'We have HERE quays.'),
        add({ table: { content: [['Fees']], headingRows: 0, totalRow: false } }),
        add({ table: { content: [['Staff']], headingRows: 0, totalRow: false } }),
        lines('Look at '),
      ],
      [{ edit: 'bookmark', at: 'paragraph 2', name: 'Quays' }],
      [
        { edit: 'addCaption', at: 'table 1', text: 'Fees' },
        { edit: 'addCaption', at: 'table 2', text: 'Staff' },
      ],
      [{ edit: 'addReference', at: 'paragraph 8', to: 'table 2', show: 'number' }],
    ),
    arrived = changed(plain, 'word/document.xml', (text) =>
      text.replace(/<w:r>(?:(?!<\/w:r>).)*We have HERE quays\.<\/w:t><\/w:r>/, () =>
        [
          '<w:r><w:t xml:space="preserve">We have </w:t></w:r>',
          condition,
          '<w:r><w:t xml:space="preserve"> quays.</w:t></w:r>',
        ].join(''),
      ),
    ),
    session = good(documents.importOffice(arrived, 'Fields.docx', host()))
  try {
    good(session.edit([{ edit: 'updateWordFields', instructions: ['REF', 'SEQ', 'IF'], updatePolicy: 'requireAll' }]))
    return good(session.exportOffice()).bytes
  } finally {
    session.dispose()
  }
}

export const fieldDocuments: readonly Specimen[] = [
  {
    name: 'conditional-fields',
    program: 'Word',
    make: withCondition,
    claims: [
      {
        line: 'W09',
        caps: ['DO-47', 'DO-48', 'DO-51'],
        did: 'an IF field asks a REF field for a number, beside a SEQ field in each caption and a REF field to a caption. Word works them out again. Date fields are not compared',
        file: {
          'paragraph 2 text': '12',
          'paragraph 4 text': 'Table 1: Fees',
          'paragraph 6 text': 'Table 2: Staff',
          'paragraph 8 text': 'Look at Table 2',
        },
        live: {
          'field 1 recalculated': 'many',
          'field 2 recalculated': '12',
          'field 3 recalculated': '1',
          'field 4 recalculated': '2',
          'field 5 recalculated': 'Table 2',
        },
        printed: { 'page 1 says We have many quays.': true, 'page 1 says Look at Table 2': true },
      },
    ],
  },
  one({
    name: 'diagram-in-text',
    line: 'W01',
    caps: ['DO-40'],
    did: 'a diagram is drawn in a document, one item moves below another, and Word shows and keeps all items. The look of the diagram is not compared',
    edits: [
      [lines('Crew', 'After the crew')],
      [
        {
          edit: 'diagram',
          at: 'paragraph 1',
          change: {
            action: 'create',
            width: 400,
            height: 240,
            layout: 'down',
            nodes: [
              { id: 1, parent: null, text: 'Captain' },
              { id: 2, parent: 1, text: 'Engine' },
              { id: 3, parent: 1, text: 'Bridge' },
              { id: 4, parent: 1, text: 'Radio' },
            ],
          },
        },
      ],
      [{ edit: 'diagram', at: 'picture 1', change: { action: 'move', id: 4, parent: 3, index: 0 } }],
    ],
    file: { 'document diagram 1': 'Bridge > Radio | Captain > Bridge | Captain > Engine' },
    printed: {
      pages: 1,
      'page 1 says Captain': true,
      'page 1 says Engine': true,
      'page 1 says Bridge': true,
      'page 1 says Radio': true,
      'page 1 says After the crew': true,
    },
  }),
  one({
    name: 'table-totals',
    line: 'W03',
    caps: ['DO-35'],
    did: 'a row is inserted above the totals of a table, and Word works out the same sums, average and doubled difference',
    edits: [
      [
        add({
          table: {
            content: [
              ['Quay', 'Fees', 'Costs', 'Left'],
              ['North', '4', '2', ''],
              ['South', '7', '3', ''],
              ['Total', '', '', ''],
            ],
            headingRows: 1,
            totalRow: true,
          },
        }),
      ],
      [{ edit: 'setTableCells', table: 'table 1', cells: 'B4', expression: '=SUM(ABOVE)' }],
      [{ edit: 'setTableCells', table: 'table 1', cells: 'C4', expression: '=SUM(ABOVE)' }],
      [{ edit: 'setTableCells', table: 'table 1', cells: 'D3', expression: '=(B3-C3)*2' }],
      [{ edit: 'setTableCells', table: 'table 1', cells: 'D4', expression: '=AVERAGE(B2:B3)' }],
      [{ edit: 'insertTableRows', table: 'table 1', before: 4, content: [['West', '10', '8', '']] }],
    ],
    file: {
      'table 1 rows': 5,
      'table 1 D3 text': '8',
      'table 1 B5 text': '21',
      'table 1 C5 text': '13',
      'table 1 D5 text': '5.5',
    },
    live: {
      'field 1 recalculated': 8,
      'field 2 recalculated': 21,
      'field 3 recalculated': 13,
      'field 4 recalculated': 5.5,
    },
    printed: { 'page 1 says Total 21 13 5.5': true },
  }),
]
