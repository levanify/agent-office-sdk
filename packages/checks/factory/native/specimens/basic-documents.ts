import { document, type Specimen } from '../specimen.ts'

export const basicDocuments: readonly Specimen[] = [
  {
    name: 'text',
    program: 'Word',
    make: () =>
      document([
        {
          edit: 'insertBlocks',
          where: 'end',
          blocks: [
            { paragraph: 'Harbour review', named: 'Heading 1' },
            { paragraph: 'The harbour opened in 1912.' },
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
          ],
        },
      ]),
    claims: [
      {
        line: 'W03',
        did: 'a table with a heading row is added',
        file: {
          'table 1 rows': 2,
          'table 1 columns': 2,
          'table 1 heading rows': 1,
          'table 1 A2 text': 'North',
          'table 1 B2 text': '120',
        },
      },
    ],
  },
]
