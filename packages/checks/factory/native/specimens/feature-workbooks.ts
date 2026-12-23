import type { WorkbookEdit } from '@office/sheet'
import { type Specimen, workbook } from '../specimen.ts'

const cells = (
  at: string,
  values: Extract<WorkbookEdit, { edit: 'setCells' }>['values'],
): Extract<WorkbookEdit, { edit: 'setCells' }> => ({ edit: 'setCells', at, values })
const day = (date: string) => ({ kind: 'date', date }) as const
const red = '#FFC7CE',
  green = '#C6EFCE',
  blue = '#BDD7EE',
  yellow = '#FFEB9C',
  white = '#FFFFFF'

export const featureWorkbooks: readonly Specimen[] = [
  {
    name: 'rules-on-a-growing-table',
    program: 'Excel',
    make: () =>
      workbook(
        [
          cells('Sheet1!A1', [
            ['Item', 'Amount'],
            ['Anchor', 101],
            ['Buoy', 202],
            ['Chain', 303],
          ]),
          { edit: 'setTable', range: 'Sheet1!A1:B4', name: 'Stock' },
          {
            edit: 'setConditionalFormats',
            range: 'Sheet1!A2:B4',
            rules: [
              { when: 'formula', formula: '=$B2>400', look: { fill: blue } },
              { when: 'text', is: 'contains', text: 'an', look: { fill: green } },
              { when: 'value', is: 'greaterThan', value: 200, look: { fill: red } },
            ],
          },
        ],
        [
          {
            edit: 'insertRows',
            before: 'Sheet1!4',
            values: [
              ['Crane', 404],
              ['Drum', 99],
            ],
          },
        ],
      ),
    claims: [
      {
        line: 'S15',
        caps: ['SH-16'],
        did: 'a formula rule, a text rule and a number rule compete after two rows were put into the table',
        file: {
          'table Stock range': 'Sheet1!A1:B6',
          'Sheet1!A2:B6 condition 1 formula': '$B2>400',
          'Sheet1!A2:B6 condition 2 kind': 'containsText',
          'Sheet1!A2:B6 condition 3 formula': '200',
        },
        printed: {
          'page 1 colour behind Anchor': green,
          'page 1 colour behind 101': white,
          'page 1 colour behind Buoy': red,
          'page 1 colour behind 202': red,
          'page 1 colour behind Crane': blue,
          'page 1 colour behind 404': blue,
          'page 1 colour behind Drum': red,
          'page 1 colour behind 99': white,
          'page 1 colour behind 303': red,
        },
      },
    ],
  },
  {
    name: 'scales-bars-and-icons',
    program: 'Excel',
    make: () =>
      workbook([
        cells('Sheet1!A1', [
          [-11, -21, -31],
          [null, null, null],
          [12, 22, 32],
          [0, 0, 0],
          [15, 25, 35],
        ]),
        {
          edit: 'setConditionalFormats',
          range: 'Sheet1!A1:A5',
          rules: [
            {
              when: 'colourScale',
              stops: [
                { at: { at: 'num', value: -11 }, colour: '#F8696B' },
                { at: { at: 'num', value: 0 }, colour: '#FFFFFF' },
                { at: { at: 'num', value: 15 }, colour: '#63BE7B' },
              ],
            },
          ],
        },
        {
          edit: 'setConditionalFormats',
          range: 'Sheet1!B1:B5',
          rules: [{ when: 'bar', colour: '#638EC6', from: 'min', to: { at: 'num', value: 50 } }],
        },
        {
          edit: 'setConditionalFormats',
          range: 'Sheet1!C1:C5',
          rules: [
            { when: 'icons', icons: '3Arrows', from: [-99, 0, 33].map((value) => ({ at: 'num' as const, value })) },
          ],
        },
      ]),
    claims: [
      {
        line: 'S15',
        caps: ['SH-17'],
        did: 'colours, bars and icons keep their thresholds beside negative numbers and blanks',
        file: {
          'Sheet1!A1:A5 condition 3 thresholds': 'num -11, num 0, num 15',
          'Sheet1!A1:A5 condition 3 colours': '#F8696B #FFFFFF #63BE7B',
          'Sheet1!B1:B5 condition 2 thresholds': 'min, num 50',
          'Sheet1!B1:B5 condition 2 colours': '#638EC6',
          'Sheet1!C1:C5 condition 1 icons': '3Arrows',
          'Sheet1!C1:C5 condition 1 thresholds': 'num -99, num 0, num 33',
          'Sheet1!B1 value': -21,
        },
        printed: {
          'page 1 colour behind -11': '#F8696B',
          'page 1 colour behind 15': '#63BE7B',
          'page 1 colour behind 0': white,
        },
      },
    ],
  },
  {
    name: 'rules-reordered',
    program: 'Excel',
    make: () =>
      workbook(
        [
          cells('Sheet1!A1', [[101], [505], [909]]),
          {
            edit: 'setConditionalFormats',
            range: 'Sheet1!A1:A3',
            rules: [
              { when: 'value', is: 'greaterThan', value: 500, look: { fill: green } },
              { when: 'value', is: 'greaterThan', value: 900, look: { fill: red }, stop: true },
              { when: 'value', is: 'greaterThan', value: 100, look: { fill: blue, bold: true } },
            ],
          },
        ],
        [{ edit: 'setConditionalFormats', only: { sheet: 'Sheet1', rule: 2 }, place: 1 }],
      ),
    claims: [
      {
        line: 'S15',
        caps: ['SH-18'],
        did: 'a rule that stops is put first, and the first rule that holds decides',
        file: {
          'Sheet1!A1:A3 condition 1 formula': '900',
          'Sheet1!A1:A3 condition 1 stops': true,
          'Sheet1!A1:A3 condition 2 formula': '500',
          'Sheet1!A1:A3 condition 3 formula': '100',
        },
        printed: {
          'page 1 colour behind 101': blue,
          'page 1 colour behind 505': green,
          'page 1 colour behind 909': red,
        },
      },
    ],
  },
  {
    name: 'ties-and-links',
    program: 'Excel',
    make: () =>
      workbook(
        [
          cells('Sheet1!A1', [
            ['Port', 'Length', 'Id', null, 'Third'],
            ['North', 20, 'n20', null, '=C4'],
            ['East', 10, 'e10'],
            ['North', 10, 'n10'],
            ['East', 20, 'e20'],
          ]),
          { edit: 'setHyperlink', at: 'Sheet1!C4', to: 'https://example.com/n10' },
        ],
        [{ edit: 'sort', range: 'Sheet1!A1:C5', by: [{ column: 'Port' }, { column: 'Length', descending: true }] }],
      ),
    claims: [
      {
        line: 'S13',
        caps: ['SH-19'],
        did: 'ties are sorted on a second key, and each row keeps its own link',
        file: {
          'Sheet1!C2 value': 'e20',
          'Sheet1!C3 value': 'e10',
          'Sheet1!C4 value': 'n20',
          'Sheet1!C5 value': 'n10',
          'Sheet1!C5 link': 'https://example.com/n10',
          'Sheet1!E2 value': 'n20',
        },
      },
    ],
  },
  {
    name: 'list-and-date-filters',
    program: 'Excel',
    make: () =>
      workbook(
        [
          ...['Kept', 'Cleared'].map((name): WorkbookEdit => ({ edit: 'addSheet', name })),
          ...['Kept', 'Cleared'].map((name) =>
            cells(name + '!A1', [
              ['Port', 'Day'],
              ['North', day('2026-11-10')],
              ['East', day('2026-12-20')],
              ['South', day('2027-01-05')],
              ['North', day('2027-02-14')],
            ]),
          ),
        ],
        ['Kept', 'Cleared'].map((name) => ({
          edit: 'setFilter',
          range: name + '!A1:B5',
          columns: [
            { column: 'Port', values: ['North', 'South'] },
            { column: 'Day', conditions: [{ is: 'greaterThanOrEqual', value: 46388 }] },
          ],
        })),
        [{ edit: 'setFilter', range: 'Cleared!A1:B5', columns: null }],
      ),
    claims: [
      {
        line: 'S14',
        caps: ['SH-20'],
        did: 'a list and a date condition filter together, and a cleared filter shows every row',
        file: {
          'Kept row 2 hidden': true,
          'Kept row 3 hidden': true,
          'Kept row 4 hidden': false,
          'Kept row 5 hidden': false,
          'Kept filter column 1': 'North or South',
          'Kept filter column 2': 'greaterThanOrEqual 46388',
          'Cleared row 2 hidden': false,
          'Cleared row 3 hidden': false,
        },
      },
    ],
  },
  {
    name: 'filtered-by-colour',
    program: 'Excel',
    make: () =>
      workbook(
        [
          { edit: 'addSheet', name: 'Text' },
          ...['Sheet1', 'Text'].flatMap((name): WorkbookEdit[] => [
            cells(name + '!A1', [
              ['Id', 'Share'],
              ['one', 0.5],
              ['two', 0.25],
              ['three', 0.5],
              ['four', 0.75],
            ]),
            { edit: 'setStyle', range: name + '!B2:B5', numberFormat: '0%' },
            { edit: 'setStyle', range: name + '!A3:A4', fill: yellow },
          ]),
        ],
        [
          { edit: 'setFilter', range: 'Sheet1!A1:B5', columns: [{ column: 'Id', fill: yellow }] },
          { edit: 'setFilter', range: 'Text!A1:B5', columns: [{ column: 'Share', values: ['50%'] }] },
        ],
      ),
    claims: [
      {
        line: 'S14',
        caps: ['SH-21'],
        did: 'rows are filtered by the text that a cell shows, and by its fill',
        file: {
          'Sheet1 filter column 1': 'colour ' + yellow,
          'Sheet1 row 2 hidden': true,
          'Sheet1 row 3 hidden': false,
          'Sheet1 row 4 hidden': false,
          'Sheet1 row 5 hidden': true,
          'Sheet1!A3 value': 'two',
          'Sheet1!A4 value': 'three',
          'Text filter column 2': '50%',
          'Text row 2 hidden': false,
          'Text row 3 hidden': true,
          'Text row 4 hidden': false,
          'Text row 5 hidden': true,
        },
      },
    ],
  },
  {
    name: 'sorted-by-rule-colour',
    program: 'Excel',
    make: () =>
      workbook(
        [
          cells('Sheet1!A1', [
            ['Id', 'Value'],
            ['a', 1],
            ['b', 9],
            ['c', 2],
            ['d', 8],
            ['e', 7],
          ]),
          {
            edit: 'setConditionalFormats',
            range: 'Sheet1!B2:B6',
            rules: [{ when: 'value', is: 'greaterThan', value: 5, look: { fill: green } }],
          },
        ],
        [{ edit: 'sort', range: 'Sheet1!A1:B6', by: [{ column: 'Value', fill: green }] }],
      ),
    claims: [
      {
        line: 'S13',
        caps: ['SH-23'],
        did: 'cells with the colour of a rule come first, and equal colours keep their order',
        file: {
          'Sheet1!A2 value': 'b',
          'Sheet1!A3 value': 'd',
          'Sheet1!A4 value': 'e',
          'Sheet1!A5 value': 'a',
          'Sheet1!A6 value': 'c',
        },
        printed: { 'page 1 colour behind 9': green, 'page 1 colour behind 7': green, 'page 1 colour behind 1': white },
      },
    ],
  },
  {
    name: 'grid-and-scenario',
    program: 'Excel',
    make: () =>
      workbook(
        [
          cells('Sheet1!A1', [
            ['Rate', 0.1],
            ['Sum', 1000],
            ['Result', '=B1*B2+B2'],
          ]),
          cells('Sheet1!D1', [
            ['=B3', 0.1, 0.2],
            [1000, null, null],
            [2000, null, null],
          ]),
          { edit: 'setSensitivityTable', range: 'Sheet1!D1:F3', rowInput: 'Sheet1!B1', columnInput: 'Sheet1!B2' },
          { edit: 'setScenario', sheet: 'Sheet1', name: 'Base', action: 'capture', inputs: ['Sheet1!B1', 'Sheet1!B2'] },
        ],
        [cells('Sheet1!B1', [[0.5], [7]])],
        [{ edit: 'setScenario', sheet: 'Sheet1', name: 'Base', action: 'restore' }],
      ),
    claims: [
      {
        line: 'S21',
        caps: ['SH-62'],
        did: 'a grid over two inputs is recalculated, and a saved scenario puts its inputs back',
        file: {
          'Sheet1!B1 value': 0.1,
          'Sheet1!B2 value': 1000,
          'Sheet1!B3 value': 1100,
          'Sheet1!E2 value': 1100,
          'Sheet1!F2 value': 1200,
          'Sheet1!E3 value': 2200,
          'Sheet1!F3 value': 2400,
          'Sheet1 scenario Base': 'B1 0.1, B2 1000',
        },
      },
    ],
  },
  {
    name: 'note-beside-a-comment',
    program: 'Excel',
    make: () =>
      workbook([
        cells('Sheet1!A1', [['Plain'], ['Discussed']]),
        { edit: 'setNote', cell: 'Sheet1!A1', text: 'Counted by hand' },
        { edit: 'addComment', at: 'Sheet1!A2', text: 'Is this right?' },
      ]),
    claims: [
      {
        line: 'S19',
        caps: ['SH-65'],
        did: 'a note stays a note beside a discussion',
        file: { 'Sheet1!A1 note': 'Counted by hand', 'Sheet1!A2 comment': 'Is this right?' },
      },
    ],
  },
  {
    name: 'locked-tabs-with-an-input',
    program: 'Excel',
    make: () =>
      workbook([
        cells('Sheet1!A1', [
          ['Input', 5],
          ['Double', '=B1*2'],
        ]),
        { edit: 'protectSheet', sheet: 'Sheet1', on: true, editable: 'Sheet1!B1' },
        { edit: 'protectWorkbook', on: true },
      ]),
    claims: [
      {
        line: 'S18',
        caps: ['SH-69'],
        did: 'the tabs are locked, and one cell stays open for input',
        file: {
          'structure protected': true,
          'Sheet1 protected': true,
          'Sheet1!B1 locked': false,
          'Sheet1!B2 locked': true,
        },
      },
    ],
  },
  {
    name: 'formats-replayed',
    program: 'Excel',
    make: () =>
      workbook([
        cells('Sheet1!A1', [
          ['Head', 'Head'],
          [1, 1],
          [2, 2],
        ]),
        ...(['A1', 'B1'] as const).map((target): WorkbookEdit => ({
          edit: 'recordOperations',
          action: 'replay',
          steps: [
            { edit: 'setStyle', range: 'A1', font: { bold: true }, fill: yellow },
            { edit: 'setStyle', range: 'A2:A3', numberFormat: '0.00' },
          ],
          parameters: { target: 'Sheet1!' + target },
        })),
      ]),
    claims: [
      {
        line: 'S07',
        caps: ['SH-82'],
        did: 'recorded formats are replayed on another range',
        file: {
          'Sheet1!B1 bold': true,
          'Sheet1!B1 fill': yellow,
          'Sheet1!B2 format': '0.00',
          'Sheet1!B3 format': '0.00',
        },
        live: { 'Sheet1!B2 shown': '1.00' },
        printed: { 'page 1 colour behind 2.00': white },
      },
    ],
  },
  {
    name: 'pivot-refreshed',
    program: 'Excel',
    make: () =>
      workbook(
        [
          cells('Sheet1!A1', [
            ['Region', 'Quarter', 'Revenue'],
            ['North', 'Q1', 10],
            ['North', 'Q2', 20],
            ['South', 'Q1', 5],
            [null, 'Q1', 100],
          ]),
          { edit: 'setTable', range: 'Sheet1!A1:C5', name: 'Sales' },
          { edit: 'addSheet', name: 'Summary' },
        ],
        [
          {
            edit: 'setPivot',
            at: 'Summary!A3',
            source: 'Sales',
            rows: 'Region',
            columns: 'Quarter',
            values: 'Revenue',
            aggregate: 'sum',
          },
        ],
      ),
    claims: [
      {
        line: 'S27',
        did: 'Excel calculates the pivot table again from its table, with a blank region',
        file: {
          pivots: 1,
          'Summary!A5 value': 'North',
          'Summary!A6 value': 'South',
          'Summary!A7 value': '(blank)',
          'Summary!B5 value': 10,
          'Summary!C5 value': 20,
          'Summary!D5 value': 30,
          'Summary!B6 value': 5,
          'Summary!B7 value': 100,
          'Summary!B8 value': 115,
          'Summary!C8 value': 20,
          'Summary!D8 value': 135,
        },
      },
    ],
  },
]
