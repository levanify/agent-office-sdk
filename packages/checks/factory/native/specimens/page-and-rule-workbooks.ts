import type { WorkbookEdit } from '@office/sheet'
import { type Specimen, workbook } from '../specimen.ts'

const berths: WorkbookEdit = {
  edit: 'setCells',
  at: 'Sheet1!A1',
  values: [
    ['Berth', 'Length'],
    ['North', 10],
    ['South', 20],
    ['East', 30],
  ],
}
export const pageAndRuleWorkbooks: readonly Specimen[] = [
  {
    name: 'printing',
    program: 'Excel',
    make: () =>
      workbook([
        {
          edit: 'setCells',
          at: 'Sheet1!A1',
          values: [
            ['Berth', 'Length', 'Outside'],
            ...Array.from({ length: 79 }, (_, n) => ['Berth ' + (n + 1), n + 1, 'hidden ' + (n + 1)]),
          ],
        },
        {
          edit: 'setPageSetup',
          sheet: 'Sheet1',
          printArea: 'Sheet1!A1:B80',
          direction: 'landscape',
          paper: 'A4',
          fitWide: 1,
          fitTall: 0,
          repeatRows: 'Sheet1!1:1',
          breaksBeforeRows: ['Sheet1!21:21'],
          footer: { left: 'Confidential', right: 'Page {page} of {pages}' },
        },
      ]),
    claims: [
      {
        line: 'S16',
        did: 'a print area, landscape, one page wide, a repeated heading, a page break and a footer are set',
        file: {
          'Sheet1 direction': 'landscape',
          'Sheet1 paper': 9,
          'Sheet1 pages wide': 1,
          'Sheet1 pages tall': 0,
          'Sheet1 footer': '&LConfidential&RPage &P of &N',
          'Sheet1 row breaks': '20',
          'name Sheet1!_xlnm.Print_Area': 'Sheet1!$A$1:$B$80',
          'name Sheet1!_xlnm.Print_Titles': 'Sheet1!$1:$1',
        },
        printed: {
          'page 1 says Confidential': true,
          'page 1 says Berth 19': true,
          'page 1 says Berth 20': false,
          'page 2 says Berth 20': true,
          'page 2 says Length': true,
          'page 1 says hidden': false,
        },
      },
    ],
  },
  {
    name: 'protected',
    program: 'Excel',
    tries: { locked: 'A2', open: 'B2', password: 'harbour' },
    make: () =>
      workbook([
        berths,
        {
          edit: 'protectSheet',
          sheet: 'Sheet1',
          on: true,
          password: 'harbour',
          editable: 'Sheet1!B2:B4',
          allowed: ['selectLockedCells', 'selectUnlockedCells', 'formatCells', 'insertRows'],
        },
      ]),
    claims: [
      {
        line: 'S18',
        caps: ['SH-70'],
        did: 'a sheet is protected with a password, with some cells open and some actions allowed. Excel refuses a value in a locked cell and a wrong password, and takes the allowed format and the password',
        live: {
          'locked cell takes a value': false,
          'open cell takes a value': true,
          'locked cell takes a format': true,
          'protected after a wrong password': true,
          'protected after the password': false,
        },
        file: {
          'Sheet1 protected': true,
          'Sheet1 password': true,
          'Sheet1!B2 locked': false,
          'Sheet1!A2 locked': true,
          'Sheet1 may format cells': true,
          'Sheet1 may insert rows': true,
        },
      },
    ],
  },
  {
    name: 'goal',
    program: 'Excel',
    make: () =>
      workbook(
        [{ edit: 'setCells', at: 'Sheet1!A1', values: [[1], ['=A1*4']] }],
        [
          { edit: 'goalSeek', result: 'Sheet1!A2', wanted: 100, input: 'Sheet1!A1' },
          { edit: 'setStyle', range: 'Sheet1!A1:A2', numberFormat: '0.000000' },
          { edit: 'setSize', columns: 'Sheet1!A:A', size: 120 },
        ],
      ),
    claims: [
      {
        line: 'S21',
        did: 'the input that makes the result 100 is found, to six decimals',
        live: { 'Sheet1!A1 shown': '25.000000', 'Sheet1!A2 shown': '100.000000' },
      },
    ],
  },
  {
    name: 'special-pastes',
    program: 'Excel',
    make: () =>
      workbook(
        [
          {
            edit: 'setCells',
            at: 'Sheet1!A1',
            values: [
              [1, 1000, 7],
              [2, null, 8],
              ['=A1+A2', 5, 9],
            ],
          },
        ],
        [
          { edit: 'copyCells', from: 'Sheet1!B1', to: 'Sheet1!A1', combine: 'multiply', what: 'values' },
          { edit: 'copyCells', from: 'Sheet1!B1:B3', to: 'Sheet1!C1', skipBlanks: true },
        ],
        [{ edit: 'copyCells', from: 'Sheet1!A3', to: 'Sheet1!A3', what: 'values' }],
      ),
    claims: [
      {
        line: 'S23',
        did: 'a cell is multiplied, blanks are skipped and a formula becomes its value',
        file: {
          'Sheet1!A1 value': 1000,
          'Sheet1!C1 value': 1000,
          'Sheet1!C2 value': 8,
          'Sheet1!C3 value': 5,
          'Sheet1!A3 value': 1002,
        },
      },
    ],
  },
  {
    name: 'fixed-references',
    program: 'Excel',
    make: () =>
      workbook(
        [
          { edit: 'setCells', at: 'Sheet1!B1', values: [[2, 3]] },
          { edit: 'setCells', at: 'Sheet1!A1', values: [['=B1+C1'], ['=$B$1*C1'], ['=B1&"x"'], ['=SUM(B1:C1)']] },
        ],
        [
          { edit: 'setReferences', range: 'Sheet1!A1:A2', fixed: 'all' },
          { edit: 'setReferences', range: 'Sheet1!A3', fixed: 'row' },
          { edit: 'setReferences', range: 'Sheet1!A4', fixed: 'column' },
        ],
      ),
    claims: [
      {
        line: 'S24',
        did: 'references are switched to fixed, fixed by row and fixed by column',
        file: {
          'Sheet1!A1 formula in file': '=$B$1+$C$1',
          'Sheet1!A2 formula in file': '=$B$1*$C$1',
          'Sheet1!A3 formula in file': '=B$1&"x"',
          'Sheet1!A4 formula in file': '=SUM($B1:$C1)',
          'Sheet1!A1 value': 5,
          'Sheet1!A2 value': 6,
          'Sheet1!A3 value': '2x',
          'Sheet1!A4 value': 5,
        },
      },
    ],
  },
  {
    name: 'input-rules',
    program: 'Excel',
    make: () =>
      workbook([
        { edit: 'addSheet', name: 'Lists' },
        { edit: 'setCells', at: 'Lists!A1', values: [['Open'], ['Shut']] },
        {
          edit: 'setInputRule',
          range: 'Sheet1!A1:A3',
          rule: { allow: 'list', from: ['Actual', 'Forecast'] },
          whenWrong: { do: 'stop', text: 'Choose one' },
        },
        {
          edit: 'setInputRule',
          range: 'Sheet1!B1:B3',
          rule: { allow: 'list', from: 'Lists!A1:A2' },
          whenWrong: { do: 'warn', text: 'Not in the list' },
        },
        {
          edit: 'setInputRule',
          range: 'Sheet1!C1:C3',
          rule: { allow: 'wholeNumber', is: 'between', value: 1, and: 10 },
          whenWrong: { do: 'mention', text: 'One to ten' },
        },
        { edit: 'setInputRule', range: 'Sheet1!D1:D3', rule: { allow: 'textLength', is: 'lessThanOrEqual', value: 5 } },
        { edit: 'setInputRule', range: 'Sheet1!E1:E3', rule: { allow: 'formula', formula: '=E1>D1' } },
      ]),
    claims: [
      {
        line: 'S25',
        did: 'lists, whole numbers, text length and a formula limit what may be typed',
        file: {
          'Sheet1!A1:A3 input kind': 'list',
          'Sheet1!A1:A3 input first': '"Actual,Forecast"',
          'Sheet1!A1:A3 input when wrong': 'stop',
          'Sheet1!A1:A3 input text': 'Choose one',
          'Sheet1!B1:B3 input first': 'Lists!$A$1:$A$2',
          'Sheet1!B1:B3 input when wrong': 'warning',
          'Sheet1!C1:C3 input kind': 'whole',
          'Sheet1!C1:C3 input first': '1',
          'Sheet1!C1:C3 input second': '10',
          'Sheet1!C1:C3 input when wrong': 'information',
          'Sheet1!D1:D3 input test': 'lessThanOrEqual',
          'Sheet1!E1:E3 input kind': 'custom',
          'Sheet1!E1:E3 input first': 'E1>D1',
        },
      },
    ],
  },
  {
    name: 'notes-and-comments',
    program: 'Excel',
    make: () =>
      workbook([
        berths,
        { edit: 'setNote', cell: 'Sheet1!B2', text: 'Measured in spring' },
        { edit: 'addComment', at: 'Sheet1!B3', text: 'Is this still right?' },
      ]),
    claims: [
      {
        line: 'S26',
        did: 'a note and a newer comment are put on two cells',
        file: {
          'Sheet1!B2 note': 'Measured in spring',
          'Sheet1!B3 comment': 'Is this still right?',
          'Sheet1!B2 value': 10,
        },
      },
    ],
  },
  {
    name: 'pivot',
    program: 'Excel',
    make: () =>
      workbook(
        [
          {
            edit: 'setCells',
            at: 'Sheet1!A1',
            values: [
              ['Region', 'Quarter', 'Revenue'],
              ['North', 'Q1', 10],
              ['North', 'Q2', 20],
              ['South', 'Q1', 5],
              ['South', 'Q2', 7],
            ],
          },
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
        did: 'a pivot table over a table is made and kept',
        file: { pivots: 1, 'table Sales range': 'Sheet1!A1:C5', sheets: 'Sheet1 | Summary' },
      },
    ],
  },
  {
    name: 'links-and-shapes',
    program: 'Excel',
    make: () =>
      workbook(
        [
          berths,
          { edit: 'setHyperlink', at: 'Sheet1!A2', to: 'https://example.com/north' },
          { edit: 'setHyperlink', at: 'Sheet1!A3', place: 'Sheet1!B4' },
          { edit: 'addShape', kind: 'rect', name: 'Start', text: 'Take order', at: 'Sheet1!D6' },
        ],
        [{ edit: 'insertRows', before: 'Sheet1!3', count: 2 }],
      ),
    claims: [
      {
        line: 'S28',
        did: 'two links and a shape are placed, and rows are inserted above them',
        file: {
          'Sheet1!A2 link': 'https://example.com/north',
          'Sheet1!A5 link': '#Sheet1!B4',
          'Sheet1/Start from': 'D8',
          'Sheet1/Start kind': 'rect',
          'Sheet1/Start text': 'Take order',
        },
      },
    ],
  },
]
