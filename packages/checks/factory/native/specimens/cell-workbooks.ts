import { type Specimen, workbook } from '../specimen.ts'

const long = 'harbour '.repeat(4_000)
export const cellWorkbooks: readonly Specimen[] = [
  {
    name: 'cells',
    program: 'Excel',
    make: () =>
      workbook([
        {
          edit: 'setCells',
          at: 'Sheet1!A1',
          values: [
            ['Berth', 'Length', 'Double'],
            ['North', 120, '=B2*2'],
            ['South', 95.5, '=B3*2'],
            ['Total', '=SUM(B2:B3)', '=SUM(C2:C3)'],
            [{ kind: 'text', text: '00123' }, true, '=1/0'],
            [long, { kind: 'date', date: '1900-01-15' }, { kind: 'date', date: '1900-03-01' }],
            [{ kind: 'date', date: '2026-12-31' }, -0.1, 1e300],
          ],
        },
        { edit: 'setStyle', range: 'Sheet1!B2:C4', numberFormat: '#,##0.00' },
      ]),
    claims: [
      {
        line: 'S01',
        did: 'text, numbers, a truth value, text that looks like a number, old dates, long text and formulas are typed',
        file: {
          'Sheet1!A2 value': 'North',
          'Sheet1!B3 value': 95.5,
          'Sheet1!C2 value': 240,
          'Sheet1!B4 value': 215.5,
          'Sheet1!C4 value': 431,
          'Sheet1!A5 value': '00123',
          'Sheet1!A5 kind': 'text',
          'Sheet1!B5 value': true,
          'Sheet1!C5 value': '#DIV/0!',
          'Sheet1!A6 value': long,
          'Sheet1!B6 value': 15,
          'Sheet1!C6 value': 61,
          'Sheet1!A7 value': 46387,
          'Sheet1!B7 value': -0.1,
          'Sheet1!C7 value': 1e300,
        },
        live: { 'Sheet1!B4 shown': '215.50', 'Sheet1!C5 shown': '#DIV/0!', 'Sheet1!A5 shown': '00123' },
      },
    ],
  },
  {
    name: 'number-formats',
    program: 'Excel',
    make: () => {
      const rows: readonly (readonly [number, string])[] = [
        [1234567.891, '#,##0'],
        [1234567.891, '#,##0.0,,"m"'],
        [-1234.5, '#,##0.0;(#,##0.0)'],
        [0, '#,##0;(#,##0);"-"'],
        [0.1234, '0.0%'],
        [0.75, '# ?/?'],
        [1234.5, '0.00E+00'],
        [46387, 'd mmm yyyy'],
        [46387, 'yyyy-mm-dd'],
        [0.5, 'h:mm AM/PM'],
        [1.5, '[h]:mm'],
        [-5, '[Red]0;[Blue]-0'],
        [7, '000'],
        [12.5, '0.0" km"'],
        [2.5, '0'],
      ]
      return workbook([
        { edit: 'setCells', at: 'Sheet1!A1', values: rows.map(([value]) => [value]) },
        ...rows.map(([, numberFormat], n) => ({
          edit: 'setStyle' as const,
          range: 'Sheet1!A' + (n + 1),
          numberFormat,
        })),
        { edit: 'setSize', columns: 'Sheet1!A:A', size: 160 },
      ])
    },
    claims: [
      {
        line: 'S06',
        did: 'fifteen number formats are shown',
        file: { 'Sheet1!A1 format': '#,##0', 'Sheet1!A9 format': 'yyyy-mm-dd', 'Sheet1!A1 value': 1234567.891 },
        live: {
          'Sheet1!A1 shown': '1,234,568',
          'Sheet1!A2 shown': '1.2m',
          'Sheet1!A3 shown': '(1,234.5)',
          'Sheet1!A4 shown': '-',
          'Sheet1!A5 shown': '12.3%',
          'Sheet1!A6 shown': ' 3/4',
          'Sheet1!A7 shown': '1.23E+03',
          'Sheet1!A8 shown': '31 Dec 2026',
          'Sheet1!A9 shown': '2026-12-31',
          'Sheet1!A10 shown': '12:00 PM',
          'Sheet1!A11 shown': '36:00',
          'Sheet1!A12 shown': '-5',
          'Sheet1!A13 shown': '007',
          'Sheet1!A14 shown': '12.5 km',
          'Sheet1!A15 shown': '3',
        },
      },
    ],
  },
  {
    name: 'styles',
    program: 'Excel',
    make: () =>
      workbook([
        {
          edit: 'setCells',
          at: 'Sheet1!A1',
          values: [
            ['Heading', 'Next'],
            ['A long note that wraps in its cell', 5],
            ['Turned', 6],
          ],
        },
        {
          edit: 'setStyle',
          range: 'Sheet1!A1',
          font: { bold: true, italic: true, size: 14, colour: '#174664', name: 'Arial' },
          fill: '#E2F0FA',
          borders: { bottom: 'medium' },
        },
        {
          edit: 'setStyle',
          range: 'Sheet1!B1',
          font: { colour: { theme: 'accent1' } },
          fill: { theme: 'accent2', lighter: 0.6 },
        },
        { edit: 'setStyle', range: 'Sheet1!A2', alignment: { wrap: true, down: 'top' } },
        { edit: 'setStyle', range: 'Sheet1!A3', alignment: { turn: 45, across: 'centre' } },
        { edit: 'setStyle', range: 'Sheet1!B2:B3', borders: { all: 'thin' }, numberFormat: '0.0' },
        { edit: 'setStyle', range: 'Sheet1!D:D', font: { bold: true } },
      ]),
    claims: [
      {
        line: 'S07',
        did: 'fonts, colours with a tint, fills, borders shared by two cells and alignment are set',
        file: {
          'Sheet1!A1 bold': true,
          'Sheet1!A1 italic': true,
          'Sheet1!A1 size': 14,
          'Sheet1!A1 font': 'Arial',
          'Sheet1!A1 colour': '#174664',
          'Sheet1!A1 fill': '#E2F0FA',
          'Sheet1!A1 bottom border': 'medium',
          'Sheet1!B1 colour': 'theme 4',
          'Sheet1!B1 fill': 'theme 5 tint 0.6',
          'Sheet1!A2 wrapped': true,
          'Sheet1!A2 down': 'top',
          'Sheet1!A2 bold': false,
          'Sheet1!A3 turned': 45,
          'Sheet1!A3 across': 'center',
          'Sheet1!B2 bottom border': 'thin',
          'Sheet1!B3 top border': 'thin',
          'Sheet1!B3 format': '0.0',
        },
      },
    ],
  },
  {
    name: 'merged',
    program: 'Excel',
    make: () =>
      workbook([
        {
          edit: 'setCells',
          at: 'Sheet1!A1',
          values: [
            ['Plan', null, null],
            [1, 2, 3],
            ['=A1&"!"', null, null],
          ],
        },
        { edit: 'mergeCells', range: 'Sheet1!A1:C1', how: 'merge' },
      ]),
    claims: [
      {
        line: 'S29',
        did: 'a heading is merged over three cells',
        file: { 'Sheet1 merged': 'A1:C1', 'Sheet1!A1 value': 'Plan', 'Sheet1!A3 value': 'Plan!' },
        live: { 'Sheet1!A1 shown': 'Plan' },
      },
    ],
  },
  {
    name: 'hidden-and-grouped',
    program: 'Excel',
    make: () =>
      workbook([
        {
          edit: 'setCells',
          at: 'Sheet1!A1',
          values: [
            [1, 1, 1],
            [2, 2, 2],
            [3, 3, 3],
            [4, 4, 4],
            [5, 5, 5],
            ['=SUM(A1:A5)', '=SUBTOTAL(109,B1:B5)', '=SUBTOTAL(9,C1:C5)'],
          ],
        },
        { edit: 'setHidden', rows: 'Sheet1!2:2', hidden: true },
        { edit: 'setGroup', rows: 'Sheet1!3:4', level: 1, closed: false },
        { edit: 'setGroup', rows: 'Sheet1!4:4', level: 2, closed: false },
        { edit: 'setSize', rows: 'Sheet1!5:5', size: 40 },
        { edit: 'setHidden', columns: 'Sheet1!C:C', hidden: true },
      ]),
    claims: [
      {
        line: 'S08',
        did: 'a row and a column are hidden, rows are grouped at two levels and one is made taller',
        file: {
          'Sheet1 row 2 hidden': true,
          'Sheet1 row 1 hidden': false,
          'Sheet1 row 3 level': 1,
          'Sheet1 row 4 level': 2,
          'Sheet1 row 5 height': 40,
          'Sheet1 column C hidden': true,
          'Sheet1!A6 value': 15,
          'Sheet1!B6 value': 13,
          'Sheet1!C6 value': 15,
        },
      },
    ],
  },
]
