export interface EditCase {
  readonly edit: string
  readonly proves: string
  readonly inputs: readonly Readonly<Record<string, unknown>>[]
}
export const everyEdit: readonly EditCase[] = [
  { edit: 'rename', proves: 'A01', inputs: [{ title: 'Plan 2027' }] },
  { edit: 'splitText', proves: 'S01', inputs: [{ range: 'Revenue!A8', delimiter: ' ', destination: 'Revenue!J8' }] },
  {
    edit: 'setSparkline',
    proves: 'S28',
    inputs: [{ target: 'Revenue!J8', source: 'Revenue!B8:D8', kind: 'column', colour: '#CC4477' }],
  },
  {
    edit: 'setCells',
    proves: 'S01',
    inputs: [
      {
        at: 'Revenue!B3',
        values: [
          [120, '=B3*2'],
          ['text', null],
        ],
      },
      { at: 'Deals!A5', values: [['Dunn', 4, 4]] },
      { at: 'Revenue!J3', values: [['=SEQUENCE(3)']] },
      { at: 'Revenue!H3', values: [[1], [2]] },
      { at: 'Deals!D1', values: [['Price']] },
    ],
  },
  {
    edit: 'fillCells',
    proves: 'S19',
    inputs: [
      { range: 'Revenue!D4:D6', direction: 'down' },
      { range: 'Revenue!B15:F15', direction: 'right', mode: 'series', from: 2 },
    ],
  },
  {
    edit: 'copyCells',
    proves: 'S19',
    inputs: [
      { from: 'Revenue!B2:D4', to: 'Revenue!J2' },
      { from: 'Revenue!B7:C7', to: 'Deals!F8', what: 'values' },
    ],
  },
  {
    edit: 'moveCells',
    proves: 'S04',
    inputs: [
      { from: 'Revenue!B3:C4', to: 'Revenue!J3' },
      { from: 'Revenue!A8:C8', to: 'Deals!F8' },
    ],
  },
  {
    edit: 'clearCells',
    proves: 'S01',
    inputs: [
      { range: 'Revenue!B3:C4' },
      { range: 'Revenue!A1:D9', what: 'everything', linksMayGo: true },
      { range: 'Model!E2:F3' },
    ],
  },
  { edit: 'insertCells', proves: 'S20', inputs: [{ range: 'Revenue!B16:C16', shift: 'down' }] },
  { edit: 'deleteCells', proves: 'S20', inputs: [{ range: 'Revenue!A16:C16', shift: 'up' }] },
  {
    edit: 'mergeCells',
    proves: 'S29',
    inputs: [
      { range: 'Revenue!J2:K3', how: 'merge' },
      { range: 'Revenue!F2:G2', how: 'split' },
    ],
  },
  { edit: 'setReferences', proves: 'S24', inputs: [{ range: 'Revenue!D3:D7', fixed: 'all' }] },
  {
    edit: 'replaceText',
    proves: 'S01',
    inputs: [
      { find: 'revenue', replacement: 'Sales', matchCase: false, formulas: 'leave' },
      { find: 'cost', replacement: 'spend', in: ['Revenue'], matchCase: false },
      { find: 'high', replacement: 'top', in: ['Deals!F1:F4'], formulas: 'change' },
    ],
  },
  {
    edit: 'setHyperlink',
    proves: 'S28',
    inputs: [
      { at: 'Revenue!J2', to: 'https://example.com/report' },
      { at: 'Revenue!A3:A4', place: "'Q1 Notes'!A1", tip: 'The notes' },
      { at: 'Revenue!A8', to: null },
    ],
  },
  {
    edit: 'setNote',
    proves: 'S26',
    inputs: [
      { cell: 'Revenue!C3', text: 'Hello' },
      { cell: 'Revenue!B4', text: null },
    ],
  },
  {
    edit: 'insertRows',
    proves: 'S02',
    inputs: [
      { before: 'Revenue!3', count: 2 },
      { before: 'Revenue!8', values: [['New', 5, 6]] },
      { before: 'Deals!3', count: 1 },
      { before: 'Model!1', count: 3 },
    ],
  },
  {
    edit: 'deleteRows',
    proves: 'S03',
    inputs: [{ rows: 'Revenue!8:9' }, { rows: 'Revenue!16:16' }, { rows: 'Deals!2:2' }],
  },
  {
    edit: 'insertColumns',
    proves: 'S02',
    inputs: [
      { before: 'Revenue!C', count: 2 },
      { before: 'Deals!B', count: 1 },
    ],
  },
  { edit: 'deleteColumns', proves: 'S03', inputs: [{ columns: 'Revenue!D:D' }, { columns: 'Deals!B:B' }] },
  {
    edit: 'setSize',
    proves: 'S08',
    inputs: [
      { rows: 'Revenue!3:4', size: 30 },
      { columns: 'Revenue!B:C', size: 20 },
    ],
  },
  {
    edit: 'setHidden',
    proves: 'S08',
    inputs: [
      { rows: 'Revenue!3:4', hidden: true },
      { columns: 'Revenue!B:B', hidden: true },
    ],
  },
  {
    edit: 'setGroup',
    proves: 'S08',
    inputs: [
      { rows: 'Revenue!8:9', level: 1, closed: true },
      { columns: 'Revenue!B:C', level: 2 },
    ],
  },
  { edit: 'moveAxes', proves: 'S04', inputs: [{ range: 'Revenue!14:14', before: 'Revenue!16:16' }] },
  {
    edit: 'addShape',
    proves: 'S28',
    inputs: [{ at: 'Revenue!B8', kind: 'roundRect', text: 'Margin', width: 90, height: 40 }],
  },
  {
    edit: 'addPicture',
    proves: 'S28',
    inputs: [{ at: 'Revenue!B8', upload: 'u_logo', description: 'North', width: 72 }],
  },
  { edit: 'setTextStyle', proves: 'S07', inputs: [{ at: 'Revenue!A2', from: 0, to: 1, font: { italic: true } }] },
  {
    edit: 'recordOperations',
    proves: 'S07',
    inputs: [
      {
        action: 'replay',
        steps: [
          { edit: 'setStyle', range: 'A1:B1', font: { bold: true } },
          { edit: 'setStyle', range: 'B2:B4', numberFormat: '0.00' },
        ],
        parameters: { target: 'Revenue!B3' },
      },
    ],
  },
  {
    edit: 'setStyle',
    proves: 'S07',
    inputs: [
      {
        range: 'Revenue!A2:D4',
        font: { italic: true, colour: { theme: 'accent2', lighter: 0.4 } },
        fill: '#FFF2CC',
        numberFormat: '0.00',
      },
      { range: 'Revenue!B:B', font: { bold: true } },
    ],
  },
  {
    edit: 'setPivot',
    proves: 'S11',
    inputs: [{ at: 'Revenue!M18', source: 'Deals', rows: 'Company', columns: 'Units', values: 'Value' }],
  },
  {
    edit: 'setTable',
    proves: 'S11',
    inputs: [
      { range: 'Revenue!A15:C17', name: 'People' },
      { range: 'Deals!A1:D4', table: 'Deals', name: 'Sales', totals: { Value: 'sum' } },
    ],
  },
  { edit: 'removeTable', proves: 'S11', inputs: [{ table: 'Deals' }] },
  { edit: 'sort', proves: 'S12', inputs: [{ range: 'Deals!A10:C12', by: [{ column: 'A', descending: false }] }] },
  {
    edit: 'setFilter',
    proves: 'S13',
    inputs: [{ range: 'Deals!A1:D4', columns: [{ column: 'Price', conditions: [{ is: 'greaterThan', value: 4 }] }] }],
  },
  {
    edit: 'setConditionalFormats',
    proves: 'S14',
    inputs: [
      {
        range: 'Revenue!B3:C4',
        rules: [
          { when: 'value', is: 'greaterThan', value: 150, look: { fill: '#C6EFCE' } },
          { when: 'bar', colour: { theme: 'accent1' } },
        ],
      },
      { range: 'Revenue!A1:D20', rules: null },
      { only: { sheet: 'Revenue', rule: 1 }, rules: [{ when: 'blanks', look: { fill: '#C6EFCE' } }] },
      { only: { sheet: 'Revenue', rule: 1 }, range: 'Revenue!B4:C6' },
      { only: { sheet: 'Revenue', rule: 1 }, rules: null },
    ],
  },
  {
    edit: 'setInputRule',
    proves: 'S25',
    inputs: [
      { range: 'Revenue!B16', rule: { allow: 'list', from: 'Deals!A2:A4' }, help: { text: 'Choose a company' } },
      { range: 'Revenue!B16:C17', rule: null },
      { only: { sheet: 'Revenue', rule: 1 }, rule: { allow: 'wholeNumber', is: 'between', value: 0, and: 50 } },
      { only: { sheet: 'Revenue', rule: 1 }, range: 'Revenue!C16:C18', rule: { allow: 'anything' } },
      { only: { sheet: 'Revenue', rule: 1 }, rule: null },
    ],
  },
  { edit: 'setCellWatch', proves: 'L05', inputs: [{ cell: 'Revenue!B3', watched: true }] },
  {
    edit: 'setScenario',
    proves: 'S21',
    inputs: [{ sheet: 'Model', name: 'Rates', action: 'capture', inputs: ['Model!B1', 'Model!B2'] }],
  },
  { edit: 'setArrayFormula', proves: 'N05', inputs: [{ range: 'Revenue!Q20:R21', formula: '={1,2;3,4}' }] },
  {
    edit: 'setSensitivityTable',
    proves: 'S15',
    inputs: [
      { range: 'Model!H1:J4', rowInput: 'B2', columnInput: 'B1' },
      { table: 'Model!E2', range: 'Model!D1:E2', keepNumbers: true },
      { table: 'Model!F3', remove: true },
    ],
  },
  { edit: 'goalSeek', proves: 'S21', inputs: [{ result: 'Model!B5', wanted: 0.7, input: 'Model!B1' }] },
  { edit: 'setOutsideLinks', proves: 'S22', inputs: [{ workbook: 'Budget.xlsx', become: 'values' }] },
  {
    edit: 'setPageSetup',
    proves: 'S16',
    inputs: [
      {
        sheet: 'Revenue',
        printArea: ['Revenue!A1:C12'],
        direction: 'landscape',
        margins: { left: 36 },
        footer: { centre: 'Confidential' },
      },
    ],
  },
  { edit: 'setCalculation', proves: 'N10', inputs: [{ loops: true, loopCount: 50 }, { zone: 'Asia/Singapore' }] },
  { edit: 'recalculate', proves: 'N25', inputs: [{ random: true }] },
  { edit: 'protectWorkbook', proves: 'S18', inputs: [{ on: true, allowed: ['move'] }] },
  {
    edit: 'protectSheet',
    proves: 'S18',
    inputs: [
      { sheet: 'Revenue', on: true, allowed: ['sort'] },
      { sheet: 'Input', on: false },
    ],
  },
  { edit: 'addSheet', proves: 'S09', inputs: [{ name: 'Extra', position: 2 }] },
  { edit: 'renameSheet', proves: 'S09', inputs: [{ sheet: 'Revenue', name: 'Sales 2026' }] },
  { edit: 'moveSheet', proves: 'S09', inputs: [{ sheet: 'Deals', position: 1 }] },
  { edit: 'copySheet', proves: 'S09', inputs: [{ sheet: 'Revenue', name: 'Revenue copy' }] },
  { edit: 'deleteSheet', proves: 'S09', inputs: [{ sheet: 'Deals' }, { sheet: 'Model' }] },
  {
    edit: 'setSheetView',
    proves: 'S09',
    inputs: [{ sheet: 'Revenue', frozenRows: 3, zoom: 80, gridLines: false, hidden: true }],
  },
  {
    edit: 'setName',
    proves: 'S10',
    inputs: [
      { name: 'Growth', means: 'Revenue!D3:D7' },
      { name: 'Rate', means: '=0.06' },
    ],
  },
  { edit: 'deleteName', proves: 'S10', inputs: [{ name: 'Rate' }] },
  { edit: 'linkTo', proves: 'L01', inputs: [{ at: 'Revenue!F8', artifact: 'a_1', address: 'Model!C12' }] },
  { edit: 'updateLinks', proves: 'L04', inputs: [{ links: 'all' }] },
  { edit: 'removeLink', proves: 'L01', inputs: [{ at: 'l_1', oldIsFine: true }] },
  { edit: 'citeSource', proves: 'L05', inputs: [{ at: 'Revenue!B3', web: 'https://example.com/' }] },
  { edit: 'removeSource', proves: 'L05', inputs: [{ at: 'Revenue!B9' }] },
  { edit: 'addComment', proves: 'S26', inputs: [{ at: 'Revenue!B3', text: 'Is this right?' }] },
  { edit: 'replyToComment', proves: 'S26', inputs: [{ comment: 'm_1', text: 'Yes' }] },
  { edit: 'editComment', proves: 'S26', inputs: [{ comment: 'm_1', text: 'Is this really final?' }] },
  { edit: 'resolveComment', proves: 'S26', inputs: [{ comment: 'm_1', open: false }] },
  { edit: 'deleteComment', proves: 'S26', inputs: [{ comment: 'm_1' }] },
]
export interface LaterCase extends EditCase {
  readonly first: Readonly<Record<string, unknown>> & { readonly edit: string }
}
export const onOldResults: readonly LaterCase[] = [
  {
    edit: 'confirmResults',
    proves: 'F11',
    first: { edit: 'setCells', at: 'Model!B2', values: [[4]] },
    inputs: [{ range: 'Model!A7:A9', oldIsFine: true }, { oldIsFine: true }],
  },
]
