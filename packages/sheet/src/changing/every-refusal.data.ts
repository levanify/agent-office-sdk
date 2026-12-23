export interface RefusalCase {
  readonly input: Readonly<Record<string, unknown>>
  readonly first?: Readonly<Record<string, unknown>>
  readonly in?: 'pivot' | 'unknown'
}
export interface RefusalCases {
  readonly edit: string
  readonly proves: string
  readonly cases: Readonly<Record<string, RefusalCase>>
}
const locked = { deleted: { range: 'Gone!A1' }, not_allowed: { range: 'Input!A2' } } as const
const open = true

export const everyRefusal: readonly RefusalCases[] = [
  {
    edit: 'splitText',
    proves: 'S01',
    cases: {
      invalid: { input: { range: 'Revenue!A8', delimiter: ' ' } },
      part_of_array: { input: { range: 'Revenue!J4', delimiter: ',', destination: 'Revenue!H4', overwrite: true } },
      linked: { input: { range: 'Revenue!A8', delimiter: ' ', destination: 'Revenue!B8', overwrite: true } },
      covered: { input: { range: 'Revenue!J2', delimiter: ',', destination: 'Revenue!G2', overwrite: true } },
    },
  },
  {
    edit: 'setSparkline',
    proves: 'S28',
    cases: {
      invalid: { input: { target: 'Revenue!B8', source: 'Revenue!B8:C8' } },
      not_allowed: {
        input: { target: 'Revenue!E8', source: 'Revenue!B8:C8' },
        first: { edit: 'protectSheet', sheet: 'Revenue', on: true },
      },
    },
  },
  {
    edit: 'setCells',
    proves: 'S01',
    cases: {
      not_allowed: { input: { at: 'Input!A2', values: [[1]] } },
      part_of_array: { input: { at: 'Revenue!H4', values: [[1]] } },
      part_of_sensitivity: { input: { at: 'Model!F3', values: [[1]] } },
      covered: { input: { at: 'Revenue!G2', values: [[1]] } },
      pivot: { input: { at: "'Q1 Notes'!F3", values: [[1]] }, in: 'pivot' },
      linked: { input: { at: 'Revenue!B8', values: [[1]] } },
      unsupported: { input: { at: 'Revenue!J1', values: [['=WEBSERVICE("x")']] } },
      invalid: { input: { at: 'Revenue!J1', values: [['=Gone!A1']] } },
    },
  },
  {
    edit: 'fillCells',
    proves: 'S19',
    cases: {
      invalid: { input: { range: 'Gone!A1:A3', direction: 'down' } },
      not_allowed: { input: { range: 'Input!A2:A4', direction: 'down' } },
      part_of_array: {
        input: { range: 'Revenue!H2:H3', direction: 'down' },
        first: { edit: 'setCells', at: 'Revenue!H2', values: [[1]] },
      },
      part_of_sensitivity: { input: { range: 'Model!F1:F2', direction: 'down' } },
      covered: {
        input: { range: 'Revenue!G1:G2', direction: 'down' },
        first: { edit: 'setCells', at: 'Revenue!G1', values: [[1]] },
      },
      pivot: { input: { range: "'Q1 Notes'!F2:F4", direction: 'down' }, in: 'pivot' },
      linked: { input: { range: 'Revenue!B7:B8', direction: 'down' } },
      in_the_way: {
        input: { range: 'Revenue!G2:H4', direction: 'left' },
        first: { edit: 'mergeCells', range: 'Revenue!F4:G4', how: 'merge', contentMayGo: open },
      },
    },
  },
  {
    edit: 'copyCells',
    proves: 'S19',
    cases: {
      invalid: { input: { from: 'Gone!A1', to: 'Revenue!J1' } },
      not_allowed: { input: { from: 'Revenue!B3', to: 'Input!A2' } },
      part_of_array: { input: { from: 'Revenue!B3', to: 'Revenue!H4' } },
      part_of_sensitivity: { input: { from: 'Revenue!B3', to: 'Model!E3' } },
      covered: { input: { from: 'Revenue!B3', to: 'Revenue!G2' } },
      pivot: { input: { from: 'Revenue!B3', to: "'Q1 Notes'!G4" }, in: 'pivot' },
      linked: { input: { from: 'Revenue!B3', to: 'Revenue!B8' } },
      in_the_way: { input: { from: 'Revenue!F1:G2', to: 'Deals!A2' } },
      unconfirmed: {
        input: { from: 'Model!A8', to: 'Model!H8', what: 'values' },
        first: { edit: 'setCells', at: 'Model!B2', values: [[4]] },
      },
    },
  },
  {
    edit: 'clearCells',
    proves: 'S01',
    cases: {
      invalid: { input: { range: 'Gone!A1' } },
      not_allowed: { input: { range: 'Input!A2' } },
      part_of_array: { input: { range: 'Revenue!H3' } },
      part_of_sensitivity: { input: { range: 'Model!E2:E3' } },
      pivot: { input: { range: "'Q1 Notes'!A1:G3" }, in: 'pivot' },
      linked: { input: { range: 'Revenue!A7:D9' } },
    },
  },
  {
    edit: 'moveCells',
    proves: 'S04',
    cases: {
      invalid: { input: { from: 'Gone!A1', to: 'Revenue!J1' } },
      not_allowed: { input: { from: 'Revenue!B3', to: 'Input!B2' } },
      unsupported: { input: { from: 'Revenue!B3', to: 'Revenue!J3' }, in: 'unknown' },
      would_split: { input: { from: 'Revenue!F2', to: 'Revenue!J3' } },
      pivot: { input: { from: "'Q1 Notes'!F2", to: "'Q1 Notes'!J2" }, in: 'pivot' },
      linked: { input: { from: 'Revenue!B3', to: 'Revenue!B8' } },
      in_the_way: { input: { from: 'Revenue!F1:G2', to: 'Deals!A2' } },
    },
  },
  {
    edit: 'insertCells',
    proves: 'S20',
    cases: {
      invalid: { input: { range: 'Gone!A1', shift: 'down' } },
      not_allowed: { input: { range: 'Input!A2', shift: 'down' } },
      unsupported: { input: { range: 'Revenue!B16', shift: 'down' }, in: 'unknown' },
      falls_off: {
        input: { range: 'Revenue!J1:J5', shift: 'down' },
        first: { edit: 'setCells', at: 'Revenue!J1048576', values: [[1]] },
      },
      would_split: { input: { range: 'Revenue!H4', shift: 'down' } },
      pivot: { input: { range: "'Q1 Notes'!F1", shift: 'down' }, in: 'pivot' },
    },
  },
  {
    edit: 'deleteCells',
    proves: 'S20',
    cases: {
      invalid: { input: { range: 'Gone!A1', shift: 'up' } },
      not_allowed: { input: { range: 'Input!A2', shift: 'up' } },
      unsupported: { input: { range: 'Revenue!B16', shift: 'up' }, in: 'unknown' },
      would_split: { input: { range: 'Revenue!H4', shift: 'up' } },
      pivot: { input: { range: "'Q1 Notes'!F3", shift: 'up' }, in: 'pivot' },
    },
  },
  {
    edit: 'mergeCells',
    proves: 'S29',
    cases: {
      invalid: { input: { range: 'Gone!A1:B2', how: 'merge' } },
      not_allowed: { input: { range: 'Input!A1:B1', how: 'merge' } },
      pivot: { input: { range: "'Q1 Notes'!F2:G2", how: 'merge', contentMayGo: open }, in: 'pivot' },
      linked: { input: { range: 'Revenue!A8:B8', how: 'merge', contentMayGo: open } },
      would_lose: { input: { range: 'Revenue!B3:C3', how: 'merge' } },
      in_the_way: { input: { range: 'Deals!A2:B2', how: 'merge', contentMayGo: open } },
    },
  },
  {
    edit: 'setReferences',
    proves: 'S24',
    cases: {
      invalid: { input: { range: 'Gone!A1', fixed: 'all' } },
      not_allowed: {
        input: { range: 'Revenue!D3:D4', fixed: 'all' },
        first: { edit: 'protectSheet', sheet: 'Revenue', on: true },
      },
    },
  },
  {
    edit: 'replaceText',
    proves: 'S01',
    cases: {
      invalid: { input: { find: 'Nowhere at all', replacement: 'x' } },
      would_change_formulas: { input: { find: 'Revenue', replacement: 'Sales' } },
      not_allowed: { input: { find: 'Locked', replacement: 'Open' } },
      unsupported: { input: { find: 'SUM(', replacement: 'WEBSERVICE(', in: ['Revenue!B7'], formulas: 'change' } },
    },
  },
  {
    edit: 'setHyperlink',
    proves: 'S28',
    cases: {
      invalid: { input: { at: 'Revenue!A3', to: 'javascript:alert(1)' } },
      not_allowed: { input: { at: 'Input!A2', to: 'https://example.com/' } },
      covered: { input: { at: 'Revenue!G2', to: 'https://example.com/' } },
    },
  },
  {
    edit: 'setNote',
    proves: 'S26',
    cases: {
      invalid: { input: { cell: 'Gone!A1', text: 'x' } },
      not_allowed: { input: { cell: 'Input!A2', text: 'x' } },
      in_the_way: { input: { cell: 'Revenue!C4', text: 'x' } },
    },
  },
  {
    edit: 'insertRows',
    proves: 'S02',
    cases: {
      invalid: { input: { before: 'Gone!1', count: 1 } },
      not_allowed: { input: { before: 'Input!2', count: 1 } },
      unsupported: { input: { before: 'Revenue!8', count: 1 }, in: 'unknown' },
      falls_off: {
        input: { before: 'Revenue!8', count: 5 },
        first: { edit: 'setCells', at: 'Revenue!J1048576', values: [[1]] },
      },
      would_split: { input: { before: 'Revenue!4', count: 1 } },
      covered: { input: { before: 'Revenue!13', values: [[null, null, null, null, null, 9]] } },
      pivot: { input: { before: "'Q1 Notes'!3", count: 1 }, in: 'pivot' },
    },
  },
  {
    edit: 'insertColumns',
    proves: 'S02',
    cases: {
      invalid: { input: { before: 'Gone!A', count: 1 } },
      not_allowed: { input: { before: 'Input!B', count: 1 } },
      unsupported: { input: { before: 'Revenue!C', count: 1 }, in: 'unknown' },
      falls_off: {
        input: { before: 'Revenue!C', count: 5 },
        first: { edit: 'setCells', at: 'Revenue!XFD1', values: [[1]] },
      },
      would_split: { input: { before: 'Model!F', count: 1 } },
      covered: { input: { before: 'Revenue!G', values: [[null], [9]] } },
      pivot: { input: { before: "'Q1 Notes'!G", count: 1 }, in: 'pivot' },
    },
  },
  {
    edit: 'deleteRows',
    proves: 'S03',
    cases: {
      invalid: { input: { rows: 'Gone!1:1' } },
      not_allowed: { input: { rows: 'Input!2:2' } },
      unsupported: { input: { rows: 'Revenue!8:8' }, in: 'unknown' },
      would_split: { input: { rows: 'Revenue!3:3' } },
      heading: { input: { rows: 'Deals!1:1' } },
      pivot: { input: { rows: "'Q1 Notes'!3:3" }, in: 'pivot' },
      everything: { input: { rows: 'Revenue!1:1048576' } },
    },
  },
  {
    edit: 'deleteColumns',
    proves: 'S03',
    cases: {
      invalid: { input: { columns: 'Gone!A:A' } },
      not_allowed: { input: { columns: 'Input!B:B' } },
      unsupported: { input: { columns: 'Revenue!C:C' }, in: 'unknown' },
      would_split: { input: { columns: 'Model!F:F' } },
      pivot: { input: { columns: "'Q1 Notes'!F:F" }, in: 'pivot' },
      everything: { input: { columns: 'Revenue!A:XFD' } },
    },
  },
  {
    edit: 'setSize',
    proves: 'S08',
    cases: {
      invalid: { input: { rows: 'Gone!1:1', size: 20 } },
      not_allowed: { input: { rows: 'Input!1:1', size: 20 } },
    },
  },
  {
    edit: 'setHidden',
    proves: 'S08',
    cases: {
      invalid: { input: { rows: 'Gone!1:1', hidden: true } },
      not_allowed: { input: { columns: 'Input!A:A', hidden: true } },
    },
  },
  {
    edit: 'setGroup',
    proves: 'S08',
    cases: {
      invalid: { input: { rows: 'Gone!1:1', level: 1 } },
      not_allowed: { input: { rows: 'Input!1:1', level: 1 } },
      too_deep: { input: { rows: 'Revenue!3:4', level: 8 } },
    },
  },
  {
    edit: 'moveAxes',
    proves: 'S04',
    cases: {
      invalid: { input: { range: 'Revenue!A:A', before: 'Revenue!B:B' } },
      would_split: { input: { range: 'Revenue!8:8', before: 'Revenue!10:10' } },
      not_allowed: { input: { range: 'Input!1:1', before: 'Input!4:4' } },
    },
  },
  {
    edit: 'addShape',
    proves: 'S28',
    cases: {
      invalid: { input: { from: 'Revenue!Absent', to: 'Revenue!Unknown', kind: 'connector' } },
      not_allowed: { input: { at: 'Input!B8', kind: 'diamond' } },
    },
  },
  {
    edit: 'addPicture',
    proves: 'S28',
    cases: {
      invalid: { input: { at: 'Revenue!B8', upload: 'missing', description: 'Missing' } },
      not_allowed: { input: { at: 'Input!B8', upload: 'u_logo', description: 'North' } },
    },
  },
  {
    edit: 'setTextStyle',
    proves: 'S07',
    cases: { invalid: { input: { at: 'Revenue!A2', from: 0, to: 26, font: { bold: true } } } },
  },
  {
    edit: 'recordOperations',
    proves: 'S07',
    cases: {
      invalid: {
        input: {
          action: 'replay',
          steps: [{ edit: 'setStyle', range: 'A1:B2', font: { bold: true } }],
          parameters: { target: 'Revenue!XFD1048576' },
        },
      },
      not_allowed: {
        input: {
          action: 'replay',
          steps: [{ edit: 'setStyle', range: 'A1', font: { bold: true } }],
          parameters: { target: 'Revenue!B3' },
        },
        first: { edit: 'protectSheet', sheet: 'Revenue', on: true },
      },
    },
  },
  {
    edit: 'setStyle',
    proves: 'S07',
    cases: {
      invalid: { input: { ...locked.deleted, font: { bold: true } } },
      not_allowed: {
        input: { range: 'Revenue!B3', font: { bold: true } },
        first: { edit: 'protectSheet', sheet: 'Revenue', on: true },
      },
    },
  },
  {
    edit: 'setPivot',
    proves: 'S11',
    cases: {
      in_the_way: { input: { at: 'Deals!A1', source: 'Deals', rows: 'Company', columns: 'Units', values: 'Value' } },
      linked: { input: { at: 'Revenue!B3', source: 'Deals', rows: 'Company', columns: 'Units', values: 'Value' } },
      deleted: { input: { at: 'Deals!G9', remove: true } },
      invalid: { input: { at: 'Deals!G9', source: 'Missing' } },
    },
  },
  {
    edit: 'setTable',
    proves: 'S11',
    cases: {
      deleted: { input: { table: 'Gone', name: 'x' } },
      not_allowed: { input: { range: 'Input!A1:B2', name: 'Locked' } },
      in_the_way: { input: { range: 'Deals!C3:F5', name: 'Second' } },
      heading: { input: { table: 'Deals', headings: false } },
      bad_name: { input: { table: 'Deals', name: 'A1' } },
      name_taken: { input: { table: 'Deals', name: 'Rate' } },
    },
  },
  {
    edit: 'removeTable',
    proves: 'S11',
    cases: {
      deleted: { input: { table: 'Gone' } },
      not_allowed: { input: { table: 'Deals' }, first: { edit: 'protectSheet', sheet: 'Deals', on: true } },
    },
  },
  {
    edit: 'sort',
    proves: 'S12',
    cases: {
      invalid: { input: { range: 'Gone!A1:B2', by: [{ column: 'A' }] } },
      not_allowed: { input: { range: 'Input!A1:B2', by: [{ column: 'A' }] } },
      unsupported: { input: { range: 'Deals!A10:C12', by: [{ column: 'A' }] }, in: 'unknown' },
      would_split: { input: { range: 'Revenue!F1:H6', by: [{ column: 'F' }] } },
      pivot: { input: { range: "'Q1 Notes'!F1:G4", by: [{ column: 'F' }] }, in: 'pivot' },
      unconfirmed: {
        input: { range: 'Model!A7:A9', headings: false, by: [{ column: 'A' }] },
        first: { edit: 'setCells', at: 'Model!B2', values: [[4]] },
      },
    },
  },
  {
    edit: 'setFilter',
    proves: 'S13',
    cases: {
      invalid: { input: { range: 'Gone!A1:B2', columns: [] } },
      not_allowed: { input: { range: 'Input!A1:B2', columns: [] } },
      elsewhere: { input: { range: 'Deals!F1:F4', columns: [] } },
      in_the_way: { input: { range: 'Deals!A3:C12', columns: [], replace: open } },
    },
  },
  {
    edit: 'setConditionalFormats',
    proves: 'S14',
    cases: {
      invalid: { input: { ...locked.deleted, rules: null } },
      not_allowed: {
        input: { range: 'Revenue!B3', rules: null },
        first: { edit: 'protectSheet', sheet: 'Revenue', on: true },
      },
      unsupported: {
        input: {
          range: 'Revenue!B3',
          rules: [{ when: 'formula', formula: '=WEBSERVICE("x")=1', look: { bold: true } }],
        },
      },
    },
  },
  {
    edit: 'setInputRule',
    proves: 'S25',
    cases: {
      invalid: { input: { ...locked.deleted, rule: null } },
      not_allowed: { input: { ...locked.not_allowed, rule: null } },
      unsupported: { input: { range: 'Revenue!B16', rule: { allow: 'formula', formula: '=WEBSERVICE("x")=1' } } },
      not_a_line: { input: { range: 'Revenue!B16', rule: { allow: 'list', from: 'Deals!A2:B4' } } },
    },
  },
  {
    edit: 'setCellWatch',
    proves: 'L05',
    cases: {
      invalid: { input: { cell: 'Revenue!A2:A3', watched: true } },
      not_allowed: { input: { cell: 'Input!A2', watched: true } },
      nothing_to_change: { input: { cell: 'Revenue!B3', watched: false } },
    },
  },
  {
    edit: 'setScenario',
    proves: 'S21',
    cases: {
      invalid: { input: { sheet: 'Model', name: 'Rates', action: 'capture', inputs: ['Model!B1', 'Model!B1'] } },
      deleted: { input: { sheet: 'Model', name: 'No rates', action: 'restore' } },
    },
  },
  {
    edit: 'setArrayFormula',
    proves: 'N05',
    cases: {
      invalid: { input: { range: 'Revenue!A1:B5001', formula: '=1' } },
      would_cover: { input: { range: 'Revenue!A1:C4', formula: '=1' } },
      not_allowed: { input: { range: 'Input!D1:F3', formula: '=1' } },
    },
  },
  {
    edit: 'setSensitivityTable',
    proves: 'S15',
    cases: {
      invalid: { input: { table: 'Gone!A1', remove: true } },
      not_allowed: { input: { range: 'Input!D1:F3', rowInput: 'A2' } },
      other_sheet: { input: { range: 'Model!H1:J4', rowInput: 'Deals!B2' } },
      in_the_way: { input: { range: 'Deals!B2:D4', rowInput: 'H9', mayCover: open } },
      would_cover: { input: { range: 'Revenue!A1:C4', rowInput: 'B8' } },
      part_of_array: { input: { range: 'Revenue!G2:H3', rowInput: 'B8', mayCover: open } },
      covered: { input: { range: 'Revenue!E1:G3', rowInput: 'B8', mayCover: open } },
      pivot: { input: { range: "'Q1 Notes'!E2:G4", rowInput: 'A3', mayCover: open }, in: 'pivot' },
      linked: { input: { range: 'Revenue!A7:B9', rowInput: 'B3', mayCover: open } },
    },
  },
  {
    edit: 'goalSeek',
    proves: 'S21',
    cases: {
      invalid: { input: { result: 'Gone!A1', wanted: 1, input: 'Model!B1' } },
      not_allowed: {
        input: { result: 'Model!B5', wanted: 1, input: 'Model!B1' },
        first: { edit: 'protectSheet', sheet: 'Model', on: true },
      },
      unknown_number: { input: { result: 'Model!A8', wanted: 1, input: 'Model!B2' } },
      not_connected: { input: { result: 'Model!B5', wanted: 1, input: 'Revenue!B3' } },
      not_found: { input: { result: 'Model!B5', wanted: 5, input: 'Model!B1' } },
      linked: { input: { result: 'Revenue!B11', wanted: 5, input: 'Revenue!B8' } },
    },
  },
  {
    edit: 'confirmResults',
    proves: 'F11',
    cases: {
      invalid: { input: { range: 'Model!A7', oldIsFine: open } },
      unconfirmed: { input: { range: 'Model!A7:A9' }, first: { edit: 'setCells', at: 'Model!B2', values: [[4]] } },
    },
  },
  {
    edit: 'setOutsideLinks',
    proves: 'S22',
    cases: {
      invalid: { input: { workbook: 'Gone.xlsx', become: 'values' } },
      not_allowed: {
        input: { workbook: 'Budget.xlsx', become: 'values' },
        first: { edit: 'protectSheet', sheet: 'Model', on: true },
      },
      unconfirmed: {
        input: { workbook: 'Budget.xlsx', become: 'values' },
        first: { edit: 'setCells', at: 'Model!B2', values: [[4]] },
      },
      missing_number: { input: { workbook: 'Budget.xlsx', become: { artifact: 'a_gone' } } },
      mixed: { input: { workbook: 'Budget.xlsx', become: { artifact: 'a_1' }, oldIsFine: open } },
      nothing_to_change: {
        input: { workbook: 'Budget.xlsx', become: 'values' },
        first: { edit: 'clearCells', range: 'Model!A7:A9' },
      },
    },
  },
  { edit: 'setCalculation', proves: 'N10', cases: { nothing_to_change: { input: {} } } },
  { edit: 'rename', proves: 'A01', cases: { empty: { input: { title: ' ' } } } },
  {
    edit: 'addSheet',
    proves: 'S09',
    cases: { name_taken: { input: { name: 'deals' } }, bad_name: { input: { name: 'A/B' } } },
  },
  {
    edit: 'renameSheet',
    proves: 'S09',
    cases: {
      invalid: { input: { sheet: 'Gone', name: 'x' } },
      name_taken: { input: { sheet: 'Revenue', name: 'Deals' } },
      bad_name: { input: { sheet: 'Revenue', name: 'History' } },
      pivot: { input: { sheet: 'Deals', name: 'x' }, in: 'pivot' },
      unsupported: { input: { sheet: 'Deals', name: 'x' }, in: 'unknown' },
    },
  },
  {
    edit: 'copySheet',
    proves: 'S09',
    cases: {
      invalid: { input: { sheet: 'Gone', name: 'x' } },
      name_taken: { input: { sheet: 'Revenue', name: 'Deals' } },
      bad_name: { input: { sheet: 'Revenue', name: "'" } },
      unsupported: { input: { sheet: 'Deals', name: 'x' }, in: 'unknown' },
    },
  },
  {
    edit: 'moveSheet',
    proves: 'S09',
    cases: {
      not_allowed: { input: { sheet: 'Deals', position: 1 }, first: { edit: 'protectWorkbook', on: true } },
      invalid: { input: { sheet: 'Gone', position: 1 } },
      unsupported: { input: { sheet: 'Deals', position: 1 }, in: 'unknown' },
    },
  },
  {
    edit: 'deleteSheet',
    proves: 'S09',
    cases: {
      invalid: { input: { sheet: 'Gone' } },
      pivot: { input: { sheet: 'Deals' }, in: 'pivot' },
      unsupported: { input: { sheet: 'Deals' }, in: 'unknown' },
    },
  },
  { edit: 'protectWorkbook', proves: 'S18', cases: { invalid: { input: { on: false, allowed: ['move'] } } } },
  {
    edit: 'protectSheet',
    proves: 'S18',
    cases: {
      invalid: { input: { sheet: 'Gone', on: true } },
      wrong_password: {
        input: { sheet: 'Revenue', on: false, password: 'b' },
        first: { edit: 'protectSheet', sheet: 'Revenue', on: true, password: 'a' },
      },
    },
  },
  { edit: 'setPageSetup', proves: 'S16', cases: { invalid: { input: { sheet: 'Gone', direction: 'landscape' } } } },
  { edit: 'setSheetView', proves: 'S09', cases: { invalid: { input: { sheet: 'Gone', zoom: 90 } } } },
  {
    edit: 'setName',
    proves: 'S10',
    cases: {
      invalid: { input: { name: 'Growth', means: 'Gone!A1' } },
      bad_name: { input: { name: 'R1C1', means: '=1' } },
      name_taken: { input: { name: 'Deals', means: '=1' } },
      unsupported: { input: { name: 'Growth', means: '=WEBSERVICE("x")' } },
    },
  },
  { edit: 'deleteName', proves: 'S10', cases: { deleted: { input: { name: 'Gone' } } } },
  {
    edit: 'linkTo',
    proves: 'L01',
    cases: {
      invalid: { input: { at: 'Gone!A1', artifact: 'a_1', address: 'A1' } },
      not_allowed: { input: { at: 'Input!A2', artifact: 'a_1', address: 'A1' } },
      part_of_array: { input: { at: 'Revenue!H3', artifact: 'a_1', address: 'A1' } },
      part_of_sensitivity: { input: { at: 'Model!E2', artifact: 'a_1', address: 'A1' } },
      covered: { input: { at: 'Revenue!G2', artifact: 'a_1', address: 'A1' } },
      unconfirmed: { input: { at: 'Revenue!J1', artifact: 'a_old', address: 'A1' } },
      missing_number: { input: { at: 'Revenue!J1', artifact: 'a_gone', address: 'A1' } },
    },
  },
  {
    edit: 'updateLinks',
    proves: 'L04',
    cases: {
      deleted: { input: { links: ['l_9'] } },
      not_allowed: { input: { links: 'all' }, first: { edit: 'protectSheet', sheet: 'Revenue', on: true } },
    },
  },
  {
    edit: 'removeLink',
    proves: 'L01',
    cases: { deleted: { input: { at: 'Revenue!B3' } }, unconfirmed: { input: { at: 'l_1' } } },
  },
  { edit: 'citeSource', proves: 'L05', cases: { deleted: { input: { at: 'Gone!A1', note: 'From the report' } } } },
  { edit: 'removeSource', proves: 'L05', cases: { deleted: { input: { at: 'Revenue!B3' } } } },
  {
    edit: 'addComment',
    proves: 'S26',
    cases: { deleted: { input: { at: 'Gone!A1', text: 'x' } }, in_the_way: { input: { at: 'Revenue!B4', text: 'x' } } },
  },
  {
    edit: 'replyToComment',
    proves: 'S26',
    cases: {
      deleted: { input: { comment: 'm_9', text: 'x' } },
      resolved: { input: { comment: 'm_1', text: 'x' }, first: { edit: 'resolveComment', comment: 'm_1' } },
    },
  },
  {
    edit: 'editComment',
    proves: 'S26',
    cases: { deleted: { input: { comment: 'm_9', text: 'x' } }, not_yours: { input: { comment: 'm_1', text: 'x' } } },
  },
  { edit: 'resolveComment', proves: 'S26', cases: { deleted: { input: { comment: 'm_9' } } } },
  {
    edit: 'deleteComment',
    proves: 'S26',
    cases: { deleted: { input: { comment: 'm_9' } }, not_yours: { input: { comment: 'm_1' } } },
  },
]
