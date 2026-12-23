import type { WorkbookEdit } from '@office/sheet'
import { type Specimen, workbook } from '../specimen.ts'
import { cells, white, yellow } from './cells.ts'

const replayed = (target: 'A1' | 'B1'): WorkbookEdit => ({
  edit: 'recordOperations',
  action: 'replay',
  steps: [
    { edit: 'setStyle', range: 'A1', font: { bold: true }, fill: yellow },
    { edit: 'setStyle', range: 'A2:A3', numberFormat: '0.00' },
  ],
  parameters: { target: 'Sheet1!' + target },
})
export const reviewWorkbooks: readonly Specimen[] = [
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
        did: 'a note stays a note beside a discussion. Excel reads the note, and the discussion only stays in the file',
        file: { 'Sheet1!A1 note': 'Counted by hand', 'Sheet1!A2 comment': 'Is this right?' },
      },
    ],
  },
  {
    name: 'locked-tabs-with-an-input',
    program: 'Excel',
    tries: { locked: 'B2', open: 'B1' },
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
        did: 'the tabs are locked, and one cell stays open for input. Excel refuses a new sheet and a change in a locked cell, and takes the input',
        live: {
          'locked cell takes a value': false,
          'open cell takes a value': true,
          'locked cell takes a format': false,
          'workbook takes a new sheet': false,
          'sheet is protected': true,
          'workbook is protected': true,
        },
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
        replayed('A1'),
        replayed('B1'),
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
    name: 'pivot-groups',
    program: 'Excel',
    make: () =>
      workbook(
        [
          cells('Sheet1!A1', [
            ['Date', 'Region', 'Amount'],
            [45292, 'West', 5],
            [45383, 'East', 7],
            [45412, 'East', 9],
            [45658, 'West', 8],
            [null, 'East', 2],
          ]),
          { edit: 'setStyle', range: 'Sheet1!A2:A6', numberFormat: 'yyyy-mm-dd' },
          { edit: 'setTable', range: 'Sheet1!A1:C6', name: 'Sales' },
          { edit: 'addSheet', name: 'Summary' },
          { edit: 'addSheet', name: 'Across' },
        ],
        [
          {
            edit: 'setPivot',
            at: 'Summary!A3',
            source: 'Sales',
            rows: 'Date',
            columns: 'Region',
            values: 'Amount',
            aggregate: 'sum',
            rowDates: 'quarter',
            rowOrder: 'largest',
          },
          {
            edit: 'setPivot',
            at: 'Across!A3',
            source: 'Sales',
            rows: 'Region',
            columns: 'Date',
            values: 'Amount',
            aggregate: 'sum',
            columnDates: 'year',
          },
        ],
      ),
    claims: [
      {
        line: 'S27',
        caps: ['SH-50'],
        did: 'Excel calculates a pivot with quarters, the largest first, from its table. Rows behind a value are not compared',
        file: {
          pivots: 2,
          'Summary!A5 value': '2024 Q2',
          'Summary!B5 value': 16,
          'Summary!D5 value': 16,
          'Summary!A6 value': '2025 Q1',
          'Summary!C6 value': 8,
          'Summary!A7 value': '2024 Q1',
          'Summary!C7 value': 5,
          'Summary!A8 value': '(blank)',
          'Summary!B8 value': 2,
          'Summary!B9 value': 18,
          'Summary!C9 value': 13,
          'Summary!D9 value': 31,
        },
      },
      {
        line: 'S27',
        caps: ['SH-50'],
        did: 'Excel calculates a pivot with a column for each year from its table. Our own copy holds the years as numbers, Excel turns them into text',
        file: {
          'Across!A5 value': 'East',
          'Across!A6 value': 'West',
          'Across!A7 value': 'Grand Total',
          'Across!B4 value': '2024',
          'Across!C4 value': '2025',
          'Across!D4 value': '(blank)',
          'Across!B5 value': 16,
          'Across!D5 value': 2,
          'Across!E5 value': 18,
          'Across!B6 value': 5,
          'Across!C6 value': 8,
          'Across!E6 value': 13,
          'Across!E7 value': 31,
        },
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
        caps: ['SH-49'],
        did: 'Excel calculates the pivot table again from its table, with a blank region and without a filter',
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
