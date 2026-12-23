import { unpackFiles } from '@office/ooxml'
import { expect, it } from 'vitest'
import { overHttpAndMcp, throughInstalledClient, type Feature } from './sheet-lifecycle.ts'

const people = 'Sheet1!A1:C6',
  duplicates = { keys: ['A', 'B'] }
const unique: Feature = {
  id: 'SH-26',
  discovers: 'spreadsheet.deleteRows',
  given: [
    {
      edit: 'setCells',
      at: 'Sheet1!A1',
      values: [
        ['Code', 'Team', 'Owner'],
        ['=1+1', 'East', 'First'],
        [2, 'east', 'Repeat'],
        ['A1', null, 'Blank team'],
        ['a1', null, 'Blank again'],
        [3, 'West', 'Last'],
      ],
    },
    { edit: 'setCells', at: 'Sheet1!E1', values: [['=C6']] },
  ],
  change: [{ edit: 'deleteRows', rows: people, duplicates }],
  besideMoves: 'Sheet1!Z88',
  read: async ({ values, objects }) => ({
    rows: await values(people),
    linked: await values('Sheet1!E1'),
    preview: (await objects({ place: 'Sheet1!A1:C4', duplicates })).map((row) => [row['place'], row['text']]),
  }),
  before: {
    rows: [
      ['Code', 'Team', 'Owner'],
      [2, 'East', 'First'],
      [2, 'east', 'Repeat'],
      ['A1', null, 'Blank team'],
      ['a1', null, 'Blank again'],
      [3, 'West', 'Last'],
    ],
    linked: [['Last']],
    preview: [['Sheet1!3:3', 'Sheet1!2:2']],
  },
  after: {
    rows: [
      ['Code', 'Team', 'Owner'],
      [2, 'East', 'First'],
      ['A1', null, 'Blank team'],
      [3, 'West', 'Last'],
      [null, null, null],
      [null, null, null],
    ],
    linked: [['Last']],
    preview: [],
  },
  refused: [
    {
      why: 'a key outside the range',
      edits: [{ edit: 'deleteRows', rows: people, duplicates: { keys: ['D'] } }],
      says: 'invalid',
    },
  ],
}
const text = 'Sheet1!A1:A2'
const split: Feature = {
  id: 'SH-27',
  discovers: 'spreadsheet.splitText',
  given: [
    {
      edit: 'setCells',
      at: 'Sheet1!A1',
      values: [['"Smith, Ann",12,"said ""yes"""', 'Kept'], ['Lee,=1+1']],
    },
  ],
  change: [{ edit: 'splitText', range: text, delimiter: ',', destination: 'D1' }],
  read: async ({ values, objects }) => ({
    cells: await values('Sheet1!A1:F2'),
    beside: (await objects({ place: text, split: { delimiter: ',' } }))
      .filter((field) => field['kind'] === 'collision')
      .map((field) => [field['place'], field['text']]),
  }),
  before: {
    cells: [
      ['"Smith, Ann",12,"said ""yes"""', 'Kept', null, null, null, null],
      ['Lee,=1+1', null, null, null, null, null],
    ],
    beside: [['Sheet1!B1', '12']],
  },
  after: {
    cells: [
      ['"Smith, Ann",12,"said ""yes"""', 'Kept', null, 'Smith, Ann', '12', 'said "yes"'],
      ['Lee,=1+1', null, null, 'Lee', '=1+1', null],
    ],
    beside: [['Sheet1!B1', '12']],
  },
  refused: [
    {
      why: 'a neighbour in the way',
      edits: [{ edit: 'splitText', range: text, delimiter: ',' }],
      says: 'invalid',
    },
  ],
}
const spaces: Feature = {
  id: 'SH-28',
  discovers: 'spreadsheet.clearCells',
  given: [
    {
      edit: 'setCells',
      at: 'Sheet1!A1',
      values: [
        ['  North   East ', '="  a  b "'],
        ['One  \n two\u00a0\u00a0', 7],
      ],
    },
  ],
  change: [{ edit: 'clearCells', range: 'Sheet1!A1:B2', what: 'spaces' }],
  read: async ({ values, formulas }) => [await values('Sheet1!A1:B2'), await formulas('Sheet1!B1')],
  before: [
    [
      ['  North   East ', '  a  b '],
      ['One  \n two\u00a0\u00a0', 7],
    ],
    [['="  a  b "']],
  ],
  after: [
    [
      ['North East', '  a  b '],
      ['One \n two\u00a0\u00a0', 7],
    ],
    [['="  a  b "']],
  ],
  refused: [
    {
      why: 'a sheet that is not there',
      edits: [{ edit: 'clearCells', range: 'Nowhere!A1', what: 'spaces' }],
      says: 'invalid',
    },
  ],
}
const design: Feature = {
  id: 'SH-29',
  discovers: 'spreadsheet.setTable',
  given: [
    {
      edit: 'setCells',
      at: 'Sheet1!A1',
      values: [
        ['Team', 'Score'],
        ['North', 4],
        ['South', 6],
      ],
    },
    { edit: 'setCells', at: 'Sheet1!E1', values: [['Other'], [1]] },
    { edit: 'setTable', range: 'Sheet1!E1:E2', name: 'Other' },
    { edit: 'setTable', range: 'Sheet1!A1:B3', name: 'Scores', filter: true, style: 'TableStyleMedium9' },
  ],
  change: [
    { edit: 'setCells', at: 'Sheet1!A4', values: [['East', 5]] },
    { edit: 'setTable', table: 'Scores', totals: { Score: 'sum' }, bandedColumns: true },
  ],
  read: async ({ values, look, office }) => {
    const file = unpackFiles(await office()),
      tables = [...file]
        .filter(([path]) => path.startsWith('xl/tables/'))
        .map(([, xml]) => new TextDecoder().decode(xml)),
      xml = tables.find((one) => one.includes('name="Scores"')) ?? '',
      said = (pattern: RegExp) => pattern.exec(xml)?.[1]
    return {
      cells: await values('Sheet1!A1:B5'),
      whole: said(/<table [^>]*ref="([^"]*)"/),
      filter: said(/<autoFilter [^>]*ref="([^"]*)"/),
      stripes: [said(/showRowStripes="([^"]*)"/), said(/showColumnStripes="([^"]*)"/)],
      alike: [
        (await look('Sheet1!A2'))['fill'] === (await look('Sheet1!A4'))['fill'],
        (await look('Sheet1!A4'))['fill'] === null,
      ],
    }
  },
  before: {
    cells: [
      ['Team', 'Score'],
      ['North', 4],
      ['South', 6],
      [null, null],
      [null, null],
    ],
    whole: 'A1:B3',
    filter: 'A1:B3',
    stripes: ['1', '0'],
    alike: [false, true],
  },
  after: {
    cells: [
      ['Team', 'Score'],
      ['North', 4],
      ['South', 6],
      ['East', 5],
      ['Total', 15],
    ],
    whole: 'A1:B5',
    filter: 'A1:B4',
    stripes: ['1', '1'],
    alike: [true, false],
  },
  refused: [
    {
      why: 'a table over another',
      edits: [{ edit: 'setTable', range: 'Sheet1!B1:E2', name: 'Both' }],
      says: 'in_the_way',
    },
  ],
}
const total = '=[@Qty]*[@Price]',
  renamed = '=[@Qty]*[@[Unit price]]'
const columns: Feature = {
  id: 'SH-30',
  discovers: 'spreadsheet.setCells',
  given: [
    {
      edit: 'setCells',
      at: 'Sheet1!A1',
      values: [
        ['Item', 'Qty', 'Price', 'Total'],
        ['Tea', 3, 2, null],
        ['Rice', 5, 4, null],
      ],
    },
    { edit: 'setTable', range: 'Sheet1!A1:D3', name: 'Orders' },
    { edit: 'setCells', at: 'Sheet1!G1', values: [['=SUM(Orders[Price])']] },
  ],
  change: [
    { edit: 'setCells', at: 'Sheet1!D2', values: [[total], [total]] },
    { edit: 'setCells', at: 'Sheet1!A4', values: [['Oil', 7, 10]] },
    { edit: 'setCells', at: 'Sheet1!C1', values: [['Unit price']] },
  ],
  read: async ({ values, formulas }) => ({
    totals: await values('Sheet1!D2:D4'),
    whole: await values('Sheet1!G1'),
    formulas: await formulas('Sheet1!D2:D4'),
    sum: await formulas('Sheet1!G1'),
  }),
  before: {
    totals: [[null], [null], [null]],
    whole: [[6]],
    formulas: [[null], [null], [null]],
    sum: [['=SUM(Orders[Price])']],
  },
  after: {
    totals: [[6], [20], [70]],
    whole: [[16]],
    formulas: [[renamed], [renamed], [renamed]],
    sum: [['=SUM(Orders[Unit price])']],
  },
  refused: [
    {
      why: 'a table that is not there',
      edits: [{ edit: 'setCells', at: 'Sheet1!D2', values: [['=SUM(Returns[Qty])']] }],
      says: 'unsupported',
    },
  ],
}
const features = [unique, split, spaces, design, columns]

it('A11 S01 S11 removes duplicates, splits, cleans spaces and extends tables with their formulas through the installed client [cap:SH-26] [cap:SH-27] [cap:SH-28] [cap:SH-29] [cap:SH-30]', async () => {
  expect(await throughInstalledClient(async () => features)).toBe(
    features.reduce((rows, f) => rows + 11 + f.refused.length, 0),
  )
}, 300_000)

it('A11 S01 S11 gives the same rows, fields, spaces and tables over HTTP and MCP [cap:SH-26] [cap:SH-27] [cap:SH-28] [cap:SH-29] [cap:SH-30]', async () => {
  expect(await overHttpAndMcp(async () => features)).toBe(features.reduce((rows, f) => rows + 11 + f.refused.length, 0))
}, 300_000)
