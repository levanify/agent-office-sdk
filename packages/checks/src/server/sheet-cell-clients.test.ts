import { unpackFiles } from '@office/ooxml'
import { expect, it } from 'vitest'
import { Schema } from 'effect'
import { overHttpAndMcp, throughInstalledClient, type Feature } from './sheet-lifecycle.ts'

const cell = 'Sheet1!A1'
const setCells = (at: string, values: readonly (readonly (string | number)[])[]) =>
  ({ edit: 'setCells', at: `Sheet1!${at}`, values: values.map((row) => [...row]) }) as const
const xmlOf = (file: Uint8Array, path: string) => new TextDecoder().decode(unpackFiles(file).get(path))
const plain = { across: 'general', down: 'bottom', wrap: false, shrink: false, indent: 0, turn: 0 }

const fill: Feature = {
  id: 'SH-08',
  discovers: 'spreadsheet.fillCells',
  given: [
    setCells('A4', [[5]]),
    {
      edit: 'setCells',
      at: 'Sheet1!B4',
      values: [[{ kind: 'date', date: '2024-03-02' }, '=A4*10']],
    },
  ],
  change: [
    { edit: 'fillCells', range: 'Sheet1!A1:B4', direction: 'up', mode: 'series', from: 1 },
    { edit: 'fillCells', range: 'Sheet1!A4:B5', direction: 'down', mode: 'series', from: 1 },
    { edit: 'fillCells', range: 'Sheet1!C1:C4', direction: 'up' },
    { edit: 'fillCells', range: 'Sheet1!C4:C5', direction: 'down' },
  ],
  read: async ({ values, formulas }) => ({
    values: await values('Sheet1!A1:C5'),
    formulas: await formulas('Sheet1!C1:C5'),
  }),
  before: {
    values: [
      [null, null, null],
      [null, null, null],
      [null, null, null],
      [5, 45353, 50],
      [null, null, null],
    ],
    formulas: [[null], [null], [null], ['=A4*10'], [null]],
  },
  after: {
    values: [
      [2, 45350, 20],
      [3, 45351, 30],
      [4, 45352, 40],
      [5, 45353, 50],
      [6, 45354, 60],
    ],
    formulas: [['=A1*10'], ['=A2*10'], ['=A3*10'], ['=A4*10'], ['=A5*10']],
  },
  refused: [
    {
      why: 'nothing to fill',
      edits: [{ edit: 'fillCells', range: 'Sheet1!A3:A4', direction: 'up', from: 2 }],
      says: 'invalid',
    },
  ],
}
const swap = { edit: 'replaceText', find: 'gate', replacement: 'door', matchCase: false, wholeWords: true } as const
const replace: Feature = {
  id: 'SH-09',
  discovers: 'spreadsheet.replaceText',
  given: [
    setCells('A1', [
      ['North gate', 1200, '=B1*2'],
      ['Gateway', 'GATE', '="gate "&B1'],
    ]),
    { edit: 'setStyle', range: 'Sheet1!C1', numberFormat: '#,##0.00' },
  ],
  change: [{ ...swap, formulas: 'leave', in: ['Sheet1!A1:C2'] }],
  read: async ({ values, objects }) => {
    const place = 'Sheet1!A1:C2',
      found = async (text: string, inside: 'value' | 'shown' | 'formula') =>
        (await objects({ place, find: { text, inside } })).map((hit) => hit['place'])
    return {
      cells: await values(place),
      value: await found('2400', 'value'),
      shown: await found('2,400.00', 'shown'),
      formula: await found('b1*2', 'formula'),
      old: await found('gate', 'value'),
    }
  },
  before: {
    cells: [
      ['North gate', 1200, 2400],
      ['Gateway', 'GATE', 'gate 1200'],
    ],
    value: ['Sheet1!C1'],
    shown: ['Sheet1!C1'],
    formula: ['Sheet1!C1'],
    old: ['Sheet1!A1', 'Sheet1!A2', 'Sheet1!B2', 'Sheet1!C2'],
  },
  after: {
    cells: [
      ['North door', 1200, 2400],
      ['Gateway', 'door', 'gate 1200'],
    ],
    value: ['Sheet1!C1'],
    shown: ['Sheet1!C1'],
    formula: ['Sheet1!C1'],
    old: ['Sheet1!A2', 'Sheet1!C2'],
  },
  refused: [
    { why: 'formulas hold the words', edits: [swap], says: 'would_change_formulas' },
    { why: 'words that are nowhere', edits: [{ ...swap, find: 'bridge' }], says: 'invalid' },
  ],
}
const half: Feature = {
  id: 'SH-10',
  discovers: 'spreadsheet.setTextStyle',
  given: [
    setCells('A1', [['Open the report', '="Open"&1']]),
    { edit: 'setTextStyle', at: cell, from: 9, to: 15, font: { italic: true } },
    { edit: 'setHyperlink', at: cell, to: 'https://example.com/report' },
  ],
  change: [{ edit: 'setTextStyle', at: cell, from: 0, to: 4, font: { bold: true, colour: '#C00000' } }],
  read: async ({ cells, office }) => ({
    runs: (await cells(cell))
      .flat()
      .flatMap((one) => one.runs ?? [])
      .map(({ text, font }) => [text, font?.bold === true, font?.italic === true, font?.colour ?? null]),
    link: /<hyperlink [^>]*ref="([A-Z]+[0-9]+)"/.exec(xmlOf(await office(), 'xl/worksheets/sheet1.xml'))?.[1],
  }),
  before: {
    runs: [
      ['Open the ', false, false, null],
      ['report', false, true, null],
    ],
    link: 'A1',
  },
  after: {
    runs: [
      ['Open', true, false, '#C00000'],
      [' the ', false, false, null],
      ['report', false, true, null],
    ],
    link: 'A1',
  },
  refused: [
    {
      why: 'letters past the end',
      edits: [{ edit: 'setTextStyle', at: cell, from: 10, to: 90, font: { bold: true } }],
      says: 'invalid',
    },
    {
      why: 'part of a result',
      edits: [{ edit: 'setTextStyle', at: 'Sheet1!B1', from: 0, to: 2, font: { bold: true } }],
      says: 'invalid',
    },
  ],
}
const format: Feature = {
  id: 'SH-11',
  discovers: 'spreadsheet.setStyle',
  given: [
    setCells('A1', [
      ['A long heading over two lines', 'Total'],
      ['North', 12],
    ]),
  ],
  change: [
    {
      edit: 'setStyle',
      range: 'Sheet1!A1:B2',
      alignment: { wrap: true, across: 'centre', down: 'middle' },
      fill: '#DAEAF8',
      borders: { outline: 'medium', inside: 'thin' },
    },
  ],
  read: async ({ look, values }) => {
    const { alignment, fill: behind, borders } = await look('Sheet1!A1')
    return {
      alignment,
      behind,
      lines: Object.entries(
        Schema.decodeUnknownSync(Schema.Record(Schema.String, Schema.Struct({ kind: Schema.String })))(borders),
      )
        .map(([side, { kind }]) => `${side} ${kind}`)
        .toSorted(),
      next: (await look('Sheet1!B2'))['fill'],
      outside: (await look('Sheet1!C3'))['fill'],
      values: await values('Sheet1!A1:B2'),
    }
  },
  before: {
    alignment: plain,
    behind: null,
    lines: [],
    next: null,
    outside: null,
    values: [
      ['A long heading over two lines', 'Total'],
      ['North', 12],
    ],
  },
  after: {
    alignment: { ...plain, wrap: true, across: 'centre', down: 'middle' },
    behind: '#DAEAF8',
    lines: ['bottom thin', 'left medium', 'right thin', 'top medium'],
    next: '#DAEAF8',
    outside: null,
    values: [
      ['A long heading over two lines', 'Total'],
      ['North', 12],
    ],
  },
  refused: [
    {
      why: 'a colour that is not one',
      edits: [{ edit: 'setStyle', range: cell, fill: '#12' }],
      says: 'invalid',
    },
  ],
}
const codes: Feature = {
  id: 'SH-12',
  discovers: 'spreadsheet.setStyle',
  given: [
    { edit: 'setCells', at: cell, values: [[1234.5, -1200, { kind: 'date', date: '2024-02-29' }, 0.0375]] },
    { edit: 'setStyle', range: 'Sheet1!C1', numberFormat: 'yyyy-mm-dd' },
  ],
  change: [
    { edit: 'setStyle', range: 'Sheet1!A1', numberFormat: '"$"#,##0.00' },
    { edit: 'setStyle', range: 'Sheet1!B1', numberFormat: '#,##0;[Red](#,##0)' },
    { edit: 'setStyle', range: 'Sheet1!C1', numberFormat: '[$-407]d. mmmm yyyy' },
    { edit: 'setStyle', range: 'Sheet1!D1', numberFormat: '0.0%' },
  ],
  read: async ({ values, shown }) => ({ raw: await values('Sheet1!A1:D1'), shown: await shown('Sheet1!A1:D1') }),
  before: { raw: [[1234.5, -1200, 45351, 0.0375]], shown: [[1234.5, -1200, '2024-02-29', 0.0375]] },
  after: {
    raw: [[1234.5, -1200, 45351, 0.0375]],
    shown: [['$1,234.50', '(1,200)', '29. Februar 2024', '3.8%']],
  },
  refused: [
    {
      why: 'a code with an open bracket',
      edits: [{ edit: 'setStyle', range: cell, numberFormat: '0.00 [Red' }],
      says: 'invalid',
    },
  ],
}
const turned: Feature = {
  id: 'SH-13',
  discovers: 'spreadsheet.setStyle',
  given: [setCells('A1', [['Upwards', 'Downwards', 'Stacked', 'Level']])],
  change: [
    { edit: 'setStyle', range: 'Sheet1!A1', alignment: { turn: 60 } },
    { edit: 'setStyle', range: 'Sheet1!B1', alignment: { turn: 180 } },
    { edit: 'setStyle', range: 'Sheet1!C1', alignment: { turn: 255 } },
  ],
  read: async ({ look }) => {
    const turns = []
    for (const at of ['A1', 'B1', 'C1', 'D1'])
      turns.push(
        Schema.decodeUnknownSync(Schema.Struct({ turn: Schema.Finite }))((await look(`Sheet1!${at}`))['alignment'])
          .turn,
      )
    return turns
  },
  before: [0, 0, 0, 0],
  after: [60, 180, 255, 0],
  refused: [
    {
      why: 'an angle that no worksheet has',
      edits: [{ edit: 'setStyle', range: cell, alignment: { turn: 200 } }],
      says: 'invalid',
    },
  ],
}
const features = [fill, replace, half, format, codes, turned]

it('A11 S07 S19 fills backwards, replaces words, styles part of a link and sets borders, codes and angles through the installed client [cap:SH-08] [cap:SH-09] [cap:SH-10] [cap:SH-11] [cap:SH-12] [cap:SH-13]', async () => {
  expect(await throughInstalledClient(async () => features)).toBe(
    features.reduce((rows, f) => rows + 11 + f.refused.length, 0),
  )
}, 300_000)

it('A11 S07 S19 gives the same fills, replacements, styles, codes and angles over HTTP and MCP [cap:SH-08] [cap:SH-09] [cap:SH-10] [cap:SH-11] [cap:SH-12] [cap:SH-13]', async () => {
  expect(await overHttpAndMcp(async () => features)).toBe(features.reduce((rows, f) => rows + 11 + f.refused.length, 0))
}, 300_000)
