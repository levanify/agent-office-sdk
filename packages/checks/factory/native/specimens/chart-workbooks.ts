import type { WorkbookEdit } from '@office/sheet'
import { type Specimen, workbook } from '../specimen.ts'

const figures: WorkbookEdit = {
  edit: 'setCells',
  at: 'Sheet1!A1',
  values: [
    ['Year', 'Cargo', 'Ferries', 'Share'],
    ['2024', 100, 40, 0.4],
    ['2025', -20, null, 0.5],
    ['2026', 130, 60, 0.6],
  ],
}
const chart = (kind: 'column' | 'bar' | 'line', at: string): WorkbookEdit => ({
  edit: 'addChart',
  on: 'Sheet1!' + at,
  kind,
  title: 'Traffic as ' + kind,
  data: { range: 'Sheet1!A1:C4' },
})
const change = (
  name: string,
  line: string,
  did: string,
  edits: readonly (readonly WorkbookEdit[])[],
  file: Readonly<Record<string, string | number | boolean>>,
  caps: readonly string[] = [],
): Specimen => ({
  name,
  program: 'Excel',
  make: () => workbook([figures], [chart('column', 'F1')], ...edits),
  claims: [{ line, caps, did, file }],
})
const one = 'Sheet1 chart 1'
export const chartWorkbooks: readonly Specimen[] = [
  {
    name: 'charts',
    program: 'Excel',
    make: () =>
      workbook([
        figures,
        chart('column', 'F1'),
        chart('bar', 'F20'),
        chart('line', 'F40'),
        {
          edit: 'addChart',
          on: 'Sheet1!F60',
          kind: 'pie',
          title: 'Shares',
          data: { labels: 'Sheet1!A2:A4', series: [{ name: '=Sheet1!D1', values: 'Sheet1!D2:D4' }] },
        },
        {
          edit: 'addChart',
          on: 'Sheet1!P1',
          kind: 'scatter',
          title: 'Two companies',
          data: {
            points: [
              { name: 'First', x: 'Sheet1!B2:B4', y: 'Sheet1!D2:D4' },
              { name: 'Second', x: 'Sheet1!C2:C4', y: 'Sheet1!D2:D4' },
            ],
          },
        },
      ]),
    claims: [
      {
        line: 'H01',
        caps: ['SH-55'],
        did: 'column, bar, line and pie charts are made from cells with a negative value and a blank',
        printed: { 'page 1 says Traffic as column': true, 'page 1 says Traffic as line': true },
        file: {
          'Sheet1 charts': 5,
          'Sheet1 chart 1 kinds': 'barChart',
          'Sheet1 chart 1 series 1 direction': 'col',
          'Sheet1 chart 1 title': 'Traffic as column',
          'Sheet1 chart 1 series': 2,
          'Sheet1 chart 1 series 1 name': 'Cargo',
          'Sheet1 chart 1 series 1 values from': 'Sheet1!$B$2:$B$4',
          'Sheet1 chart 1 series 1 values': '0=100; 1=-20; 2=130',
          'Sheet1 chart 1 series 1 labels': '0=2024; 1=2025; 2=2026',
          'Sheet1 chart 1 series 2 values': '0=40; 2=60',
          'Sheet1 chart 2 series 1 direction': 'bar',
          'Sheet1 chart 3 kinds': 'lineChart',
          'Sheet1 chart 4 kinds': 'pieChart',
          'Sheet1 chart 4 series': 1,
        },
      },
      {
        line: 'H15',
        did: 'each series of a scatter chart has its own x and y',
        file: {
          'Sheet1 chart 5 kinds': 'scatterChart',
          'Sheet1 chart 5 series 1 x from': 'Sheet1!$B$2:$B$4',
          'Sheet1 chart 5 series 1 y from': 'Sheet1!$D$2:$D$4',
          'Sheet1 chart 5 series 2 x from': 'Sheet1!$C$2:$C$4',
          'Sheet1 chart 5 series 2 y': '0=0.4; 1=0.5; 2=0.6',
        },
      },
    ],
  },
  change(
    'chart-data',
    'H03',
    'the chart is given one column and two rows less',
    [[{ edit: 'setChartData', chart: 'Sheet1!Chart 1', data: { range: 'Sheet1!A1:B3' } }]],
    {
      [one + ' series']: 1,
      [one + ' series 1 values from']: 'Sheet1!$B$2:$B$3',
      [one + ' series 1 values']: '0=100; 1=-20',
    },
  ),
  change(
    'chart-series',
    'H04',
    'a series is added and moved to the front, and another is removed',
    [
      [
        {
          edit: 'addSeries',
          chart: 'Sheet1!Chart 1',
          data: { series: [{ name: '=Sheet1!D1', values: 'Sheet1!D2:D4' }] },
        },
      ],
      [{ edit: 'moveSeries', chart: 'Sheet1!Chart 1', series: 'Share', to: 1 }],
      [{ edit: 'removeSeries', chart: 'Sheet1!Chart 1', series: 'Ferries' }],
    ],
    {
      [one + ' series']: 2,
      [one + ' series 1 name']: 'Share',
      [one + ' series 1 name from']: 'Sheet1!$D$1',
      [one + ' series 2 name']: 'Cargo',
    },
    ['SH-55'],
  ),
  change(
    'chart-kind',
    'H05',
    'one series becomes a line',
    [[{ edit: 'setSeries', chart: 'Sheet1!Chart 1', series: 'Ferries', kind: 'line' }]],
    {
      [one + ' kinds']: 'barChart lineChart',
      [one + ' series 1 kind']: 'barChart',
      [one + ' series 2 kind']: 'lineChart',
      [one + ' series 2 name']: 'Ferries',
    },
    ['SH-55'],
  ),
  change(
    'chart-axes',
    'H06',
    'a series moves to a second axis and the first axis gets limits, a unit and a format',
    [
      [
        { edit: 'setSeries', chart: 'Sheet1!Chart 1', series: 'Ferries', kind: 'line', axis: 'second' },
        {
          edit: 'setAxis',
          chart: 'Sheet1!Chart 1',
          axis: 'values',
          least: -50,
          most: 200,
          format: '#,##0',
          title: 'Ships',
        },
      ],
    ],
    {
      [one + ' axes']: 4,
      [one + ' axis 2 least']: -50,
      [one + ' axis 2 most']: 200,
      [one + ' axis 2 format']: '#,##0',
      [one + ' axis 2 title']: 'Ships',
    },
  ),
  change(
    'chart-text',
    'H07',
    'the title, legend, labels, colours and a table below are changed',
    [
      [
        { edit: 'setChartText', chart: 'Sheet1!Chart 1', title: 'Cargo fell once', legend: 'bottom', table: true },
        { edit: 'setChartStyle', chart: 'Sheet1!Chart 1', colours: ['#174664', { theme: 'accent2' }] },
      ],
    ],
    {
      [one + ' title']: 'Cargo fell once',
      [one + ' legend']: 'b',
      [one + ' table']: true,
      [one + ' series 1 fill']: '174664',
      [one + ' series 2 fill']: 'accent2',
    },
  ),
  change(
    'chart-marks',
    'H16',
    'one point is coloured by hand and a row is inserted above it',
    [
      [{ edit: 'setSeries', chart: 'Sheet1!Chart 1', series: 'Cargo', points: [{ point: '2025', colour: '#C00000' }] }],
      [{ edit: 'insertRows', before: 'Sheet1!3', values: [['2024b', 50, 5, 0.1]] }],
    ],
    {
      [one + ' series 1 values']: '0=100; 1=50; 2=-20; 3=130',
      [one + ' series 1 values from']: 'Sheet1!$B$2:$B$5',
      [one + ' series 1 point 2 fill']: 'C00000',
    },
  ),
  {
    name: 'finance-charts',
    program: 'Excel',
    make: () =>
      workbook([
        {
          edit: 'setCells',
          at: 'Sheet1!A1',
          values: [
            ['Step', 'Amount'],
            ['2024', 100],
            ['New trade', 40],
            ['Lost trade', -60],
            ['2025', 80],
          ],
        },
        {
          edit: 'addChart',
          on: 'Sheet1!F1',
          kind: 'bridge',
          title: 'From 2024 to 2025',
          data: { range: 'Sheet1!A1:B5' },
          totals: ['2024', '2025'],
        },
        {
          edit: 'setCells',
          at: 'Sheet1!A10',
          values: [
            ['Year', 'North', 'South'],
            ['2024', 1, 2],
            ['2025', 3, 4],
          ],
        },
        {
          edit: 'addChart',
          on: 'Sheet1!F30',
          kind: 'stacked_with_totals',
          title: 'Both berths',
          data: { range: 'Sheet1!A10:C12' },
        },
      ]),
    claims: [
      {
        line: 'H02',
        did: 'a bridge and a stacked chart with totals are made',
        file: {
          'Sheet1 charts': 2,
          'Sheet1 chart 1 title': 'From 2024 to 2025',
          'Sheet1 chart 2 title': 'Both berths',
          'Sheet1 chart 2 series 1 values': '0=1; 1=3',
          'Sheet1 chart 2 series 2 values': '0=2; 1=4',
        },
      },
    ],
  },
]
