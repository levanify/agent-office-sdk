import type { WorkbookEdit } from '@office/sheet'
import { type Claim, deck, document, type Specimen, workbook } from '../specimen.ts'

const costs: WorkbookEdit = {
  edit: 'setCells',
  at: 'Sheet1!A1',
  values: [
    ['Day', 'Sales', 'Costs', 'Over', 'Under'],
    ['Mon', 110, 5, 6, 1],
    ['Tue', 150, 7, 0, 2],
    ['Wed', 200, 9, 11, 5],
  ],
}
const quarters = (lastRevenue: number) => ({
  labels: ['Q1', 'Q2', 'Q3'],
  series: [
    { name: 'Revenue', values: [112, 131, lastRevenue] },
    { name: 'Costs', values: [94, 101, 108] },
    { name: 'Margin', values: [18, 30, 52] },
  ],
})
const columnsAndLine = (chart: string): NonNullable<Claim['file']> => ({
  [chart + ' kinds']: 'barChart lineChart',
  [chart + ' title']: 'Revenue and margin',
  [chart + ' series']: 3,
  [chart + ' series 1 labels']: '0=Q1; 1=Q2; 2=Q3',
  [chart + ' series 1 kind']: 'barChart',
  [chart + ' series 2 kind']: 'barChart',
  [chart + ' series 3 name']: 'Margin',
  [chart + ' series 3 kind']: 'lineChart',
  [chart + ' series 3 values']: '0=18; 1=30; 2=52',
})
export const analysisCharts: readonly Specimen[] = [
  {
    name: 'fit-and-error-bars',
    program: 'Excel',
    make: () =>
      workbook(
        [costs],
        [{ edit: 'addChart', on: 'Sheet1!G2', kind: 'line', title: 'Costs', data: { range: 'Sheet1!A1:C4' } }],
        [
          {
            edit: 'setSeries',
            chart: 'Sheet1!Chart 1',
            series: 'Costs',
            axis: 'second',
            fit: 'linear',
            errors: { plusRange: 'Sheet1!D2:D4', minusRange: 'Sheet1!E2:E4' },
          },
        ],
      ),
    claims: [
      {
        line: 'S22',
        caps: ['SH-60'],
        did: 'one line of a chart gets a fitted line on a second axis and paired error bars that read their sizes from cells',
        printed: { 'page 1 says 250 200 150': true },
        file: {
          'Sheet1 chart 1 axes': 4,
          'Sheet1 chart 1 series 1 name': 'Sales',
          'Sheet1 chart 1 series 1 measured on': 'l',
          'Sheet1 chart 1 series 2 name': 'Costs',
          'Sheet1 chart 1 series 2 measured on': 'r',
          'Sheet1 chart 1 series 2 trend': 'linear',
          'Sheet1 chart 1 series 2 error bars': 'both',
          'Sheet1 chart 1 series 2 error plus from': 'Sheet1!$D$2:$D$4',
          'Sheet1 chart 1 series 2 error plus': '0=6; 1=0; 2=11',
          'Sheet1 chart 1 series 2 error minus from': 'Sheet1!$E$2:$E$4',
          'Sheet1 chart 1 series 2 error minus': '0=1; 1=2; 2=5',
        },
      },
    ],
  },
  {
    name: 'chart-sheet',
    program: 'Excel',
    make: () =>
      workbook(
        [costs],
        [{ edit: 'addChart', on: 'Sheet1!G2', kind: 'line', title: 'Costs', data: { range: 'Sheet1!A1:C4' } }],
        [{ edit: 'moveChartToSheet', chart: 'Sheet1!Chart 1', name: 'Dashboard', position: 1 }],
      ),
    claims: [
      {
        line: 'S09',
        caps: ['SH-57'],
        did: 'a chart is moved onto a sheet of its own in front of its numbers',
        printed: { 'page 1 says 250 200': true, 'page 1 says Mon Tue Wed': true },
        file: {
          sheets: 'Dashboard | Sheet1',
          'Dashboard is': 'chartsheet',
          'Dashboard charts': 1,
          'Dashboard chart 1 kinds': 'lineChart',
          'Dashboard chart 1 title': 'Costs',
          'Dashboard chart 1 series': 2,
          'Dashboard chart 1 series 1 values from': 'Sheet1!$B$2:$B$4',
          'Dashboard chart 1 series 2 values': '0=5; 1=7; 2=9',
          'Sheet1 is': 'worksheet',
          'Sheet1 charts': 0,
        },
      },
    ],
  },
  {
    name: 'bins-and-quartiles',
    program: 'Excel',
    make: () =>
      workbook([
        {
          edit: 'setCells',
          at: 'Sheet1!A1',
          values: [[5, 20], [1, 3], [6, 1], [6, 4], [0, 6], [0, 2], [0, 5], [6]],
        },
        {
          edit: 'setCells',
          at: 'Sheet1!C1',
          values: [
            ['=COUNTIF(A1:A8,"<=0")', '=QUARTILE.EXC(B1:B7,1)'],
            ['=COUNTIFS(A1:A8,">0",A1:A8,"<=3")', '=MEDIAN(B1:B7)'],
            ['=COUNTIF(A1:A8,">3")', '=QUARTILE.EXC(B1:B7,3)'],
          ],
        },
        {
          edit: 'addChart',
          on: 'Sheet1!F1',
          kind: 'column',
          title: 'Histogram',
          snapshotBins: [0, 3],
          data: { series: [{ values: 'Sheet1!A1:A8' }] },
        },
        {
          edit: 'addChart',
          on: 'Sheet1!F20',
          kind: 'combo',
          title: 'Pareto',
          snapshotBins: [0, 3],
          data: { series: [{ values: 'Sheet1!A1:A8' }] },
        },
        {
          edit: 'addChart',
          on: 'Sheet1!F40',
          kind: 'scatter',
          title: 'Spread',
          snapshotBox: { median: 'exclude' },
          data: { series: [{ values: 'Sheet1!B1:B7' }] },
        },
      ]),
    claims: [
      {
        line: 'S22',
        caps: ['SH-58'],
        did: 'a histogram and a ranked one show the counts that Excel calculates, drawn as ordinary column and line charts and not as the own histogram kind of Excel',
        printed: { 'page 1 says Histogram': true, 'page 1 says Pareto': true },
        file: {
          'Sheet1!C1 value': 3,
          'Sheet1!C2 value': 1,
          'Sheet1!C3 value': 4,
          'Sheet1 chart 1 title': 'Histogram',
          'Sheet1 chart 1 kinds': 'barChart',
          'Sheet1 chart 1 series 1 values': '0=3; 1=1; 2=4',
          'Sheet1 chart 2 title': 'Pareto',
          'Sheet1 chart 2 kinds': 'barChart lineChart',
          'Sheet1 chart 2 series 1 values': '0=4; 1=3; 2=1',
          'Sheet1 chart 2 series 2 values': '0=0.5; 1=0.875; 2=1',
          'Sheet1 chart 2 series 2 measured on': 'r',
        },
      },
      {
        line: 'S22',
        caps: ['SH-58'],
        did: 'a box with whiskers shows the quartiles and the median that Excel calculates and one value far outside, drawn as an ordinary point chart and not as the own box kind of Excel',
        printed: { 'page 1 says Spread': true },
        file: {
          'Sheet1!D1 value': 2,
          'Sheet1!D2 value': 4,
          'Sheet1!D3 value': 6,
          'Sheet1 chart 3 title': 'Spread',
          'Sheet1 chart 3 kinds': 'scatterChart',
          'Sheet1 chart 3 series 1 name': 'Quartiles',
          'Sheet1 chart 3 series 1 y': '0=2; 1=2; 2=6; 3=6; 4=2',
          'Sheet1 chart 3 series 2 name': 'Median',
          'Sheet1 chart 3 series 2 y': '0=4; 1=4',
          'Sheet1 chart 3 series 5 name': 'Outliers',
          'Sheet1 chart 3 series 5 y': '0=20',
        },
      },
    ],
  },
  {
    name: 'word-chart',
    program: 'Word',
    make: () =>
      document(
        [{ edit: 'insertBlocks', where: 'end', blocks: [{ paragraph: 'Revenue grew each quarter.' }] }],
        [{ edit: 'addChart', where: 'end', kind: 'combo', title: 'Revenue and margin', data: quarters(148) }],
        [{ edit: 'setChartData', chart: 'chart 1', data: quarters(160) }],
      ),
    claims: [
      {
        line: 'W09',
        caps: ['DO-41'],
        did: 'a chart of columns and a line stands in a document, and one of its values is changed',
        printed: { 'page 1 says Q1 Q2 Q3': true, 'page 1 says 180 60 160 50': true },
        file: {
          ...columnsAndLine('chart 1'),
          'chart 1 series 1 name': 'Revenue',
          'chart 1 series 1 values': '0=112; 1=131; 2=160',
          'chart 1 series 2 name': 'Costs',
          'chart 1 series 2 values': '0=94; 1=101; 2=108',
        },
      },
    ],
  },
  {
    name: 'slide-chart',
    program: 'PowerPoint',
    make: () =>
      deck(
        [{ edit: 'addSlide', where: 'end', layout: 'Title Only', title: 'Results' }],
        [
          {
            edit: 'addChart',
            on: 'Slide 1',
            position: { x: 60, y: 130, width: 520, height: 300 },
            kind: 'combo',
            title: 'Revenue and margin',
            data: quarters(148),
          },
        ],
        [{ edit: 'setChartData', chart: 'Slide 1/Chart 2', data: quarters(160) }],
        [{ edit: 'moveSeries', chart: 'Slide 1/Chart 2', series: 'Costs', to: 'earlier' }],
      ),
    claims: [
      {
        line: 'D12',
        caps: ['SL-32'],
        did: 'a chart of columns and a line stands on a slide, one of its values is changed and its second column series moves to the front',
        printed: { 'page 1 says Q1 Q2 Q3': true, 'page 1 says 180 60 160 50': true },
        file: {
          ...columnsAndLine('Slide 1 chart 1'),
          'Slide 1 chart 1 series 1 name': 'Costs',
          'Slide 1 chart 1 series 1 values': '0=94; 1=101; 2=108',
          'Slide 1 chart 1 series 2 name': 'Revenue',
          'Slide 1 chart 1 series 2 values': '0=112; 1=131; 2=160',
        },
      },
    ],
  },
]
