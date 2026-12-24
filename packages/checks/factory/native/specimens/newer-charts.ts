import type { DeckEdit } from '@office/deck'
import type { WorkbookEdit } from '@office/sheet'
import { type Claim, deck, document, type Specimen, workbook } from '../specimen.ts'
import { ranges, score, shop, spokes, visits, week } from './newer-charts.data.ts'

type Expected = Readonly<Record<string, string | number | boolean>>
interface Table {
  readonly labels: readonly string[]
  readonly outerLabels?: readonly (readonly string[])[]
  readonly series: readonly { readonly name: string; readonly values: readonly number[] }[]
}
type Kind = 'radar' | 'filled_radar' | 'gauge' | 'candlestick' | 'high_low_close' | 'funnel' | 'treemap' | 'sunburst'
interface Cells {
  readonly at: string
  readonly range: string
  readonly from: Expected
}
interface Drawn {
  readonly kind: Kind
  readonly title: string
  readonly did: string
  readonly data: Table
  readonly cells: Cells
  readonly expected: Expected
}
const cars: Expected = {
    series: 2,
    'series 1 name': 'Car A',
    'series 1 labels': '0=Speed; 1=Price; 2=Style; 3=Range; 4=Comfort',
    'series 1 values': '0=4; 1=3; 2=5; 3=2; 4=4',
    'series 2 name': 'Car B',
    'series 2 values': '0=3; 1=5; 2=2; 3=4; 4=3',
  },
  days = '0=Mon; 1=Tue; 2=Wed; 3=Thu; 4=Fri',
  high = '0=16; 1=15; 2=13; 3=17; 4=18',
  low = '0=9; 1=8; 2=7; 3=11; 4=13',
  close = '0=14; 1=9; 2=12; 3=16; 4=14',
  groups: Expected = {
    series: 1,
    'series 1 name': 'Sales',
    'series 1 labels': '0=Clothes > Shoes; 1=Clothes > Hats; 2=Tech > Phones; 3=Tech > Laptops',
    'series 1 values': '0=30; 1=10; 2=20; 3=40',
    'series 1 labels show names': true,
  }
const classic: readonly Drawn[] = [
  {
    kind: 'radar',
    title: 'Two cars',
    did: 'a radar chart shows two series on five spokes',
    data: spokes,
    cells: {
      at: 'Sheet1!A10',
      range: 'Sheet1!A1:C6',
      from: { 'series 1 labels from': 'Sheet1!$A$2:$A$6', 'series 2 values from': 'Sheet1!$C$2:$C$6' },
    },
    expected: { kinds: 'radarChart', radar: 'marker', ...cars },
  },
  {
    kind: 'filled_radar',
    title: 'Filled cars',
    did: 'a filled radar chart shows two series on five spokes',
    data: spokes,
    cells: {
      at: 'Sheet1!K10',
      range: 'Sheet1!A1:C6',
      from: { 'series 1 labels from': 'Sheet1!$A$2:$A$6', 'series 2 values from': 'Sheet1!$C$2:$C$6' },
    },
    expected: { kinds: 'radarChart', radar: 'filled', ...cars },
  },
  {
    kind: 'gauge',
    title: 'Score of the month',
    did: 'a gauge shows 70 between 0 and 100 on three coloured bands',
    data: score,
    cells: {
      at: 'Sheet1!A31',
      range: 'Sheet1!E1:F6',
      from: {
        'series 1 labels from': "'Chart data'!$B$7:$B$11",
        'series 3 values': '0=0; 1=50; 2=30; 3=20; 4=100',
        'series 4 values': '0=70; 1=30; 2=0; 3=0; 4=100',
      },
    },
    expected: {
      kinds: 'doughnutChart',
      'starts at': 270,
      'series 1 words in labels': '0=70',
      'series 2 words in labels': '1=100; 4=0',
      'series 3 values': '1=50; 2=30; 3=20; 4=100',
      'series 3 point 1 fill': 'accent2',
      'series 3 point 2 fill': 'accent3',
      'series 3 point 3 fill': 'accent4',
      'series 4 values': '0=70; 1=30; 4=100',
      'series 4 point 0 fill': 'accent1',
    },
  },
  {
    kind: 'candlestick',
    title: 'Price of the week',
    did: 'a candlestick chart shows open, high, low and close for five days',
    data: week,
    cells: {
      at: 'Sheet1!K31',
      range: 'Sheet1!H1:L6',
      from: { 'series 1 labels from': 'Sheet1!$H$2:$H$6', 'series 4 values from': 'Sheet1!$L$2:$L$6' },
    },
    expected: {
      kinds: 'stockChart',
      series: 4,
      'series 1 name': 'Open',
      'series 1 labels': days,
      'series 1 values': '0=10; 1=14; 2=9; 3=12; 4=15',
      'series 2 name': 'High',
      'series 2 values': high,
      'series 3 name': 'Low',
      'series 3 values': low,
      'series 4 name': 'Close',
      'series 4 values': close,
      'lines from high to low': true,
      'bars from open to close': true,
      'rising fill': 'bg1',
    },
  },
  {
    kind: 'high_low_close',
    title: 'Range of the week',
    did: 'a high low close chart shows five days without an open',
    data: ranges,
    cells: {
      at: 'Sheet1!A52',
      range: 'Sheet1!N1:Q6',
      from: { 'series 1 labels from': 'Sheet1!$N$2:$N$6', 'series 3 values from': 'Sheet1!$Q$2:$Q$6' },
    },
    expected: {
      kinds: 'stockChart',
      series: 3,
      'series 1 name': 'High',
      'series 1 labels': days,
      'series 1 values': high,
      'series 2 name': 'Low',
      'series 2 values': low,
      'series 3 name': 'Close',
      'series 3 values': close,
      'lines from high to low': true,
      'bars from open to close': false,
    },
  },
]
const newer: readonly Drawn[] = [
  {
    kind: 'funnel',
    title: 'From visit to order',
    did: 'a funnel shows four falling numbers',
    data: visits,
    cells: {
      at: 'Sheet1!A10',
      range: 'Sheet1!A1:B5',
      from: { 'series 1 labels from': 'Sheet1!$A$2:$A$5', 'series 1 values from': 'Sheet1!$B$2:$B$5' },
    },
    expected: {
      kinds: 'funnel',
      series: 1,
      'series 1 name': 'People',
      'series 1 labels': '0=Visits; 1=Baskets; 2=Orders; 3=Returns',
      'series 1 values': '0=900; 1=420; 2=180; 3=25',
      'series 1 labels show value': true,
    },
  },
  {
    kind: 'treemap',
    title: 'Sales by group',
    did: 'a treemap shows four items in two groups',
    data: shop,
    cells: {
      at: 'Sheet1!K10',
      range: 'Sheet1!D1:F5',
      from: { 'series 1 labels from': 'Sheet1!$D$2:$E$5', 'series 1 values from': 'Sheet1!$F$2:$F$5' },
    },
    expected: { kinds: 'treemap', ...groups },
  },
  {
    kind: 'sunburst',
    title: 'Sales in rings',
    did: 'a sunburst shows four items in two groups',
    data: shop,
    cells: {
      at: 'Sheet1!A31',
      range: 'Sheet1!D1:F5',
      from: { 'series 1 labels from': 'Sheet1!$D$2:$E$5', 'series 1 values from': 'Sheet1!$F$2:$F$5' },
    },
    expected: { kinds: 'sunburst', ...groups },
  },
]

const rowsOf = (table: Table): (string | number)[][] => [
  [...(table.outerLabels ?? []).map(() => 'Group'), 'Label', ...table.series.map(({ name }) => name)],
  ...table.labels.map((label, n) => [
    ...(table.outerLabels ?? []).map((level) => level[n] ?? ''),
    label,
    ...table.series.map(({ values }) => values[n] ?? 0),
  ]),
]
const typedIn = ({ labels, outerLabels, series }: Table) => ({
  labels: [...labels],
  outerLabels: outerLabels?.map((level) => [...level]),
  series: series.map(({ name, values }) => ({ name, values: [...values] })),
})
const inExcel = (charts: readonly Drawn[]): Uint8Array =>
  workbook(
    charts.map(({ data, cells }): WorkbookEdit => ({
      edit: 'setCells',
      at: cells.range.split(':')[0] ?? '',
      values: rowsOf(data),
    })),
    charts.map(({ kind, title, cells }): WorkbookEdit => ({
      edit: 'addChart',
      on: cells.at,
      kind,
      title,
      data: { range: cells.range, seriesIn: 'columns' },
    })),
    [{ edit: 'setPageSetup', sheet: 'Sheet1', fitWide: 1, fitTall: 1 }],
  )
const inPowerPoint = (charts: readonly Drawn[]): Uint8Array =>
  deck(
    charts.map((): DeckEdit => ({ edit: 'addSlide', where: 'end', layout: 'Blank' })),
    charts.map(({ kind, title, data }, n): DeckEdit => ({
      edit: 'addChart',
      on: 'Slide ' + (n + 1),
      kind,
      title,
      data: typedIn(data),
    })),
  )
const inWord = (charts: readonly Drawn[]): Uint8Array =>
  document(
    charts.map(({ kind, title, data }) => ({
      edit: 'addChart' as const,
      where: 'end' as const,
      kind,
      title,
      data: typedIn(data),
    })),
  )
const under = (place: string, facts: Expected): Expected =>
  Object.fromEntries(Object.entries(facts).map(([key, value]) => [place + ' ' + key, value]))
const programs = [
  {
    program: 'Excel',
    make: inExcel,
    place: (n: number) => 'Sheet1 chart ' + n,
    also: ({ cells }: Drawn) => cells.from,
    page: () => 1,
    whole: (count: number): Expected => ({ 'Sheet1 charts': count, 'names shown': 'none' }),
  },
  {
    program: 'PowerPoint',
    make: inPowerPoint,
    place: (n: number) => 'Slide ' + n + ' chart 1',
    also: (): Expected => ({}),
    page: (n: number) => n,
    whole: (count: number): Expected => ({ slides: count }),
  },
  {
    program: 'Word',
    make: inWord,
    place: (n: number) => 'chart ' + n,
    also: (): Expected => ({}),
    page: undefined,
    whole: (): Expected => ({}),
  },
] as const
const files = [
  { name: 'new-kinds-classic', charts: classic, printed: true },
  { name: 'new-kinds-newer-format', charts: newer, printed: false },
]
export const newerCharts: readonly Specimen[] = programs.flatMap(({ program, make, place, also, page, whole }) =>
  files.map(({ name, charts, printed }) => ({
    name,
    program,
    make: () => make(charts),
    claims: charts.map((one, n): Claim => ({
      line: 'H14',
      caps: program === 'Excel' ? ['SH-55'] : [],
      did: one.did,
      file: {
        ...(n === 0 ? whole(charts.length) : {}),
        ...under(place(n + 1), { title: one.title, ...one.expected, ...also(one) }),
      },
      ...(printed && page !== undefined ? { printed: { ['page ' + page(n + 1) + ' says ' + one.title]: true } } : {}),
    })),
  })),
)
