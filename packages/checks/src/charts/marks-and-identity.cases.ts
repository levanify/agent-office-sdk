import { Schema } from 'effect'
import { Address, Amount, ArtifactId, UserText, type LinkedRange, type LinkedValue } from '@office/core'
import { seriesPoints } from './points-of-series.ts'
import { chartIn, inXml, type ChartAtWork } from './uploaded-chart.ts'

export const one = { labels: ['a', 'b', 'c'], series: [{ name: 'A', values: [10, 20, 30] }] }
export const mark = (point: number | string): object => ({
  series: 'A',
  points: [{ point, colour: '#C00000', label: 'Key' }],
})
export const marks = (work: ChartAtWork, series = 'A'): readonly string[] => seriesPoints(work.chart(), series)
export const xml = (work: ChartAtWork): string => {
  const pack = work.pack()
  return pack.text(pack.paths.find((p) => /\/charts\/chart[^/]*\.xml$/.test(p)) ?? '') ?? ''
}
export const sheetsIn = (work: ChartAtWork): readonly string[] => {
  const pack = work.pack()
  return pack.paths.filter((p) => /worksheets\/sheet\d+\.xml$/.test(p)).map((p) => pack.text(p) ?? '')
}
type Cell = string | number | null
export class Source {
  #rows: readonly (readonly Cell[])[]
  #gone = ''
  constructor(rows: readonly (readonly Cell[])[]) {
    this.#rows = rows
  }
  set(rows: readonly (readonly Cell[])[], gone = ''): void {
    this.#rows = rows
    this.#gone = gone
  }
  readonly linked = (artifact: string, address: string): LinkedRange | undefined => {
    const read = /^S!([A-Z])(\d+)(?::([A-Z])(\d+))?$/.exec(address)
    if (read === null || read[1] === this.#gone) return undefined
    const [, a = 'A', top = '1', b = a, end = top] = read,
      rows = this.#rows
        .slice(Number(top) - 1, Number(end))
        .map((row) => row.slice(a.charCodeAt(0) - 65, b.charCodeAt(0) - 64))
    const value = (c: Cell): LinkedValue =>
      typeof c === 'number'
        ? { kind: 'number', number: Schema.decodeUnknownSync(Amount)(c) }
        : c === null
          ? { kind: 'missing' }
          : { kind: 'text', text: Schema.decodeUnknownSync(UserText)(c) }
    return {
      artifact: Schema.decodeUnknownSync(ArtifactId)(artifact),
      address: Schema.decodeUnknownSync(Address)(address),
      revision: 1,
      mark: JSON.stringify(rows),
      format: undefined,
      rows: rows.map((r) => r.map(value)),
      shown: rows.map((r) => r.map((c) => String(c ?? ''))),
      old: false,
    }
  }
}
export const artifact = 'a_model'
export const update = (work: ChartAtWork): void => {
  work.run('updateLinks', { links: 'all' })
}
const bars = (low: string, high: string): string =>
  ['x', 'y']
    .map(
      (way) =>
        `<c:errBars><c:errDir val="${way}"/><c:errBarType val="both"/><c:errValType val="fixedVal"/><c:noEndCap val="0"/><c:val val="1"/></c:errBars>`,
    )
    .join('') +
  low +
  high

export function linkedCategories() {
  const source = new Source([
    ['north', 'Same', 0, 10],
    ['south', 'Same', null, 20],
  ])
  const data = {
    artifact,
    ids: 'S!A1:A2',
    labels: 'S!B1:B2',
    series: [
      { name: 'A', values: 'S!C1:C2' },
      { name: 'B', values: 'S!D1:D2' },
    ],
  }
  const work = chartIn.deck({ data }, source.linked)
  return { source, data, work }
}

export function linkedIds() {
  const source = new Source([
    ['east', 'Same', 7],
    ['west', 'Same', 10],
  ])
  const data = { artifact, ids: 'S!A1:A2', labels: 'S!B1:B2', series: [{ name: 'A', values: 'S!C1:C2' }] }
  const work = chartIn.deck({ data }, source.linked)
  return { source, data, work }
}

export function renamedIds() {
  const source = new Source([
    ['one', 1, 7],
    ['two', 2, 10],
  ])
  const data = { artifact, ids: 'S!A1:A2', labels: 'S!B1:B2', series: [{ name: 'A', values: 'S!C1:C2' }] }
  const work = chartIn.deck({ data }, source.linked)
  return { source, work }
}

export function linkedPairs() {
  const source = new Source([
    ['n', 'Same', 1, 2],
    ['s', 'Same', 3, 4],
    ['n', 'Same', 5, 6],
    ['s', 'Same', 7, 8],
  ])
  const first = { name: 'A', ids: 'S!A1:A2', texts: 'S!B1:B2', x: 'S!C1:C2', y: 'S!D1:D2' }
  const second = { name: 'B', ids: 'S!A3:A4', texts: 'S!B3:B4', x: 'S!C3:C4', y: 'S!D3:D4' }
  const work = chartIn.deck({ kind: 'scatter', data: { artifact, points: [first, second] } }, source.linked)
  return { source, first, second, work }
}

export function linkedBubbles() {
  const source = new Source([
    ['n', 'Same', 2, 3, 4, 'n'],
    ['s', 'Same', 4, 5, 6, 's'],
  ])
  const group = { name: 'A', ids: 'S!A1:A2', texts: 'S!B1:B2', x: 'S!C1:C2', y: 'S!D1:D2', size: 'S!E1:E2' }
  const work = chartIn.deck({ kind: 'bubble', data: { artifact, points: [group] } }, source.linked)
  return { source, group, work }
}

export function annotatedBubble() {
  const source = new Source([
    ['n', 'Acme', 2, 3, 4],
    ['s', 'Acme', 4, 5, 6],
  ])
  const data = {
    artifact,
    sourceRevision: 1,
    points: [{ name: 'A', ids: 'S!A1:A2', texts: 'S!B1:B2', x: 'S!C1:C2', y: 'S!D1:D2', size: 'S!E1:E2' }],
  }
  const work = chartIn.deck({ kind: 'bubble', data }, source.linked)
  return { source, data, work }
}

export const ownErrorBars =
  '<c:errBars><c:errDir val="y"/><c:errBarType val="plus"/><c:errValType val="cust"/><c:noEndCap val="0"/><c:plus><c:numRef><c:f>Sheet1!$C$2:$C$4</c:f><c:numCache><c:formatCode>General</c:formatCode><c:ptCount val="3"/><c:pt idx="0"><c:v>2</c:v></c:pt><c:pt idx="1"><c:v>3</c:v></c:pt><c:pt idx="2"><c:v>4</c:v></c:pt></c:numCache></c:numRef></c:plus></c:errBars>'

export function bubbleOfManyLooks() {
  const points = Array.from(
      { length: 10_001 },
      (_, i) => `<c:dPt><c:idx val="${i}"/><c:bubble3D val="0"/></c:dPt>`,
    ).join(''),
    many = Array.from({ length: 10_001 }, (_, i) => i + 1)
  return chartIn
    .deck({ kind: 'bubble', data: { points: [{ name: 'A', x: many, y: many, size: many }] } })
    .altered(
      inXml((text) =>
        text.replace(/<c:invertIfNegative val="0"\/>(<c:dPt>.*<\/c:dPt>)?/, `<c:invertIfNegative val="0"/>${points}`),
      ),
    )
}

export const chartOfManyKeys = () =>
  chartIn
    .deck()
    .altered(
      inXml((text) =>
        text.replace(
          '</c:chartSpace>',
          `<c:extLst><c:ext uri="{4C1D0E52-7C1B-4B57-9B4B-0A8D5F2E7A10}"><ao:memory xmlns:ao="https://agentoffice.dev/chart/2026"><ao:points keys="${'0-1048575 '.repeat(200)}"/></ao:memory></c:ext></c:extLst></c:chartSpace>`,
        ),
      ),
    )

export const footballField = () =>
  chartIn.deck({
    kind: 'football_field',
    data: {
      labels: ['a', 'b', 'c'],
      series: [
        { name: 'Low', values: [1, 2, 3] },
        { name: 'High', values: [10, 20, 30] },
      ],
    },
  })

export const twoScatters = () =>
  chartIn.deck({
    kind: 'scatter',
    data: {
      points: [
        { name: 'A', x: [1, 2, 3], y: [4, 5, 6] },
        { name: 'B', x: [1, 2, 3], y: [7, 8, 9] },
      ],
    },
  })

export function linkedPoints() {
  const source = new Source([
      [1, 10],
      [2, 11],
      [3, 12],
    ]),
    work = chartIn.deck(
      { kind: 'scatter', data: { artifact, points: [{ name: 'A', x: 'S!A1:A3', y: 'S!B1:B3' }] } },
      source.linked,
    )
  return { source, work }
}

export function linkedTable() {
  const source = new Source([
      ['', 'A', 'B'],
      ['a', 1, 2],
      ['b', 3, 4],
    ]),
    work = chartIn.deck({ data: { artifact, range: 'S!A1:C3' } }, source.linked)
  return { source, work }
}

export function linkedFootballField() {
  const rows = (low: number, high: number): readonly (readonly Cell[])[] => [
      [low, high],
      [11, 31],
      [12, 32],
    ],
    source = new Source(rows(10, 30))
  const data = {
      artifact,
      labels: ['a', 'b', 'c'],
      series: [
        { name: 'Low', values: 'S!A1:A3' },
        { name: 'High', values: 'S!B1:B3' },
      ],
    },
    work = chartIn.deck({ kind: 'football_field', data }, source.linked)
  return { rows, source, work }
}

export function twoLinkedSeries() {
  const source = new Source([
      ['a', 10, 2],
      ['b', 20, 3],
    ]),
    work = chartIn.deck(
      {
        data: {
          artifact,
          labels: 'S!A1:A2',
          series: [
            { name: 'A', values: 'S!B1:B2' },
            { name: 'B', values: 'S!C1:C2' },
          ],
        },
      },
      source.linked,
    )
  return { source, work }
}

export const scatterWithTwoBars = () =>
  chartIn
    .deck({ kind: 'scatter', data: { points: [{ name: 'A', x: [1, 2, 3], y: [4, 5, 6] }] } })
    .altered(inXml((text) => text.replace('<c:xVal>', `${bars('', '')}<c:xVal>`)))

export function bubblesWithGap(role: number) {
  const row = (id: string, missing: boolean) => [id, ...[1, 2, 3].map((i) => (i !== role ? 5 : missing ? null : 0))]
  const source = new Source([row('n', false), row('s', true)])
  const data = { artifact, points: [{ name: 'A', ids: 'S!A1:A2', x: 'S!B1:B2', y: 'S!C1:C2', size: 'S!D1:D2' }] }
  const work = chartIn.deck({ kind: 'bubble', data }, source.linked)
  return { row, source, work }
}
