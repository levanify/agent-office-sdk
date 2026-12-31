import { Schema } from 'effect'
import { Address, Amount, ArtifactId, UserText, type LinkedRange, type LinkedValue } from '@office/core'
import { linesOf, seriesPoints } from './points-of-series.ts'
import { describe, expect, it } from 'vitest'
import { cells, chartIn, inXml, plainData, type ChartAtWork } from './uploaded-chart.ts'

const one = { labels: ['a', 'b', 'c'], series: [{ name: 'A', values: [10, 20, 30] }] },
  mark = (point: number | string): object => ({ series: 'A', points: [{ point, colour: '#C00000', label: 'Key' }] })
const marks = (work: ChartAtWork, series = 'A'): readonly string[] => seriesPoints(work.chart(), series)
const xml = (work: ChartAtWork): string => {
  const pack = work.pack()
  return pack.text(pack.paths.find((p) => /\/charts\/chart[^/]*\.xml$/.test(p)) ?? '') ?? ''
}
type Cell = string | number | null
class Source {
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
const artifact = 'a_model',
  update = (work: ChartAtWork): void => {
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

describe('marks, links and series keep to what they belong to', () => {
  it('H04 H16 keeps a mark with its row when one person marks a point and another replaces the rows', () => {
    const base = chartIn.deck({ data: one })
    for (const [labels, values, left] of [
      [['a', 'b'], [10, 20], []],
      [['c', 'b', 'a'], [30, 20, 10], ['0 colour label']],
      [['x', 'c', 'a', 'b'], [5, 30, 10, 20], ['1 colour label']],
    ] as const) {
      const mine = base.twin().run('setSeries', mark('c')).recorded,
        theirs = base.twin().run('setChartData', { data: { labels, series: [{ name: 'A', values }] } }).recorded
      for (const [first, second] of [
        [mine, theirs],
        [theirs, mine],
      ] as const) {
        const work = base.twin()
        expect(work.also(first)).toBeUndefined()
        const met = work.also(second)
        if (left.length === 0 && second === mine) {
          expect(met).toMatchObject({ refused: 'deleted' })
          continue
        }
        expect([met, marks(work), work.says().notes]).toEqual([undefined, left, []])
      }
    }
  })
  it('H08 S04 keeps the points that two authors marked at once, also when the rows have changed places before', () => {
    const base = chartIn.deck()
    base.run('setChartData', { data: { labels: ['c', 'a', 'b'], series: [{ name: 'A', values: [30, 10, 20] }] } })
    base.run('setSeries', mark('c'))
    const all = ['a', 'b'].map((point) => base.twin().run('setSeries', mark(point)).recorded),
      ends = [all, all.toReversed()].map((order) => {
        const work = base.twin()
        return [...order.map((r) => work.also(r)), marks(work)]
      })
    expect(ends).toEqual(
      [0, 1].map(() => [undefined, undefined, ['0 colour label', '1 colour label', '2 colour label']]),
    )
  })
  it('H16 keeps a mark with its row when another person puts a row above it on the sheet', () => {
    const base = chartIn.sheet(),
      mine = base.twin().run('setSeries', mark('b')).recorded,
      theirs = base.twin().run('insertRows', { before: 'Sheet1!2', count: 1 }).recorded,
      work = base.twin()
    expect([work.also(theirs), work.also(mine), marks(work)]).toEqual([
      undefined,
      undefined,
      [`${work.says().rows.findIndex((r) => r[0] === 'b')} colour label`],
    ])
  })
  it('H16 keeps the marks of a hidden row when the chart changes, and shows them with the row', () => {
    const work = chartIn.sheet()
    work.run('setSeries', mark('b'))
    const { undo } = work.run('setHidden', { rows: ['Sheet1!3:3'], hidden: true })
    expect(marks(work)).toEqual([])
    work.run('setChartText', { title: 'New' })
    work.run('setSeries', { series: 'A', points: [{ point: 2, colour: '#1F3864' }] })
    work.run('setSeries', { series: 'all', kind: 'line' })
    expect([marks(work), work.says().rows.map((r) => r[0])]).toEqual([['1 colour'], ['a', 'c']])
    expect([undo(), marks(work)]).toEqual([undefined, ['1 colour label', '2 colour']])
  })
  it('H16 moves typed labels with their rows', () => {
    const work = chartIn.sheet(),
      texts = (): unknown => linesOf(work.chart())[0]?.labels?.cells?.texts
    work.run('setSeries', { series: 'A', labelTexts: ['one', 'two', 'three'] })
    work.run('insertRows', { before: 'Sheet1!3', count: 1 })
    work.run('setCells', { at: 'Sheet1!A3', values: [['z', 99, 99]] })
    expect(texts()).toEqual(['one', null, 'two', 'three'])
    work.run('deleteRows', { rows: ['Sheet1!3:4'] })
    expect(texts()).toEqual(['one', 'three'])
  })
  it('H05 keeps the marks of every series when a scatter chart becomes columns', () => {
    const work = chartIn.deck({
      kind: 'scatter',
      data: {
        points: [
          { name: 'A', x: [1, 2, 3], y: [4, 5, 6] },
          { name: 'B', x: [1, 2, 3], y: [7, 8, 9] },
        ],
      },
    })
    work.run('setSeries', { series: 'B', points: [{ point: 2, colour: '#CA1234', label: 'Key' }] })
    work.run('setSeries', { series: 'all', kind: 'column' })
    expect([marks(work, 'B'), xml(work).includes('CA1234')]).toEqual([['1 colour label'], true])
  })
  it('H05 gives each series its own colour back after it was a pie', () => {
    const work = chartIn.deck()
    work.run('setSeries', { series: 'A', colour: '#00B050' })
    work.run('setSeries', { series: 'B', colour: '#C00000' })
    work.run('setSeries', { series: 'all', kind: 'pie' })
    work.run('setSeries', { series: 'all', kind: 'doughnut' })
    const again = work.again()
    again.run('setSeries', { series: 'all', kind: 'column' })
    expect(linesOf(again.chart()).map((s) => /val":"([0-9A-F]{6})"/.exec(JSON.stringify(s.look))?.[1])).toEqual([
      '00B050',
      'C00000',
    ])
  })
  it('H06 H13 keeps the error bars of a series on its own sizes when another series changes its place in the workbook', () => {
    const custom =
      '<c:errBars><c:errDir val="y"/><c:errBarType val="plus"/><c:errValType val="cust"/><c:noEndCap val="0"/><c:plus><c:numRef><c:f>Sheet1!$C$2:$C$4</c:f><c:numCache><c:formatCode>General</c:formatCode><c:ptCount val="3"/><c:pt idx="0"><c:v>2</c:v></c:pt><c:pt idx="1"><c:v>3</c:v></c:pt><c:pt idx="2"><c:v>4</c:v></c:pt></c:numCache></c:numRef></c:plus></c:errBars>'
    const work = chartIn.deck().altered(inXml((text) => text.replace('<c:cat>', `${custom}<c:cat>`))),
      before = work.files().workbook
    work.run('setSeries', { series: 'A', axis: 'second' })
    const after = xml(work)
    expect(/<c:plus><c:numRef><c:f>Sheet1!\$C\$2:\$C\$4<\/c:f>/.test(after)).toBe(true)
    if (before !== undefined)
      expect([/Sheet1!\$B\$2/.test(after), after.includes("'Chart data'!$B$2:$B$4")]).toEqual([false, true])
  })
  it('H03 reads each shared range once per refresh and checks access again on the next edit', () => {
    const source = new Source([
      [1, 10],
      [2, 11],
      [3, 12],
    ])
    let reads = 0,
      allowed = true
    const data = { artifact, points: [{ name: 'A', x: 'S!A1:A3', y: 'S!B1:B3' }] }
    const work = chartIn.deck({ kind: 'scatter', data }, (id, address) => {
      reads++
      return allowed ? source.linked(id, address) : undefined
    })
    work.run('addChart', { on: 'Slide 1', kind: 'scatter', name: 'Chart 2', data })
    reads = 0
    source.set([
      [1, 50],
      [2, 11],
      [3, 12],
    ])
    update(work)
    expect(reads).toBe(2)
    for (const n of [1, 2]) expect(work.says(n).rows[0]?.at(-1)).toBe('50')
    allowed = false
    source.set([
      [1, 70],
      [2, 11],
      [3, 12],
    ])
    expect(work.ask('updateLinks', { links: [work.name] })).toHaveProperty('refused')
    expect(reads).toBeGreaterThan(2)
    expect(work.says().rows[0]?.at(-1)).toBe('50')
  })
  it('H03 H05 keeps an annotated bubble with its company ID when duplicate names move and prices change', () => {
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
    work.run('setSeries', mark(1))
    source.set([
      ['s', 'Acme', 2, 3, 7],
      ['n', 'Acme', 4, 5, 99],
    ])
    const { undo } = work.run('updateLinks', { links: 'all' })
    expect(marks(work)).toEqual(['1 colour label'])
    expect(work.says().rows[1]?.at(-1)).toBe('99')
    expect(marks(work.again())).toEqual(['1 colour label'])
    const twin = work.twin()
    source.set([
      ['x', 'Acme', 1, 2, 3],
      ['x', 'Acme', 4, 5, 6],
    ])
    expect(twin.ask('updateLinks', { links: 'all', oldIsFine: true })).toMatchObject({ refused: 'invalid' })
    expect(marks(twin)).toEqual(['1 colour label'])
    source.set([
      ['n', 'Acme', 4, 5, 12],
      ['x', 'Acme', 1, 2, 3],
    ])
    update(twin)
    expect(marks(twin)).toEqual(['0 colour label'])
    expect(undo()).toBeUndefined()
    expect(marks(work)).toEqual(['0 colour label'])
    expect(work.ask('setChartData', { data: { ...data, sourceRevision: 2 } })).toHaveProperty(
      'message',
      expect.stringContaining('revision'),
    )
    source.set([
      ['', 'Acme', 1, 2, 3],
      ['x', 'Acme', 4, 5, 6],
    ])
    expect(work.ask('setChartData', { data })).toHaveProperty('message', expect.stringContaining('ID'))
  })
  it('H03 keeps the links of a chart on their numbers when its points become columns', () => {
    const source = new Source([
        [1, 10],
        [2, 11],
        [3, 12],
      ]),
      work = chartIn.deck(
        { kind: 'scatter', data: { artifact, points: [{ name: 'A', x: 'S!A1:A3', y: 'S!B1:B3' }] } },
        source.linked,
      )
    work.run('setSeries', { series: 'all', kind: 'column' })
    source.set([
      [8, 13],
      [2, 11],
      [3, 12],
    ])
    update(work)
    expect(work.says().rows[0]).toEqual(['8', '13'])
    work.run('setSeries', { series: 'all', kind: 'scatter' })
    source.set([
      [9, 14],
      [2, 11],
      [3, 12],
    ])
    update(work)
    expect(work.says().rows[0]?.slice(-2)).toEqual(['9', '14'])
  })
  it('H03 follows the columns of a linked table, also after their headings changed places', () => {
    const source = new Source([
        ['', 'A', 'B'],
        ['a', 1, 2],
        ['b', 3, 4],
      ]),
      work = chartIn.deck({ data: { artifact, range: 'S!A1:C3' } }, source.linked)
    source.set([
      ['', 'B', 'A'],
      ['a', 1, 2],
      ['b', 3, 4],
    ])
    update(work)
    source.set([
      ['', 'B', 'A'],
      ['a', 111, 222],
      ['b', 3, 4],
    ])
    update(work)
    expect([work.says().columns, work.says().rows[0]]).toEqual([
      ['Label', 'B', 'A'],
      ['a', '111', '222'],
    ])
  })
  it('H02 H03 keeps the links of a football field on low, middle and high', () => {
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
      work = chartIn.deck({ kind: 'football_field', data }, source.linked),
      first = (): unknown => work.says().rows[0]
    const other = work.twin()
    work.run('setFinanceParts', { middle: [20, 21, 22] })
    source.set(rows(13, 40))
    update(work)
    expect(first()).toEqual(['a', '13', '20', '40'])
    source.set(rows(10, 30))
    other.run('setFinanceParts', { high: [80, 81, 82] })
    source.set(rows(13, 40))
    update(other)
    expect(other.says().rows[0]).toEqual(['a', '13', '80'])
  })
  it('H03 H04 follows the rest of its sources after a linked series went', () => {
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
      ),
      { undo } = work.run('removeSeries', { series: 'B' })
    source.set(
      [
        ['a', 111, 2],
        ['b', 20, 3],
      ],
      'C',
    )
    update(work)
    expect(work.says().rows[0]).toEqual(['a', '111'])
    expect(undo).toBeTypeOf('function')
  })
  it('H05 H08 refuses to lose one of two pairs of error bars, and loses it when it may', () => {
    const work = chartIn
      .deck({ kind: 'scatter', data: { points: [{ name: 'A', x: [1, 2, 3], y: [4, 5, 6] }] } })
      .altered(inXml((text) => text.replace('<c:xVal>', `${bars('', '')}<c:xVal>`)))
    expect(work.ask('setSeries', { series: 'all', kind: 'line' })).toMatchObject({ refused: 'would_lose' })
    work.run('setSeries', { series: 'all', kind: 'line', mayLose: true })
    expect([xml(work).split('<c:errBars>').length - 1, xml(work).includes('<c:errDir val="y"/>')]).toEqual([1, true])
  })
  it('H08 writes the parts of a series in their order, however many points have a look', () => {
    const points = Array.from(
        { length: 10_001 },
        (_, i) => `<c:dPt><c:idx val="${i}"/><c:bubble3D val="0"/></c:dPt>`,
      ).join(''),
      many = Array.from({ length: 10_001 }, (_, i) => i + 1)
    const work = chartIn
      .deck({ kind: 'bubble', data: { points: [{ name: 'A', x: many, y: many, size: many }] } })
      .altered(
        inXml((text) =>
          text.replace(/<c:invertIfNegative val="0"\/>(<c:dPt>.*<\/c:dPt>)?/, `<c:invertIfNegative val="0"/>${points}`),
        ),
      )
    work.run('setChartText', { title: 'New' })
    expect(/<c:invertIfNegative val="0"\/><c:dPt><c:idx val="0"\/>/.test(xml(work))).toBe(true)
  }, 240_000)
  it('H07 H08 takes whole numbers where the file holds nothing else', () => {
    const round = chartIn.deck({ kind: 'doughnut' }),
      work = chartIn.deck()
    for (const input of [{ hole: 37.5 }, { turned: 10.5 }])
      expect(round.ask('setChartStyle', input)).toMatchObject({ refused: 'invalid' })
    expect(round.ask('setSeries', { series: 'A', points: [{ point: 1, apart: 3.5 }] })).toMatchObject({
      refused: 'invalid',
    })
    for (const input of [{ gap: 23.5 }, { overlap: 2.5 }])
      expect(work.ask('setChartStyle', input)).toMatchObject({ refused: 'invalid' })
    const uploaded = work.altered(inXml((text) => text.replace(/<c:gapWidth val="\d+"\/>/, '<c:gapWidth val="23.5"/>')))
    uploaded.run('setChartText', { title: 'New' })
    expect(xml(uploaded)).toContain('<c:gapWidth val="24"/>')
  })
  it('H04 H13 refuses a new series when the chart has no number left for one', () => {
    const work = chartIn
      .deck({ data: one })
      .altered(inXml((text) => text.replace('<c:idx val="0"/>', '<c:idx val="4294967295"/>')))
    expect(work.ask('addSeries', { data: { series: [{ name: 'C', values: [7, 8, 9] }] } })).toMatchObject({
      refused: 'invalid',
    })
    work.run('setChartText', { title: 'New' })
    expect(xml(work)).toContain('<c:idx val="4294967295"/>')
  })
  it('H02 refuses markers of another length than the football field has rows', () => {
    const work = chartIn.deck({
      kind: 'football_field',
      data: {
        labels: ['a', 'b', 'c'],
        series: [
          { name: 'Low', values: [1, 2, 3] },
          { name: 'High', values: [10, 20, 30] },
        ],
      },
    })
    for (const high of [[5], [10, 20, 30, 40]])
      expect(work.ask('setFinanceParts', { high })).toMatchObject({ refused: 'different_lengths' })
  })
  it('H04 keeps an average on its series while the cells of that series are empty', () => {
    const work = chartIn.sheet({ data: { range: 'Sheet1!A1:B4' } }),
      average = (): unknown => linesOf(work.chart())[1]?.values.values
    work.run('addSeries', { straight: { averageOf: 'A' } })
    work.run('setCells', { at: 'Sheet1!B2', values: [[null], [null], [null]] })
    work.run('setChartText', { title: 'New' })
    expect(average()).toEqual([null, null, null])
    work.run('setCells', { at: 'Sheet1!B2', values: [[3], [6], [9]] })
    expect(average()).toEqual([6, 6, 6])
  })
  it('H03 H09 saves an average of 513 rows of which every other one is hidden', () => {
    const work = chartIn.sheet()
    work.run('setCells', { at: 'Sheet1!D1', values: Array.from({ length: 513 }, (_, i) => [i + 1]) })
    work.run('setChartData', { data: { series: [{ name: 'A', values: 'Sheet1!D1:D513' }] } })
    work.run('addSeries', { straight: { averageOf: 'A' } })
    work.run('setHidden', {
      rows: Array.from({ length: 256 }, (_, i) => `Sheet1!${2 * i + 2}:${2 * i + 2}`),
      hidden: true,
    })
    expect(linesOf(work.again().chart())[1]?.values.values[0]).toBe(257)
  }, 60_000)
  it('H02 H03 leaves a hidden column out of the totals that Excel works out, and the arrow when no row is left to see', () => {
    const work = chartIn.sheet({ kind: 'stacked_with_totals' })
    work.run('setHidden', { columns: ['Sheet1!B:B'], hidden: true })
    const totals = (): unknown => linesOf(work.chart()).at(-1)?.values.values,
      held = work.pack(),
      helper =
        held.paths
          .filter((p) => /worksheets\/sheet\d+\.xml$/.test(p))
          .map((p) => held.text(p) ?? '')
          .find((t) => t.includes('Stacked numbers')) ?? ''
    expect([totals(), /<v>12<\/v>/.test(helper)]).toEqual([[2, 3, 4], false])
    const growth = chartIn.sheet({ kind: 'growth_line' })
    growth.run('setHidden', { rows: ['Sheet1!2:4'], hidden: true })
    const pack = growth.pack()
    expect(
      pack.paths.filter((p) => /worksheets\/sheet\d+\.xml$/.test(p)).some((p) => /0\.7320/.test(pack.text(p) ?? '')),
    ).toBe(false)
  })
  it('H04 H09 lets the average of an average follow the cells in Excel too', () => {
    const work = chartIn.sheet({ data: { range: 'Sheet1!A1:B4' } })
    work.run('addSeries', { straight: { averageOf: 'A', name: 'First' } })
    work.run('addSeries', { straight: { averageOf: 'First', name: 'Second' } })
    expect(xml(work)).not.toContain('<c:numLit>')
  })
  it('E06 opens a list of points that says more than the chart has without working it out', () => {
    const work = chartIn
        .deck()
        .altered(
          inXml((text) =>
            text.replace(
              '</c:chartSpace>',
              `<c:extLst><c:ext uri="{4C1D0E52-7C1B-4B57-9B4B-0A8D5F2E7A10}"><ao:memory xmlns:ao="https://agentoffice.dev/chart/2026"><ao:points keys="${'0-1048575 '.repeat(200)}"/></ao:memory></c:ext></c:extLst></c:chartSpace>`,
            ),
          ),
        ),
      from = process.memoryUsage().heapUsed
    for (let i = 0; i < 5; i++) work.chart()
    expect([work.says().rows.length, (process.memoryUsage().heapUsed - from) / 1e6 < 60]).toEqual([
      cells.length - 1,
      true,
    ])
  })
  it('H05 keeps its numbers through every kind', () => {
    const work = chartIn.deck({ data: plainData })
    work.run('setSeries', { series: 'all', kind: 'pie' })
    work.run('setSeries', { series: 'all', kind: 'column' })
    expect(work.says().rows[0]).toEqual(['a', '10', '2'])
  })
})

it('H16 keeps marks on linked category IDs through reorder, retry, replacement and undo [cap:BINDING-1]', () => {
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
  work.run('setSeries', mark(1))
  const before = work.says(),
    twin = work.twin()
  source.set([
    ['south', 'Same', null, 21],
    ['north', 'Same', 0, 11],
  ])
  const change = work.run('updateLinks', { links: 'all' })
  expect(work.says().rows).toEqual([
    ['Same', 'missing', '21'],
    ['Same', '0', '11'],
  ])
  expect(marks(work.again())).toEqual(['1 colour label'])
  expect(marks(twin)).toEqual(['0 colour label'])
  const saved = work.twin()
  update(saved)
  expect(marks(saved)).toEqual(['1 colour label'])
  expect(change.undo()).toBeUndefined()
  expect(work.says()).toEqual(before)
  expect(marks(work)).toEqual(['0 colour label'])
  work.run('setChartData', { data })
  expect(marks(work)).toEqual(['1 colour label'])
  work.run('setChartData', { data: { ...data, artifact: 'a_other' } })
  expect(marks(work)).toEqual([])
})

it('H03 refuses ambiguous or incomplete category IDs before changing the saved chart [cap:BINDING-1]', () => {
  const source = new Source([
    ['east', 'Same', 7],
    ['west', 'Same', 10],
  ])
  const data = { artifact, ids: 'S!A1:A2', labels: 'S!B1:B2', series: [{ name: 'A', values: 'S!C1:C2' }] }
  const work = chartIn.deck({ data }, source.linked)
  work.run('setSeries', mark(1))
  const before = work.says()
  expect(work.ask('setChartData', { data: { ...data, ids: 'S!A1' } })).toMatchObject({ refused: 'different_lengths' })
  expect(work.ask('setChartData', { data: { ...data, labels: ['X', 'Y'] } })).toMatchObject({ refused: 'invalid' })
  expect(work.ask('addSeries', { data })).toMatchObject({ refused: 'invalid' })
  for (const id of ['east', ' ', null]) {
    source.set([
      ['east', 'Same', 70],
      [id, 'Same', 100],
    ])
    expect(work.ask('updateLinks', { links: 'all', oldIsFine: true })).toMatchObject({ refused: 'invalid' })
    expect(work.says()).toEqual(before)
    expect(marks(work)).toEqual(['0 colour label'])
  }
  source.set([
    ['west', 'Same', 70],
    ['east', 'Same', null],
  ])
  const lost = work.ask('updateLinks', { links: 'all' })
  expect(lost).toMatchObject({ refused: 'invalid' })
  expect(lost).toHaveProperty('message', expect.stringContaining('now empty or holds an error'))
  expect(work.says()).toEqual(before)
  source.set([
    ['west', 'Same', 70],
    ['east', 'Same', 100],
  ])
  update(work)
  expect(marks(work)).toEqual(['1 colour label'])
})

it('H16 follows a renamed category through rotation and refuses to lose IDs on XY conversion [cap:BINDING-1]', () => {
  const source = new Source([
    ['one', 1, 7],
    ['two', 2, 10],
  ])
  const data = { artifact, ids: 'S!A1:A2', labels: 'S!B1:B2', series: [{ name: 'A', values: 'S!C1:C2' }] }
  const work = chartIn.deck({ data }, source.linked)
  work.run('setSeries', mark(1))
  work.run('setSeries', { series: 'all', kind: 'bar' })
  source.set([
    ['two', 3, 9],
    ['one', 4, 8],
  ])
  update(work)
  expect(marks(work)).toEqual(['1 colour label'])
  expect(work.ask('setSeries', { series: 'all', kind: 'scatter' })).toMatchObject({ refused: 'would_lose' })
  work.run('setSeries', { series: 'all', kind: 'scatter', mayLose: true })
  source.set([
    ['one', 5, 11],
    ['one', 6, 12],
  ])
  update(work)
  expect(work.says().rows[0]?.at(-1)).toBe('11')
})

it('H16 follows linked XY identities through group and row replacement, undo and retry [cap:BINDING-1]', () => {
  const source = new Source([
    ['n', 'Same', 1, 2],
    ['s', 'Same', 3, 4],
    ['n', 'Same', 5, 6],
    ['s', 'Same', 7, 8],
  ])
  const first = { name: 'A', ids: 'S!A1:A2', texts: 'S!B1:B2', x: 'S!C1:C2', y: 'S!D1:D2' }
  const second = { name: 'B', ids: 'S!A3:A4', texts: 'S!B3:B4', x: 'S!C3:C4', y: 'S!D3:D4' }
  const work = chartIn.deck({ kind: 'scatter', data: { artifact, points: [first, second] } }, source.linked)
  work.run('setSeries', mark(1))
  work.run('setSeries', { ...mark(2), series: 'B' })
  source.set([
    ['s', 'Same', 11, 12],
    ['n', 'Same', 13, 14],
    ['n', 'Same', 15, 16],
    ['s', 'Same', 17, 18],
  ])
  const data = { artifact, points: [second, first] },
    change = work.run('setChartData', { data })
  expect(marks(work.again())).toEqual(['1 colour label'])
  expect(marks(work.again(), 'B')).toEqual(['1 colour label'])
  expect(change.undo()).toBeUndefined()
  expect(marks(work)).toEqual(['0 colour label'])
  work.run('setChartData', { data })
  work.run('setChartData', { data })
  expect(marks(work)).toEqual(['1 colour label'])
  source.set([
    ['n', 'Same', 11, 12],
    ['s', 'Same', 13, 14],
    ['s', 'Same', 15, 16],
    ['n', 'Same', 17, 18],
  ])
  update(work)
  expect(marks(work.again())).toEqual(['0 colour label'])
  expect(marks(work.again(), 'B')).toEqual(['0 colour label'])
})

it('H03 retires bubble marks on replacement of an ID range or file with coincident names and IDs [cap:BINDING-1]', () => {
  const source = new Source([
    ['n', 'Same', 2, 3, 4, 'n'],
    ['s', 'Same', 4, 5, 6, 's'],
  ])
  const group = { name: 'A', ids: 'S!A1:A2', texts: 'S!B1:B2', x: 'S!C1:C2', y: 'S!D1:D2', size: 'S!E1:E2' }
  const work = chartIn.deck({ kind: 'bubble', data: { artifact, points: [group] } }, source.linked)
  work.run('setSeries', mark(1))
  for (const data of [
    { artifact: 'a_other', points: [group] },
    { artifact, points: [{ ...group, ids: 'S!F1:F2' }] },
  ]) {
    const copy = work.twin()
    copy.run('setChartData', { data })
    expect.soft(marks(copy.again())).toEqual([])
  }
  source.set([
    ['n', 'Same', 2, 3, 4],
    ['n', 'Same', 4, 5, 6],
  ])
  expect(work.ask('setChartData', { data: { artifact, points: [group] } })).toHaveProperty('refused', 'invalid')
  expect(marks(work)).toEqual(['0 colour label'])
})

it('H03 compares gaps by bubble ID for X, Y and size when the source order changes [cap:BINDING-1]', () => {
  for (const role of [1, 2, 3]) {
    const row = (id: string, missing: boolean) => [id, ...[1, 2, 3].map((i) => (i !== role ? 5 : missing ? null : 0))]
    const source = new Source([row('n', false), row('s', true)])
    const data = { artifact, points: [{ name: 'A', ids: 'S!A1:A2', x: 'S!B1:B2', y: 'S!C1:C2', size: 'S!D1:D2' }] }
    const work = chartIn.deck({ kind: 'bubble', data }, source.linked)
    work.run('setSeries', mark(1))
    const before = work.says()
    source.set([row('s', false), row('n', true)])
    expect(work.ask('updateLinks', { links: 'all' })).toHaveProperty('message', expect.stringContaining('empty'))
    expect(work.says()).toEqual(before)
    source.set([row('s', true), row('n', false)])
    update(work)
    expect(marks(work.again())).toEqual(['1 colour label'])
  }
})
