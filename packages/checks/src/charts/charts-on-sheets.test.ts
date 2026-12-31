import { Schema } from 'effect'
import { Address, Amount, ArtifactId, isRefusal, type Context, type Refusal } from '@office/core'
import {
  chartSays,
  drawChart,
  loadFonts,
  plainTheme,
  openChart,
  shelfContext,
  type Chart,
  type ChartSays,
  type FontBook,
} from '@office/draw'
import { attribute, element, everyElement, OfficePackage, readXml, type Element } from '@office/ooxml'
import {
  chartsRead,
  emptyWorkbook,
  readSheet,
  readWorkbook,
  sheet as sheetType,
  SheetMetrics,
  viewInstructions,
  writeWorkbook,
  type Workbook,
} from '@office/sheet'
import { readFile } from 'node:fs/promises'
import { beforeAll, describe, expect, it } from 'vitest'
import { putBack } from './put-back.ts'

const table = [
  ['Year', 'Cloud', 'Devices', 'Step'],
  ['2021', 120, 80, 200],
  ['2022', 150, 70, 30],
  ['2023', 190, 65, 255],
]
type Undo = () => void
interface Book {
  readonly book: Workbook
  readonly ask: (name: string, input: unknown) => Refusal | Undo
  readonly run: (name: string, input: unknown) => Undo
  readonly add: (kind: string, data: unknown) => Undo
  readonly chart: (name?: string) => Chart
  readonly says: (name?: string) => ChartSays
  readonly saved: () => Uint8Array
  readonly again: () => Book
  readonly xml: () => string
}
function opened(book: Workbook, context: Context = shelfContext()): Book {
  const ask = (name: string, input: unknown): Refusal | Undo => {
    const ready = sheetType.listed(name)?.prepare(book, input, context),
      done = ready === undefined || isRefusal(ready) ? ready : ready.run(book)
    if (done === undefined) throw new Error(`There is no ${name}`)
    if (isRefusal(done)) return done
    const step = sheetType.inverses.find((i) => i.name === done.edit)
    return () => {
      if (step !== undefined) putBack(step, book, done.recorded)
    }
  }
  const run = (name: string, input: unknown): Undo => {
    const done = ask(name, input)
    if (typeof done !== 'function') throw new Error(`${name} was refused: ${done.message}`)
    return done
  }
  const chart = (name = 'Sheet1!Chart 1'): Chart => {
    const { charts } = chartsRead(book),
      at = charts.find(name),
      files = isRefusal(at) ? undefined : charts.files(at),
      found = files === undefined ? undefined : openChart(files)
    if (found?.kind !== 'editable') throw new Error(`There is no chart called ${name}`)
    return found.chart
  }
  const saved = (): Uint8Array => writeWorkbook(book, { copy: 'full', now: context.now }).bytes
  return {
    book,
    ask,
    run,
    chart,
    saved,
    add: (kind, data) => run('addChart', { on: 'Sheet1!F2', kind, title: 'Growth', data }),
    says: (name) => chartSays(chart(name)),
    again: () => opened(readWorkbook(saved(), { title: 'Charts', zone: 'UTC' }).book),
    xml: () => {
      const pack = OfficePackage.open(saved())
      return pack.paths
        .filter((p) => p.startsWith('xl/charts/'))
        .map((p) => pack.text(p) ?? '')
        .join('\n')
    },
  }
}
function newBook(context?: Context): Book {
  const file = opened(emptyWorkbook('Charts'), context)
  file.run('setCells', { at: 'Sheet1!A1', values: table })
  return file
}
const whole = { range: 'Sheet1!A1:C4' }
const colours = (chart: Chart): readonly string[] => {
  const { plot } = chart.spec
  return plot.kind === 'axes'
    ? plot.groups.flatMap((g) => g.series.flatMap((s) => s.points.map((p) => `${plot.rows.keys.indexOf(p.key)}`)))
    : []
}
const red = { points: [{ point: '2022', colour: '#C00000' }] }
let fonts: FontBook
beforeAll(async () => {
  fonts = await loadFonts((file) => readFile(new URL(`../../../draw/fonts/${file}`, import.meta.url)))
})

describe('charts on a sheet', () => {
  it('H12 shows the cells it stands for, and follows them when they change', () => {
    const file = newBook()
    file.add('column', whole)
    expect(file.says()).toMatchObject({
      kind: 'column',
      title: 'Growth',
      columns: ['Label', 'Cloud', 'Devices'],
      rows: [
        ['2021', '120', '80'],
        ['2022', '150', '70'],
        ['2023', '190', '65'],
      ],
    })
    file.run('setCells', { at: 'Sheet1!B3', values: [[155]] })
    expect(file.says().rows[1]).toEqual(['2022', '155', '70'])
    expect(file.again().says()).toEqual(file.says())
  })
  it('H09 saves the numbers of the cells with the chart, also when a cell changed after the last edit of the chart', () => {
    const file = newBook()
    file.add('column', whole)
    const next = file.again()
    next.run('setCells', { at: 'Sheet1!B3', values: [[987]] })
    expect(next.xml()).toContain('<c:v>987</c:v>')
    expect(next.xml()).not.toContain('<c:v>150</c:v>')
  })
  it('H06 shows a number below zero that is typed into a chart of ours that starts at zero, and saves it so', () => {
    const file = newBook(),
      least = (at: Book): number | undefined => {
        const { plot } = at.chart().spec
        return plot.kind === 'axes' ? plot.first.y.least : undefined
      }
    file.run('setCells', { at: 'Sheet1!B2', values: [[90], [95], [100]] })
    file.add('column', { range: 'Sheet1!A1:B4' })
    expect([least(file), least(file.again())]).toEqual([0, 0])
    const back = file.run('setCells', { at: 'Sheet1!B3', values: [[-5]] })
    expect([least(file), least(file.again())]).toEqual([undefined, undefined])
    back()
    expect([least(file), least(file.again())]).toEqual([0, 0])
  })
  it('H14 draws a white area and a grey frame for a chart on a sheet whose file does not say how its area looks, and follows a file that does', () => {
    const file = newBook()
    file.add('column', whole)
    const { charts } = chartsRead(file.book),
      at = charts.find('Sheet1!Chart 1'),
      held = isRefusal(at) ? undefined : charts.files(at)
    const area = (looks: readonly Element[], on: 'sheet' | 'page'): readonly unknown[] => {
      const found =
        held === undefined
          ? undefined
          : openChart({
              ...held,
              xml: {
                ...held.xml,
                children: [...held.xml.children.filter((c) => typeof c === 'string' || c.name !== 'c:spPr'), ...looks],
              },
            })
      if (found?.kind !== 'editable') throw new Error('The chart cannot be read')
      return drawChart(
        found.chart,
        { x: 0, y: 0, width: 480, height: 288 },
        fonts,
        plainTheme(),
        on,
      ).instructions.filter((i) => i.kind === 'path' && i.path.startsWith('M0 0H480'))
    }
    expect(area([], 'sheet')).toMatchObject([
      { fill: { colour: '#FFFFFF' }, stroke: { colour: '#898989', width: 0.75 } },
    ])
    expect(area([], 'page')).toEqual([])
    expect(
      area([element('c:spPr', {}, [element('a:noFill'), element('a:ln', {}, [element('a:noFill')])])], 'sheet'),
    ).toEqual([])
  })
  it('H14 keeps a minimum of zero that stands in a file beside a number below zero, because Excel does', () => {
    const file = newBook()
    file.run('setCells', { at: 'Sheet1!B2', values: [[90], [-5], [100]] })
    file.add('column', { range: 'Sheet1!A1:B4' })
    file.run('setAxis', { chart: 'Sheet1!Chart 1', axis: 'values', least: 0 })
    file.run('setCells', { at: 'Sheet1!B2', values: [[80]] })
    expect(file.says().notes.join()).toContain('Some numbers lie outside the value axis, which was set to start at 0')
    expect(file.again().says().notes).toEqual(file.says().notes)
  })
  it('H09 leaves a chart that nobody changed as it is, byte for byte', () => {
    const file = newBook()
    file.add('bar', whole)
    const next = file.again(),
      before = file.xml()
    next.run('setCells', { at: 'Sheet1!A30', values: [['A note']] })
    expect(next.xml()).toBe(before)
    next.run('setChartText', { chart: 'Sheet1!Chart 1', title: 'Another title' })()
    expect(next.xml()).toBe(before)
  })
  it('H16 keeps a red point with its row when rows are inserted, deleted and put back', () => {
    const file = newBook()
    file.add('column', { range: 'Sheet1!A1:B4' })
    file.run('setSeries', { chart: 'Sheet1!Chart 1', series: 'Cloud', ...red })
    expect(colours(file.chart())).toEqual(['1'])
    const insert = file.run('insertRows', { before: 'Sheet1!3', count: 2 })
    expect(colours(file.chart())).toEqual(['3'])
    expect(colours(file.again().chart())).toEqual(['3'])
    insert()
    const remove = file.run('deleteRows', { rows: ['Sheet1!2:2'] })
    expect(colours(file.chart())).toEqual(['0'])
    remove()
    const lost = file.run('deleteRows', { rows: ['Sheet1!3:3'] })
    expect(colours(file.chart())).toEqual([])
    file.run('setChartText', { chart: 'Sheet1!Chart 1', title: 'While the row is gone' })()
    lost()
    expect(colours(file.chart())).toEqual(['1'])
  })
  it('H16 draws computed bridge endpoints and keeps the missing input distinct across an XLSX round trip', () => {
    const file = newBook()
    file.run('setCells', { at: 'Sheet1!D2', values: [[null], [-130], [-30]] })
    file.add('bridge', { labels: 'Sheet1!A2:A4', series: [{ name: 'Step', values: 'Sheet1!D2:D4' }] })
    expect(file.says().rows[0]).toEqual(['2021', '100', 'yes'])
    const opened = file.again()
    expect(opened.says()).toEqual(file.says())
    opened.run('setCells', { at: 'Sheet1!D4', values: [[-35]] })
    expect(opened.says().rows[0]).toEqual(['2021', '95', 'yes'])
    expect(opened.xml()).toContain('<c:v>95</c:v>')
    const finance = opened.chart().spec.finance
    expect(finance?.kind === 'bridge' && finance.steps.values[0]).toBeNull()
    opened.run('setCells', { at: 'Sheet1!D4', values: [[null]] })
    expect(opened.says().rows[0]).toEqual(['2021', 'missing', 'yes'])
    expect(opened.says().rows[2]).toEqual(['2023', 'missing', 'yes'])
    opened.run('setCells', { at: 'Sheet1!D2', values: [[100], [10], [null]] })
    expect(opened.says().rows[2]).toEqual(['2023', '110', 'yes'])
    expect(opened.again().says()).toEqual(opened.says())
  })
  it('H16 keeps the totals of a bridge with their rows, and works its bars out again from the cells', () => {
    const file = newBook()
    file.add('bridge', { labels: 'Sheet1!A2:A4', series: [{ name: 'Step', values: 'Sheet1!D2:D4' }] })
    const before = file.says()
    expect(before).toMatchObject({
      kind: 'bridge',
      rows: [
        ['2021', '200', 'yes'],
        ['2022', '30', ''],
        ['2023', '255', 'yes'],
      ],
    })
    expect(before.notes.join(' ')).toContain('255')
    file.run('insertRows', { before: 'Sheet1!4', count: 1 })
    file.run('setCells', { at: 'Sheet1!A4', values: [['2022 H2', null, null, 25]] })
    expect(file.says()).toMatchObject({
      kind: 'bridge',
      rows: [
        ['2021', '200', 'yes'],
        ['2022', '30', ''],
        ['2022 H2', '25', ''],
        ['2023', '255', 'yes'],
      ],
    })
    expect(file.says().notes.join(' ')).not.toContain('255')
    expect(file.again().says()).toEqual(file.says())
  })
  it('H03 leaves hidden rows out, as Excel does, and brings them back', () => {
    const file = newBook()
    file.add('column', whole)
    file.run('setHidden', { rows: ['Sheet1!3:3'], hidden: true })
    expect(file.says().rows.map((r) => r[0])).toEqual(['2021', '2023'])
    expect(file.again().says()).toEqual(file.says())
    file.run('setHidden', { rows: ['Sheet1!3:3'], hidden: false })
    expect(file.says().rows).toHaveLength(3)
  })
  it('H03 keeps the last numbers and says nothing wrong when the cells of a chart are deleted', () => {
    const file = newBook()
    file.add('column', { range: 'Sheet1!A1:B4' })
    const back = file.run('deleteColumns', { columns: ['Sheet1!B:B'] })
    expect(file.says().rows.map((r) => r[1])).toEqual(['120', '150', '190'])
    expect(file.xml()).toContain('#REF!')
    back()
    expect(file.xml()).toContain('Sheet1!$B$2:$B$4')
  })
  it('H12 follows a sheet that gets another name, and a copied sheet shows its own cells', () => {
    const file = newBook()
    file.add('line', whole)
    file.run('renameSheet', { sheet: 'Sheet1', name: "Bob's plan" })
    expect(file.xml()).toContain("'Bob''s plan'!$B$2:$B$4")
    file.run('copySheet', { sheet: "Bob's plan", name: 'Copy' })
    file.run('setCells', { at: 'Copy!B2', values: [[999]] })
    expect(file.says('Copy!Chart 1').rows[0]).toEqual(['2021', '999', '80'])
    expect(file.says("'Bob''s plan'!Chart 1").rows[0]).toEqual(['2021', '120', '80'])
    expect(file.again().says('Copy!Chart 1')).toEqual(file.says('Copy!Chart 1'))
  })
  it('H10 changes a copy and leaves the original alone', () => {
    const file = newBook()
    file.add('column', whole)
    const before = file.says()
    file.run('copyChart', { chart: 'Sheet1!Chart 1', to: 'Sheet1!F30', name: 'Second' })
    file.run('setSeries', { chart: 'Sheet1!Second', series: 'all', kind: 'line' })
    file.run('removeSeries', { chart: 'Sheet1!Second', series: 'Devices' })
    expect(file.says()).toEqual(before)
    expect(file.again().says('Sheet1!Second')).toMatchObject({ kind: 'line', columns: ['Label', 'Cloud'] })
  })
  it('H02 makes every finance chart from cells, and opens each of them again as the same chart', () => {
    for (const [kind, data] of [
      ['stacked_with_totals', whole],
      ['combo', whole],
      ['growth_line', whole],
      ['bridge', { labels: 'Sheet1!A2:A4', series: [{ name: 'Step', values: 'Sheet1!D2:D4' }] }],
      [
        'football_field',
        {
          labels: 'Sheet1!A2:A4',
          series: [
            { name: 'Low', values: 'Sheet1!C2:C4' },
            { name: 'High', values: 'Sheet1!D2:D4' },
          ],
        },
      ],
    ] as const) {
      const file = newBook(),
        ready = file.ask('addChart', { on: 'Sheet1!F2', kind, data })
      if (kind === 'football_field') {
        expect(ready).toMatchObject({ refused: 'invalid' })
        continue
      }
      expect(typeof ready, kind).toBe('function')
      expect(file.again().says(), kind).toEqual(file.says())
    }
  })
  it('H01 tells an agent what a chart shows, when it reads the chart by its name', () => {
    const file = newBook()
    file.add('column', whole)
    const outline = (place: string | undefined): readonly string[] => {
      const part = readSheet(file.book, { what: 'outline', place, after: undefined, limit: 50, role: 'editor' })
      return isRefusal(part) ? [] : (part.outline?.map((o) => o.title) ?? [])
    }
    expect(outline(undefined)).toContain('Chart Chart 1: column, "Growth"')
    expect(outline('Sheet1!Chart 1')[0]?.split('\n').slice(1)).toEqual([
      'Label | Cloud | Devices',
      '2021 | 120 | 80',
      '2022 | 150 | 70',
      '2023 | 190 | 65',
    ])
  })
  it('H13 refuses to change a chart on a protected sheet, and a chart that is not there', () => {
    const file = newBook()
    file.add('column', whole)
    expect(file.ask('setChartText', { chart: 'Sheet1!Chart 7', title: 'x' })).toMatchObject({ refused: 'invalid' })
    file.run('protectSheet', { sheet: 'Sheet1', on: true })
    expect(file.ask('setChartText', { chart: 'Sheet1!Chart 1', title: 'x' })).toMatchObject({ refused: 'invalid' })
    expect(file.says().title).toBe('Growth')
  })
  it('H03 takes numbers from another file with a link, and takes them again with updateLinks and with setChartData', () => {
    let value = 10
    const linked: Context['linked'] = (artifact, address) => ({
      artifact: Schema.decodeUnknownSync(ArtifactId)(artifact),
      address: Schema.decodeUnknownSync(Address)(address),
      revision: 1,
      mark: `${address}|1`,
      format: '0',
      rows: [
        [{ kind: 'number', number: Schema.decodeUnknownSync(Amount)(value) }],
        [{ kind: 'number', number: Schema.decodeUnknownSync(Amount)(20) }],
      ],
      shown: [[String(value)], ['20']],
      old: value === 99,
    })
    const file = newBook(shelfContext(linked)),
      data = { artifact: 'a_model', labels: ['One', 'Two'], series: [{ name: 'Linked', values: 'Model!B2:B3' }] }
    file.add('column', data)
    expect(file.book.margin.links).toHaveLength(1)
    expect(file.says().rows).toEqual([
      ['One', '10'],
      ['Two', '20'],
    ])
    value = 11
    file.run('updateLinks', { links: 'all' })
    expect(file.says().rows[0]).toEqual(['One', '11'])
    value = 12
    file.run('setChartData', { chart: 'Sheet1!Chart 1', data })
    expect(file.says().rows[0]).toEqual(['One', '12'])
    expect(file.book.margin.links).toHaveLength(1)
    value = 99
    expect(file.ask('setChartData', { chart: 'Sheet1!Chart 1', data })).toMatchObject({ refused: 'unconfirmed' })
  })
  it('S17 draws the charts of a sheet from its cells, and says what it leaves out', () => {
    const file = newBook()
    file.add('column', whole)
    const [on] = file.book.sheets
    if (on === undefined) throw new Error('A workbook has a sheet')
    const metrics = new SheetMetrics(file.book, on, fonts),
      seen = { left: 0, top: 0, width: 2_000, height: 2_000 },
      inside = (): number => {
        return JSON.stringify(viewInstructions(file.book, on, seen, metrics)).length
      }
    const shown = inside(),
      gone = file.run('deleteShapes', {
        sheet: 'Sheet1',
        shapes: file.book.sheets[0]?.parts.drawings.map((d) => d.id) ?? [],
      })
    metrics.changed()
    expect(shown - inside()).toBeGreaterThan(1_000)
    gone()
    metrics.changed()
    expect(inside()).toBe(shown)
    file.run('setHidden', { rows: ['Sheet1!4:4'], hidden: true })
    metrics.changed()
    expect(inside()).not.toBe(shown)
  })
  it('H12 moves, sizes and deletes a chart on the sheet, and puts each back', () => {
    const file = newBook(),
      place = (): string => JSON.stringify(file.book.sheets[0]?.parts.drawings.map((d) => d.anchor))
    file.add('column', whole)
    const id = file.book.sheets[0]?.parts.drawings[0]?.id ?? '',
      before = place(),
      moved = file.run('placeOnSheet', { shape: id, at: 'Sheet1!B12', right: 4, down: 2, width: 300, height: 200 })
    expect(place()).not.toBe(before)
    expect(file.again().says()).toEqual(file.says())
    moved()
    expect(place()).toBe(before)
    const gone = file.run('deleteShapes', { sheet: 'Sheet1', shapes: [id] })
    expect(file.xml()).toBe('')
    gone()
    expect(file.says().title).toBe('Growth')
  })
  it('H09 writes each chart with a place on its sheet, so that no chart is left without one', () => {
    const file = newBook()
    for (const kind of ['column', 'line', 'pie']) file.run('addChart', { on: 'Sheet1!F2', kind, data: whole })
    const saved = OfficePackage.open(file.saved()),
      drawing = saved.paths.find((p) => p.startsWith('xl/drawings/drawing')) ?? '',
      text = saved.text(drawing),
      tree: Element | undefined = text === undefined ? undefined : readXml(text)
    const ids =
      tree === undefined
        ? []
        : [...everyElement(tree)].filter((e) => e.name === 'c:chart').map((e) => attribute(e, 'r:id') ?? '')
    expect(new Set(ids).size).toBe(3)
    expect(
      saved
        .relations(drawing)
        .filter((r) => r.type.endsWith('/chart'))
        .map((r) => r.id)
        .sort(),
    ).toEqual([...ids].sort())
  })
})
