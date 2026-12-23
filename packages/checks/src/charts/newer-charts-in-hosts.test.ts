import { chartKinds, drawChart, loadFonts, plainTheme, type FontBook } from '@office/draw'
import { child, everyElement, type OfficePackage, readXml, writeXml } from '@office/ooxml'
import { readFile } from 'node:fs/promises'
import { beforeAll, describe, expect, it } from 'vitest'
import { chartIn, type ChartAtWork } from './uploaded-chart.ts'

let fonts: FontBook
beforeAll(async () => {
  fonts = await loadFonts((file) => readFile(new URL(`../../../draw/fonts/${file}`, import.meta.url)))
})
const newer = ['funnel', 'treemap', 'sunburst'],
  relation = 'http://schemas.microsoft.com/office/2014/relationships/chartEx',
  content = 'application/vnd.ms-office.chartex+xml',
  graphic = 'http://schemas.microsoft.com/office/drawing/2014/chartex'
const goods = {
  labels: ['Shoes', 'Hats', 'Phones', 'Laptops'],
  outerLabels: [['Clothes', 'Clothes', 'Tech', 'Tech']],
  series: [{ name: 'Sales', values: [30, 10, 20, 40] }],
}
const flat = { labels: goods.labels, series: goods.series }
interface Host {
  readonly name: string
  readonly make: () => ChartAtWork
  readonly place: object
  readonly holder: RegExp
  readonly data: (kind: string) => object
  readonly change: object
  readonly gone: (work: ChartAtWork) => object
  readonly removes: string
}
const own = (kind: string): object => (kind === 'funnel' ? flat : goods)
const hosts: readonly Host[] = [
  {
    name: 'deck',
    make: () => chartIn.deck(),
    place: { on: 'Slide 1' },
    holder: /^ppt\/slides\/[^/]+\.xml$/,
    data: own,
    change: { ...flat, series: [{ name: 'Sales', values: [30, 10, 20, 90] }] },
    gone: () => ({ shapes: ['Slide 1/Chart 2'] }),
    removes: 'deleteShapes',
  },
  {
    name: 'document',
    make: () => chartIn.text(),
    place: { where: 'end' },
    holder: /^word\/document\.xml$/,
    data: own,
    change: { ...flat, series: [{ name: 'Sales', values: [30, 10, 20, 90] }] },
    gone: (work) => ({ blocks: [`paragraph ${paragraphsIn(work.pack())}`] }),
    removes: 'deleteBlocks',
  },
  {
    name: 'sheet',
    make: () => {
      const work = chartIn.sheet()
      work.run('setCells', {
        at: 'Sheet1!A10',
        values: [
          ['Group', 'Item', 'Sales'],
          ['Clothes', 'Shoes', 30],
          ['Clothes', 'Hats', 10],
          ['Tech', 'Phones', 20],
          ['Tech', 'Laptops', 40],
        ],
      })
      return work
    },
    place: { on: 'Sheet1!H30' },
    holder: /^xl\/drawings\/drawing\d+\.xml$/,
    data: (kind) => ({ range: kind === 'funnel' ? 'Sheet1!B10:C14' : 'Sheet1!A10:C14' }),
    change: { labels: 'Sheet1!B11:B13', series: [{ name: '=Sheet1!C10', values: 'Sheet1!C11:C13' }] },
    gone: () => ({ shapes: ['Sheet1!Chart 2'] }),
    removes: 'deleteShapes',
  },
]
function hostNamed(name: string): Host {
  const host = hosts.find((h) => h.name === name)
  if (host === undefined) throw new Error(`There is no ${name}`)
  return host
}
const paragraphsIn = (pack: OfficePackage): number =>
  [...everyElement(readXml(pack.text('word/document.xml') ?? '<a/>'))].filter((e) => e.name === 'w:p').length
const second = (work: ChartAtWork): object => ({
  chart: work.name.replace(/1$/, '2'),
})
const partsOf = (work: ChartAtWork): readonly string[] =>
  work.pack().paths.filter((path) => /\/charts\/[^/]*\.xml$/.test(path) && work.pack().contentType(path) === content)
const holding = (work: ChartAtWork, holder: RegExp): string => {
  const pack = work.pack()
  return pack.paths
    .filter((path) => holder.test(path))
    .map((path) => pack.text(path) ?? '')
    .join('')
}
const relationsTo = (pack: OfficePackage, part: string): readonly string[] =>
  pack.paths.flatMap((path) =>
    pack
      .relations(path)
      .filter((r) => r.target === part)
      .map((r) => r.type),
  )
function added(
  host: Host,
  kind: string,
  data = host.data(kind),
): { readonly work: ChartAtWork; readonly result: unknown } {
  const work = host.make()
  return {
    work,
    result: work.ask('addChart', {
      ...host.place,
      name: 'Chart 2',
      kind,
      data,
      title: 'What we sell',
    }),
  }
}
const shown = (work: ChartAtWork): number =>
  drawChart(work.chart(2), { x: 0, y: 0, width: 480, height: 300 }, fonts, plainTheme()).targets.length

describe('funnel, treemap and sunburst in the three kinds of file', () => {
  for (const host of hosts) {
    it(`H14 keeps each as the chart of Office 2016 in a ${host.name}, and draws it after reopening [cap:SH-55]`, () => {
      expect(chartKinds).toEqual(expect.arrayContaining(newer))
      for (const kind of newer) {
        const { work, result } = added(host, kind)
        expect(result, kind).toHaveProperty('recorded')
        const again = work.again(),
          parts = partsOf(again),
          pack = again.pack(),
          held = holding(again, host.holder)
        expect(parts, kind).toHaveLength(1)
        expect(relationsTo(pack, parts[0] ?? ''), kind).toEqual([relation])
        expect(held, kind).toContain(`uri="${graphic}"`)
        expect(held, kind).toContain('<mc:AlternateContent')
        expect(held, kind).toContain('<mc:Fallback')
        expect(held, kind).toContain(`Requires="${kind === 'funnel' ? 'cx2' : 'cx1'}"`)
        const xml = pack.text(parts[0] ?? '') ?? ''
        expect(xml, kind).toContain(`layoutId="${kind}"`)
        expect(xml.includes('<cx:externalData'), kind).toBe(host.name !== 'sheet')
        expect(again.files(2).workbook !== undefined, kind).toBe(host.name !== 'sheet')
        const group = (name: string): string => (kind === 'funnel' ? '' : `${name} `)
        expect(again.says(2), kind).toMatchObject({
          kind,
          title: 'What we sell',
          rows: [
            [`${group('Clothes')}Shoes`, '30'],
            [`${group('Clothes')}Hats`, '10'],
            [`${group('Tech')}Phones`, '20'],
            [`${group('Tech')}Laptops`, '40'],
          ],
        })
        expect(shown(again), kind).toBeGreaterThanOrEqual(4)
      }
    })
    it(`H04 edits, copies, deletes and undoes each in a ${host.name} [cap:SH-55]`, () => {
      for (const kind of newer) {
        const { work, result } = added(host, kind)
        expect(result, kind).toHaveProperty('recorded')
        const first = writeXml(work.files(2).xml, false)
        for (const [edit, input] of [
          ['setChartData', { data: host.change }],
          ['setChartText', { title: 'Sold', labels: { shows: ['category', 'value'] } }],
          ['setChartStyle', { colours: ['#112233', '#445566'] }],
          ['setSeries', { series: 'Sales', name: 'Sold goods' }],
        ] as const) {
          const before = writeXml(work.files(2).xml, false),
            done = work.ask(edit, { ...second(work), ...input })
          expect(done, `${kind} ${edit}`).toHaveProperty('recorded')
          expect(writeXml(work.files(2).xml, false), `${kind} ${edit}`).not.toBe(before)
          expect('undo' in done ? done.undo() : done, `${kind} ${edit}`).toBeUndefined()
          expect(writeXml(work.files(2).xml, false), `${kind} ${edit}`).toBe(before)
          expect(work.ask(edit, { ...second(work), ...input }), `${kind} ${edit}`).toHaveProperty('recorded')
        }
        expect(work.again().says(2), kind).toMatchObject({ kind, title: 'Sold' })
        expect(work.again().says(2).columns, kind).toContain('Sold goods')
        const copy = work.ask('copyChart', {
          ...second(work),
          ...(host.name === 'document' ? { where: 'end' } : { to: host.name === 'deck' ? 'Slide 1' : 'Sheet1!H60' }),
        })
        expect(copy, kind).toHaveProperty('recorded')
        expect(partsOf(work.again()), kind).toHaveLength(2)
        expect('undo' in copy ? copy.undo() : copy, kind).toBeUndefined()
        expect(partsOf(work.again()), kind).toHaveLength(1)
        const removed = work.ask(host.removes, host.gone(work))
        expect(removed, kind).toHaveProperty('recorded')
        expect(partsOf(work.again()), kind).toHaveLength(0)
        expect('undo' in removed ? removed.undo() : removed, kind).toBeUndefined()
        expect(partsOf(work.again()), kind).toHaveLength(1)
        expect(work.again().says(2), kind).toMatchObject({ kind, title: 'Sold' })
        expect(first).toContain(`layoutId="${kind}"`)
      }
    })
    it(`H04 turns a pie into each and back in a ${host.name}, and changes what holds it [cap:SH-55]`, () => {
      for (const kind of newer) {
        const { work, result } = added(host, 'pie', host.data('funnel'))
        expect(result, kind).toHaveProperty('recorded')
        const turned = work.ask('setSeries', { ...second(work), series: 'all', kind })
        expect(turned, kind).toHaveProperty('recorded')
        const again = work.again()
        expect(partsOf(again), kind).toHaveLength(1)
        expect(holding(again, host.holder), kind).toContain(`uri="${graphic}"`)
        expect(again.says(2), kind).toMatchObject({ kind, title: 'What we sell' })
        expect(again.ask('setSeries', { ...second(again), series: 'all', kind: 'pie' }), kind).toHaveProperty(
          'recorded',
        )
        const back = again.again()
        expect(partsOf(back), kind).toHaveLength(0)
        expect(holding(back, host.holder), kind).not.toContain(`uri="${graphic}"`)
        expect(back.says(2), kind).toMatchObject({ kind: 'pie', title: 'What we sell' })
        expect('undo' in turned ? turned.undo() : turned, kind).toBeUndefined()
        expect(partsOf(work.again()), kind).toHaveLength(0)
        expect(work.again().says(2), kind).toMatchObject({ kind: 'pie' })
      }
    })
  }
  it('H04 follows changed, inserted and renamed cells in a sheet [cap:SH-55]', () => {
    for (const kind of newer) {
      const { work, result } = added(hostNamed('sheet'), kind)
      expect(result, kind).toHaveProperty('recorded')
      expect(work.ask('setCells', { at: 'Sheet1!C12', values: [[77]] }), kind).toHaveProperty('recorded')
      expect(work.says(2).rows[1]?.[1], kind).toBe('77')
      expect(work.ask('insertRows', { before: 'Sheet1!12', count: 1 }), kind).toHaveProperty('recorded')
      const pack = work.pack(),
        xml = readXml(pack.text(partsOf(work)[0] ?? '') ?? '<a/>'),
        formula = [...everyElement(xml)].find((e) => e.name === 'cx:numDim')
      expect(child(formula, 'cx:f')?.children, kind).toEqual(['Sheet1!$C$11:$C$15'])
      expect(work.again().says(2).rows.at(-1)?.[1], kind).toBe('40')
    }
  })
  it('H12 keeps the hidden names that Excel writes for the cells of a chart, and still follows those cells [cap:SH-55]', () => {
    const { work, result } = added(hostNamed('sheet'), 'treemap')
    expect(result).toHaveProperty('recorded')
    const excel = work.altered((pack) => {
      const path = pack.paths.find((p) => p.includes('/chartEx')) ?? '',
        cells: string[] = [],
        text = (pack.text(path) ?? '').replace(/<cx:f>([^<]*)<\/cx:f>/g, (_, at: string) => {
          cells.push(at)
          return `<cx:f>_xlchart.v1.${cells.length - 1}</cx:f>`
        }),
        names = cells.map((at, i) => `<definedName name="_xlchart.v1.${i}" hidden="1">${at}</definedName>`).join('')
      pack.setBytes(path, new TextEncoder().encode(text))
      pack.setBytes(
        'xl/workbook.xml',
        new TextEncoder().encode(
          (pack.text('xl/workbook.xml') ?? '').replace('</sheets>', `</sheets><definedNames>${names}</definedNames>`),
        ),
      )
    })
    expect(excel.says(2).rows.map((r) => r[1])).toEqual(['30', '10', '20', '40'])
    expect(excel.ask('setCells', { at: 'Sheet1!C12', values: [[77]] })).toHaveProperty('recorded')
    expect(excel.says(2).rows[1]?.[1]).toBe('77')
    expect(excel.ask('insertRows', { before: 'Sheet1!12', count: 1 })).toHaveProperty('recorded')
    expect(excel.ask('setChartText', { ...second(excel), title: 'Sold' })).toHaveProperty('recorded')
    const again = excel.again()
    expect(again.pack().text('xl/workbook.xml')).toContain('Sheet1!$C$11:$C$15')
    expect(again.says(2)).toMatchObject({ kind: 'treemap', title: 'Sold' })
    expect(again.says(2).rows.at(-1)?.[1]).toBe('40')
  })
  it('H04 moves and resizes a chart on a slide with the shape that stands in for it, and undoes that [cap:SH-55]', () => {
    for (const kind of newer) {
      const { work, result } = added(hostNamed('deck'), kind)
      expect(result, kind).toHaveProperty('recorded')
      const slide = hostNamed('deck').holder,
        before = holding(work, slide),
        moved = work.ask('setPosition', { shapes: ['Slide 1/Chart 2'], x: 30, y: 50, width: 400, height: 200 })
      expect(moved, kind).toHaveProperty('recorded')
      expect(holding(work, slide).split('<a:ext cx="5080000" cy="2540000"/>'), kind).toHaveLength(3)
      expect(work.again().says(2), kind).toMatchObject({ kind })
      expect('undo' in moved ? moved.undo() : moved, kind).toBeUndefined()
      expect(holding(work, slide), kind).toBe(before)
    }
  })
})
