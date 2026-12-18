import { isRefusal, replay, type Refusal } from '@office/core'
import { deck as deckType, emptyDeck, readDeck, shapesOn, writeDeck, type Deck } from '@office/deck'
import { chartSays, openChart, shelfContext, type Chart, type ChartFiles, type ChartSays } from '@office/draw'
import { OfficePackage } from '@office/ooxml'
import { describe, expect, it } from 'vitest'

type Undo = () => void
interface Slides {
  readonly deck: Deck
  readonly ask: (name: string, input: object) => Refusal | Undo
  readonly run: (name: string, input: object) => Undo
  readonly files: (slide: number) => ChartFiles
  readonly chart: (slide?: number) => Chart
  readonly says: (slide?: number) => ChartSays
  readonly saved: () => Uint8Array
  readonly again: () => Slides
}
function opened(deck: Deck): Slides {
  const context = shelfContext()
  const ask = (name: string, input: object): Refusal | Undo => {
    const ready = deckType.listed(name)?.prepare(deck, input, context), done = ready === undefined || isRefusal(ready) ? ready : ready.run(deck)
    if (done === undefined) throw new Error(`There is no ${name}`)
    if (isRefusal(done)) return done
    const step = deckType.inverses.find((i) => i.name === done.edit)
    return () => { if (step !== undefined) replay(step, deck, done.recorded) }
  }
  const run = (name: string, input: object): Undo => {
    const done = ask(name, input)
    if (typeof done !== 'function') throw new Error(`${name} was refused: ${done.message}`)
    return done
  }
  const files = (slide: number): ChartFiles => {
    const on = deck.slides[slide - 1], shape = on === undefined ? undefined : shapesOn(deck.tree(on.path)).find((s) => s.kind === 'chart'), found = on === undefined || shape === undefined ? undefined : deck.charts.files(`${on.id}/${shape.id}`)
    if (found === undefined) throw new Error(`There is no chart on slide ${slide}`)
    return found
  }
  const chart = (slide = 1): Chart => {
    const found = openChart(files(slide))
    if (found.kind === 'kept') throw new Error(found.why)
    return found.chart
  }
  const saved = (): Uint8Array => writeDeck(deck).bytes
  return { deck, ask, run, files, chart, says: (slide) => chartSays(chart(slide)), saved, again: () => opened(readDeck(saved()).deck) }
}
const data = { labels: ['2023', '2024', '2025'], series: [{ name: 'Cloud', values: [10, 20, 30] }, { name: 'Devices', values: [9, 8, 7] }, { name: 'Margin', values: [0.1, 0.2, 0.3], format: '0%' }] }
const one = 'Slide 1/Growth'
function withChart(kind = 'column', given: object = data): Slides {
  const slides = opened(emptyDeck('Charts'))
  slides.run('addSlide', { layout: 'Title Only', where: 'end' })
  slides.run('addChart', { on: 'Slide 1', kind, name: 'Growth', title: 'Growth', data: given })
  return slides
}
const cells = (files: ChartFiles): string => { const pack = OfficePackage.open(files.workbook ?? new Uint8Array()); return pack.paths.filter((p) => /sheet\d+\.xml$|sharedStrings/.test(p)).map((p) => pack.text(p) ?? '').join('') }

describe('charts on slides', () => {
  it('H09 keeps the workbook inside the chart the same as what the chart shows, after an edit and after undo', () => {
    const slides = withChart(), before = slides.saved(), undo = slides.run('setChartData', { chart: one, data: { labels: ['A', 'B'], series: [{ name: 'Cloud', values: [777, 888] }] } })
    expect(slides.says()).toMatchObject({ columns: ['Label', 'Cloud'], rows: [['A', '777'], ['B', '888']] })
    expect(cells(slides.files(1))).toContain('777')
    expect(cells(slides.files(1))).not.toContain('Devices')
    undo()
    expect(OfficePackage.open(slides.saved()).paths.map((p) => OfficePackage.open(slides.saved()).text(p))).toEqual(OfficePackage.open(before).paths.map((p) => OfficePackage.open(before).text(p)))
  })
  it('H04 keeps the colour of each series when the first one goes, and refuses to remove the last one', () => {
    const slides = withChart(), colour = (name: string): string => JSON.stringify(slides.chart().spec.plot.kind === 'axes' ? slides.chart().spec.plot : undefined).split(name)[1]?.match(/accent\d/)?.[0] ?? 'none', devices = colour('Devices')
    slides.run('removeSeries', { chart: one, series: 'Cloud' })
    expect(colour('Devices')).toBe(devices)
    slides.run('moveSeries', { chart: one, series: 'Margin', to: 1 })
    expect(slides.again().says().columns).toEqual(['Label', 'Margin', 'Devices'])
    slides.run('removeSeries', { chart: one, series: 'Margin' })
    expect(slides.ask('removeSeries', { chart: one, series: 'Devices' })).toHaveProperty('refused')
  })
  it('H05 turns columns into a pie without losing the other series, and back', () => {
    const slides = withChart()
    slides.run('setSeries', { chart: one, series: 'all', kind: 'pie' })
    expect(slides.again().says()).toMatchObject({ kind: 'pie', notes: [expect.stringContaining('2 more')] })
    slides.run('setSeries', { chart: one, series: 'all', kind: 'column' })
    expect(slides.again().says()).toMatchObject({ columns: ['Label', 'Cloud', 'Devices', 'Margin'], rows: [['2023', '10', '9', '10%'], ['2024', '20', '8', '20%'], ['2025', '30', '7', '30%']] })
  })
  it('H06 adds a second axis, and takes it away when its last series leaves it', () => {
    const slides = withChart(), axes = (): number => JSON.stringify(slides.files(1).xml).split('"name":"c:valAx"').length - 1
    expect(axes()).toBe(1)
    slides.run('setSeries', { chart: one, series: 'Margin', kind: 'line', axis: 'second' })
    slides.run('setAxis', { chart: one, axis: 'second_values', most: 0.5 })
    expect(axes()).toBe(2)
    slides.run('setSeries', { chart: one, series: 'Margin', axis: 'first' })
    expect(axes()).toBe(1)
    expect(slides.ask('setAxis', { chart: one, axis: 'second_values', most: 1 })).toMatchObject({ refused: 'not_that_kind' })
  })
  it('H07 changes the title, one label and the legend, and puts each back', () => {
    const slides = withChart(), before = JSON.stringify(slides.files(1).xml)
    const undo = [
      slides.run('setChartText', { chart: one, title: 'Cloud & devices < 40', legend: 'bottom', legendLeavesOut: ['Margin'] }), slides.run('setSeries', { chart: one, series: 'Cloud', points: [{ point: '2024', label: 'Record year', colour: '#C00000' }] }),
      slides.run('setChartText', { chart: one, title: null, table: true }),
    ]
    expect(slides.again().says().title).toBe('')
    expect(JSON.stringify(slides.files(1).xml)).toContain('Record year')
    for (const back of undo.toReversed()) back()
    expect(JSON.stringify(slides.files(1).xml)).toBe(before)
  })
  it('H10 leaves the original alone when a copied slide, a copied shape or a copied chart changes', () => {
    const slides = withChart(), before = slides.says()
    slides.run('duplicateSlide', { slide: 'Slide 1' })
    slides.run('addSlide', { layout: 'Title Only', where: 'end' })
    slides.run('copyChart', { chart: one, to: 'Slide 3' })
    slides.run('copyShapes', { shapes: [one], to: 'Slide 1' })
    slides.run('setChartData', { chart: 'Slide 2/Growth', data: { labels: ['X'], series: [{ name: 'New', values: [1] }] } })
    slides.run('setChartText', { chart: 'Slide 3/Growth', title: 'Copy' })
    expect(slides.says(1)).toEqual(before)
    const again = slides.again()
    expect(again.says(1)).toEqual(before)
    expect(again.says(2).columns).toEqual(['Label', 'New'])
    expect(again.says(3)).toEqual({ ...before, title: 'Copy' })
    expect(cells(again.files(1))).toContain('Devices')
  })
  it('H06 writes labels that can be read on the slices of this template, also into the file', () => {
    const slides = withChart('pie', { labels: ['A', 'B', 'C'], series: [{ name: 'Cloud', values: [41, 33, 26] }] }), colours = (xml: string): readonly (string | undefined)[] => [...xml.slice(xml.indexOf('"c:dLbls"')).matchAll(/"a:defRPr".{0,200}?"a:schemeClr","attributes":\{"val":"(\w+)"/g)].map((m) => m[1]).slice(0, 2), theme = slides.deck.charts.house(`${slides.deck.slides[0]?.id ?? ''}/x`).theme().colours
    slides.run('setChartText', { chart: one, labels: { shows: ['value'], place: 'centre' } })
    expect([theme.get('tx1'), theme.get('accent1')]).not.toContain('#000000')
    const written = JSON.stringify(slides.again().files(1).xml)
    expect(colours(written)).toEqual(['tx1', 'bg1'])
    slides.run('setChartStyle', { chart: one, colours: ['#FFF4C2', '#FFF4C2', '#FFF4C2'] })
    expect(colours(JSON.stringify(slides.again().files(1).xml))).not.toContain('bg1')
  })
  it('H03 says no in words to text where numbers belong and to a chart that is not there', () => {
    const slides = withChart(), before = slides.says()
    for (const ready of [slides.ask('setChartData', { chart: one, data: { labels: ['A'], series: [{ name: 'Cloud', values: ['many'] }] } }), slides.ask('setChartText', { chart: 'Slide 1/Chart 9', title: 'x' }), slides.ask('setChartData', { chart: one, data: { range: 'Sheet1!A1:B2' } })]) {
      expect(typeof ready === 'function' ? 'accepted' : ready.message.length).toBeGreaterThan(10)
    }
    expect(slides.says()).toEqual(before)
  })
})
