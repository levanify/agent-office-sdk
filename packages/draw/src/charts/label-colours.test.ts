import { isRefusal } from '@office/core'
import { readFile } from 'node:fs/promises'
import { beforeAll, describe, expect, it } from 'vitest'
import { ChartShelf, shelfContext } from '../changing/chart-shelf.ts'
import { addChart } from '../edits/chart/add-chart.ts'
import { setChartStyle } from '../edits/chart/set-chart-style.ts'
import { setChartText } from '../edits/chart/set-chart-text.ts'
import { setSeries } from '../edits/chart/set-series.ts'
import { loadFonts, type FontBook } from '../fonts/font-book.ts'
import type { Instruction } from '../model/drawing.ts'
import { chartFiles, openChart, storedChart } from './chart-files.ts'
import { linesOf, type Chart } from './chart.ts'
import { drawChart } from './draw-chart.ts'
import type { ChartKind } from './chart-kinds.data.ts'
import { plainTheme, type ChartTheme } from './theme-colours.ts'

let fonts: FontBook
beforeAll(async () => {
  fonts = await loadFonts((file) => readFile(new URL(`../../fonts/${file}`, import.meta.url)))
})
const navy: ChartTheme = {
    ...plainTheme(),
    colours: new Map([...plainTheme().colours, ['dk1', '12284C'], ['accent1', '1F3A5F'], ['accent2', 'F2D16B']]),
  },
  white = '#FFFFFF',
  dark = '#12284C'
const glyphs = (list: readonly Instruction[]): readonly { readonly text: string; readonly colour: string }[] =>
  list.flatMap((i) =>
    i.kind === 'glyphs'
      ? [{ text: i.text, colour: i.colour }]
      : i.kind === 'clip' || i.kind === 'group'
        ? glyphs(i.inside)
        : [],
  )

class Drawn {
  readonly shelf = new ChartShelf('deck', navy)
  constructor(kind: ChartKind, series: readonly (readonly number[])[]) {
    this.#run(
      addChart.prepare(
        this.shelf,
        {
          on: 'page',
          kind,
          data: {
            labels: ['One', 'Two', 'Three'].slice(0, series[0]?.length),
            series: series.map((values, i) => ({ name: `Series ${i}`, values })),
          },
        },
        shelfContext(),
      ),
    )
  }
  #run(ready: ReturnType<typeof addChart.prepare> | ReturnType<typeof setSeries.prepare>): void {
    if (isRefusal(ready)) throw new Error(ready.message)
    ready.run(this.shelf)
  }
  text(input: object): this {
    this.#run(setChartText.prepare(this.shelf, { chart: 's_', ...input }, shelfContext()))
    return this
  }
  style(input: object): this {
    this.#run(setChartStyle.prepare(this.shelf, { chart: 's_', ...input }, shelfContext()))
    return this
  }
  series(input: object): this {
    this.#run(setSeries.prepare(this.shelf, { chart: 's_', ...input }, shelfContext()))
    return this
  }
  get chart(): Chart {
    const files = this.shelf.charts.files(this.shelf.names[0] ?? ''),
      opened = files === undefined ? undefined : openChart(chartFiles(storedChart(files)))
    if (opened?.kind !== 'editable') throw new Error('The chart cannot be read')
    return opened.chart
  }
  colourOf(text: string): string | undefined {
    return glyphs(drawChart(this.chart, { x: 0, y: 0, width: 480, height: 288 }, fonts, navy).instructions).find(
      (g) => g.text === text,
    )?.colour
  }
}

describe('colours of labels', () => {
  it('H06 gives each label inside a slice a colour that can be read on that slice, in the picture and in the file', () => {
    const pie = new Drawn('pie', [[41, 33, 26]]).text({ labels: { shows: ['value'], place: 'centre', format: '0' } })
    expect([pie.colourOf('41'), pie.colourOf('33')]).toEqual([white, dark])
    expect(linesOf(pie.chart.spec)[0]?.labels?.points.map((p) => p.gone === true || p.tint)).toEqual(['light1'])
    pie.style({ colours: ['#FFF4C2', '#000000'] })
    expect([pie.colourOf('41'), pie.colourOf('33')]).toEqual([dark, white])
    pie.text({ labels: { format: '0.0' } })
    expect([pie.colourOf('41.0'), pie.colourOf('33.0')]).toEqual([dark, white])
    pie.text({ labels: { place: 'outside_end' } })
    expect([pie.colourOf('41.0'), pie.colourOf('33.0')]).not.toContain(white)
  })
  it('H06 shows the numbers with their own format when labels change from shares to values', () => {
    const pie = new Drawn('pie', [[41, 33, 26]]).text({ labels: { shows: ['value'] } })
    expect(pie.colourOf('4100%')).toBeUndefined()
    expect(pie.colourOf('41')).toBeDefined()
  })
  it('H06 does the same in rings, stacked columns, areas and columns', () => {
    const rings = new Drawn('doughnut', [[41, 33, 26]]).text({ labels: { shows: ['value'], format: '0' } })
    expect([rings.colourOf('41'), rings.colourOf('33')]).toEqual([white, dark])
    const stacked = new Drawn('stacked_column', [
      [41, 42],
      [33, 34],
    ])
    expect([stacked.colourOf('41'), stacked.colourOf('33')]).toEqual([white, dark])
    const columns = new Drawn('column', [[41, 42, 43]])
    expect(columns.colourOf('41')).not.toBe(white)
    expect(columns.series({ series: 'Series 0', labels: { place: 'inside_end' } }).colourOf('41')).toBe(white)
    expect(columns.series({ series: 'Series 0', points: [{ point: 'Two', colour: '#FFF4C2' }] }).colourOf('42')).toBe(
      dark,
    )
    expect(columns.colourOf('43')).toBe(white)
    const areas = new Drawn('stacked_area', [
      [41, 42],
      [33, 34],
    ]).text({ labels: { shows: ['value'] } })
    expect([areas.colourOf('41'), areas.colourOf('33')]).toEqual([white, dark])
  })
  it('H06 keeps a colour that somebody chose, and puts labels that may stand anywhere outside', () => {
    const pie = new Drawn('pie', [[41, 33, 26]])
      .text({ labels: { shows: ['value'], place: 'centre', format: '0', words: { colour: '#C00000' } } })
      .style({ colours: ['#FFF4C2'] })
    expect([pie.colourOf('41'), pie.colourOf('33')]).toEqual(['#C00000', '#C00000'])
    expect(
      linesOf(new Drawn('pie', [[41, 33, 26]]).text({ labels: { place: 'best' } }).chart.spec)[0]?.labels?.place,
    ).toBe('outside_end')
  })
})
