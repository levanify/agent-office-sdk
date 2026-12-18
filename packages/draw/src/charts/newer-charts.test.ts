import { readFile } from 'node:fs/promises'
import { beforeAll, expect, it } from 'vitest'
import { readXml } from '@office/ooxml'
import { loadFonts, type FontBook } from '../fonts/font-book.ts'
import { drawChart } from './draw-chart.ts'
import { openNewerChart, openNewerText } from './newer-charts.ts'
import { plainTheme } from './theme-colours.ts'

let fonts: FontBook
beforeAll(async () => { fonts = await loadFonts((file) => readFile(new URL(`../../fonts/${file}`, import.meta.url))) })
const whole = /^M([\d.-]+) ([\d.-]+)H([\d.-]+)V([\d.-]+)H[\d.-]+Z$/

const point = (v: string | number | null, i: number): string => (v === null ? '' : `<cx:pt idx="${i}">${v}</cx:pt>`)
interface Made { readonly kind: string; readonly labels: readonly string[]; readonly values: readonly (number | null)[]; readonly inside?: string; readonly legend?: string }
const newer = ({ kind, labels, values, inside = '', legend = '' }: Made): string => `<cx:chartSpace xmlns:a="http://schemas.openxmlformats.org/drawingml/2006/main" xmlns:cx="http://schemas.microsoft.com/office/drawing/2014/chartex"><cx:chartData><cx:data id="0"><cx:strDim type="cat"><cx:f>Sheet1!$A$2:$A$6</cx:f><cx:lvl ptCount="${labels.length}">${labels.map(point).join('')}</cx:lvl></cx:strDim><cx:numDim type="val"><cx:f>Sheet1!$B$2:$B$6</cx:f><cx:lvl ptCount="${labels.length}" formatCode="General">${values.map(point).join('')}</cx:lvl></cx:numDim></cx:data></cx:chartData><cx:chart><cx:title pos="t" align="ctr" overlay="0"><cx:tx><cx:txData><cx:v>From first to last</cx:v></cx:txData></cx:tx></cx:title><cx:plotArea><cx:plotAreaRegion><cx:series layoutId="${kind}" uniqueId="{00000000-0000-4000-8000-000000000001}"><cx:tx><cx:txData><cx:v>Amount</cx:v></cx:txData></cx:tx><cx:dataPt idx="1"><cx:spPr><a:solidFill><a:srgbClr val="112233"/></a:solidFill></cx:spPr></cx:dataPt><cx:dataLabels pos="outEnd"><cx:visibility seriesName="0" categoryName="0" value="1"/></cx:dataLabels><cx:dataId val="0"/>${inside}</cx:series></cx:plotAreaRegion><cx:axis id="0"><cx:catScaling gapWidth="0.5"/><cx:tickLabels/></cx:axis>${kind === 'funnel' ? '' : '<cx:axis id="1"><cx:valScaling/><cx:majorGridlines/><cx:tickLabels/></cx:axis>'}</cx:plotArea>${legend}</cx:chart></cx:chartSpace>`
interface Bar { readonly colour: string; readonly x: number; readonly y: number; readonly width: number; readonly height: number }
function drawn(text: string): { readonly bars: readonly Bar[]; readonly words: string; readonly paths: number } {
  const opened = openNewerChart(readXml(text))
  if (opened.kind === 'kept') throw new Error(opened.why)
  const { instructions } = drawChart(opened.chart, { x: 0, y: 0, width: 400, height: 260 }, fonts, plainTheme()), bars: Bar[] = []
  let words = '', paths = 0
  const walk = (list: typeof instructions): void => {
    for (const i of list) {
      if (i.kind === 'group' || i.kind === 'clip') walk(i.inside)
      if (i.kind === 'glyphs') words += i.text
      if (i.kind !== 'path') continue
      paths++
      const [left = 0, top = 0, right = 0, bottom = 0] = whole.exec(i.path)?.slice(1).map(Number) ?? []
      if (i.fill?.kind === 'solid') bars.push({ colour: i.fill.colour, x: Math.min(left, right), y: Math.min(top, bottom), width: Math.abs(right - left), height: Math.abs(bottom - top) })
    }
  }
  walk(instructions)
  return { bars, words, paths }
}

it('H14 H08 draws the waterfall that Office 2016 added, from its own saved numbers', () => {
  const { bars, words } = drawn(newer({ kind: 'waterfall', labels: ['Start', 'New', 'Lost', 'End'], values: [100, 50, -30, 120], inside: '<cx:layoutPr><cx:visibility connectorLines="1"/><cx:subtotals><cx:idx val="3"/></cx:subtotals></cx:layoutPr>', legend: '<cx:legend pos="t" align="ctr" overlay="0"/>' }))
  const by = (colour: string): readonly Bar[] => bars.filter((b) => b.colour === colour && b.width > 15), [start] = by('#4472C4'), [added] = by('#112233'), [lost] = by('#ED7D31'), [end] = by('#A5A5A5')
  expect([by('#4472C4').length, by('#112233').length, by('#ED7D31').length, by('#A5A5A5').length]).toEqual([1, 1, 1, 1])
  expect([added, lost, end].map((b) => ((b?.height ?? 0) / (start?.height ?? 1)).toFixed(2))).toEqual(['0.50', '0.30', '1.20'])
  expect((added?.y ?? 0) + (added?.height ?? 0)).toBeCloseTo(start?.y ?? 0, 1)
  expect(lost?.y).toBeCloseTo(added?.y ?? 0, 1)
  for (const said of ['From first to last', 'Start', 'Lost', '-30', 'Increase', 'Decrease', 'Total']) expect(words).toContain(said)
  expect(words).not.toContain('Connector')
})
it('H14 H08 draws a waterfall that crosses zero, without its connector lines', () => {
  const made = (lines: 0 | 1): ReturnType<typeof drawn> => drawn(newer({ kind: 'waterfall', labels: ['A', 'B', 'C', 'D'], values: [40, -90, 20, null], inside: `<cx:layoutPr><cx:visibility connectorLines="${lines}"/></cx:layoutPr>` }))
  expect(made(0).bars.filter((b) => b.colour === '#112233' && b.width > 15)).toHaveLength(2)
  expect(made(0).paths).toBeLessThan(made(1).paths)
})
it('H14 H08 draws the funnel centred, the first row on top', () => {
  const { bars, words } = drawn(newer({ kind: 'funnel', labels: ['Leads', 'Calls', 'Deals'], values: [200, 100, 50] })), [deals, calls, leads] = bars.filter((b) => b.width > 15 && b.height > 15 && (b.colour === '#4472C4' || b.colour === '#112233')).sort((a, b) => a.width - b.width)
  expect([calls, deals].map((b) => ((b?.width ?? 0) / (leads?.width ?? 1)).toFixed(2))).toEqual(['0.50', '0.25'])
  for (const b of [calls, deals]) expect((b?.x ?? 0) + (b?.width ?? 0) / 2).toBeCloseTo((leads?.x ?? 0) + (leads?.width ?? 0) / 2, 1)
  expect((leads?.y ?? 0) < (calls?.y ?? 0) && (calls?.y ?? 0) < (deals?.y ?? 0)).toBe(true)
  expect(words).toContain('200')
})
it('H14 says why it does not draw the others', () => {
  const why = (text: string): string => { const o = openNewerText(text); return o.kind === 'kept' ? o.why : '' }
  expect(why(newer({ kind: 'treemap', labels: ['A'], values: [1] }))).toBe('It is one of the newer kinds that Office 2016 added')
  expect(why(newer({ kind: 'funnel', labels: ['A', 'B'], values: [1, -1] }))).toContain('not above zero')
  expect(why(newer({ kind: 'waterfall', labels: [], values: [] }))).toBe('Its file holds no saved numbers')
  expect(why('<cx:chartSpace>')).toBe('Its file is damaged')
})
