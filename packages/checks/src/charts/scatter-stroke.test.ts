import { readFile } from 'node:fs/promises'
import { drawChart, loadFonts, openToDraw, plainTheme } from '@office/draw'
import { readXml } from '@office/ooxml'
import { expect, it } from 'vitest'
import { seenIn } from './drawn-marks.ts'

const hidden = '<c:spPr><a:ln><a:noFill/></a:ln></c:spPr>'
const red = '<c:spPr><a:ln><a:solidFill><a:srgbClr val="BB1122"/></a:solidFill></a:ln></c:spPr>'
function data(values: readonly number[]) {
  return `<c:numLit><c:ptCount val="${values.length}"/>${values.map((v, i) => `<c:pt idx="${i}"><c:v>${v}</c:v></c:pt>`).join('')}</c:numLit>`
}
function series(index: number, look = '', symbol = 'none', point = '') {
  return `<c:ser><c:idx val="${index}"/><c:order val="${index}"/><c:tx><c:v>Path${index}</c:v></c:tx>${look}<c:marker><c:symbol val="${symbol}"/></c:marker>${point}<c:xVal>${data([1, 2, 3, 4, 5])}</c:xVal><c:yVal>${data([-1, 2, 0, 3, 4])}</c:yVal><c:smooth val="0"/></c:ser>`
}
async function strokes(entries: string, key = false, style = 'lineMarker') {
  const xml =
      readXml(`<c:chartSpace xmlns:c="http://schemas.openxmlformats.org/drawingml/2006/chart" xmlns:a="http://schemas.openxmlformats.org/drawingml/2006/main">
    <c:chart><c:autoTitleDeleted val="1"/><c:plotArea>
    <c:scatterChart><c:scatterStyle val="${style}"/>${entries}<c:axId val="1"/><c:axId val="2"/></c:scatterChart>
    <c:valAx><c:axId val="1"/><c:delete val="1"/><c:axPos val="b"/><c:crossAx val="2"/></c:valAx>
    <c:valAx><c:axId val="2"/><c:delete val="1"/><c:axPos val="l"/><c:crossAx val="1"/></c:valAx>
    </c:plotArea>${key ? '<c:legend><c:legendPos val="b"/></c:legend>' : ''}</c:chart></c:chartSpace>`),
    { opened } = openToDraw(xml)
  if (opened.kind === 'kept') throw new Error(opened.why)
  const fonts = await loadFonts((file) => readFile(new URL(`../../../draw/fonts/${file}`, import.meta.url))),
    drawn = drawChart(opened.chart, { x: 0, y: 0, width: 480, height: 288 }, fonts, plainTheme()),
    { paths, texts } = seenIn(drawn.instructions),
    lines = paths.filter((p) => p.stroke !== undefined && p.fill === undefined)
  return {
    segments: lines.filter((p) => p.path.split('L').length === 2),
    plot: lines.filter((p) => p.path.split('L').length === 5),
    keys: lines.filter((p) => p.path.includes('H')),
    names: texts.map((t) => t.text),
    dots: paths.filter((p) => p.path.includes('C') && p.fill !== undefined),
  }
}
it('H14 connects five scatter observations when neither markers nor series formatting are present [cap:TC13]', async () => {
  expect((await strokes(series(0))).plot).toHaveLength(1)
})
it('H14 draws a matching key and keeps marker-only series independent [cap:TC13]', async () => {
  const drawn = await strokes(series(0) + series(1, hidden, 'circle'), true)
  expect(drawn.names).toEqual(['Path0', 'Path1'])
  expect(drawn.keys).toHaveLength(1)
  expect(drawn.plot).toHaveLength(1)
  expect(drawn.dots).toHaveLength(6)
})
it('H14 respects visible and invisible series strokes on the plot and legend', async () => {
  const drawn = await strokes(series(0, red) + series(1, hidden), true)
  expect(drawn.plot.map((p) => p.stroke)).toEqual(['#BB1122'])
  expect(drawn.keys.map((p) => p.stroke)).toEqual(['#BB1122'])
})
it('H14 resolves each of three series independently for default, mixed and marker-only strokes [cap:TC13]', async () => {
  const all = await strokes(series(0) + series(1) + series(2), true),
    mixed = await strokes(series(0) + series(1, hidden, 'circle') + series(2, red), true),
    dots = await strokes([0, 1, 2].map((i) => series(i, hidden, 'circle')).join(''), true)
  expect(all.plot).toHaveLength(3)
  expect(new Set(all.plot.map((p) => p.stroke)).size).toBe(3)
  expect(mixed.plot.map((p) => p.stroke)).toEqual([all.plot[0]?.stroke, '#BB1122'])
  expect(mixed.keys.map((p) => p.stroke)).toEqual([all.plot[0]?.stroke, '#BB1122'])
  expect(mixed.dots).toHaveLength(6)
  expect(dots.plot).toHaveLength(0)
  expect(dots.keys).toHaveLength(0)
  expect(dots.dots).toHaveLength(18)
})
it('H14 uses theme strokes for a fill without a line, width alone and marker style without overrides', async () => {
  const fill = '<c:spPr><a:solidFill><a:srgbClr val="BB1122"/></a:solidFill></c:spPr>',
    width = '<c:spPr><a:ln w="25400"/></c:spPr>'
  for (const chart of [
    await strokes(series(0, fill)),
    await strokes(series(0, width)),
    await strokes(series(0), false, 'marker'),
  ]) {
    expect(chart.plot.map((p) => p.stroke)).toEqual(['#4472C4'])
  }
})
it('H14 breaks only the segment ending at the third point when that point hides its stroke [cap:TC13]', async () => {
  const point = `<c:dPt><c:idx val="2"/>${hidden}</c:dPt>`,
    drawn = await strokes(series(0, '', 'none', point))
  expect(drawn.segments).toHaveLength(3)
  const [first, third, fourth] = drawn.segments.map((p) => p.box)
  expect((third?.x ?? 0) - (first?.x ?? 0)).toBeCloseTo(2 * (first?.width ?? 0))
  expect((fourth?.x ?? 0) - (third?.x ?? 0)).toBeCloseTo(first?.width ?? 0)
})
