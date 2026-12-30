import { decks } from '@office/deck'
import { loadFonts, shelfContext } from '@office/draw'
import { readXml } from '@office/ooxml'
import { readFile } from 'node:fs/promises'
import { expect, it } from 'vitest'
import { seenIn } from './drawn-marks.ts'
import { chartIn } from './uploaded-chart.ts'

function data(key: string, values: readonly number[]) {
  return `<c:${key}><c:numLit><c:ptCount val="${values.length}"/>${values.map((v, i) => `<c:pt idx="${i}"><c:v>${v}</c:v></c:pt>`).join('')}</c:numLit></c:${key}>`
}
async function render(plot: string, legend = '') {
  const xml =
    readXml(`<c:chartSpace xmlns:c="http://schemas.openxmlformats.org/drawingml/2006/chart" xmlns:a="http://schemas.openxmlformats.org/drawingml/2006/main" xmlns:c15="http://schemas.microsoft.com/office/drawing/2012/chart">
 <c:chart><c:plotArea><c:layout><c:manualLayout><c:layoutTarget val="inner"/><c:xMode val="edge"/><c:yMode val="edge"/><c:x val="0"/><c:y val="0"/><c:w val="1"/><c:h val="1"/></c:manualLayout></c:layout>${plot}</c:plotArea>${legend}</c:chart></c:chartSpace>`)
  const file = chartIn
    .deck()
    .altered((pack, path) => pack.setXml(path, xml))
    .file()
  const fonts = await loadFonts((file) => readFile(new URL(`../../../draw/fonts/${file}`, import.meta.url)))
  const session = decks.importOffice(file, 'Check.pptx', { context: shelfContext })
  if ('refused' in session) throw new Error(session.message)
  try {
    const pages = session.pages(fonts)
    if ('refused' in pages) throw new Error(pages.message)
    const page = pages.page(0)
    if (page === undefined) throw new Error('Missing slide')
    return { ...seenIn(page.instructions), notes: page.notExact }
  } finally {
    session.dispose()
  }
}
const axis = (id: number, cross: number, max: number, kind = 'valAx') =>
  `<c:${kind}><c:axId val="${id}"/><c:scaling><c:max val="${max}"/><c:min val="0"/></c:scaling><c:delete val="1"/><c:axPos val="${id < cross ? 'b' : 'l'}"/><c:crossAx val="${cross}"/></c:${kind}>`
const labelRange = (on: number) =>
  `<c:extLst><c:ext uri="{CE6537A1-D6FC-4f65-9D91-7224C49458BB}"><c15:showDataLabelsRange val="${on}"/></c:ext></c:extLst>`
it('H06 shows the saved cell text of one label when only that label asks for it [cap:TC11]', async () => {
  const texts = ['Sun', 'Wind', 'Rain'].map((t, i) => `<c:pt idx="${i}"><c:v>${t}</c:v></c:pt>`).join('')
  const saved = `<c:extLst><c:ext uri="{02D57815-91ED-43cb-92C2-25804820EDAC}"><c15:datalabelsRange><c15:f>Sheet1!$C$2:$C$4</c15:f><c15:dlblRangeCache><c:ptCount val="3"/>${texts}</c15:dlblRangeCache></c15:datalabelsRange></c:ext></c:extLst>`
  for (const series of [labelRange(0), '']) {
    const labels = `<c:dLbls><c:dLbl><c:idx val="1"/><c:showVal val="0"/>${labelRange(1)}</c:dLbl><c:showVal val="0"/>${series}</c:dLbls>`
    const seen = await render(
      `<c:barChart><c:barDir val="col"/><c:grouping val="clustered"/><c:ser><c:idx val="0"/><c:order val="0"/>${labels}${data('val', [3, 7, 5])}${saved}</c:ser><c:axId val="1"/><c:axId val="2"/></c:barChart>` +
        axis(1, 2, 3, 'catAx') +
        axis(2, 1, 9),
    )
    expect(seen.texts.map((t) => t.text)).toEqual(['Wind'])
    expect(seen.notes).toEqual([])
  }
})
it('H06 leaves a deleted name out of the legend of varied bars and scatter points [cap:TC11]', async () => {
  for (const [gone, left] of [
    [0, 'Offer'],
    [1, 'Base'],
  ] as const) {
    const seen = await render(
      `<c:barChart><c:barDir val="bar"/><c:grouping val="stacked"/><c:varyColors val="1"/><c:ser><c:idx val="0"/><c:order val="0"/><c:tx><c:v>Base</c:v></c:tx>${data('val', [20, 30])}</c:ser><c:axId val="1"/><c:axId val="2"/></c:barChart><c:scatterChart><c:scatterStyle val="lineMarker"/><c:ser><c:idx val="1"/><c:order val="1"/><c:tx><c:v>Offer</c:v></c:tx>${data('xVal', [10, 20])}${data('yVal', [0.5, 1.5])}</c:ser><c:axId val="3"/><c:axId val="4"/></c:scatterChart>` +
        axis(4, 3, 2) +
        axis(1, 2, 2, 'catAx') +
        axis(3, 4, 40) +
        axis(2, 1, 100),
      `<c:legend><c:legendPos val="b"/><c:legendEntry><c:idx val="${gone}"/><c:delete val="1"/></c:legendEntry></c:legend>`,
    )
    expect(seen.texts.map((t) => t.text)).toEqual([left])
  }
})
it('H14 leaves a gap for a missing close in every stock layout and never draws it as zero [cap:TC11]', async () => {
  const lowest = async (close: number | undefined, parts: string, blanks: string) => {
    const series = [
      [20, 22, 21],
      [30, 27, 29],
      [15, 16, 14],
      [25, close, 26],
    ].map((row, i) => {
      const points = row.map((v, at) => (v === undefined ? '' : `<c:pt idx="${at}"><c:v>${v}</c:v></c:pt>`)).join('')
      return `<c:ser><c:idx val="${i}"/><c:order val="${i}"/><c:val><c:numLit><c:ptCount val="3"/>${points}</c:numLit></c:val></c:ser>`
    })
    const { paths } = await render(
      `<c:stockChart>${series.join('')}${parts}<c:axId val="1"/><c:axId val="2"/></c:stockChart>` +
        axis(1, 2, 3, 'catAx') +
        axis(2, 1, 40),
      blanks,
    )
    return Math.max(...paths.filter((p) => p.stroke !== undefined).map((p) => p.box.y + p.box.height))
  }
  const bodies = '<c:upDownBars><c:upBars/><c:downBars/></c:upDownBars>'
  for (const blanks of ['', '<c:dispBlanksAs val="zero"/>'])
    for (const parts of ['', '<c:hiLowLines/>', bodies, '<c:hiLowLines/>' + bodies])
      expect(await lowest(undefined, parts, blanks)).toBeCloseTo(await lowest(25, parts, blanks))
})
