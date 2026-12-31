import { decks } from '@office/deck'
import { drawChart, loadFonts, openToDraw, plainTheme, shelfContext } from '@office/draw'
import { readXml } from '@office/ooxml'
import { readFile } from 'node:fs/promises'
import { expect, it } from 'vitest'
import { chartIn } from './uploaded-chart.ts'

const warning = 'Series 2 (Helper) has no values. The chart shows the available numbers.'
const numbers = (name: string, values: readonly number[]) =>
  `<c:${name}><c:numLit><c:ptCount val="${values.length}"/>${values.map((v, i) => `<c:pt idx="${i}"><c:v>${v}</c:v></c:pt>`).join('')}</c:numLit></c:${name}>`
const series = (at: number, name: string, data: string) =>
  `<c:ser><c:idx val="${at}"/><c:order val="${at}"/><c:tx><c:v>${name}</c:v></c:tx>${data}</c:ser>`
const axis = (kind: string, id: number, cross: number) =>
  `<c:${kind}><c:axId val="${id}"/><c:scaling><c:max val="40"/><c:min val="0"/></c:scaling><c:delete val="1"/><c:axPos val="${id < cross ? 'b' : 'l'}"/><c:crossAx val="${cross}"/></c:${kind}>`
const chart = (plot: string, setting = '') =>
  readXml(
    `<c:chartSpace xmlns:c="http://schemas.openxmlformats.org/drawingml/2006/chart"><c:chart><c:plotArea>${plot}</c:plotArea>${setting}</c:chart></c:chartSpace>`,
  )
const fontsHere = () => loadFonts((file) => readFile(new URL(`../../../draw/fonts/${file}`, import.meta.url)))

it('H14 keeps the known areas when blank cells are to leave a gap or be joined [cap:TC03]', async () => {
  const fonts = await fontsHere(),
    uri = 'https://agentoffice.dev/chart/2026/areaBlanks'
  for (const grouping of ['stacked', 'percentStacked'])
    for (const policy of ['gap', 'interpolate']) {
      const setting = `<c:extLst><c:ext uri="${uri}"><ao:areaBlanks xmlns:ao="https://agentoffice.dev/chart/2026" val="${policy}"/></c:ext></c:extLst>`,
        { opened, notes } = openToDraw(
          chart(
            `<c:areaChart><c:grouping val="${grouping}"/>${series(0, 'Sales', numbers('val', [12, 18, 15]))}${series(1, 'Helper', '')}<c:axId val="1"/><c:axId val="2"/></c:areaChart>${axis('catAx', 1, 2)}${axis('valAx', 2, 1)}`,
            setting,
          ),
        )
      if (opened.kind === 'kept') throw new Error(opened.why)
      const drawn = drawChart(opened.chart, { x: 0, y: 0, width: 480, height: 288 }, fonts, plainTheme())
      expect([grouping, policy, drawn.targets.map((t) => t.value)]).toEqual([grouping, policy, [12, 18, 15]])
      expect(notes).toEqual([warning])
    }
})
it('H14 names the empty series on a slide whose bars share the chart with dots [cap:TC03]', async () => {
  const bars = `<c:barChart><c:barDir val="bar"/><c:grouping val="stacked"/>${series(0, 'Base', numbers('val', [20, 30]))}${series(1, 'Helper', '')}<c:axId val="1"/><c:axId val="2"/></c:barChart>`,
    dots = `<c:scatterChart><c:scatterStyle val="lineMarker"/>${series(2, 'Offer', numbers('xVal', [10, 10]) + numbers('yVal', [0, 2]))}<c:axId val="3"/><c:axId val="4"/></c:scatterChart>`,
    xml = chart(bars + dots + axis('catAx', 1, 2) + axis('valAx', 2, 1) + axis('valAx', 3, 4) + axis('valAx', 4, 3)),
    file = chartIn
      .deck()
      .altered((pack, path) => pack.setXml(path, xml))
      .file(),
    session = decks.importOffice(file, 'Check.pptx', { context: shelfContext })
  if ('refused' in session) throw new Error(session.message)
  try {
    const pages = session.pages(await fontsHere())
    if ('refused' in pages) throw new Error(pages.message)
    expect(pages.page(0)?.notExact).toEqual([warning])
  } finally {
    session.dispose()
  }
})
