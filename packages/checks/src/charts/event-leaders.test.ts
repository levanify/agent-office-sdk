import { decks } from '@office/deck'
import { loadFonts, shelfContext } from '@office/draw'
import { readXml } from '@office/ooxml'
import { readFile } from 'node:fs/promises'
import { expect, it } from 'vitest'
import { seenIn, numbersOf } from './drawn-marks.ts'
import { chartIn } from './uploaded-chart.ts'

function data(key: string, values: readonly number[]) {
  return `<c:${key}><c:numLit><c:ptCount val="${values.length}"/>${values.map((v, i) => `<c:pt idx="${i}"><c:v>${v}</c:v></c:pt>`).join('')}</c:numLit></c:${key}>`
}
function axis(id: number, cross: number, max: number, kind = 'valAx') {
  return `<c:${kind}><c:axId val="${id}"/><c:scaling><c:max val="${max}"/><c:min val="0"/></c:scaling><c:delete val="1"/><c:axPos val="${id < cross ? 'b' : 'l'}"/><c:crossAx val="${cross}"/></c:${kind}>`
}
async function render(plot: string) {
  const xml =
    readXml(`<c:chartSpace xmlns:c="http://schemas.openxmlformats.org/drawingml/2006/chart" xmlns:a="http://schemas.openxmlformats.org/drawingml/2006/main" xmlns:c15="http://schemas.microsoft.com/office/drawing/2012/chart">
 <c:chart><c:plotArea><c:layout><c:manualLayout><c:layoutTarget val="inner"/><c:xMode val="edge"/><c:yMode val="edge"/><c:x val="0"/><c:y val="0"/><c:w val="1"/><c:h val="1"/></c:manualLayout></c:layout>${plot}</c:plotArea></c:chart></c:chartSpace>`)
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
it('H06 connects a moved label to the plotted point only when leader lines are enabled [cap:TC11]', async () => {
  for (const flag of [1, 0]) {
    const result = await render(`<c:scatterChart><c:scatterStyle val="marker"/><c:ser><c:idx val="0"/><c:order val="0"/>
 <c:dLbls><c:dLbl><c:idx val="0"/><c:layout><c:manualLayout><c:x val="0.18"/><c:y val="-0.14"/></c:manualLayout></c:layout><c:dLblPos val="ctr"/><c:showVal val="1"/></c:dLbl>
 <c:showVal val="0"/><c:extLst><c:ext uri="{CE6537A1-D6FC-4f65-9D91-7224C49458BB}"><c15:showLeaderLines val="${flag}"/></c:ext>
 <c:ext uri="{CE6537A1-D6FC-4f65-9D91-7224C49458BB}"><c15:leaderLines><c:spPr><a:ln><a:solidFill><a:srgbClr val="B63421"/></a:solidFill></a:ln></c:spPr></c15:leaderLines></c:ext></c:extLst></c:dLbls>
 ${data('xVal', [2, 3])}${data('yVal', [2, 3])}</c:ser>
 <c:axId val="1"/><c:axId val="2"/></c:scatterChart>${axis(1, 2, 4)}${axis(2, 1, 4)}`)
    const lines = result.paths.filter((p) => p.stroke === '#B63421')
    expect(lines).toHaveLength(flag)
    if (flag === 1) {
      const path = lines[0]?.path ?? ''
      const segments = numbersOf(path)
      expect(segments).toHaveLength(6)
      expect(segments[5]).toBeCloseTo(segments[3] ?? 0, 2)
      expect(Math.abs((segments[4] ?? 0) - (segments[2] ?? 0))).toBeCloseTo(4.5, 2)
      const [x = NaN, y = NaN, endX = NaN, endY = NaN] = numbersOf(path)
      expect(endX).toBeGreaterThan(x)
      expect(endY).toBeLessThan(y)
      expect(endX).toBeLessThanOrEqual(x * 1.36)
      expect(endY).toBeGreaterThanOrEqual(y * 0.72)
    }
  }
})
