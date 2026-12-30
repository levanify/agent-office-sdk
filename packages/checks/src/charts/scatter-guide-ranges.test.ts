import { decks } from '@office/deck'
import { loadFonts, shelfContext } from '@office/draw'
import { readXml } from '@office/ooxml'
import { readFile } from 'node:fs/promises'
import { expect, it } from 'vitest'
import { seenIn } from './drawn-marks.ts'
import { chartIn } from './uploaded-chart.ts'

const numbers = (key: string, values: readonly number[]) =>
  `<c:${key}><c:numLit><c:ptCount val="${values.length}"/>${values.map((v, i) => `<c:pt idx="${i}"><c:v>${v}</c:v></c:pt>`).join('')}</c:numLit></c:${key}>`
const axis = (id: number, cross: number, max: number, kind = 'valAx') =>
  `<c:${kind}><c:axId val="${id}"/><c:scaling><c:max val="${max}"/><c:min val="0"/></c:scaling><c:delete val="1"/><c:axPos val="${id < cross ? 'b' : 'l'}"/><c:crossAx val="${cross}"/></c:${kind}>`
const bars = `<c:barChart><c:barDir val="bar"/><c:grouping val="stacked"/><c:ser><c:idx val="0"/><c:order val="0"/>${numbers('val', [20, 30])}</c:ser><c:axId val="1"/><c:axId val="2"/></c:barChart>`
const guides = `<c:scatterChart><c:scatterStyle val="lineMarker"/><c:ser><c:idx val="1"/><c:order val="1"/><c:marker><c:symbol val="none"/></c:marker>
 <c:errBars><c:errDir val="x"/><c:errBarType val="both"/><c:errValType val="fixedVal"/><c:noEndCap val="1"/><c:val val="4"/><c:spPr><a:ln><a:solidFill><a:srgbClr val="4A32CE"/></a:solidFill></a:ln></c:spPr></c:errBars>
 ${numbers('xVal', [10, 20])}${numbers('yVal', [0.5, 1.5])}</c:ser><c:axId val="3"/><c:axId val="4"/></c:scatterChart>`
const axes = axis(4, 3, 2) + axis(1, 2, 2, 'catAx') + axis(3, 4, 40) + axis(2, 1, 100)

it('H06 draws horizontal error bars of a scatter chart on top of bars [cap:TC11]', async () => {
  const xml =
    readXml(`<c:chartSpace xmlns:c="http://schemas.openxmlformats.org/drawingml/2006/chart" xmlns:a="http://schemas.openxmlformats.org/drawingml/2006/main">
 <c:chart><c:plotArea><c:layout><c:manualLayout><c:layoutTarget val="inner"/><c:xMode val="edge"/><c:yMode val="edge"/><c:x val="0"/><c:y val="0"/><c:w val="1"/><c:h val="1"/></c:manualLayout></c:layout>${bars}${guides}${axes}</c:plotArea></c:chart></c:chartSpace>`)
  const file = chartIn
    .deck()
    .altered((pack, path) => pack.setXml(path, xml))
    .file()
  const fonts = await loadFonts((name) => readFile(new URL(`../../../draw/fonts/${name}`, import.meta.url)))
  const session = decks.importOffice(file, 'Ranges.pptx', { context: shelfContext })
  if ('refused' in session) throw new Error(session.message)
  try {
    const pages = session.pages(fonts)
    if ('refused' in pages) throw new Error(pages.message)
    const page = pages.page(0)
    if (page === undefined) throw new Error('Missing slide')
    expect(page.notExact).toEqual([])
    const { paths } = seenIn(page.instructions)
    const plot = paths.find((p) => p.fill !== undefined && p.clip !== undefined)?.clip
    const ranges = paths.filter((p) => p.stroke === '#4A32CE')
    expect(ranges).toHaveLength(2)
    for (const { path } of ranges) {
      const [left = NaN, top = NaN, right = NaN, bottom = NaN] = (path.match(/-?[\d.]+/g) ?? []).map(Number)
      expect(top).toBeCloseTo(bottom)
      expect(Math.abs(right - left)).toBeCloseTo(((plot?.width ?? 0) - 2) / 5)
    }
  } finally {
    session.dispose()
  }
})
