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
it('H06 places asymmetric X and Y ranges at each scatter point, with perpendicular caps [cap:TC11]', async () => {
  function error(dir: string, colour: string, plus: readonly number[], minus: readonly number[]) {
    return `<c:errBars><c:errDir val="${dir}"/><c:errBarType val="both"/><c:errValType val="cust"/>${data('plus', plus)}${data('minus', minus)}<c:spPr><a:ln><a:solidFill><a:srgbClr val="${colour}"/></a:solidFill></a:ln></c:spPr></c:errBars>`
  }
  const result = await render(`<c:scatterChart><c:scatterStyle val="marker"/><c:ser><c:idx val="0"/><c:order val="0"/>
 ${error('x', '008479', [3, 1], [2, 3])}${error('y', 'BD724A', [2, 1], [1, 2])}
 ${data('xVal', [11, 5])}${data('yVal', [7, 4])}</c:ser>
 <c:axId val="1"/><c:axId val="2"/></c:scatterChart>${axis(1, 2, 20)}${axis(2, 1, 10)}`)
  const rows = result.paths.filter((p) => p.stroke === '#008479'),
    columns = result.paths.filter((p) => p.stroke === '#BD724A')
  expect(rows).toHaveLength(2)
  expect(columns).toHaveLength(2)
  for (const [i, line] of rows.entries()) {
    if (line.clip === undefined) throw new Error('Missing plot clip')
    const w = line.clip.width - 2,
      h = line.clip.height - 2
    const [low = NaN, y = NaN, high = NaN] = numbersOf(line.path)
    expect((20 * low) / w).toBeCloseTo(i === 0 ? 9 : 2)
    expect((20 * high) / w).toBeCloseTo(i === 0 ? 14 : 6)
    expect(10 * (1 - y / h)).toBeCloseTo(i === 0 ? 7 : 4)
    expect(line.path).toContain('v6')
    expect(columns[i]?.path).toContain('h6')
  }
  expect(result.notes).toEqual([])
})
