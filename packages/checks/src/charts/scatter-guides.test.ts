import { decks } from '@office/deck'
import { loadFonts, shelfContext } from '@office/draw'
import { readXml } from '@office/ooxml'
import { readFile } from 'node:fs/promises'
import { expect, it } from 'vitest'
import { numbersOf, seenIn } from './drawn-marks.ts'
import { chartIn } from './uploaded-chart.ts'

function data(key: string, values: readonly number[]) {
  return `<c:${key}><c:numLit><c:ptCount val="${values.length}"/>${values.map((v, i) => `<c:pt idx="${i}"><c:v>${v}</c:v></c:pt>`).join('')}</c:numLit></c:${key}>`
}
function axis(id: number, cross: number, max: number, kind = 'valAx') {
  return `<c:${kind}><c:axId val="${id}"/><c:scaling><c:max val="${max}"/><c:min val="0"/></c:scaling><c:delete val="1"/><c:axPos val="${id < cross ? 'b' : 'l'}"/><c:crossAx val="${cross}"/></c:${kind}>`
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
function combo(extra = '', symbol = 'none', style = 'lineMarker', legend = '', hidden = true) {
  const bars = `<c:barChart><c:barDir val="bar"/><c:grouping val="stacked"/><c:ser><c:idx val="0"/><c:order val="0"/><c:tx><c:v>Base</c:v></c:tx>${data('val', [20, 30])}</c:ser><c:axId val="1"/><c:axId val="2"/></c:barChart>`
  const guides = `<c:scatterChart><c:scatterStyle val="${style}"/><c:ser><c:idx val="1"/><c:order val="1"/><c:tx><c:v>Offer</c:v></c:tx>
 <c:spPr><a:ln><a:solidFill><a:srgbClr val="AD3366"/></a:solidFill></a:ln></c:spPr>
 <c:marker><c:symbol val="${symbol}"/><c:spPr><a:solidFill><a:srgbClr val="B33488"/></a:solidFill></c:spPr></c:marker>${extra}${data('xVal', [10, 10])}${data('yVal', [0, 2])}</c:ser><c:axId val="3"/><c:axId val="4"/></c:scatterChart>`
  const axes = axis(4, 3, 2) + axis(1, 2, 2, 'catAx') + axis(3, 4, 40) + axis(2, 1, 100)
  return render(bars + guides + (hidden ? axes : axes.replace('<c:delete val="1"/>', '<c:delete val="0"/>')), legend)
}
it('H06 scales scatter guides against their own axis pair on a bar plot [cap:TC11]', async () => {
  const result = await combo('', 'none', 'line')
  expect(result.notes).toEqual([])
  const line = result.paths.find((p) => p.stroke === '#AD3366')
  const bar = result.paths.find((p) => p.fill !== undefined && p.clip !== undefined)
  if (line === undefined || bar?.clip === undefined) throw new Error('Missing marks')
  expect(line.box.x).toBeCloseTo((bar.clip.width - 2) / 4)
  expect(line.box.height).toBeCloseTo(bar.clip.height - 2)
})
it('H06 follows each scatter marker setting on a mixed chart [cap:TC11]', async () => {
  for (const symbol of ['none', 'circle']) {
    const a = await combo('', symbol)
    expect(a.paths.some((p) => p.stroke === '#AD3366')).toBe(true)
    expect(a.paths.filter((p) => p.fill === '#B33488')).toHaveLength(symbol === 'none' ? 0 : 2)
  }
})
it('H06 reads scatter values from the second scale on a mixed chart [cap:TC11]', async () => {
  const a = await combo('<c:dLbls><c:dLblPos val="r"/><c:showVal val="1"/></c:dLbls>')
  expect(a.texts.map((t) => t.text).sort()).toEqual(['0', '2'])
})
it('H06 draws each scatter error interval at the mixed plot scale [cap:TC11]', async () => {
  const a = await combo(
    '<c:errBars><c:errDir val="y"/><c:errBarType val="both"/><c:errValType val="fixedVal"/><c:val val="0.25"/><c:spPr><a:ln><a:solidFill><a:srgbClr val="4A32CE"/></a:solidFill></a:ln></c:spPr></c:errBars>',
  )
  const line = a.paths.find((p) => p.stroke === '#AD3366')
  const ranges = a.paths.filter((p) => p.stroke === '#4A32CE' && p.box.height > 0)
  expect(ranges).toHaveLength(2)
  const [, start = NaN, , end = NaN] = numbersOf(ranges[0]?.path ?? '')
  expect(Math.abs(end - start)).toBeCloseTo((line?.box.height ?? 0) / 4)
})
it('H06 lists bar and scatter names once and honors hidden keys [cap:TC11]', async () => {
  for (const omit of [false, true]) {
    const a = await combo(
      '',
      'none',
      'lineMarker',
      '<c:legend><c:legendPos val="b"/>' +
        (omit ? '<c:legendEntry><c:idx val="1"/><c:delete val="1"/></c:legendEntry>' : '') +
        '</c:legend>',
    )
    expect(a.texts.map((t) => t.text)).toEqual(omit ? ['Base'] : ['Base', 'Offer'])
  }
})
it('H06 retains bars and warns if the second scale cannot be drawn [cap:TC11]', async () => {
  const a = await combo('', 'none', 'lineMarker', '', false)
  expect(a.paths.filter((p) => p.fill !== undefined && p.clip !== undefined)).toHaveLength(2)
  expect(a.notes.join(' ')).toContain('scatter')
})
