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
it('H06 scales chart values only on their owning display axis [cap:TC11]', async () => {
  function bars(order: number, start: number, values: readonly number[]) {
    return `<c:barChart><c:barDir val="col"/><c:grouping val="clustered"/><c:ser><c:idx val="${order}"/><c:order val="${order}"/>${data('val', values)}</c:ser>
 <c:dLbls><c:numFmt formatCode="#,##0" sourceLinked="0"/><c:showVal val="1"/></c:dLbls><c:axId val="${start}"/><c:axId val="${start + 1}"/></c:barChart>`
  }
  const scaled = axis(2, 1, 120000).replace(
    '</c:valAx>',
    '<c:dispUnits><c:builtInUnit val="thousands"/></c:dispUnits></c:valAx>',
  )
  const chart = await render(
    bars(0, 1, [72000, 96000, 48000]) +
      bars(1, 3, [3000, 6000, 9000]) +
      axis(1, 2, 3, 'catAx') +
      scaled +
      axis(3, 4, 3, 'catAx') +
      axis(4, 3, 12000),
  )
  expect(chart.texts.map((t) => t.text).sort()).toEqual(['72', '96', '48', '3,000', '6,000', '9,000'].sort())
})
