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
async function chart(direction: string, min: number, max: number) {
  const series = (idx: number, n: number, place: string) =>
    `<c:ser><c:idx val="${idx}"/><c:order val="${idx}"/><c:dLbls><c:numFmt formatCode="$0" sourceLinked="0"/><c:dLblPos val="${place}"/><c:showVal val="1"/></c:dLbls>${data('val', [n])}</c:ser>`
  const cat = axis(1, 2, 1, 'catAx'),
    val = axis(2, 1, max).replace('<c:min val="0"', `<c:min val="${min}"`)
  const result = await render(
    `<c:barChart><c:barDir val="${direction}"/><c:grouping val="stacked"/>${series(0, 32, 'inEnd')}${series(1, 18, 'inBase')}<c:overlap val="100"/><c:axId val="1"/><c:axId val="2"/></c:barChart>` +
      (direction === 'bar' ? cat.replace('val="b"', 'val="l"') + val.replace('val="l"', 'val="b"') : cat + val),
  )
  expect(result.texts.map((t) => t.text).sort()).toEqual(['$18', '$32'])
  const point = result.texts.find((t) => t.text === '$18')
  if (!point) throw new Error('Missing starting price')
  return direction === 'bar' ? point.x : -point.y
}
it('H06 keeps stacked bar prices at and above the maximum [cap:TC11]', async () => {
  const edge = await chart('bar', 0, 32)
  expect(await chart('bar', 0, 10)).toBeCloseTo(edge, 2)
  expect(await chart('bar', 0, 64)).toBeLessThan(edge)
})
it('H06 keeps stacked bar prices below the minimum and at the first visible point [cap:TC11]', async () => {
  const edge = await chart('bar', 32, 72)
  expect(await chart('bar', 60, 100)).toBeCloseTo(edge, 2)
  expect(await chart('bar', 20, 60)).toBeGreaterThan(edge)
})
it('H06 keeps stacked col prices at and above the maximum [cap:TC11]', async () => {
  const edge = await chart('col', 0, 32)
  expect(await chart('col', 0, 10)).toBeCloseTo(edge, 2)
  expect(await chart('col', 0, 64)).toBeLessThan(edge)
})
it('H06 keeps stacked col prices below the minimum and at the first visible point [cap:TC11]', async () => {
  const edge = await chart('col', 32, 72)
  expect(await chart('col', 60, 100)).toBeCloseTo(edge, 2)
  expect(await chart('col', 20, 60)).toBeGreaterThan(edge)
})
