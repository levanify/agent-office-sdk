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
async function render(plot: string) {
  const xml =
    readXml(`<c:chartSpace xmlns:c="http://schemas.openxmlformats.org/drawingml/2006/chart" xmlns:a="http://schemas.openxmlformats.org/drawingml/2006/main" xmlns:c15="http://schemas.microsoft.com/office/drawing/2012/chart">
 <c:chart><c:plotArea>${plot}</c:plotArea></c:chart></c:chartSpace>`)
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
    const layer = page.instructions.at(-1)
    if (layer?.kind !== 'group') throw new Error('Expected chart')
    const items = layer.inside.flatMap((i) => (i.kind === 'group' ? i.inside : [i]))
    return { ...seenIn(items), items }
  } finally {
    session.dispose()
  }
}
async function axis(ticks: readonly number[], major: string) {
  const chart = await render(
    `<c:lineChart><c:grouping val="standard"/><c:ser><c:idx val="0"/><c:order val="0"/>${data('cat', ticks)}${data(
      'val',
      ticks.map((_, i) => i + 1),
    )}</c:ser><c:axId val="1"/><c:axId val="2"/></c:lineChart><c:dateAx><c:axId val="1"/><c:scaling/><c:axPos val="b"/><c:numFmt formatCode="dd-mmm-yy" sourceLinked="0"/><c:crossAx val="2"/><c:baseTimeUnit val="days"/><c:majorUnit val="1"/><c:majorTimeUnit val="${major}"/></c:dateAx><c:valAx><c:axId val="2"/><c:scaling/><c:delete val="1"/><c:axPos val="l"/><c:crossAx val="1"/></c:valAx>`,
  )
  return chart
}
async function dates(ticks: readonly number[], major: string) {
  return (await axis(ticks, major)).texts.map((t) => t.text)
}
it('H06 advances month ticks across February on a daily scale [cap:TC11]', async () => {
  expect(await dates([45292, 45323, 45352, 45383, 45413, 45444, 45474], 'months')).toEqual([
    '01-Jan-24',
    '01-Feb-24',
    '01-Mar-24',
    '01-Apr-24',
    '01-May-24',
    '01-Jun-24',
    '01-Jul-24',
  ])
})
it('H06 retains January after a leap year even without a source row at the tick [cap:TC11]', async () => {
  expect(await dates([43466, 43831, 44562], 'years')).toEqual(['01-Jan-19', '01-Jan-20', '01-Jan-21', '01-Jan-22'])
})
