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
const flag = (on: number) =>
  `<c:extLst><c:ext uri="{CE6537A1-D6FC-4f65-9D91-7224C49458BB}"><c15:showDataLabelsRange val="${on}"/></c:ext></c:extLst>`
function bars(labels: string, extra = '') {
  return render(
    `<c:barChart><c:barDir val="col"/><c:grouping val="clustered"/><c:ser><c:idx val="0"/><c:order val="0"/><c:dLbls>${labels}</c:dLbls>${data('val', [3, 7, 5])}${extra}</c:ser><c:axId val="1"/><c:axId val="2"/></c:barChart>` +
      axis(1, 2, 3, 'catAx') +
      axis(2, 1, 9),
  )
}
it('H06 reads a range caption at the moved point and honors an explicit off switch [cap:TC11]', async () => {
  const range =
    '<c:extLst><c:ext uri="{02D57815-91ED-43cb-92C2-25804820EDAC}"><c15:datalabelsRange><c15:f>Sheet1!$C$2:$C$4</c15:f><c15:dlblRangeCache><c:ptCount val="3"/><c:pt idx="2"><c:v>Rain</c:v></c:pt><c:pt idx="0"><c:v>Sun</c:v></c:pt><c:pt idx="1"><c:v>Wind</c:v></c:pt></c15:dlblRangeCache></c15:datalabelsRange></c:ext></c:extLst>'
  const r = await bars(
    `<c:dLbl><c:idx val="1"/><c:dLblPos val="inBase"/><c:showVal val="0"/>${flag(1)}</c:dLbl><c:dLbl><c:idx val="2"/>${flag(0)}</c:dLbl><c:dLblPos val="outEnd"/>${flag(1)}`,
    range,
  )
  expect(r.texts.map((t) => t.text)).toEqual(['Sun', 'Wind'])
  expect(r.texts[1]?.y).toBeGreaterThan(r.texts[0]?.y ?? 0)
})
it('H06 draws the cached single-cell caption instead of dropping the label [cap:TC11]', async () => {
  const ref = (cache: string) =>
    `<c:dLbl><c:idx val="1"/><c:tx><c:strRef><c:f>Sheet1!$C$3</c:f>${cache}</c:strRef></c:tx><c:showVal val="0"/></c:dLbl><c:showVal val="1"/>`
  const r = await bars(ref('<c:strCache><c:ptCount val="1"/><c:pt idx="0"><c:v>Peak</c:v></c:pt></c:strCache>'))
  expect(r.texts.map((t) => t.text)).toEqual(['3', 'Peak', '5'])
  expect((await bars(ref(''))).notes.join(' ')).toContain('caption')
})
