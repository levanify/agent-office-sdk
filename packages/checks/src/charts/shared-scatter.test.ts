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
function shared(bar: boolean, mode: 'fixed' | 'reverse' | 'auto' | 'wrong' | 'visible') {
  const values = [20, 30, 15, 70],
    positions = [0.5, 1.5, 2.5, 3.5]
  const [x, y] = bar ? [values, positions] : [positions, values]
  const axis = (n: number) => '<c:axId val="' + n + '"/>'
  const ids = bar !== (mode === 'wrong') ? axis(2) + axis(3) : axis(3) + axis(2)
  const bounds = mode === 'auto' ? '' : '<c:max val="80"/><c:min val="0"/>'
  return render(`<c:barChart><c:barDir val="${bar ? 'bar' : 'col'}"/><c:grouping val="clustered"/><c:ser><c:idx val="0"/><c:order val="0"/>${data('val', [10, 40, 25, 35])}</c:ser>${axis(1) + axis(2)}</c:barChart>
 <c:scatterChart><c:scatterStyle val="lineMarker"/><c:ser><c:idx val="1"/><c:order val="1"/><c:spPr><a:ln><a:solidFill><a:srgbClr val="87235E"/></a:solidFill></a:ln></c:spPr>
 <c:marker><c:symbol val="circle"/><c:size val="9"/><c:spPr><a:solidFill><a:srgbClr val="AD3366"/></a:solidFill></c:spPr></c:marker>${data('xVal', x) + data('yVal', y)}</c:ser>${ids}</c:scatterChart>
 <c:catAx>${axis(1)}<c:scaling/><c:axPos val="${bar ? 'l' : 'b'}"/><c:crossAx val="2"/></c:catAx>
 <c:valAx>${axis(3)}<c:scaling><c:max val="4"/><c:min val="0"/></c:scaling><c:delete val="${mode === 'visible' ? 0 : 1}"/><c:axPos val="${bar ? 'r' : 't'}"/><c:crossAx val="2"/></c:valAx>
 <c:valAx>${axis(2)}<c:scaling><c:orientation val="${mode === 'reverse' ? 'maxMin' : 'minMax'}"/>${bounds}</c:scaling><c:axPos val="${bar ? 'b' : 'l'}"/><c:crossAx val="1"/></c:valAx>`)
}
it('H06 locates joined scatter points on the shared bar or column axis [cap:TC11]', async () => {
  for (const bar of [false, true]) {
    const invalid: ('wrong' | 'visible')[] = ['wrong', 'visible']
    for (const mode of invalid) {
      const bad = await shared(bar, mode)
      expect(bad.notes.join(' ')).toContain('scatter')
      expect(bad.paths.filter((p) => p.fill !== undefined && p.clip !== undefined)).toHaveLength(4)
    }
    const valid: ('fixed' | 'reverse')[] = ['fixed', 'reverse']
    for (const mode of valid) {
      const a = await shared(bar, mode)
      const points = a.paths.filter((p) => p.fill === '#AD3366')
      expect(points).toHaveLength(4)
      expect(a.notes).toEqual([])
      expect(a.paths.some((p) => p.stroke === '#87235E')).toBe(true)
      const frame = a.paths.find((p) => p.fill !== undefined && p.clip !== undefined)?.clip
      if (frame === undefined) throw new Error('Missing bars')
      for (const [i, p] of points.entries()) {
        const v = ([20, 30, 15, 70][i] ?? NaN) / 80,
          t = mode === 'reverse' ? 1 - v : v,
          pos = (i + 0.5) / 4
        expect(p.box.x + p.box.width / 2).toBeCloseTo((bar ? t : pos) * (frame.width - 2))
        expect(p.box.y + p.box.height / 2).toBeCloseTo((1 - (bar ? pos : t)) * (frame.height - 2))
      }
    }
  }
})
it('H06 expands one automatic scale for both the bars and higher scatter points [cap:TC11]', async () => {
  for (const bar of [false, true]) {
    const a = await shared(bar, 'auto')
    const peak = a.paths.filter((p) => p.fill === '#AD3366').at(-1)
    expect(peak).toBeDefined()
    const bars = a.paths.filter((p) => p.fill !== undefined && p.clip !== undefined)
    const mid = bars[1]?.box
    if (!peak || !mid) throw new Error('Missing series')
    const point = bar ? peak.box.x + peak.box.width / 2 : peak.box.y + peak.box.height / 2
    expect(bar ? point - mid.x : mid.y + mid.height - point).toBeCloseTo(((bar ? mid.width : mid.height) * 70) / 40)
    expect(a.texts.map((t) => t.text)).toContain('80')
  }
})
