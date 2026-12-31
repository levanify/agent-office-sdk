import { readFile } from 'node:fs/promises'
import { decks } from '@office/deck'
import { loadFonts, shelfContext } from '@office/draw'
import { child, childrenOf, everyElement, writeXml } from '@office/ooxml'
import { expect, it } from 'vitest'
import { chartIn, inXml, type ChartAtWork } from './uploaded-chart.ts'
import { seenIn } from './drawn-marks.ts'

function sample() {
  const w = chartIn.deck({ kind: 'column', data: { labels: ['A', 'B'], series: [{ name: 'S', values: [37, -6] }] } })
  w.run('setSeries', { series: 'S', labels: null })
  w.run('setSeries', { series: 'S', labelTexts: ['Up', 'Down'] })
  return w
}
const move = { point: 1, label: { place: 'centre' } }
function clear(w: ChartAtWork) {
  const file = w.again()
  file.run('setSeries', { series: 'S', labelTexts: null })
  return file.again()
}
function labels(w: ChartAtWork) {
  const xml = w.files().xml
  const series = [...everyElement(xml)].find((e) => e.name === 'c:ser')
  const own = childrenOf(child(series, 'c:dLbls'), 'c:dLbl')
  expect(writeXml(xml)).not.toContain('datalabelsRange')
  for (const point of own) {
    expect(writeXml(point)).not.toContain('CELLRANGE')
    expect(writeXml(point)).not.toContain('showDataLabelsRange')
  }
  return own
}
it('H14 returns a moved point to its value when the label range goes away [cap:TC03]', () => {
  const w = sample()
  w.run('setSeries', { series: 'S', points: [move] })
  const [p] = labels(clear(w))
  expect(child(p, 'c:dLblPos')?.attributes['val']).toBe('ctr')
  expect(child(p, 'c:showVal')?.attributes['val']).toBe('1')
})
it('H14 preserves the point colour when its words give way to the value [cap:TC03]', () => {
  const w = sample()
  w.run('setSeries', { series: 'S', points: [{ point: 1, label: { words: { colour: '#AA1144' } } }] })
  const [p] = labels(clear(w))
  expect(child(p, 'c:showVal')?.attributes['val']).toBe('1')
  const style = child(p, 'c:txPr')
  expect(style && writeXml(style)).toContain('AA1144')
})
it('H14 clears imported point fields with their own field ids [cap:TC03]', () => {
  const w = sample()
  const imported = w.altered(inXml((xml) => xml.replaceAll('00000000-0000-4000', '9BA179D1-BCE1-4F76')))
  expect(writeXml(imported.files().xml).match(/9BA179D1/g)).toHaveLength(2)
  const clean = clear(imported)
  const points = labels(clean)
  for (const p of points) expect(child(p, 'c:showVal')?.attributes['val']).toBe('1')
  expect(writeXml(clean.files().xml)).toContain('<c:showVal val="1"')
})
it('H14 keeps independently typed words beside a point that follows the series again [cap:TC03]', () => {
  const w = sample()
  w.run('setSeries', { series: 'S', points: [move, { point: 2, label: 'Held' }] })
  const [first, last] = labels(clear(w))
  expect(child(first, 'c:showVal')?.attributes['val']).toBe('1')
  expect(last && writeXml(last)).toContain('Held')
})
it('H14 draws the restored amount at the centre of the original column [cap:TC03]', async () => {
  const w = sample()
  w.run('setSeries', { series: 'S', points: [move] })
  const fonts = await loadFonts((name) => readFile(new URL('../../../draw/fonts/' + name, import.meta.url)))
  function position(file: ChartAtWork) {
    const session = decks.importOffice(file.file(), 'Amounts.pptx', { context: shelfContext })
    if ('refused' in session) throw Error(session.message)
    try {
      const pages = session.pages(fonts)
      if ('refused' in pages) throw Error(pages.message)
      const page = pages.page(0)
      if (page === undefined) throw Error('Missing slide')
      return seenIn(page.instructions).texts.find((t) => t.text === '37')
    } finally {
      session.dispose()
    }
  }
  const control = sample()
  control.run('setSeries', { series: 'S', points: [{ point: 1, label: { place: 'centre', shows: ['value'] } }] })
  const expected = position(control)
  expect(expected).toBeDefined()
  const actual = position(clear(w))
  expect(actual).toBeDefined()
  expect(actual?.x).toBeCloseTo(expected?.x ?? -1, 2)
  expect(actual?.y).toBeCloseTo(expected?.y ?? -1, 2)
})
