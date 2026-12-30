import { decks } from '@office/deck'
import { loadFonts, shelfContext, type FontBook, type Instruction } from '@office/draw'
import { checkPackage, element, mapElements, OfficePackage, withChild, type Element } from '@office/ooxml'
import { readFile } from 'node:fs/promises'
import { expect, it } from 'vitest'
import { chartIn } from './uploaded-chart.ts'

type Flag = 'sourceLinked' | 'showVal' | 'showCatName' | 'showSerName' | 'delete'
type Spelling = '0' | 'false' | '1' | 'true' | undefined

function example() {
  const work = chartIn.deck({
    kind: 'combo',
    data: {
      labels: ['FY26', 'FY27', 'FY28'],
      series: [
        { name: 'Revenue', values: [55, 64, 83] },
        { name: 'Margin', values: [0.31, 0.42, 0.37], format: '0%' },
      ],
    },
  })
  work.run('setChartText', { legend: 'bottom' })
  return work.file()
}

function flags(file: Uint8Array, flag: Flag, spelling: Spelling): Uint8Array {
  const pack = OfficePackage.open(file)
  const path = pack.paths.find((p) => /^ppt\/charts\/chart[^/]*\.xml$/.test(p))
  if (path === undefined) throw new Error('No chart')
  const root = pack.xml(path)
  if (root === undefined) throw new Error('No chart XML')
  const value = (name: Flag, usual: string) => (flag === name ? spelling : usual)
  const point = element('c:dLbl', {}, [
    element('c:idx', { val: 1 }),
    element('c:numFmt', { formatCode: '0', sourceLinked: value('sourceLinked', '1') }),
    element('c:dLblPos', { val: 't' }),
    element('c:showVal', { val: value('showVal', '1') }),
    element('c:showCatName', { val: value('showCatName', '0') }),
    element('c:showSerName', { val: value('showSerName', '0') }),
  ])
  const labels = element('c:dLbls', {}, [point, element('c:dLblPos', { val: 't' }), element('c:showVal', { val: 1 })])
  const line = (node: Element) => (node.name === 'c:ser' ? withChild(node, labels, ['c:dLbls', 'c:cat']) : node)
  pack.setXml(
    path,
    mapElements(root, (node) => {
      if (node.name === 'c:lineChart') return mapElements(node, line)
      if (node.name !== 'c:legend' || flag !== 'delete') return node
      const entry = element('c:legendEntry', {}, [element('c:idx', { val: 0 }), element('c:delete', { val: spelling })])
      return withChild(node, entry, ['c:legendEntry', 'c:overlay', 'c:txPr'])
    }),
  )
  expect(checkPackage(pack)).toEqual([])
  return pack.save()
}

function words(items: readonly Instruction[]): string[] {
  return items.flatMap((p) => (p.kind === 'glyphs' ? [p.text] : 'inside' in p ? words(p.inside) : []))
}

function rendered(file: Uint8Array, fonts: FontBook) {
  const session = decks.importOffice(file, 'Margin.pptx', { context: shelfContext })
  if ('refused' in session) throw new Error(session.message)
  try {
    const pages = session.pages(fonts)
    if ('refused' in pages) throw new Error(pages.message)
    const page = pages.page(0)
    if (page === undefined) throw new Error('No first slide')
    expect(page.notExact).toEqual([])
    return words(page.instructions)
  } finally {
    session.dispose()
  }
}

const margin: Readonly<Record<Flag, { readonly on: string; readonly off: string }>> = {
  sourceLinked: { on: '42%', off: '0' },
  showVal: { on: '42%', off: '' },
  showCatName: { on: 'FY27, 42%', off: '42%' },
  showSerName: { on: 'Margin, 42%', off: '42%' },
  delete: { on: '42%', off: '42%' },
}

const issue45 = {
  'sourceLinked/true': '0',
  'sourceLinked/default': '0',
  'showVal/true': '',
  'showVal/default': '',
  'showCatName/true': '42%',
  'showCatName/default': '42%',
  'showSerName/true': '42%',
  'showSerName/default': '42%',
}

it('H07 H14 checks ECMA-376 §21.2.2 label flags and legend deletion on an imported PPTX [cap:SL-32]', async () => {
  const fonts = await loadFonts((file) => readFile(new URL(`../../../draw/fonts/${file}`, import.meta.url)))
  const deck = example()
  const mismatches: Record<string, string> = {}
  const names: readonly Flag[] = ['sourceLinked', 'showVal', 'showCatName', 'showSerName', 'delete']
  const spellings: readonly Spelling[] = ['0', 'false', '1', 'true', undefined]
  for (const name of names) {
    for (const spelling of spellings) {
      const key = name + '/' + (spelling ?? 'default')
      const text = rendered(flags(deck, name, spelling), fonts)
      const on = spelling !== '0' && spelling !== 'false'
      const first = text.indexOf('31%')
      const last = text.indexOf('37%')
      expect(first, key).toBeGreaterThanOrEqual(0)
      expect(last, key).toBeGreaterThan(first)
      expect(text.includes('Revenue'), key).toBe(name !== 'delete' || !on)
      expect(text, key).toContain('Margin')
      const point = text.slice(first + 1, last).join(' ')
      if (point !== margin[name][on ? 'on' : 'off']) mismatches[key] = point
    }
  }
  expect(mismatches, 'Remove recovered #45 cases from the baseline').toEqual(
    process.env['OFFICE_OOXML_STRICT'] === '1' ? {} : issue45,
  )
})
