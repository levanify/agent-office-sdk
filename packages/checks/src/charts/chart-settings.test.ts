import { checkPackage, element, mapElements, OfficePackage, type Element } from '@office/ooxml'
import { decks } from '@office/deck'
import { loadFonts, shelfContext } from '@office/draw'
import { readFile } from 'node:fs/promises'
import { expect, it } from 'vitest'
import { chartIn } from './uploaded-chart.ts'
function examine(change: (e: Element) => Element) {
  const pack = OfficePackage.open(
    chartIn
      .deck({
        kind: 'column',
        data: { labels: ['2023', '2024', '2025'], series: [{ name: 'Sales', values: [10, 14, 19] }] },
      })
      .file(),
  )
  const path = pack.paths.find((p) => p.startsWith('ppt/charts/') && p.endsWith('.xml'))
  if (path === undefined) throw new Error('No chart')
  const root = pack.xml(path)
  if (root === undefined) throw new Error('Missing XML')
  const changed = mapElements(root, change)
  pack.setXml(path, changed)
  return { faults: checkPackage(pack).filter((f) => f.part === path), file: pack.save() }
}
async function notes(file: Uint8Array) {
  const fonts = await loadFonts((file) => readFile(new URL('../../../draw/fonts/' + file, import.meta.url)))
  const session = decks.importOffice(file, 'Check.pptx', { context: shelfContext })
  if ('refused' in session) throw new Error(session.message)
  try {
    const pages = session.pages(fonts)
    if ('refused' in pages) throw new Error(pages.message)
    return pages.page(0)?.notExact.join(' ') ?? ''
  } finally {
    session.dispose()
  }
}
it('H06 rejects invalid chart Boolean instructions and reports them during drawing [cap:TC11]', async () => {
  const flag = (val: string) => examine((e) => (e.name === 'c:varyColors' ? element(e.name, { val }) : e))
  expect(
    flag('yes')
      .faults.map((f) => f.message)
      .join(' '),
  ).toContain('c:varyColors')
  expect(await notes(flag('yes').file)).toContain('yes')
  for (const value of ['0', '1', 'true', 'false']) expect(flag(value).faults).toEqual([])
})
it('H06 applies the enumeration of the named chart setting [cap:TC11]', async () => {
  const direction = (val: string) => examine((e) => (e.name === 'c:barDir' ? element('c:barDir', { val }) : e))
  expect(
    direction('invalid')
      .faults.map((f) => f.message)
      .join(' '),
  ).toContain('c:barDir')
  expect(await notes(direction('invalid').file)).toContain('invalid')
  expect(direction('col').faults).toEqual([])
})
