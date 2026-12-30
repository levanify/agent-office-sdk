import { decks } from '@office/deck'
import { loadFonts, shelfContext, type Instruction } from '@office/draw'
import { checkPackage, element, mapElements, readXml, withChild, writeXml, type Element } from '@office/ooxml'
import { readFile } from 'node:fs/promises'
import { expect, it } from 'vitest'
import { chartIn } from './uploaded-chart.ts'

const drawing = 'ppt/drawings/drawing1.xml'
const content = 'application/vnd.openxmlformats-officedocument.drawingml.chartshapes+xml'
const relation = 'http://schemas.openxmlformats.org/officeDocument/2006/relationships/chartUserShapes'
function annotated(extra: string) {
  const shapes = readXml(`<c:userShapes xmlns:c="http://schemas.openxmlformats.org/drawingml/2006/chart"
    xmlns:cdr="http://schemas.openxmlformats.org/drawingml/2006/chartDrawing" xmlns:a="http://schemas.openxmlformats.org/drawingml/2006/main">
    <cdr:relSizeAnchor>
      <cdr:from><cdr:x>0.25</cdr:x><cdr:y>0.5</cdr:y></cdr:from>
      <cdr:to><cdr:x>0.75</cdr:x><cdr:y>0.5</cdr:y></cdr:to>
      <cdr:cxnSp><cdr:nvCxnSpPr><cdr:cNvPr id="2" name="Step"/><cdr:cNvCxnSpPr/></cdr:nvCxnSpPr>
      <cdr:spPr><a:xfrm><a:off x="0" y="0"/><a:ext cx="12700" cy="12700"/></a:xfrm>
      <a:prstGeom prst="line"><a:avLst/></a:prstGeom>
      <a:ln w="12700"><a:solidFill><a:srgbClr val="AB2345"/></a:solidFill><a:prstDash val="dash"/></a:ln></cdr:spPr></cdr:cxnSp>
    </cdr:relSizeAnchor>${extra}
    <cdr:relSizeAnchor>
      <cdr:from><cdr:x>0.4</cdr:x><cdr:y>0.1</cdr:y></cdr:from>
      <cdr:to><cdr:x>0.6</cdr:x><cdr:y>0.3</cdr:y></cdr:to>
      <cdr:sp><cdr:nvSpPr><cdr:cNvPr id="3" name="Delta"/><cdr:cNvSpPr/></cdr:nvSpPr>
      <cdr:spPr><a:prstGeom prst="rect"><a:avLst/></a:prstGeom></cdr:spPr>
      <cdr:txBody><a:bodyPr/><a:p><a:r><a:t>(47)</a:t></a:r></a:p></cdr:txBody></cdr:sp>
    </cdr:relSizeAnchor></c:userShapes>`)
  return chartIn.deck().altered((pack, chart) => {
    const root = pack.xml(chart)
    if (root === undefined) throw new Error('Missing chart')
    pack.setXml(drawing, shapes, content)
    const link = element('c:userShapes', { 'r:id': pack.relate(chart, relation, drawing) })
    pack.setXml(chart, withChild(root, link, ['c:userShapes', 'c:extLst']))
    expect(checkPackage(pack)).toEqual([])
  })
}

function marks(items: readonly Instruction[]): string[] {
  return items.flatMap((p) => {
    if (p.kind === 'glyphs' && p.text === '(47)') return [p.text]
    if (p.kind === 'path' && p.stroke?.colour.toUpperCase() === '#AB2345' && p.stroke.dash !== undefined)
      return [p.path]
    return 'inside' in p ? marks(p.inside) : []
  })
}

async function render(file: Uint8Array) {
  const fonts = await loadFonts((file) => readFile(new URL(`../../../draw/fonts/${file}`, import.meta.url)))
  const session = decks.importOffice(file, 'Bridge.pptx', { context: shelfContext })
  if ('refused' in session) throw new Error(session.message)
  try {
    const pages = session.pages(fonts)
    if ('refused' in pages) throw new Error(pages.message)
    const page = pages.page(0)
    if (page === undefined) throw new Error('Missing slide')
    return { marks: marks(page.instructions), notes: page.notExact }
  } finally {
    session.dispose()
  }
}

function resized(node: Element) {
  return node.name === 'p:xfrm'
    ? withChild(node, element('a:ext', { cx: 5080000, cy: 2540000 }), ['a:off', 'a:ext'])
    : node
}

it('H07 draws a signed chart annotation and a level connector at the resized width after saving [cap:SL-32] [cap:TC11]', async () => {
  const work = annotated('')
  const saved = work
    .altered((pack) => {
      const slide = pack.paths.find((name) => name.startsWith('ppt/slides/') && name.endsWith('.xml'))
      if (slide === undefined) throw new Error('Missing slide part')
      const tree = pack.xml(slide)
      if (tree === undefined) throw new Error('Missing slide')
      pack.setXml(slide, mapElements(tree, resized))
    })
    .again()
  const result = await render(saved.file())
  expect(result.marks).toEqual(['M0 0L200 0', '(47)'])
  expect(result.notes).toEqual([])
  const before = work.files().overlay
  const after = saved.files().overlay
  if (before === undefined || after === undefined) throw new Error('Missing drawing')
  expect(writeXml(after)).toEqual(writeXml(before))
})

it('H07 reports a malformed chart anchor without losing the valid neighbours [cap:SL-32] [cap:TC11]', async () => {
  const result = await render(annotated('<cdr:relSizeAnchor/>').file())
  expect(result.notes.join(' ')).toContain('anchor')
  expect(result.marks).toHaveLength(2)
})
