import { isRefusal, LocalSession } from '@office/core'
import { child, childrenOf, everyElement, OfficePackage } from '@office/ooxml'
import { expect, it } from 'vitest'
import { doc, documents, documentPages, openSnapshot, read } from '../public.ts'
import { done, fonts, host, main } from './section-widths.cases.ts'
const first = {
  id: 30,
  kind: 'textBox',
  box: { x: 10, y: 6, width: 100, height: 40 },
  text: 'Orders',
  fill: 'DBECFF',
  stroke: '174C87',
}
const second = {
  id: 50,
  kind: 'ellipse',
  box: { x: 220, y: 6, width: 80, height: 40 },
  text: 'Ship',
  fill: 'EDFFEE',
  stroke: '206D4C',
}
const link = {
  id: 70,
  from: { node: 30, side: 'right' },
  to: { node: 50, side: 'left' },
  colour: '345678',
  arrow: true,
}
function graph(moved: boolean) {
  return {
    nodes: [moved ? { ...first, text: 'Plan', box: { ...first.box, x: 30, y: 26 } } : first, second],
    connectors: [link],
  }
}
const save = (kind: 'create' | 'replace', at: string, moved = false) => ({
  edit: 'drawing',
  at,
  change: { kind, canvas: graph(moved) },
})
function sample() {
  const file = documents.create('Production', host)
  done(
    file.edit([
      { edit: 'insertBlocks', where: 'end', blocks: [{ paragraph: 'Lead time' }, { paragraph: 'Next steps' }] },
    ]),
  )
  return new LocalSession(doc, done(file.save()), host)
}
it('W01 moves an anchored shape and reroutes its native Word connector after reopen [cap:CMD-DOCUMENT-DRAWING] [cap:DO-39]', () => {
  const session = sample()
  const current = () => done(documents.open(done(session.save()), host))
  expect(isRefusal(session.applyBatch([save('create', 'paragraph 1')]))).toBe(false)
  const inspect = (file: ReturnType<typeof current>) =>
    done(file.read({ what: 'object', place: 'picture 1' })).objects?.find((o) => o.kind === 'picture')
  const original = inspect(current())
  expect(original).toMatchObject({ documentDrawing: { kind: 'canvas', canvas: graph(false) } })
  if (!original) throw Error('Missing drawing')
  done(session.applyBatch([save('replace', original.id, true)]))
  expect(inspect(current())).toMatchObject({
    id: original.id,
    documentDrawing: { kind: 'canvas', canvas: graph(true) },
  })
  const snapshot = openSnapshot(done(session.save())),
    pages = documentPages(snapshot, fonts)
  expect(pages.drawingsOn(0)[0]).toMatchObject({ floating: true })
  expect(pages.linesOn(0)[0]?.top).toBeGreaterThanOrEqual(72 + 66 - 1)
  expect(done(current().read({ place: 'paragraph 2' })).text?.[0]?.text).toBe('Next steps')
  const dated = done(
    read(snapshot, {
      what: 'object',
      place: 'picture 1',
      role: 'owner',
      historyDisplay: '2026-12-19',
      after: undefined,
      limit: 10,
    }),
  )
  expect(dated.objects?.find((o) => o.kind === 'picture')).not.toHaveProperty('documentDrawing')
  const bytes = done(current().exportOffice()).bytes
  const root = OfficePackage.open(bytes).xml(main)
  if (!root) throw Error('Missing body')
  const all = [...everyElement(root)]
  const anchor = all.find((e) => e.name === 'wp:anchor')
  expect(child(anchor, 'wp:wrapTopAndBottom')).toBeDefined()
  expect(child(anchor, 'wp:positionV')?.attributes['relativeFrom']).toBe('paragraph')
  const canvas = all.find((e) => e.name === 'wpc:wpc')
  const nodes = childrenOf(canvas, 'wps:wsp')
  expect(nodes).toHaveLength(3)
  const line = nodes.find((e) => child(e, 'wps:cNvCnPr') !== undefined)
  const ports = child(line, 'wps:cNvCnPr')
  expect(child(ports, 'a:stCxn')?.attributes).toMatchObject({ id: '30', idx: '3' })
  expect(child(ports, 'a:endCxn')?.attributes).toMatchObject({ id: '50', idx: '2' })
  const transform = child(child(line, 'wps:spPr'), 'a:xfrm')
  expect(child(transform, 'a:off')?.attributes).toMatchObject({ x: String(130 * 12700), y: String(26 * 12700) })
  expect(child(transform, 'a:ext')?.attributes).toMatchObject({ cx: String(90 * 12700), cy: String(20 * 12700) })
  expect(transform?.attributes['flipV']).toBe('1')
  const reopened = done(documents.importOffice(bytes, 'Diagram.docx', host))
  expect(inspect(reopened)).toMatchObject({ documentDrawing: { kind: 'canvas', canvas: graph(true) } })
  const again = new LocalSession(doc, done(reopened.save()), host)
  done(again.applyBatch([save('replace', 'picture 1')]))
  expect(inspect(done(documents.open(done(again.save()), host)))).toMatchObject({
    documentDrawing: { canvas: graph(false) },
  })
  done(session.undo())
  expect(inspect(current())).toEqual(original)
})
it('W01 refuses duplicate and detached port IDs and invalid sizes as a single change [cap:CMD-DOCUMENT-DRAWING] [cap:DO-39]', () => {
  const session = sample(),
    before = done(session.save())
  for (const canvas of [
    { nodes: [first, first], connectors: [] },
    { nodes: [first], connectors: [link] },
    { nodes: [first, second], connectors: [{ ...link, id: 30 }] },
    { nodes: [first, second], connectors: [{ ...link, to: { node: 30, side: 'left' } }] },
    { nodes: [{ ...first, box: { ...first.box, x: 1500 } }], connectors: [] },
  ]) {
    const reply = session.applyBatch([
      save('create', 'paragraph 1'),
      { edit: 'drawing', at: 'picture 1', change: { kind: 'replace', canvas } },
    ])
    expect(reply).toHaveProperty('refused', 'invalid')
    expect(done(session.save())).toEqual(before)
  }
})
