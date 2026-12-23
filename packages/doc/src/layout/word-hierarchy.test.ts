import { isRefusal, LocalSession } from '@office/core'
import type { Instruction } from '@office/draw'
import {
  at,
  attribute,
  checkPackage,
  childrenOf,
  everyElement,
  OfficePackage,
  mapElements,
  withAttributes,
} from '@office/ooxml'
import { expect, it } from 'vitest'
import { doc, documents, documentPages, openSnapshot, read, writeOffice } from '../public.ts'
import { done, fonts, host, main } from './section-widths.cases.ts'

const row = (id: number, parent: number | null, text: string) => ({ id, parent, text })
const head = row(1, null, 'Orders'),
  local = row(2, 1, 'Home'),
  remote = row(3, 1, 'Abroad'),
  sales = row(4, 2, 'Sales'),
  leaf = row(5, 4, 'Europe')
const nodes = [head, local, sales, leaf, remote]
const create = {
  edit: 'diagram',
  at: 'paragraph 1',
  change: { action: 'create', width: 390, height: 240, layout: 'down', nodes },
}
const edit = (change: Readonly<Record<string, unknown>>, at = 'picture 1') => ({ edit: 'diagram', at, change })
function sample() {
  const file = documents.create('Hierarchy', host)
  done(file.edit([{ edit: 'insertBlocks', where: 'end', blocks: [{ paragraph: 'Team' }, { paragraph: 'Details' }] }]))
  return new LocalSession(doc, done(file.save()), host)
}
type File = ReturnType<typeof documents.create>
const inspect = (file: File) =>
  done(file.read({ what: 'object', place: 'picture 1' })).objects?.find((o) => o.kind === 'picture')
const words = (items: readonly Instruction[]): string =>
  items.map((i): string => ('inside' in i ? words(i.inside) : i.kind === 'glyphs' ? i.text : '')).join('')
function native(file: File) {
  const pack = OfficePackage.open(done(file.exportOffice()).bytes),
    root = pack.xml(main)
  if (!root) throw Error('Missing document')
  expect(checkPackage(pack)).toEqual([])
  const ids = [...everyElement(root)].find((e) => e.name === 'dgm:relIds')
  const target = (id: string | undefined, type: string) => {
    const link = pack.relations(main).find((r) => r.id === id)
    if (!link) throw Error('Missing ' + type)
    expect(link.external).toBe(false)
    expect(link.type.endsWith('/' + type)).toBe(true)
    if (!pack.xml(link.target)) throw Error('Unavailable ' + type)
    return link.target
  }
  const data = pack.xml(target(attribute(ids, 'r:dm'), 'diagramData')),
    layout = target(attribute(ids, 'r:lo'), 'diagramLayout')
  target(attribute(ids, 'r:qs'), 'diagramQuickStyle')
  target(attribute(ids, 'r:cs'), 'diagramColors')
  const drawing = target(attribute(at(data, 'dgm:extLst', 'a:ext', 'dsp:dataModelExt'), 'relId'), 'diagramDrawing')
  const locations = childrenOf(at(pack.xml(drawing), 'dsp:spTree'), 'dsp:sp')
    .filter((e) => at(e, 'dsp:txBody'))
    .map((e) => at(e, 'dsp:spPr', 'a:xfrm', 'a:off')?.attributes)
  const edges = childrenOf(at(data, 'dgm:cxnLst'), 'dgm:cxn')
    .filter((e) => attribute(e, 'type') === 'parOf')
    .map((e) => [attribute(e, 'srcId'), attribute(e, 'destId'), attribute(e, 'srcOrd')])
  return { pack, locations, edges, layout, drawing }
}
it('W01 reflows an entire Word hierarchy after moving a branch and keeps the native graph editable [cap:CMD-DOCUMENT-DIAGRAM] [cap:DO-40]', () => {
  const session = sample()
  const current = () => done(documents.open(done(session.save()), host))
  expect(isRefusal(session.applyBatch([create]))).toBe(false)
  const first = inspect(current())
  if (!first) throw Error('Missing diagram')
  expect(first).toMatchObject({ diagram: { layout: 'down', nodes } })
  const before = native(current())
  expect(before.locations).toHaveLength(5)
  expect(before.edges).toContainEqual(['2', '4', '0'])
  done(
    session.applyBatch([
      edit({ action: 'move', id: 4, parent: 3, index: 0 }, first.id),
      edit({ action: 'rename', id: 4, text: 'Retail' }, first.id),
    ]),
  )
  const next = [head, local, remote, row(4, 3, 'Retail'), leaf]
  expect(inspect(current())).toMatchObject({ id: first.id, diagram: { layout: 'down', nodes: next } })
  const moved = native(current())
  expect(moved.edges).toContainEqual(['3', '4', '0'])
  expect(moved.edges).not.toContainEqual(['2', '4', '0'])
  expect(moved.edges).toContainEqual(['4', '5', '0'])
  expect(moved.locations).not.toEqual(before.locations)
  done(session.applyBatch([edit({ action: 'layout', layout: 'right' })]))
  const right = native(current())
  expect(right.locations).not.toEqual(moved.locations)
  expect(right.edges).toEqual(moved.edges)
  done(session.undo())
  expect(inspect(current())).toMatchObject({ diagram: { layout: 'down', nodes: next } })
  done(session.redo())
  expect(inspect(current())).toMatchObject({ diagram: { layout: 'right', nodes: next } })
  const back = done(documents.importOffice(right.pack.save(), 'Hierarchy.docx', host))
  expect(inspect(back)).toMatchObject({ diagram: { layout: 'right', nodes: next } })
  const snapshot = openSnapshot(done(back.save()))
  for (const role of ['viewer', 'commenter'] as const) {
    const shown = done(read(snapshot, { role, what: 'object', place: 'picture 1', limit: 10, after: undefined }))
    expect(shown.objects?.find((o) => o.kind === 'picture')).toMatchObject({
      diagram: { layout: 'right', nodes: next },
    })
  }
  const filtered = done(writeOffice(snapshot, { copy: 'clean', format: 'office', place: undefined })).bytes
  const shownCopy = done(documents.importOffice(filtered, 'Shared.docx', host))
  expect(inspect(shownCopy)).toMatchObject({ diagram: { layout: 'right', nodes: next } })
  expect(native(shownCopy).edges).toEqual(right.edges)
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
  expect(dated.objects?.find((o) => o.kind === 'picture')).not.toHaveProperty('diagram')
  const painted = words(documentPages(snapshot, fonts).page(0)?.instructions ?? [])
  for (const node of next) expect(painted).toContain(node.text)
  expect(painted).not.toContain('Sales')
  const again = new LocalSession(doc, done(back.save()), host)
  const returned = () => done(documents.open(done(again.save()), host))
  done(
    again.applyBatch([
      edit({ action: 'promote', id: 4 }),
      edit({ action: 'add', item: row(7, 1, 'Stores'), index: 2 }),
      edit({ action: 'demote', id: 4 }),
    ]),
  )
  expect(inspect(returned())).toMatchObject({
    diagram: { nodes: [head, local, remote, row(7, 1, 'Stores'), row(4, 7, 'Retail'), leaf] },
  })
  done(again.applyBatch([edit({ action: 'remove', id: 7 })]))
  expect(inspect(returned())).toMatchObject({ diagram: { nodes: [head, local, remote] } })
  expect(native(returned()).locations).toHaveLength(3)
})
it('W01 rejects cycles, bad siblings and disconnected Word diagram edits atomically [cap:CMD-DOCUMENT-DIAGRAM] [cap:DO-40]', () => {
  const session = sample()
  expect(isRefusal(session.applyBatch([create]))).toBe(false)
  const before = done(session.save())
  for (const invalid of [
    { action: 'move', id: 1, parent: 4, index: 0 },
    { action: 'move', id: 4, parent: 3, index: 1 },
    { action: 'add', item: row(1, null, 'Again') },
    { action: 'add', item: row(10, 99, 'Orphan') },
    { action: 'promote', id: 1 },
    { action: 'demote', id: 2 },
    { action: 'remove', id: 1 },
  ]) {
    expect(session.applyBatch([edit({ action: 'rename', id: 4, text: 'Discard' }), edit(invalid)])).toHaveProperty(
      'refused',
      'invalid',
    )
    expect(done(session.save())).toEqual(before)
  }
})
it('W01 displays stored SmartArt with an unknown template and protects its original parts [cap:DO-40]', () => {
  const session = sample()
  expect(isRefusal(session.applyBatch([create]))).toBe(false)
  const { pack, layout, drawing } = native(done(documents.open(done(session.save()), host)))
  const style = pack.xml(layout)
  if (!style) throw Error('Missing layout')
  pack.setXml(layout, withAttributes(style, { uniqueId: 'urn:example:alternate-hierarchy' }))
  const imported = done(documents.importOffice(pack.save(), 'Alternate.docx', host))
  expect(inspect(imported)).not.toHaveProperty('diagram')
  const page = documentPages(openSnapshot(done(imported.save())), fonts).page(0)
  expect(words(page?.instructions ?? [])).toContain('Europe')
  expect(page?.notExact.some((s) => /diagram|SmartArt/i.test(s))).toBe(true)
  expect(
    new LocalSession(doc, done(imported.save()), host).applyBatch([edit({ action: 'remove', id: 2 })]),
  ).toHaveProperty('refused', 'unsupported')
  done(imported.edit([{ edit: 'insertBlocks', where: 'end', blocks: [{ paragraph: 'Summary' }] }]))
  const saved = OfficePackage.open(done(imported.exportOffice()).bytes)
  for (const path of [layout, drawing]) expect(saved.bytes(path)).toEqual(pack.bytes(path))
})
it('W01 removes both the stored Word diagram drawing and graph from a hidden object copy [cap:DO-40]', () => {
  const session = sample()
  expect(isRefusal(session.applyBatch([create]))).toBe(false)
  const { pack } = native(done(documents.open(done(session.save()), host))),
    root = pack.xml(main)
  if (!root) throw Error('Missing document')
  pack.setXml(
    main,
    mapElements(root, (e) => (e.name === 'wp:docPr' ? withAttributes(e, { hidden: 1 }) : e)),
  )
  const imported = done(documents.importOffice(pack.save(), 'Quiet.docx', host))
  expect(
    new LocalSession(doc, done(imported.save()), host).applyBatch([edit({ action: 'rename', id: 2, text: 'Never' })]),
  ).toHaveProperty('refused', 'not_allowed')
  const snapshot = openSnapshot(done(imported.save()))
  for (const role of ['viewer', 'editor', 'owner'] as const) {
    const reply = read(snapshot, { role, what: 'object', place: 'picture 1', limit: 10, after: undefined })
    if (!isRefusal(reply)) expect(JSON.stringify(reply.objects)).not.toContain('Europe')
  }
  const clean = OfficePackage.open(
    done(writeOffice(snapshot, { copy: 'clean', format: 'office', place: undefined })).bytes,
  )
  expect(clean.relations(main).filter((r) => r.type.includes('/diagram'))).toHaveLength(0)
  for (const path of clean.paths.filter((p) => p.endsWith('.xml'))) expect(clean.text(path)).not.toContain('Europe')
})
