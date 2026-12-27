import { isRefusal, type DocumentCanvas } from '@office/core'
import { checkPackage, child, everyElement, mapElements, OfficePackage, withAttributes } from '@office/ooxml'
import { expect, it } from 'vitest'
import { documents, openSnapshot, documentPages } from '../public.ts'
import { done, fonts, host, main } from './section-widths.cases.ts'
const graph = (text: string): DocumentCanvas => ({
  nodes: [
    { id: 71, kind: 'rect', box: { x: 10, y: 8, width: 100, height: 42 }, text, fill: 'FAF7DB', stroke: null },
    {
      id: 92,
      kind: 'roundRect',
      box: { x: 202, y: 8, width: 84, height: 42 },
      text: 'Goal',
      fill: null,
      stroke: '285EFE',
    },
  ],
  connectors: [
    { id: 200, from: { node: 92, side: 'left' }, to: { node: 71, side: 'right' }, colour: '775BAB', arrow: false },
  ],
})
function twoCanvases() {
  const file = documents.create('Teams', host)
  done(
    file.edit([
      { edit: 'insertBlocks', where: 'end', blocks: [{ paragraph: 'North' }, { paragraph: 'South' }] },
      { edit: 'drawing', at: 'paragraph 1', change: { kind: 'create', canvas: graph('First') } },
      { edit: 'drawing', at: 'paragraph 2', change: { kind: 'create', canvas: graph('Last') } },
    ]),
  )
  return file
}
it('W01 keeps local connector endpoints bound when separate paragraph drawings use identical IDs [cap:CMD-DOCUMENT-DRAWING] [cap:DO-39]', () => {
  const file = twoCanvases()
  const output = done(file.exportOffice()).bytes
  expect(checkPackage(OfficePackage.open(output))).toEqual([])
  const pack = OfficePackage.open(output),
    root = pack.xml(main)
  if (!root) throw Error('No document')
  const all = [...everyElement(root)],
    numbers = all.filter((e) => e.name === 'wp:docPr').map((e) => e.attributes['id'])
  expect(numbers).toHaveLength(2)
  expect(new Set(numbers).size).toBe(2)
  const canvases = all.filter((e) => e.name === 'wpc:wpc')
  expect(canvases).toHaveLength(2)
  for (const canvas of canvases) {
    const elements = [...everyElement(canvas)]
    const ids = elements.filter((e) => e.name === 'wps:cNvPr').map((e) => e.attributes['id'])
    expect(new Set(ids)).toEqual(new Set(['71', '92', '200']))
    const connection = elements.find((e) => e.name === 'wps:cNvCnPr')
    expect(child(connection, 'a:stCxn')?.attributes['id']).toBe('92')
    expect(child(connection, 'a:endCxn')?.attributes['id']).toBe('71')
    expect(elements.find((e) => e.name === 'a:xfrm')?.attributes['flipH']).toBe('1')
  }
  const copy = done(documents.importOffice(output, 'Teams.docx', host))
  const same = () => done(copy.read({ what: 'object', place: 'picture 1' })).objects?.find((o) => o.kind === 'picture')
  const origin = same()
  done(copy.edit([{ edit: 'drawing', at: 'picture 2', change: { kind: 'replace', canvas: graph('New') } }]))
  expect(same()).toEqual(origin)
  const page = documentPages(openSnapshot(done(copy.save())), fonts).page(0)
  const painted = JSON.stringify(page?.instructions)
  expect(painted).toContain('775BAB')
  expect(painted).toContain('FAF7DB')
  expect(
    done(copy.read({ what: 'object', place: 'picture 2' })).objects?.find((o) => o.kind === 'picture')?.documentDrawing,
  ).toMatchObject({ canvas: graph('New') })
})
it('W01 refuses changes to a locked drawing and preserves the saved document [cap:CMD-DOCUMENT-DRAWING] [cap:DO-39]', () => {
  const file = twoCanvases(),
    pack = OfficePackage.open(done(file.exportOffice()).bytes)
  const root = pack.xml(main)
  if (!root) throw Error('No document')
  pack.setXml(
    main,
    mapElements(root, (e) => (e.name === 'wp:anchor' ? withAttributes(e, { locked: 1 }) : e)),
  )
  const copy = done(documents.importOffice(pack.save(), 'Controlled.docx', host))
  const before = done(copy.save())
  const change = { kind: 'replace', canvas: graph('Changed') } as const
  const refused = copy.edit([{ edit: 'drawing', at: 'picture 1', change }])
  expect(refused).toHaveProperty('refused', 'not_allowed')
  expect(done(copy.save())).toEqual(before)
  expect(isRefusal(copy.read({ what: 'object', place: 'picture 1' }))).toBe(false)
})
