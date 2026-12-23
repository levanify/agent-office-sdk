import { readFile } from 'node:fs/promises'
import { isRefusal, type Refusal } from '@office/core'
import { loadFonts, shelfContext, type FontBook } from '@office/draw'
import { child, childrenOf, element, OfficePackage, withChildren } from '@office/ooxml'
import { beforeAll, expect, it } from 'vitest'
import { documentPages, documents, openSnapshot } from '../public.ts'

let fonts: FontBook
beforeAll(async () => {
  fonts = await loadFonts((name) => readFile(new URL(`../../../draw/fonts/${name}`, import.meta.url)))
})
function done<T>(value: T | Refusal): T {
  if (isRefusal(value)) throw new Error(value.message)
  return value
}
const host = { context: shelfContext },
  settings = 'word/settings.xml'
function report() {
  const file = documents.create('Bound report', host)
  done(
    file.edit([
      {
        edit: 'insertBlocks',
        where: 'end',
        blocks: [{ paragraph: 'Cover' }, { paragraph: 'Body' }, { paragraph: 'End' }],
      },
      { edit: 'insertBreak', kind: 'section', where: { before: 'paragraph 2' } },
      { edit: 'insertBreak', kind: 'page', where: { before: 'paragraph 3' } },
      { edit: 'setPageNumbers', section: 'section 2', start: 1 },
      { edit: 'setHeaderFooter', section: 'all', kind: 'header', pages: 'all', content: [{ paragraph: 'Report' }] },
      { edit: 'setSection', section: 'all', margins: { left: 60, right: 40 } },
      { edit: 'setSection', section: 'section 2', margins: { left: 90, right: 30 } },
    ]),
  )
  return file
}
function origins(file: ReturnType<typeof report>) {
  const pages = documentPages(openSnapshot(done(file.save())), fonts)
  return pages.seats.map(({ page }, i) => [page.label, page.regions[0]?.columns[0]?.x, pages.parts(i)?.header[0]?.x])
}
const mirrored = [
    ['1', 60, 60],
    ['2', undefined, undefined],
    ['1', 90, 90],
    ['2', 30, 30],
  ],
  plain = [
    ['1', 60, 60],
    ['1', 90, 90],
    ['2', 90, 90],
  ]
it('W05 places imported mirrored margins by physical page across a numbering restart [cap:DO-18]', () => {
  const file = report(),
    pack = OfficePackage.open(done(file.exportOffice()).bytes),
    tree = pack.xml(settings)
  if (tree === undefined) throw new Error('Missing settings')
  pack.setXml(settings, withChildren(tree, [element('w:mirrorMargins'), ...tree.children]))
  expect(origins(file)).toEqual(plain)
  expect(origins(done(documents.importOffice(pack.save(), 'Bound.docx', host)))).toEqual(mirrored)
})
it('W05 keeps section distances independent through mirror, undo, redo and DOCX reopen [cap:DO-18]', () => {
  const file = report(),
    other = documents.open(done(file.save()), host)
  done(file.edit([{ edit: 'setSection', section: 'all', mirror: true }]))
  expect(origins(file)).toEqual(mirrored)
  done(file.undo())
  expect(origins(file)).toEqual(plain)
  done(file.redo())
  const bytes = done(file.exportOffice()).bytes,
    pack = OfficePackage.open(bytes)
  expect(childrenOf(pack.xml(settings), 'w:mirrorMargins')).toHaveLength(1)
  const body = child(pack.xml('word/document.xml'), 'w:body')
  expect(child(child(body, 'w:sectPr'), 'w:pgMar')?.attributes).toMatchObject({ 'w:left': '1800', 'w:right': '600' })
  const copy = done(documents.importOffice(bytes, 'Bound.docx', host))
  expect(origins(copy)).toEqual(mirrored)
  done(copy.edit([{ edit: 'setSection', section: 'all', mirror: false }]))
  expect(origins(copy)).toEqual(plain)
  expect(origins(other)).toEqual(plain)
})
it('W05 refuses a section-local mirror switch or impossible margins atomically [cap:DO-18]', () => {
  const file = report()
  expect(file.edit([{ edit: 'setSection', section: 'section 2', mirror: true, margins: { left: 75 } }])).toHaveProperty(
    'refused',
  )
  expect(file.edit([{ edit: 'setSection', section: 'all', mirror: true, margins: { left: 900 } }])).toHaveProperty(
    'refused',
  )
  expect(origins(file)).toEqual(plain)
})
