import { LocalSession } from '@office/core'
import { element, everyElement, mapElements, OfficePackage, textOf, withChildren } from '@office/ooxml'
import { expect, it } from 'vitest'
import { doc, documents } from '../../public.ts'
import { done, host, main } from '../../layout/section-widths.cases.ts'

function withNamedPlace() {
  const file = documents.create('Named places', host)
  const blocks = ['Read more', 'See: ', 'Net sales'].map((paragraph) => ({ paragraph }))
  done(file.edit([{ edit: 'insertBlocks', where: 'end', blocks }]))
  const pack = OfficePackage.open(done(file.exportOffice()).bytes),
    body = pack.xml(main)
  if (body === undefined) throw new Error('The sample has no body')
  pack.setXml(
    main,
    mapElements(body, (node) =>
      node.name === 'w:p' && textOf(node) === 'Net sales'
        ? withChildren(node, [
            element('w:bookmarkStart', { 'w:id': '70', 'w:name': 'Turnover' }),
            ...node.children,
            element('w:bookmarkEnd', { 'w:id': '70' }),
          ])
        : node,
    ),
  )
  const opened = done(documents.importOffice(pack.save(), 'Places.docx', host))
  return new LocalSession(doc, done(opened.save()), host)
}
const opened = (session: ReturnType<typeof withNamedPlace>) => done(documents.open(done(session.save()), host))
const texts = (session: ReturnType<typeof withNamedPlace>) =>
  [1, 2, 3].map(
    (n) => done(opened(session).read({ what: 'object', place: `paragraph ${n}` })).objects?.[0]?.text.trimEnd() ?? '',
  )
function links(session: ReturnType<typeof withNamedPlace>) {
  const body = OfficePackage.open(done(opened(session).exportOffice()).bytes).xml(main)
  const all = body === undefined ? [] : [...everyElement(body)]
  return {
    leads: all.filter((node) => node.name === 'w:hyperlink').map((node) => [textOf(node), node.attributes['w:anchor']]),
    names: all.filter((node) => node.name === 'w:bookmarkStart').map((node) => node.attributes['w:name']),
  }
}

it('W09 shows the words of a named place of a Word file and follows them when they change [cap:CMD-DOCUMENT-ADD-REFERENCE]', () => {
  const session = withNamedPlace()
  session.applyBatch([{ edit: 'addReference', at: 'paragraph 2', offset: 5, to: 'bookmark Turnover', show: 'text' }])
  expect(texts(session)).toEqual(['Read more', 'See: Net sales', 'Net sales'])
  done(session.applyBatch([{ edit: 'replaceText', find: 'Net', replacement: 'Gross', in: ['paragraph 3'] }]))
  expect(texts(session)).toEqual(['Read more', 'See: Gross sales', 'Gross sales'])
  done(session.undo())
  done(session.undo())
  expect(texts(session)).toEqual(['Read more', 'See:', 'Net sales'])
})
it('W09 leads a link to a named place of a Word file without adding a second name there [cap:CMD-DOCUMENT-SET-HYPERLINK]', () => {
  const session = withNamedPlace(),
    linked = { leads: [['Read more', 'Turnover']], names: ['Turnover'] }
  session.applyBatch([{ edit: 'setHyperlink', at: 'paragraph 1', to: 'bookmark Turnover' }])
  expect(links(session)).toEqual(linked)
  done(session.undo())
  expect(links(session)).toEqual({ leads: [], names: ['Turnover'] })
  done(session.redo())
  expect(links(session)).toEqual(linked)
})
