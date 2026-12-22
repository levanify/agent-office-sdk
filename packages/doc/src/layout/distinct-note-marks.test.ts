import { isRefusal, LocalSession } from '@office/core'
import { childrenOf, everyElement, OfficePackage, textOf } from '@office/ooxml'
import { expect, it } from 'vitest'
import { doc, documents } from '../public.ts'
import { done, host, main } from './section-widths.cases.ts'

it('W05 keeps Word note families separate with the same native number and repeated editor ID seeds [cap:DO-44] [cap:DO-45]', () => {
  const file = documents.create('Mixed notes', host)
  done(file.edit([{ edit: 'insertBlocks', where: 'end', blocks: [{ paragraph: 'Target' }, { paragraph: 'Next' }] }]))
  const session = new LocalSession(doc, done(file.save()), host)
  for (const edit of ['addFootnote', 'endnote']) {
    for (const index of [1, 2]) done(session.applyBatch([{ edit, at: 'paragraph ' + index, text: edit + ' ' + index }]))
  }
  const exportFile = () =>
    OfficePackage.open(done(done(documents.open(done(session.save()), host)).exportOffice()).bytes)
  function inspect(pack: OfficePackage, kind: string) {
    const rel = pack.relations(main).find((r) => r.type.endsWith('/' + kind + 's'))
    const root = pack.xml(main)
    if (!rel || !root) throw Error('Missing note stream')
    const all = childrenOf(pack.xml(rel.target), 'w:' + kind)
    return [...everyElement(root)]
      .filter((n) => n.name === 'w:' + kind + 'Reference')
      .map((ref) => {
        const number = ref.attributes['w:id']
        const found = all.filter((n) => n.attributes['w:id'] === number)
        expect(found).toHaveLength(1)
        return [number, textOf(found[0]).trim()]
      })
  }
  const pack = exportFile()
  const feet = [
    ['1', 'addFootnote 1'],
    ['2', 'addFootnote 2'],
  ]
  expect(inspect(pack, 'footnote')).toEqual(feet)
  expect(inspect(pack, 'endnote')).toEqual([
    ['1', 'endnote 1'],
    ['2', 'endnote 2'],
  ])
  const roundTrip = done(documents.importOffice(pack.save(), 'Notes.docx', host))
  const reopened = new LocalSession(doc, done(roundTrip.save()), host)
  expect(isRefusal(reopened.applyBatch([{ edit: 'endnote', at: 'footnote 1', text: null }]))).toBe(true)
  done(reopened.applyBatch([{ edit: 'endnote', at: 'endnote 1', text: null }]))
  const removed = OfficePackage.open(done(done(documents.open(done(reopened.save()), host)).exportOffice()).bytes)
  expect(inspect(removed, 'footnote')).toEqual(feet)
  expect(inspect(removed, 'endnote')).toEqual([['2', 'endnote 2']])
})
