import { expect, it } from 'vitest'
import { documents, openSnapshot } from '../public.ts'
import { done, host } from '../layout/section-widths.cases.ts'
import { idOf } from './tree.ts'
import { edgeKinds, edgePath, sectionNumberAt } from './section-changes.ts'

it('W05 knows which section a header or footer belongs to, so that the header panel changes that one [cap:DO-21] [cap:DO-24]', () => {
  const file = documents.create('Report', host)
  const edge = { edit: 'setHeaderFooter', pages: 'all' } as const
  done(
    file.edit([
      { edit: 'insertBlocks', where: 'end', blocks: [{ paragraph: 'Cover' }, { paragraph: 'Annex' }] },
      { edit: 'insertBreak', where: { before: 'paragraph 2' }, kind: 'section' },
      { ...edge, section: 'section 1', kind: 'header', content: [{ paragraph: 'Usual' }] },
      { ...edge, section: 'section 1', kind: 'footer', content: [{ paragraph: 'Usual' }] },
      { ...edge, section: 'section 2', kind: 'header', content: [{ paragraph: 'Annex only' }] },
      { ...edge, section: 'section 2', kind: 'footer', content: [{ paragraph: 'Annex only' }] },
    ]),
  )
  const doc = openSnapshot(done(file.save()))
  const body = doc.body.blocks
    .filter(({ name }) => name === 'w:p')
    .map((block) => idOf(block))
    .filter((id) => id !== undefined)
  expect(body.map((id) => sectionNumberAt(doc, id))).toEqual([1, 2])
  for (const kind of edgeKinds)
    for (const section of doc.sections) {
      const [first] = doc.story(edgePath(doc, section, kind, 'default') ?? '')?.blocks ?? []
      const id = first === undefined ? undefined : idOf(first)
      expect(id === undefined ? 'nothing there' : sectionNumberAt(doc, id)).toBe(section.number)
    }
})
