import { isRefusal, LocalSession } from '@office/core'
import type { Instruction } from '@office/draw'
import { at, checkPackage, childrenOf, everyElement, OfficePackage, textOf } from '@office/ooxml'
import { expect, it } from 'vitest'
import { doc, documents, documentPages, openSnapshot } from '../public.ts'
import { done, fonts, host, main } from './section-widths.cases.ts'

const words = (items: readonly Instruction[]): string =>
  items
    .map((i): string => ('inside' in i ? words(i.inside) : i.kind === 'glyphs' ? i.text : ''))
    .join('')
    .replace(/\s/g, '')
const section = (number: number, placement: string, start: number) => ({
  edit: 'setSection',
  section: 'section ' + number,
  endnoteNumbers: { format: 'upperRoman', restart: 'eachSect', start, placement },
})
const note = (at: string, text: string | null) => ({ edit: 'endnote', at, text })
function sample() {
  const file = documents.create('Section notes', host)
  done(
    file.edit([
      {
        edit: 'insertBlocks',
        where: 'end',
        blocks: ['First', '', 'Second', '', 'Last'].map((paragraph) => ({ paragraph })),
      },
      { edit: 'insertBreak', where: { after: 'paragraph 2' }, kind: 'section' },
      { edit: 'insertBreak', where: { after: 'paragraph 4' }, kind: 'section' },
    ]),
  )
  return new LocalSession(doc, done(file.save()), host)
}
type Draft = ReturnType<typeof sample>
const fileOf = (session: Draft) => done(documents.open(done(session.save()), host))
function pages(session: Draft) {
  const result = documentPages(openSnapshot(done(session.save())), fonts)
  return Array.from({ length: result.count }, (_, i) => words(result.page(i)?.instructions ?? []))
}
const find = (session: Draft, place: string) => {
  const first = done(fileOf(session).read({ what: 'object', place })).objects?.[0]
  if (!first) throw Error('Missing ' + place)
  return first
}
it('W05 moves a Word section with its endnotes and keeps document notes at the end after DOCX reopen [cap:CMD-DOCUMENT-ENDNOTE] [cap:DO-45]', () => {
  const session = sample()
  expect(isRefusal(session.applyBatch([note('paragraph 1', 'Alpha')]))).toBe(false)
  done(
    session.applyBatch([
      note('paragraph 5', 'Omega'),
      note('paragraph 3', 'Beta'),
      section(1, 'document', 4),
      section(2, 'section', 8),
      section(3, 'document', 1),
    ]),
  )
  const before = ['FirstIV', 'SecondVIIIVIIIBeta', 'LastIIVAlphaIOmega']
  expect(pages(session)).toEqual(before)
  const beta = find(session, 'endnote 2')
  expect(beta).toMatchObject({
    kind: 'endnote',
    text: 'Beta',
    documentNote: { kind: 'endnote', label: 'VIII', section: 2, placement: 'section' },
  })
  done(session.applyBatch([{ edit: 'moveBlocks', blocks: ['paragraph 3', 'paragraph 4'], where: 'start' }]))
  const after = ['SecondVIIIVIIIBeta', 'FirstIV', 'LastIIVAlphaIOmega']
  expect(pages(session)).toEqual(after)
  expect(find(session, 'endnote 1')).toMatchObject({
    id: beta.id,
    text: 'Beta',
    documentNote: { label: 'VIII', section: 1 },
  })
  done(session.undo())
  expect(pages(session)).toEqual(before)
  done(session.redo())
  const pack = OfficePackage.open(done(fileOf(session).exportOffice()).bytes)
  expect(checkPackage(pack)).toEqual([])
  const link = pack.relations(main).find((r) => r.type.endsWith('/endnotes'))
  if (!link) throw Error('Missing endnotes relationship')
  expect(link.external).toBe(false)
  const endnotes = childrenOf(pack.xml(link.target), 'w:endnote').filter((n) => n.attributes['w:type'] === undefined)
  expect(endnotes).toHaveLength(3)
  const root = pack.xml(main)
  if (!root) throw Error('Missing document')
  const sections = [...everyElement(root)].filter((e) => e.name === 'w:sectPr')
  expect(sections.map((s) => at(s, 'w:endnotePr', 'w:pos')?.attributes['w:val'])).toEqual([
    'sectEnd',
    'docEnd',
    'docEnd',
  ])
  const refs = [...everyElement(root)].filter((e) => e.name === 'w:endnoteReference')
  expect(refs.map((e) => textOf(endnotes.find((n) => n.attributes['w:id'] === e.attributes['w:id'])).trim())).toEqual([
    'Beta',
    'Alpha',
    'Omega',
  ])
  const back = done(documents.importOffice(pack.save(), 'Sections.docx', host))
  const again = new LocalSession(doc, done(back.save()), host)
  expect(pages(again)).toEqual(after)
  const target = find(again, 'endnote 1').id
  done(again.applyBatch([note(target, 'Restated')]))
  expect(pages(again)[0]).toBe('SecondVIIIVIIIRestated')
  done(again.applyBatch([note(target, null)]))
  expect(pages(again)[0]).toBe('Second')
  done(again.undo())
  expect(pages(again)[0]).toBe('SecondVIIIVIIIRestated')
})
