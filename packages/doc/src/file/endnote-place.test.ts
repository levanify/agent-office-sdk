import { at, checkPackage, OfficePackage } from '@office/ooxml'
import { expect, it } from 'vitest'
import { documents, openSnapshot, writeOffice } from '../public.ts'
import { done, host } from '../layout/section-widths.cases.ts'
import { endnotesNote } from './endnote-place.ts'

type Placement = 'section' | 'document'
function report(...placements: readonly Placement[]) {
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
      ...placements.map((placement, n) => ({
        edit: 'setSection' as const,
        section: 'section ' + (n + 1),
        endnoteNumbers: { format: 'decimal' as const, start: 1, restart: 'continuous' as const, placement },
      })),
    ]),
  )
  return file
}
const noted = (file: ReturnType<typeof report>, ...paragraphs: readonly number[]) =>
  done(file.edit(paragraphs.map((n) => ({ edit: 'endnote' as const, at: 'paragraph ' + n, text: 'Note ' + n }))))
function copied(file: ReturnType<typeof report>, copy: 'full' | 'clean' = 'full') {
  const doc = openSnapshot(done(file.save())),
    left = done(writeOffice(doc, { copy, format: 'office', place: undefined })),
    pack = OfficePackage.open(left.bytes),
    link = pack.relations('word/document.xml').find((r) => r.type.endsWith('/settings'))
  expect(checkPackage(pack)).toEqual([])
  return {
    bytes: left.bytes,
    notes: left.notes ?? [],
    place: at(pack.xml(link?.target ?? ''), 'w:endnotePr', 'w:pos')?.attributes['w:val'],
  }
}

it('W09 F04 writes the place of the endnotes into the document settings, where Word reads it [cap:DO-45]', () => {
  const file = report('section', 'section', 'section')
  noted(file, 1, 3)
  for (const copy of ['full', 'clean'] as const)
    expect(copied(file, copy)).toMatchObject({ place: 'sectEnd', notes: [] })
  const back = done(documents.importOffice(copied(file).bytes, 'Notes.docx', host))
  noted(back, 5)
  done(
    back.edit([
      {
        edit: 'setSection',
        section: 'all',
        endnoteNumbers: { format: 'decimal', start: 1, restart: 'continuous', placement: 'document' },
      },
    ]),
  )
  expect(copied(back)).toMatchObject({ place: 'docEnd', notes: [] })
})
it('W09 leaves the settings alone while no endnote stands at the end of a section [cap:DO-45]', () => {
  const file = report('section')
  expect(copied(file)).toMatchObject({ place: undefined, notes: [] })
  noted(file, 3)
  expect(copied(file)).toMatchObject({ place: undefined, notes: [] })
})
it('W09 F04 follows the first section with endnotes and says so when the sections differ [cap:DO-45]', () => {
  const file = report('document', 'section', 'document')
  noted(file, 3, 5)
  expect(copied(file)).toMatchObject({ place: 'sectEnd', notes: [endnotesNote] })
  noted(file, 1)
  for (const copy of ['full', 'clean'] as const)
    expect(copied(file, copy)).toMatchObject({ place: undefined, notes: [endnotesNote] })
})
it('W09 takes the place of the endnotes from the settings for a section that says nothing [cap:DO-45]', () => {
  const file = report('section', 'section', 'section')
  noted(file, 1)
  const pack = OfficePackage.open(copied(file).bytes),
    text = new TextDecoder().decode(pack.bytes('word/document.xml'))
  pack.setBytes('word/document.xml', new TextEncoder().encode(text.replace(/<w:endnotePr>.*?<\/w:endnotePr>/gs, '')))
  const back = done(documents.importOffice(pack.save(), 'Notes.docx', host))
  expect(done(back.read({ what: 'object', place: 'endnote 1' })).objects?.[0]).toMatchObject({
    documentNote: { placement: 'section' },
  })
  expect(copied(back)).toMatchObject({ place: 'sectEnd', notes: [] })
})
it('W09 gives a file without settings a place for its endnotes [cap:DO-45]', () => {
  const pack = OfficePackage.open(copied(report()).bytes),
    main = 'word/document.xml',
    relations = pack.relations(main),
    link = relations.find((r) => r.type.endsWith('/settings'))
  pack.setRelations(
    main,
    relations.filter((r) => r !== link),
  )
  pack.remove(link?.target ?? '')
  const file = done(documents.importOffice(pack.save(), 'Bare.docx', host))
  done(
    file.edit([
      {
        edit: 'setSection',
        section: 'all',
        endnoteNumbers: { format: 'decimal', start: 1, restart: 'continuous', placement: 'section' },
      },
    ]),
  )
  noted(file, 3)
  expect(copied(file)).toMatchObject({ place: 'sectEnd', notes: [] })
})
