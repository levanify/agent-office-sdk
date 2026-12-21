import { readFile } from 'node:fs/promises'
import { isRefusal, type Refusal } from '@office/core'
import { loadFonts, shelfContext } from '@office/draw'
import { everyElement, OfficePackage } from '@office/ooxml'
import { expect, it } from 'vitest'
import { documentPages, documents, openSnapshot } from '../public.ts'

const fonts = await loadFonts((name) => readFile(new URL(`../../../draw/fonts/${name}`, import.meta.url)))
function done<T>(result: T | Refusal): T {
  if (isRefusal(result)) throw new Error(result.message)
  return result
}
const host = { context: shelfContext }
function report() {
  const file = documents.create('Breaks', host)
  done(file.edit([{ edit: 'insertBlocks', where: 'end', blocks: ['Summary', 'Body', 'Annex'].map((paragraph) => ({ paragraph })) }, { edit: 'setSection', section: 'all', paper: 'Letter' }]))
  return file
}
function sizes(file: ReturnType<typeof report>) {
  const reader = openSnapshot(done(file.save())), pages = documentPages(reader, fonts)
  return { sections: reader.sections.length, widths: pages.seats.map(({ page }) => page.shape.width) }
}
it('W04 refuses a section start mode on page and column breaks without committing earlier changes [cap:DO-19]', () => {
  const file = report(), before = done(file.save())
  for (const kind of ['page', 'column'] as const) {
    expect(file.edit([{ edit: 'setText', at: 'paragraph 1', text: 'Changed' }, { edit: 'insertBreak', kind, where: 'end', starts: 'odd page' }])).toHaveProperty('refused', 'invalid')
    expect(done(file.save())).toEqual(before)
  }
})
it('W05 keeps a plain page break inside the first section and landscape geometry only in the annex [cap:DO-19]', () => {
  const file = report(), other = documents.open(done(file.save()), host)
  done(file.edit([{ edit: 'insertBreak', kind: 'page', where: { before: 'paragraph 2' } }]))
  const before = sizes(file), base = file.revision
  expect(before).toEqual({ sections: 1, widths: [612, 612] })
  done(file.editAt(base, [
    { edit: 'insertBreak', kind: 'section', where: { before: 'paragraph 4' }, starts: 'next page' },
    { edit: 'setSection', section: 'section 2', direction: 'landscape', paper: 'Letter' },
  ]))
  expect(file.editAt(base, [{ edit: 'insertBreak', kind: 'section', where: 'end' }])).toHaveProperty('refused', 'changed_since')
  expect(sizes(other)).toEqual({ sections: 1, widths: [612] })
  done(file.undo())
  expect(sizes(file)).toEqual(before)
  done(file.redo())
  const bytes = done(file.exportOffice()).bytes, root = OfficePackage.open(bytes).xml('word/document.xml')
  if (root === undefined) throw new Error('Missing document')
  const nodes = [...everyElement(root)]
  expect(nodes.filter((e) => e.name === 'w:br').map((e) => e.attributes['w:type'])).toEqual(['page'])
  expect(nodes.filter((e) => e.name === 'w:sectPr')).toHaveLength(2)
  expect(sizes(done(documents.importOffice(bytes, 'Breaks.docx', host)))).toEqual({ sections: 2, widths: [612, 612, 792] })
})
