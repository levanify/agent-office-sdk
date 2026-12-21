import { readFile } from 'node:fs/promises'
import { isRefusal, type Refusal } from '@office/core'
import { loadFonts, shelfContext } from '@office/draw'
import { expect, it } from 'vitest'
import { countsPages, documentPages, documents, openSnapshot, read } from '../public.ts'

const fonts = await loadFonts((name) => readFile(new URL(`../../../draw/fonts/${name}`, import.meta.url)))
const host = { context: shelfContext }
function done<T>(result: T | Refusal): T {
  if (isRefusal(result)) throw new Error(result.message)
  return result
}
function report() {
  const file = documents.create('Body fields', host)
  done(file.edit([
    { edit: 'insertBlocks', where: 'end', blocks: [
      { paragraph: 'Index' },
      { paragraph: [{ text: 'Annex ' }, { field: 'page' }, { text: ' of section length ' }, { field: 'section pages' }] },
      { paragraph: 'End', style: { startOnNewPage: true } },
    ] },
    { edit: 'insertBreak', where: { before: 'paragraph 2' }, kind: 'section' },
    { edit: 'setPageNumbers', section: 'section 2', start: 4, look: 'I' },
  ]))
  return file
}
it('W05 supplies a body section counter and printed label to a viewer without a document total field [cap:DO-24]', () => {
  const file = report()
  const entry = (draft: typeof file) => {
    const doc = openSnapshot(done(draft.save())), pages = documentPages(doc, fonts)
    return done(read(doc, { what: 'content', place: 'paragraph 2', limit: 1, after: undefined, role: 'viewer' }, pages)).text?.[0]?.text
  }
  expect(entry(file)).toBe('Annex IV of section length 2')
  done(file.edit([{ edit: 'insertBlocks', where: 'end', blocks: [{ paragraph: 'Conclusion', style: { startOnNewPage: true } }] }]))
  expect(entry(file)).toBe('Annex IV of section length 3')
  done(file.undo())
  expect(entry(file)).toBe('Annex IV of section length 2')
  done(file.redo())
  const copy = done(documents.importOffice(done(file.exportOffice()).bytes, 'Body.docx', host))
  expect(entry(copy)).toBe('Annex IV of section length 3')
})
it('W05 requests layout for a live body label or section total without a bookmark [cap:DO-24]', () => {
  for (const field of ['page', 'section pages'] as const) {
    const file = documents.create('Single counter', host)
    done(file.edit([{ edit: 'insertBlocks', where: 'end', blocks: [{ paragraph: [{ field }] }] }]))
    expect(countsPages(openSnapshot(done(file.save())))).toBe(true)
  }
})
