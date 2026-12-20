import { readFile } from 'node:fs/promises'
import { isRefusal, type Refusal } from '@office/core'
import { loadFonts, shelfContext, type FontBook, type Instruction } from '@office/draw'
import { child, childrenOf, OfficePackage, withAttributes, withChildren, type Element } from '@office/ooxml'
import { beforeAll, expect, it } from 'vitest'
import { documentPages, documents, openSnapshot, read, writeDocument, type DocumentEdit } from '../public.ts'

let fonts: FontBook
beforeAll(async () => { fonts = await loadFonts((name) => readFile(new URL(`../../../draw/fonts/${name}`, import.meta.url))) })
function done<T>(value: T | Refusal): T {
  if (isRefusal(value)) throw new Error(value.message)
  return value
}
const host = { context: shelfContext }, main = 'word/document.xml'
function locked(node: Element): Element {
  if (node.name === 'w:fldChar' && node.attributes['w:fldCharType'] === 'begin') return withAttributes(node, { 'w:fldLock': '1', 'w:dirty': undefined })
  return withChildren(node, node.children.map((item) => typeof item === 'string' ? item : locked(item)))
}
function report() {
  const file = documents.create('References', host)
  done(file.edit([
    { edit: 'insertBlocks', where: 'end', blocks: [{ paragraph: 'Fixed ' }, { paragraph: 'Live ' }, { paragraph: 'Figure A' }, { paragraph: 'Appendix', style: { startOnNewPage: true } }] },
    { edit: 'addReference', at: 'paragraph 1', to: 'paragraph 3', show: 'page' },
    { edit: 'addReference', at: 'paragraph 2', to: 'paragraph 3', show: 'page' },
  ]))
  const pack = OfficePackage.open(done(file.exportOffice()).bytes), root = pack.xml(main), body = child(root, 'w:body'), first = child(body, 'w:p')
  if (root === undefined || body === undefined || first === undefined) throw new Error('Missing paragraph')
  const changed = withChildren(body, body.children.map((item) => item === first ? locked(first) : item))
  pack.setXml(main, withChildren(root, root.children.map((item) => item === body ? changed : item)))
  return done(documents.importOffice(pack.save(), 'References.docx', host))
}
const move: DocumentEdit = { edit: 'moveBlocks', blocks: ['paragraph 3'], where: 'end' }
const drawn = (all: readonly Instruction[]): string => all.map((i) => i.kind === 'glyphs' ? i.text : 'inside' in i ? drawn(i.inside) : '').join('')
function shown(file: ReturnType<typeof report>) {
  const doc = openSnapshot(done(file.save())), pages = documentPages(doc, fonts)
  const words = done(read(doc, { what: 'content', place: undefined, limit: 2, after: undefined, role: 'editor' }, pages))
  return words.text?.map((item) => item.text)
}
it('W09 keeps locked placeholders while a live page reference follows its target across undo and redo [cap:DO-48]', () => {
  const file = report()
  expect(shown(file)).toEqual(['Fixed ?', 'Live 1'])
  done(file.edit([move]))
  expect(shown(file)).toEqual(['Fixed ?', 'Live 2'])
  done(file.undo())
  expect(shown(file)).toEqual(['Fixed ?', 'Live 1'])
  done(file.redo())
  expect(shown(file)).toEqual(['Fixed ?', 'Live 2'])
  expect(drawn(done(file.pages(fonts)).page(0)?.instructions ?? [])).toContain('Fixed ?Live 2')
})
it('W09 refreshes only the unlocked result in the edited DOCX package [cap:DO-48]', () => {
  const file = report()
  done(file.edit([move]))
  const doc = openSnapshot(done(file.save())), pages = documentPages(doc, fonts)
  const bytes = writeDocument(doc, { copy: 'full', pageOf: pages.numberOf }).bytes
  const body = child(OfficePackage.open(bytes).xml(main), 'w:body'), first = child(body, 'w:p')
  expect(childrenOf(first, 'w:r').some((r) => child(r, 'w:fldChar')?.attributes['w:fldLock'] === '1')).toBe(true)
  const copy = done(documents.importOffice(bytes, 'Moved.docx', host))
  expect(done(copy.read()).text?.slice(0, 2).map((entry) => entry.text)).toEqual(['Fixed ?', 'Live 2'])
})
