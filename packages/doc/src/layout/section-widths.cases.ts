import { readFile } from 'node:fs/promises'
import { isRefusal, type Refusal } from '@office/core'
import { loadFonts, shelfContext } from '@office/draw'
import { child, element, OfficePackage, withChildren } from '@office/ooxml'
import { documentPages, documents, openSnapshot } from '../public.ts'

export const fonts = await loadFonts((name) => readFile(new URL(`../../../draw/fonts/${name}`, import.meta.url)))
export function done<T>(value: T | Refusal): T {
  if (isRefusal(value)) throw new Error(value.message)
  return value
}
export const host = { context: shelfContext }, main = 'word/document.xml'
export function unequal() {
  const file = documents.create('Columns', host)
  done(file.edit([
    { edit: 'insertBlocks', where: 'end', blocks: [{ paragraph: 'First' }, { paragraph: 'Second' }] },
    { edit: 'insertBreak', where: { before: 'paragraph 2' }, kind: 'column' },
    { edit: 'setSection', section: 'all', paper: 'Letter', margins: { left: 54, right: 54 }, columns: 2 },
  ]))
  const pack = OfficePackage.open(done(file.exportOffice()).bytes), root = pack.xml(main), body = child(root, 'w:body'), section = child(body, 'w:sectPr')
  if (root === undefined || body === undefined || section === undefined) throw new Error('Missing section')
  const cols = element('w:cols', { 'w:equalWidth': '0', 'w:num': 2 }, [
    element('w:col', { 'w:w': 3600, 'w:space': 480 }), element('w:col', { 'w:w': 6000, 'w:space': 360 }),
  ])
  const changed = withChildren(section, section.children.map((c) => typeof c !== 'string' && c.name === 'w:cols' ? cols : c))
  const inside = withChildren(body, body.children.map((c) => c === section ? changed : c))
  pack.setXml(main, withChildren(root, root.children.map((c) => c === body ? inside : c)))
  return done(documents.importOffice(pack.save(), 'Columns.docx', host))
}
export function box(file: ReturnType<typeof unequal>) {
  const doc = openSnapshot(done(file.save())), pages = documentPages(doc, fonts)
  return { size: pages.sizeOf(0), columns: pages.seats[0]?.page.regions[0]?.columns.map((c) => [c.x, c.width]), x: doc.blocks.map((b) => pages.caretAt({ block: b.id, offset: 0 })?.x) }
}
