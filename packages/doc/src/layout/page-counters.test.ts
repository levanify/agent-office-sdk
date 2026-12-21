import { readFile } from 'node:fs/promises'
import { isRefusal, type Refusal } from '@office/core'
import { loadFonts, shelfContext, type Instruction } from '@office/draw'
import { child, everyElement, OfficePackage, withAttributes, withChildren, type Element } from '@office/ooxml'
import { expect, it } from 'vitest'
import { documentPages, documents, openSnapshot, read, type DocumentEdit } from '../public.ts'

const fonts = await loadFonts((name) => readFile(new URL(`../../../draw/fonts/${name}`, import.meta.url)))
const host = { context: shelfContext }, main = 'word/document.xml'
function done<T>(value: T | Refusal): T {
  if (isRefusal(value)) throw new Error(value.message)
  return value
}
const counters = [{ field: 'page' }, { text: '/' }, { field: 'section pages' }, { text: '/' }, { field: 'pages' }] as const
const next: DocumentEdit = { edit: 'insertBlocks', where: 'end', blocks: [{ paragraph: 'Summary', style: { startOnNewPage: true } }] }
const words = (items: readonly Instruction[]): string => items.map((i): string => 'inside' in i ? words(i.inside) : i.kind === 'glyphs' ? i.text : '').join('')
function lockedReport() {
  const source = documents.create('Total', host)
  done(source.edit([
    { edit: 'insertBlocks', where: 'end', blocks: [{ paragraph: 'Title' }, { paragraph: [{ text: 'Fixed' }, ...counters, { text: 'Live' }, ...counters], style: { startOnNewPage: true } }] },
    { edit: 'setPageNumbers', section: 'section 1', start: 7 },
  ]))
  const pack = OfficePackage.open(done(source.exportOffice()).bytes), doc = pack.xml(main)
  if (doc === undefined) throw new Error('Missing document')
  let field = 0
  function lock(node: Element): Element {
    if (node.name === 'w:fldChar' && node.attributes['w:fldCharType'] === 'begin') {
      field++
      if (field <= 3) return withAttributes(node, { 'w:fldLock': 'on' })
    }
    return withChildren(node, node.children.map((item) => typeof item === 'string' ? item : lock(item)))
  }
  pack.setXml(main, lock(doc))
  expect(field).toBe(6)
  return done(documents.importOffice(pack.save(), 'Totals.docx', host))
}
function drawn(file: ReturnType<typeof lockedReport>) {
  const pages = done(file.pages(fonts))
  return Array.from({ length: pages.count }, (_, i) => words(pages.page(i)?.instructions ?? []))
}
it('W05 preserves imported locked page, section and document counts beside live counters on the same line [cap:DO-24]', () => {
  const file = lockedReport()
  expect(drawn(file)[1]).toContain('Fixed1/1/1Live8/2/2')
  done(file.edit([next]))
  expect(drawn(file)[1]).toContain('Fixed1/1/1Live8/3/3')
  const bytes = done(file.exportOffice()).bytes, doc = OfficePackage.open(bytes).xml(main)
  if (doc === undefined) throw new Error('Missing document')
  expect([...everyElement(doc)].filter((e) => e.attributes['w:fldLock'] === 'on')).toHaveLength(3)
  const copy = done(documents.importOffice(bytes, 'Saved.docx', host))
  expect(drawn(copy)).toEqual(drawn(file))
})
it('W05 reads the stored total for a locked field and the new total for its live neighbor after reflow [cap:DO-24]', () => {
  const file = lockedReport()
  const text = () => {
    const doc = openSnapshot(done(file.save())), pages = documentPages(doc, fonts)
    return done(read(doc, { what: 'content', place: 'paragraph 2', limit: 1, after: undefined, role: 'viewer' }, pages)).text?.[0]?.text
  }
  expect(text()).toMatch(/^Fixed1\/1\/1Live.*\/2$/)
  done(file.edit([next]))
  expect(text()).toMatch(/^Fixed1\/1\/1Live.*\/3$/)
  done(file.undo())
  expect(text()).toMatch(/^Fixed1\/1\/1Live.*\/2$/)
  done(file.redo())
  expect(text()).toMatch(/^Fixed1\/1\/1Live.*\/3$/)
})
it('W05 restarts Roman page numbers in the annex while counting the whole report through DOCX reopen [cap:DO-24]', () => {
  const file = documents.create('Annex', host)
  const restart: DocumentEdit = { edit: 'setPageNumbers', section: 'section 2', start: 4, look: 'I' }
  done(file.edit([
    { edit: 'insertBlocks', where: 'end', blocks: [{ paragraph: 'Cover' }, { paragraph: 'Annex' }] },
    { edit: 'insertBreak', where: { before: 'paragraph 2' }, kind: 'section' },
    restart,
    { edit: 'setHeaderFooter', kind: 'footer', section: 'all', pages: 'all', content: [{ paragraph: [...counters] }] },
  ]))
  const labels = (f: typeof file) => drawn(f).map((line) => line.match(/[IVX0-9]+\/\d+\/\d+/)?.[0])
  const before = ['1/1/2', 'IV/1/2'], after = ['1/1/3', 'IV/2/3', 'V/2/3']
  expect(labels(file)).toEqual(before)
  done(file.edit([restart]))
  expect(labels(file)).toEqual(before)
  const base = file.revision, other = documents.open(done(file.save()), host)
  done(file.editAt(base, [next]))
  expect(labels(file)).toEqual(after)
  expect(file.editAt(base, [restart])).toHaveProperty('refused', 'changed_since')
  expect(labels(other)).toEqual(before)
  done(file.undo())
  expect(labels(file)).toEqual(before)
  done(file.redo())
  const bytes = done(file.exportOffice()).bytes, body = child(OfficePackage.open(bytes).xml(main), 'w:body')
  expect(child(child(body, 'w:sectPr'), 'w:pgNumType')?.attributes).toMatchObject({ 'w:start': '4', 'w:fmt': 'upperRoman' })
  const copy = done(documents.importOffice(bytes, 'Annex.docx', host))
  expect(labels(copy)).toEqual(after)
  const snapshot = done(copy.save())
  expect(copy.edit([next, { edit: 'setPageNumbers', section: 'section 2', start: -1 }])).toHaveProperty('refused', 'invalid')
  expect(done(copy.save())).toEqual(snapshot)
})
