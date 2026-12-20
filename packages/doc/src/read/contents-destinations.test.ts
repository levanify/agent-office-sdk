import { readFile } from 'node:fs/promises'
import { isRefusal, type Refusal } from '@office/core'
import { loadFonts, shelfContext, type FontBook } from '@office/draw'
import { child, childrenOf, element, everyElement, OfficePackage, textOf, withChildren, type Element } from '@office/ooxml'
import { beforeAll, expect, it } from 'vitest'
import { documentPages, documents, openSnapshot, writeDocument } from '../public.ts'

let fonts: FontBook
beforeAll(async () => { fonts = await loadFonts((name) => readFile(new URL(`../../../draw/fonts/${name}`, import.meta.url))) })
function done<T>(result: T | Refusal): T {
  if (isRefusal(result)) throw new Error(result.message)
  return result
}
const host = { context: shelfContext }, main = 'word/document.xml'
function report() {
  const file = documents.create('Duplicate headings', host), heading = { paragraph: 'Sales', named: 'Heading 1' }
  done(file.edit([
    { edit: 'insertBlocks', where: 'end', blocks: [heading, { paragraph: 'West' }, heading, { paragraph: 'East' }] },
    { edit: 'insertBreak', kind: 'section', where: { after: 'paragraph 2' } },
    { edit: 'setPageNumbers', section: 'section 2', start: 1 },
    { edit: 'insertContents', where: 'start', title: '', from: 1, to: 2 },
  ]))
  return file
}
type Draft = ReturnType<typeof report>
function modified(node: Element, last: Element): Element {
  if (last === node) return withChildren(node, [...node.children, element('w:r', {}, [element('w:t', {}, ['Keep this note'])])])
  return withChildren(node, node.children.map((c) => typeof c === 'string' ? c : modified(c, last)))
}
it('W06 refuses a refresh that would erase unrelated words after the last field end [cap:DO-15]', () => {
  const pack = OfficePackage.open(done(report().exportOffice()).bytes), root = pack.xml(main)
  const last = childrenOf(child(child(child(root, 'w:body'), 'w:sdt'), 'w:sdtContent'), 'w:p').at(-1)
  if (root === undefined || last === undefined) throw new Error('Missing contents')
  pack.setXml(main, modified(root, last))
  const file = done(documents.importOffice(pack.save(), 'Tail.docx', host)), base = file.revision, before = done(file.save())
  expect(file.edit([{ edit: 'updateContents', contents: 'contents 1' }])).toHaveProperty('refused', 'invalid')
  expect(file.revision).toBe(base)
  expect(done(file.save())).toEqual(before)
  expect(textOf(OfficePackage.open(done(file.exportOffice()).bytes).xml(main))).toContain('Keep this note')
})
function check(file: Draft) {
  const doc = openSnapshot(done(file.save())), pages = documentPages(doc, fonts)
  const bytes = writeDocument(doc, { copy: 'full', pageOf: pages.numberOf }).bytes, root = OfficePackage.open(bytes).xml(main)
  if (root === undefined) throw new Error('Missing body')
  const links = [...everyElement(root)].filter((e) => e.name === 'w:hyperlink')
  const targets = childrenOf(child(root, 'w:body'), 'w:p').flatMap((p) => childrenOf(p, 'w:bookmarkStart').map((b) => b.attributes['w:name']))
  expect(links).toHaveLength(2)
  expect(new Set(targets).size).toBe(2)
  expect(links.map((link) => link.attributes['w:anchor'])).toEqual(targets)
  for (const link of links) {
    const nodes = [...everyElement(link)]
    expect(nodes.filter((e) => e.name === 'w:instrText').map(textOf).join('').trim()).toBe(`PAGEREF ${link.attributes['w:anchor'] ?? ''} \\h`)
    expect(nodes.filter((e) => e.name === 'w:t').map(textOf).join('')).toBe('Sales1')
  }
  return { targets, bytes }
}
it('W06 follows separate bookmarks after swapping duplicate headings on pages both numbered one [cap:DO-15]', () => {
  const file = report(), other = documents.open(done(file.save()), host), base = file.revision
  const ids = done(file.read({ what: 'outline' })).outline?.filter((h) => h.title.startsWith('Sales (heading')).map((h) => h.id ?? '') ?? []
  const a = ids[0], b = ids[1]
  if (a === undefined || b === undefined) throw new Error('Missing headings')
  const initial = check(file).targets, swapped = [...initial].reverse()
  done(file.editAt(base, [{ edit: 'moveBlocks', blocks: [b], where: { before: a } }, { edit: 'moveBlocks', blocks: [a], where: 'end' }, { edit: 'updateContents' }]))
  expect(file.editAt(base, [{ edit: 'updateContents' }])).toHaveProperty('refused', 'changed_since')
  expect(check(file).targets).toEqual(swapped)
  done(file.undo())
  expect(check(file).targets).toEqual(initial)
  done(file.redo())
  done(file.edit([{ edit: 'updateContents' }]))
  const copy = check(file)
  expect(copy.targets).toEqual(swapped)
  expect(check(other).targets).toEqual(initial)
  expect(check(done(documents.importOffice(copy.bytes, 'Links.docx', host))).targets).toEqual(swapped)
})
