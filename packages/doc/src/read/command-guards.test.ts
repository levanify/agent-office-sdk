import { isRefusal, LocalSession, type RawEdit, type Refusal } from '@office/core'
import { shelfContext } from '@office/draw'
import { child, childrenOf, element, OfficePackage, textOf, withChildren, type Element } from '@office/ooxml'
import { expect, it } from 'vitest'
import { doc, documents } from '../public.ts'

function done<T>(result: T | Refusal): T {
  if (isRefusal(result)) throw new Error(result.message)
  return result
}
const host = { context: shelfContext }, main = 'word/document.xml'
function draft() {
  const file = new LocalSession(doc, doc.empty('Review'), host)
  done(file.applyBatch([{ edit: 'insertBlocks', where: 'end', blocks: [{ paragraph: 'Plan' }] }]))
  return file
}
function saved(...edits: RawEdit[]) {
  const file = draft()
  expect(file.applyBatch(edits)).toMatchObject({ revision: 2 })
  const after = done(file.save())
  const opened = done(documents.open(after, host))
  expect(opened.save()).toEqual(after)
  return OfficePackage.open(done(opened.exportOffice()).bytes)
}

it('W04 rolls back paragraph changes before a bad column break [cap:CMD-DOCUMENT-INSERT-BREAK]', () => {
  const file = draft(), before = done(file.save())
  expect(file.applyBatch([{ edit: 'setText', at: 'paragraph 1', text: 'Discard' }, { edit: 'insertBreak', kind: 'column', where: 'end', starts: 'odd page' }])).toHaveProperty('refused', 'invalid')
  expect(done(file.save())).toEqual(before)
})
it('W01 refuses blank named styles without adding a new entry [cap:CMD-DOCUMENT-SET-NAMED-STYLE]', () => {
  const file = draft(), before = done(file.save())
  expect(file.applyBatch([{ edit: 'setNamedStyle', name: '  ', kind: 'paragraph', text: { size: 14 } }])).toHaveProperty('refused', 'invalid')
  expect(done(file.save())).toEqual(before)
})
it('W01 retains a two line plain code paragraph [cap:CMD-DOCUMENT-SET-TEXT]', () => {
  const after = saved({ edit: 'setText', at: 'paragraph 1', text: { source: 'a\nb', language: 'plain', theme: 'dark' } })
  expect(after.text(main)).toContain('Liberation Mono')
  expect(after.text(main)).toContain('<w:br')
})
it('W01 retains a completed task after opening its document [cap:CMD-DOCUMENT-SET-LIST]', () => {
  const after = saved({ edit: 'setList', paragraphs: ['paragraph 1'], list: { numbers: '1.' } }, { edit: 'setList', paragraphs: ['paragraph 1'], checked: true })
  expect(after.text(main)).toContain('☒')
  expect(after.text(main)).toContain('w14:checked w14:val="1"')
})
it('W04 retains a decimal tab stop in a header [cap:CMD-DOCUMENT-SET-HEADER-FOOTER]', () => {
  const after = saved({ edit: 'setHeaderFooter', section: 'all', kind: 'header', pages: 'all', content: [{ paragraph: 'Total', style: { tabs: [{ at: 60, align: 'decimal' }] } }] })
  expect(after.text(after.paths.find(path => path.startsWith('word/header')) ?? '')).toContain('w:val="decimal"')
})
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
function modified(node: Element, last: Element): Element {
  if (last === node) return withChildren(node, [...node.children, element('w:r', {}, [element('w:t', {}, ['Retain the closing note'])])])
  return withChildren(node, node.children.map((c) => typeof c === 'string' ? c : modified(c, last)))
}
it('W06 refuses a refresh that would erase unrelated words after the last field end [cap:CMD-DOCUMENT-UPDATE-CONTENTS]', () => {
  const pack = OfficePackage.open(done(report().exportOffice()).bytes), root = pack.xml(main)
  const last = childrenOf(child(child(child(root, 'w:body'), 'w:sdt'), 'w:sdtContent'), 'w:p').at(-1)
  if (root === undefined || last === undefined) throw new Error('Missing contents')
  pack.setXml(main, modified(root, last))
  const file = done(documents.importOffice(pack.save(), 'Tail.docx', host)), base = file.revision, before = done(file.save())
  expect(file.edit([{ edit: 'updateContents', contents: 'contents 1' }])).toHaveProperty('refused', 'invalid')
  expect(file.revision).toBe(base)
  expect(done(file.save())).toEqual(before)
  expect(textOf(OfficePackage.open(done(file.exportOffice()).bytes).xml(main))).toContain('Retain the closing note')
})
