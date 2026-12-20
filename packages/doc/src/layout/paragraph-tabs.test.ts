import { readFile } from 'node:fs/promises'
import { isRefusal, type Refusal } from '@office/core'
import { loadFonts, shelfContext, type FontBook, type Instruction } from '@office/draw'
import { child, childrenOf, element, OfficePackage, withChildren } from '@office/ooxml'
import { beforeAll, expect, it } from 'vitest'
import { documentPages, documents, openSnapshot, type DocumentEdit } from '../public.ts'

let fonts: FontBook
beforeAll(async () => { fonts = await loadFonts((name) => readFile(new URL(`../../../draw/fonts/${name}`, import.meta.url))) })
function done<T>(result: T | Refusal): T {
  if (isRefusal(result)) throw new Error(result.message)
  return result
}
const host = { context: shelfContext }, at = 'paragraph 1'
function sample() {
  const file = documents.create('Tabs', host)
  done(file.edit([
    { edit: 'insertBlocks', where: 'end', blocks: [{ paragraph: 'Net\t9.25', style: { lineSpacing: { points: 20 }, spaceBefore: 0, spaceAfter: 0 } }, { paragraph: 'Other\t10.50' }] },
    { edit: 'setSection', section: 'all', paper: { width: 240, height: 240 }, margins: { top: 20, bottom: 20, left: 20, right: 20 } },
  ]))
  return file
}
type File = ReturnType<typeof sample>
const flat = (items: readonly Instruction[]): readonly Instruction[] => items.flatMap((i) => 'inside' in i ? flat(i.inside) : [i])
const drawing = (file: File) => flat(done(file.pages(fonts)).page(0)?.instructions ?? [])
const bars = (file: File) => drawing(file).flatMap((i) => i.kind === 'path' && i.stroke !== undefined && i.path.startsWith('M80 ') ? [i.path] : [])
function decimal(file: File) {
  const reader = openSnapshot(done(file.save())), pages = documentPages(reader, fonts)
  return reader.blocks.map((block) => pages.caretAt({ block: block.id, offset: reader.inline(block.element).text.indexOf('.') })?.x)
}

it('W04 paints an imported bar relative to the paragraph column without moving the following text [cap:DO-09]', () => {
  const file = sample(), pack = OfficePackage.open(done(file.exportOffice()).bytes), path = 'word/document.xml'
  const root = pack.xml(path), body = child(root, 'w:body'), p = child(body, 'w:p'), props = child(p, 'w:pPr')
  if (root === undefined || body === undefined || p === undefined || props === undefined) throw new Error('Missing paragraph properties')
  const tabs = element('w:tabs', {}, [element('w:tab', { 'w:val': 'bar', 'w:pos': 1200 })])
  const changed = withChildren(p, p.children.map((c) => c === props ? withChildren(props, [tabs, ...props.children]) : c))
  const inside = withChildren(body, body.children.map((c) => c === p ? changed : c))
  pack.setXml(path, withChildren(root, root.children.map((c) => c === body ? inside : c)))
  const reopened = done(documents.importOffice(pack.save(), 'Rule.docx', host))
  expect(bars(reopened)).toEqual(['M80 20V40'])
  expect(decimal(reopened)).toEqual(decimal(file))
})

it('W01 keeps decimal digits aligned after an edit with a leader and a vertical rule through DOCX reopen [cap:DO-09]', () => {
  const file = sample(), other = documents.open(done(file.save()), host), before = decimal(file), base = file.revision
  const change: DocumentEdit = { edit: 'setParagraphStyle', at: [at, 'paragraph 2'], style: { tabs: [{ at: 150, align: 'decimal', leader: 'dot' }, { at: 60, align: 'bar' }] } }
  done(file.editAt(base, [change]))
  expect(file.editAt(base, [change])).toHaveProperty('refused', 'changed_since')
  for (const point of decimal(file)) expect(point).toBeCloseTo(170, 4)
  expect(bars(file)).toHaveLength(2)
  expect(drawing(file).some((i) => i.kind === 'glyphs' && i.text.includes('...'))).toBe(true)
  done(file.undo())
  expect(decimal(file)).toEqual(before)
  expect(bars(file)).toEqual([])
  done(file.redo())
  done(file.edit([{ edit: 'setText', at, part: { find: '9' }, text: '1234' }]))
  const bytes = done(file.exportOffice()).bytes, root = OfficePackage.open(bytes).xml('word/document.xml')
  for (const p of childrenOf(child(root, 'w:body'), 'w:p')) {
    const stops = childrenOf(child(child(p, 'w:pPr'), 'w:tabs'), 'w:tab')
    expect(stops.map((s) => s.attributes)).toEqual([{ 'w:val': 'bar', 'w:pos': '1200' }, { 'w:val': 'decimal', 'w:pos': '3000', 'w:leader': 'dot' }])
  }
  const restored = done(documents.importOffice(bytes, 'Tabs.docx', host))
  for (const point of decimal(restored)) expect(point).toBeCloseTo(170, 4)
  expect(bars(restored)).toEqual(bars(file))
  expect(decimal(other)).toEqual(before)
  done(restored.edit([{ edit: 'setParagraphStyle', at, style: { tabs: null } }]))
  expect(bars(restored)).toHaveLength(1)
})

it('W01 refuses duplicate tab positions after twip rounding without committing an earlier edit [cap:DO-09]', () => {
  const file = sample(), before = decimal(file), base = file.revision
  expect(file.edit([
    { edit: 'setText', at, text: 'Different' },
    { edit: 'setParagraphStyle', at, style: { tabs: [{ at: 40, align: 'left' }, { at: 40.01, align: 'right' }] } },
  ])).toHaveProperty('refused', 'invalid')
  expect(file.revision).toBe(base)
  expect(decimal(file)).toEqual(before)
})
