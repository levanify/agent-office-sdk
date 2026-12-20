import { readFile } from 'node:fs/promises'
import { isRefusal, type Refusal } from '@office/core'
import { loadFonts, shelfContext, type FontBook } from '@office/draw'
import { child, childrenOf, OfficePackage } from '@office/ooxml'
import { beforeAll, expect, it } from 'vitest'
import { documentPages, documents, openSnapshot } from '../public.ts'

let fonts: FontBook
beforeAll(async () => { fonts = await loadFonts((name) => readFile(new URL(`../../../draw/fonts/${name}`, import.meta.url))) })
function done<T>(value: T | Refusal): T {
  if (isRefusal(value)) throw new Error(value.message)
  return value
}
const host = { context: shelfContext }, at = 'paragraph 2'
const spacing = { lineSpacing: { points: 20 }, spaceBefore: 0, spaceAfter: 0 }
function report(first: string, second: string) {
  const file = documents.create('Keeps', host)
  done(file.edit([
    { edit: 'insertBlocks', where: 'end', blocks: [{ paragraph: first, style: spacing }, { paragraph: second, style: spacing }] },
    { edit: 'setSection', section: 'all', paper: { width: 240, height: 124 }, margins: { top: 20, bottom: 20, left: 20, right: 20 } },
  ]))
  return file
}
const layout = (file: ReturnType<typeof report>) => documentPages(openSnapshot(done(file.save())), fonts)
function distribution(file: ReturnType<typeof report>) {
  const pages = layout(file)
  return pages.seats.map((_, i) => pages.linesOn(i).length)
}
it('W04 changes widow control and restores inherited line breaks after undo and DOCX reopen [cap:DO-22]', () => {
  const file = report('A\vB\vC', 'D\vE\vF\vG'), other = documents.open(done(file.save()), host)
  expect(distribution(file)).toEqual([3, 4])
  done(file.edit([{ edit: 'setParagraphStyle', at, style: { widowControl: false } }]))
  expect(distribution(file)).toEqual([4, 3])
  done(file.undo())
  expect(distribution(file)).toEqual([3, 4])
  done(file.redo())
  const bytes = done(file.exportOffice()).bytes, body = child(OfficePackage.open(bytes).xml('word/document.xml'), 'w:body')
  expect(child(child(childrenOf(body, 'w:p')[1], 'w:pPr'), 'w:widowControl')?.attributes['w:val']).toBe('0')
  const copy = done(documents.importOffice(bytes, 'Keeps.docx', host))
  expect(distribution(copy)).toEqual([4, 3])
  done(copy.edit([{ edit: 'setParagraphStyle', at, style: { widowControl: null } }]))
  expect(distribution(copy)).toEqual([3, 4])
  expect(distribution(other)).toEqual([3, 4])
})
it('W04 moves a heading with its text and reports an oversized keep group only on the forced split [cap:DO-22]', () => {
  const file = report('A\vB\vC', 'Heading')
  done(file.edit([{ edit: 'setParagraphStyle', at, style: { keepWithNext: true } }, { edit: 'insertBlocks', where: 'end', blocks: [{ paragraph: 'D\vE', style: { ...spacing, keepLinesTogether: true } }] }]))
  expect(distribution(file)).toEqual([3, 3])
  done(file.edit([{ edit: 'setText', at: 'paragraph 3', text: 'D\vE\vF\vG\vH' }]))
  expect(distribution(file)).toEqual([3, 4, 2])
  const pages = layout(file)
  expect(pages.seats.map((_, i) => pages.page(i)?.notExact.some((why) => why.includes('keep together')))).toEqual([false, true, false])
})
