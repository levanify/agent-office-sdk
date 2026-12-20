import { readFile } from 'node:fs/promises'
import { isRefusal, type Refusal } from '@office/core'
import { loadFonts, shelfContext, type FontBook } from '@office/draw'
import { child, childrenOf, OfficePackage } from '@office/ooxml'
import { beforeAll, expect, it } from 'vitest'
import { documentPages, documents, openSnapshot } from '../public.ts'

let fonts: FontBook
beforeAll(async () => { fonts = await loadFonts((name) => readFile(new URL(`../../../draw/fonts/${name}`, import.meta.url))) })
function done<T>(result: T | Refusal): T {
  if (isRefusal(result)) throw new Error(result.message)
  return result
}
const host = { context: shelfContext }, first = 'paragraph 1', second = 'paragraph 2'
const lines = { lineSpacing: { points: 20 }, spaceBefore: 0, spaceAfter: 0 }
function sample(after: number) {
  const file = documents.create('Spacing', host)
  done(file.edit([
    { edit: 'insertBlocks', where: 'end', blocks: [
      { paragraph: 'A\vB', style: { ...lines, spaceAfter: after } },
      { paragraph: 'C\vD', style: { ...lines, spaceBefore: 6, startOnNewPage: true } },
    ] },
    { edit: 'setSection', section: 'all', paper: { width: 240, height: 240 }, margins: { top: 20, bottom: 20, left: 20, right: 20 } },
  ]))
  return file
}
function tops(file: ReturnType<typeof sample>) {
  const layout = documentPages(openSnapshot(done(file.save())), fonts)
  return layout.seats.map((_, page) => layout.linesOn(page).map((line) => line.top))
}
it('W04 separates space after the last paragraph on one page from space before the next [cap:DO-04]', () => {
  const file = sample(0), before = tops(file), isolated = documents.open(done(file.save()), host)
  expect(before).toEqual([[20, 40], [26, 46]])
  done(file.edit([{ edit: 'setParagraphStyle', at: first, style: { spaceAfter: 24 } }]))
  expect(tops(file)).toEqual(before)
  done(file.edit([{ edit: 'setParagraphStyle', at: second, style: { spaceBefore: 9, lineSpacing: { points: 16 } } }]))
  expect(tops(file)).toEqual([[20, 40], [29, 45]])
  done(file.undo())
  expect(tops(file)).toEqual(before)
  done(file.redo())
  expect(tops(documents.open(done(file.save()), host))).toEqual([[20, 40], [29, 45]])
  expect(tops(isolated)).toEqual(before)
})
it('W04 restores adjacent spacing when removing a forced break after DOCX reimport [cap:DO-04]', () => {
  const file = sample(24), bytes = done(file.exportOffice()).bytes
  const body = child(OfficePackage.open(bytes).xml('word/document.xml'), 'w:body')
  const [a, b] = childrenOf(body, 'w:p').map((p) => child(p, 'w:pPr'))
  expect(child(a, 'w:spacing')?.attributes['w:after']).toBe('480')
  expect(child(b, 'w:spacing')?.attributes).toMatchObject({ 'w:before': '120', 'w:lineRule': 'exact', 'w:line': '400' })
  expect(child(b, 'w:pageBreakBefore')).toBeDefined()
  const other = done(documents.importOffice(bytes, 'Spacing.docx', host))
  expect(tops(other)).toEqual([[20, 40], [26, 46]])
  done(other.edit([{ edit: 'setParagraphStyle', at: second, style: { startOnNewPage: false } }]))
  expect(tops(other)).toEqual([[20, 40, 84, 104]])
  const before = tops(other)
  expect(other.edit([{ edit: 'setParagraphStyle', at: first, style: { spaceAfter: 1 } }, { edit: 'setParagraphStyle', at: second, style: { lineSpacing: { points: 0 } } }])).toHaveProperty('refused', 'invalid')
  expect(tops(other)).toEqual(before)
})
