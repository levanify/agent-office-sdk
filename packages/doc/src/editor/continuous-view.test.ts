import { readFile } from 'node:fs/promises'
import { isRefusal, type Refusal } from '@office/core'
import { loadFonts, shelfContext, type Instruction } from '@office/draw'
import { expect, it } from 'vitest'
import { documents, openSnapshot } from '../public.ts'
import { deskOf, pointOnPage } from './desk.ts'
import { PageSource } from './page-source.ts'

const fonts = await loadFonts((name) => readFile(new URL(`../../../draw/fonts/${name}`, import.meta.url)))
const host = { context: shelfContext }
function done<T>(value: T | Refusal): T {
  if (isRefusal(value)) throw new Error(value.message)
  return value
}
const words = (items: readonly Instruction[]): string => items.map((i): string => 'inside' in i ? words(i.inside) : i.kind === 'glyphs' ? i.text : '').join('')
function report() {
  const file = documents.create('Continuous', host)
  done(file.edit([
    { edit: 'insertBlocks', where: 'end', blocks: [{ paragraph: 'First' }, { paragraph: 'Alpha beta gamma delta epsilon zeta eta theta iota', text: { font: 'Liberation Mono', size: 12 }, style: { startOnNewPage: true } }] },
    { edit: 'setSection', section: 'all', paper: 'Letter', direction: 'landscape' },
    { edit: 'setHeaderFooter', section: 'all', kind: 'header', pages: 'all', content: [{ paragraph: 'PrintOnly' }] },
  ]))
  return file
}
it('W08 reflows a session to the viewport across a page start and restores the exact print layout [cap:DO-23]', () => {
  const file = report(), before = done(file.save()), bytes = done(file.exportOffice()).bytes
  const doc = openSnapshot(before), view = new PageSource(fonts), peer = new PageSource(fonts), block = doc.blocks[1]?.id
  if (block === undefined) throw new Error('Missing second block')
  const print = view.pages(doc, undefined, 0)
  view.whole()
  expect(print.count).toBe(2)
  expect(print.sizeOf(1)).toEqual({ width: 792, height: 612 })
  const narrow = view.pages(doc, undefined, 0, undefined, 210)
  view.whole()
  expect(narrow.count).toBe(1)
  expect(narrow.sizeOf(0)?.width).toBe(210)
  expect(words(narrow.page(0)?.instructions ?? [])).not.toContain('PrintOnly')
  expect(narrow.linesOn(0).filter((line) => line.block === block).length).toBeGreaterThan(1)
  const wide = view.pages(doc, undefined, 0, undefined, 600)
  view.whole()
  expect(wide.linesOn(0).filter((line) => line.block === block)).toHaveLength(1)
  const caret = wide.caretAt({ block, offset: 4 })
  if (caret === undefined) throw new Error('Missing caret after page start')
  expect(wide.placeAt(caret.page, caret.x, caret.top + caret.height / 2)).toMatchObject({ block, offset: 4 })
  const other = peer.pages(doc, undefined, 0)
  peer.whole()
  expect(other.count).toBe(2)
  expect(done(file.save())).toEqual(before)
  expect(done(file.exportOffice()).bytes).toEqual(bytes)
  const restored = view.pages(doc, undefined, 0)
  view.whole()
  expect(restored.page(1)).toEqual(print.page(1))
  expect(words(restored.page(1)?.instructions ?? [])).toContain('PrintOnly')
})
it('W08 removes the paper gap between continuous drawing slices and targets the first row below the join [cap:DO-23]', () => {
  const desk = deskOf({ sizes: [{ width: 360, height: 1200 }, { width: 360, height: 200 }], zoom: 0.75, sharpness: 1, room: { width: 500, height: 400, x: 0, y: 1100 }, continuous: true })
  const [first, second] = desk.pages
  if (first === undefined || second === undefined) throw new Error('Missing slice')
  expect(second.top).toBe(first.top + first.height)
  expect(pointOnPage(desk, { x: second.left + 1, y: second.top - desk.y + 1 })).toEqual({ page: 1, x: 1, y: 1 })
})
