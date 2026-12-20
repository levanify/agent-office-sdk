import { readFile } from 'node:fs/promises'
import { isRefusal, type Refusal } from '@office/core'
import { loadFonts, shelfContext, type Instruction } from '@office/draw'
import { child, childrenOf, OfficePackage } from '@office/ooxml'
import { expect, it } from 'vitest'
import { documents, type DocumentEdit } from '../public.ts'

const fonts = await loadFonts((name) => readFile(new URL(`../../../draw/fonts/${name}`, import.meta.url)))
function done<T>(result: T | Refusal): T {
  if (isRefusal(result)) throw new Error(result.message)
  return result
}
const host = { context: shelfContext }
const edge = (kind: 'header' | 'footer', pages: 'all' | 'first' | 'even', text: string): DocumentEdit => ({ edit: 'setHeaderFooter', section: 'all', kind, pages, content: [{ paragraph: text }] })
function report() {
  const file = documents.create('Story variants', host)
  done(file.edit([
    { edit: 'insertBlocks', where: 'end', blocks: [{ paragraph: 'A' }, { paragraph: 'B', style: { startOnNewPage: true } }, { paragraph: 'C', style: { startOnNewPage: true } }] },
    { edit: 'setPageNumbers', section: 'section 1', start: 2 },
    edge('footer', 'all', 'OddFoot'), edge('footer', 'even', 'EvenFoot'), edge('header', 'all', 'OddHead'), edge('header', 'even', 'EvenHead'),
  ]))
  return file
}
const words = (items: readonly Instruction[]): string => items.map((i): string => 'inside' in i ? words(i.inside) : i.kind === 'glyphs' ? i.text : '').join('')
function running(file: ReturnType<typeof report>) {
  const pages = done(file.pages(fonts))
  return Array.from({ length: pages.count }, (_, i) => words(pages.page(i)?.instructions ?? []).match(/(?:Odd|Even|First)(?:Foot|Head)/g)?.sort())
}
it('W05 retains the visible even footer when the opening page receives its own running head [cap:DO-21]', () => {
  const file = report(), before = running(file), base = file.revision, other = documents.open(done(file.save()), host)
  expect(before).toEqual([['EvenFoot', 'EvenHead'], ['OddFoot', 'OddHead'], ['EvenFoot', 'EvenHead']])
  done(file.editAt(base, [edge('header', 'first', 'FirstHead')]))
  expect(running(file)).toEqual([['EvenFoot', 'FirstHead'], ['OddFoot', 'OddHead'], ['EvenFoot', 'EvenHead']])
  expect(file.editAt(base, [edge('footer', 'first', 'FirstFoot')])).toHaveProperty('refused', 'changed_since')
  expect(running(other)).toEqual(before)
  done(file.undo())
  expect(running(file)).toEqual(before)
  done(file.redo())
  const bytes = done(file.exportOffice()).bytes, pack = OfficePackage.open(bytes), section = child(child(pack.xml('word/document.xml'), 'w:body'), 'w:sectPr')
  expect(child(section, 'w:titlePg')).toBeDefined()
  expect(child(pack.xml('word/settings.xml'), 'w:evenAndOddHeaders')).toBeDefined()
  const footers = childrenOf(section, 'w:footerReference'), relation = (which: string) => footers.find((e) => e.attributes['w:type'] === which)?.attributes['r:id']
  expect(relation('first')).toBeDefined()
  expect(relation('first')).toBe(relation('even'))
  expect(relation('first')).not.toBe(relation('default'))
  const copy = done(documents.importOffice(bytes, 'First.docx', host))
  expect(running(copy)).toEqual(running(file))
  done(copy.edit([edge('footer', 'first', 'FirstFoot')]))
  expect(running(copy)[0]).toEqual(['FirstFoot', 'FirstHead'])
  expect(running(copy)[2]).toEqual(['EvenFoot', 'EvenHead'])
})
