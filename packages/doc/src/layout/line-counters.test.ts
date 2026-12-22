import { readFile } from 'node:fs/promises'
import { isRefusal, type Refusal } from '@office/core'
import { loadFonts, shelfContext, type Instruction } from '@office/draw'
import { child, element, everyElement, OfficePackage, withChildren, type Element } from '@office/ooxml'
import { expect, it } from 'vitest'
import { documents } from '../public.ts'

const fonts = await loadFonts((name) => readFile(new URL(`../../../draw/fonts/${name}`, import.meta.url)))
const host = { context: shelfContext },
  main = 'word/document.xml'
function done<T>(value: T | Refusal): T {
  if (isRefusal(value)) throw new Error(value.message)
  return value
}
function report() {
  const file = documents.create('Line numbers', host)
  const style = { lineSpacing: { points: 20 }, spaceBefore: 0, spaceAfter: 0, widowControl: false }
  done(
    file.edit([
      {
        edit: 'insertBlocks',
        where: 'end',
        blocks: ['Cover', 'A\vB', 'Aside', 'C', 'D\vE'].map((paragraph) => ({ paragraph, style })),
      },
      {
        edit: 'setSection',
        section: 'all',
        paper: { width: 270, height: 124 },
        margins: { top: 20, bottom: 20, left: 54, right: 20 },
      },
      { edit: 'insertBreak', kind: 'section', where: { before: 'paragraph 2' } },
    ]),
  )
  return file
}
const digits = (items: readonly Instruction[]): string[] =>
  items.flatMap((i) => ('inside' in i ? digits(i.inside) : i.kind === 'glyphs' && /^\d+$/.test(i.text) ? [i.text] : []))
function numbers(file: ReturnType<typeof report>) {
  const pages = done(file.pages(fonts))
  return Array.from({ length: pages.count }, (_, i) => digits(pages.page(i)?.instructions ?? []))
}
it('W04 draws imported section line numbers after pagination without counting a suppressed paragraph [cap:DO-25]', () => {
  const source = report()
  const pack = OfficePackage.open(done(source.exportOffice()).bytes)
  const doc = pack.xml(main)
  if (doc === undefined) throw Error('No document')
  let paragraph = 0
  function add(e: Element): Element {
    if (e.name === 'w:p') paragraph++
    if (e.name === 'w:pPr' && paragraph === 3) return withChildren(e, [...e.children, element('w:suppressLineNumbers')])
    if (e.name === 'w:sectPr' && paragraph === 5)
      return withChildren(e, [
        ...e.children,
        element('w:lnNumType', { 'w:start': 6, 'w:countBy': 1, 'w:restart': 'newSection', 'w:distance': 200 }),
      ])
    return withChildren(
      e,
      e.children.map((c) => (typeof c === 'string' ? c : add(c))),
    )
  }
  pack.setXml(main, add(doc))
  const file = done(documents.importOffice(pack.save(), 'Numbered.docx', host))
  expect(paragraph).toBe(5)
  expect(numbers(file)).toEqual([[], ['7', '8', '9'], ['10', '11']])
  const saved = OfficePackage.open(done(file.exportOffice()).bytes).xml(main)
  if (saved === undefined) throw Error('No saved document')
  expect([...everyElement(saved)].filter((e) => e.name === 'w:lnNumType')).toHaveLength(1)
  expect(child(child(child(saved, 'w:body'), 'w:sectPr'), 'w:lnNumType')?.attributes['w:distance']).toBe('200')
})
