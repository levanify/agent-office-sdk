import { readFile } from 'node:fs/promises'
import { isRefusal, type Refusal } from '@office/core'
import { loadFonts, shelfContext, type FontBook, type Instruction } from '@office/draw'
import { child, childrenOf, elementsOf, OfficePackage } from '@office/ooxml'
import { beforeAll, expect, it } from 'vitest'
import { documents } from '../public.ts'

let fonts: FontBook
beforeAll(async () => { fonts = await loadFonts((name) => readFile(new URL(`../../../draw/fonts/${name}`, import.meta.url))) })
function done<T>(result: T | Refusal): T {
  if (isRefusal(result)) throw new Error(result.message)
  return result
}
const host = { context: shelfContext }, at = ['paragraph 1', 'paragraph 2']
const left = '#125678', right = '#317623', divider = '#A52641', shade = '#F1FAFF'
const style = {
  fill: shade, lineLeft: { width: 1, colour: left }, lineRight: { width: 2, colour: right },
  lineBetween: { width: 1.5, colour: divider }, lineAbove: { width: 1 }, lineBelow: { width: 1 },
}
function sample() {
  const file = documents.create('Frames', host)
  const spacing = { spaceAfter: 0, spaceBefore: 0, lineSpacing: { points: 20 } }
  done(file.edit([
    { edit: 'insertBlocks', where: 'end', blocks: [{ paragraph: 'A\vB', style: spacing }, { paragraph: 'C\vD', style: spacing }] },
    { edit: 'setSection', section: 'all', paper: { width: 240, height: 240 }, margins: { left: 20, right: 20, top: 20, bottom: 20 } },
  ]))
  return file
}
type Path = Extract<Instruction, { readonly kind: 'path' }>
const paths = (items: readonly Instruction[]): readonly Path[] => items.flatMap((item) => item.kind === 'path' ? [item] : 'inside' in item ? paths(item.inside) : [])
function paint(file: ReturnType<typeof sample>) {
  const pages = done(file.pages(fonts))
  return Array.from({ length: pages.count }, (_, i) => {
    const parts = paths(pages.page(i)?.instructions ?? [])
    const strokes = (colour: string) => parts.filter((part) => part.stroke?.colour === colour).map((part) => [part.path, part.stroke?.width])
    return { left: strokes(left), right: strokes(right), divider: strokes(divider), shaded: parts.filter((part) => part.fill?.kind === 'solid' && part.fill.colour === shade).length }
  })
}
it('W04 draws side strokes and one divider between adjoining shaded paragraphs without spacing [cap:DO-05]', () => {
  const file = sample()
  done(file.edit([{ edit: 'setParagraphStyle', at, style }]))
  const [page] = paint(file)
  expect(page?.left).toHaveLength(4)
  expect(page?.right).toHaveLength(4)
  expect(page?.shaded).toBe(4)
  expect(page?.left[0]).toEqual(['M16 20V45', 1])
  expect(page?.right[0]).toEqual(['M224 20V45', 2])
  expect(page?.divider).toEqual([['M16 65H224', 1.5]])
  const bytes = done(file.exportOffice()).bytes, body = child(OfficePackage.open(bytes).xml('word/document.xml'), 'w:body')
  for (const paragraph of childrenOf(body, 'w:p')) {
    const border = child(child(paragraph, 'w:pPr'), 'w:pBdr')
    if (border === undefined) throw new Error('Missing frame')
    expect(elementsOf(border).map((e) => [e.name, e.attributes['w:sz']])).toEqual([['w:top', '8'], ['w:left', '8'], ['w:bottom', '8'], ['w:right', '16'], ['w:between', '12']])
  }
  expect(paint(done(documents.importOffice(bytes, 'Frames.docx', host)))).toEqual([page])
})
it('W01 changes one paragraph edge without disturbing its fill or opposite edge through undo and redo [cap:DO-05]', () => {
  const file = sample()
  done(file.edit([{ edit: 'setParagraphStyle', at, style }]))
  const before = paint(file), other = documents.open(done(file.save()), host)
  done(file.edit([{ edit: 'setParagraphStyle', at, style: { lineRight: 'none' } }]))
  const changed = paint(file)
  expect(changed[0]?.right).toEqual([])
  expect(changed[0]?.left).toHaveLength(4)
  expect(changed[0]?.shaded).toBe(4)
  expect(changed[0]?.divider).toEqual(before[0]?.divider)
  done(file.undo())
  expect(paint(file)).toEqual(before)
  done(file.redo())
  expect(paint(file)).toEqual(changed)
  expect(paint(other)).toEqual(before)
  done(file.edit([{ edit: 'setParagraphStyle', at, style: { lineRight: null } }]))
  const body = child(OfficePackage.open(done(file.exportOffice()).bytes).xml('word/document.xml'), 'w:body')
  expect(child(child(child(child(body, 'w:p'), 'w:pPr'), 'w:pBdr'), 'w:right')).toBeUndefined()
})
it('W04 continues the shaded edges across pages and rejects an invalid edge atomically [cap:DO-05]', () => {
  const file = sample()
  done(file.edit([{ edit: 'setText', at: 'paragraph 1', text: 'A\vB\vC\vD\vE\vF\vG\vH\vI\vJ\vK\vL' }, { edit: 'setParagraphStyle', at, style }]))
  const pages = paint(file)
  expect(pages).toHaveLength(2)
  for (const page of pages) {
    expect(page.shaded).toBeGreaterThan(0)
    expect(page.left).toHaveLength(page.shaded)
    expect(page.right).toHaveLength(page.shaded)
  }
  expect(pages.flatMap((p) => p.divider)).toHaveLength(1)
  expect(file.edit([{ edit: 'setParagraphStyle', at, style: { fill: null } }, { edit: 'setParagraphStyle', at, style: { lineLeft: { width: -1 } } }])).toHaveProperty('refused', 'invalid')
  expect(paint(file)).toEqual(pages)
})
