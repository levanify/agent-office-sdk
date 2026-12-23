import { readFile } from 'node:fs/promises'
import { isRefusal, type Refusal } from '@office/core'
import { loadFonts, shelfContext, type Instruction } from '@office/draw'
import { child, everyElement, OfficePackage } from '@office/ooxml'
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

it('W04 recalculates a wrapped annex through page restarts, suppression, undo and DOCX reopen [cap:DO-25]', () => {
  const file = report()
  const section = 'section 2'
  const rule = { step: 1, start: 7, restart: 'section' } as const
  done(
    file.edit([
      { edit: 'setSection', section, lineNumbers: rule },
      { edit: 'setParagraphStyle', at: 'paragraph 3', style: { suppressLineNumbers: true } },
    ]),
  )
  expect(numbers(file)).toEqual([[], ['7', '8', '9'], ['10', '11']])
  done(
    file.edit([
      {
        edit: 'insertBlocks',
        where: { before: 'paragraph 2' },
        blocks: [{ paragraph: 'Front', style: { lineSpacing: { points: 20 }, spaceAfter: 0, spaceBefore: 0 } }],
      },
    ]),
  )
  expect(numbers(file)).toEqual([[], ['7', '8', '9'], ['10', '11', '12']])
  done(file.edit([{ edit: 'setSection', section, lineNumbers: { ...rule, restart: 'page' } }]))
  expect(numbers(file)).toEqual([[], ['7', '8', '9'], ['7', '8', '9']])
  done(file.edit([{ edit: 'setSection', section, lineNumbers: { ...rule, step: 2 } }]))
  expect(numbers(file)).toEqual([[], ['8'], ['10', '12']])
  const bytes = done(file.exportOffice()).bytes
  const copy = done(documents.importOffice(bytes, 'Restart.docx', host))
  expect(numbers(copy)).toEqual(numbers(file))
  const body = child(OfficePackage.open(bytes).xml(main), 'w:body')
  expect(child(child(body, 'w:sectPr'), 'w:lnNumType')?.attributes).toMatchObject({
    'w:start': '6',
    'w:countBy': '2',
    'w:restart': 'newSection',
  })
  if (body === undefined) throw Error('No body')
  expect([...everyElement(body)].filter((e) => e.name === 'w:suppressLineNumbers')).toHaveLength(1)
  expect(
    [...everyElement(body)]
      .filter((e) => e.name === 'w:t')
      .flatMap((e) => e.children)
      .filter((child) => typeof child === 'string')
      .join(''),
  ).not.toMatch(/\d/)
  done(file.undo())
  expect(numbers(file)).toEqual([[], ['7', '8', '9'], ['7', '8', '9']])
  done(file.redo())
  expect(numbers(file)).toEqual(numbers(copy))
  const saved = done(file.save())
  expect(
    file.edit([
      { edit: 'setSection', section: 'all', lineNumbers: null },
      { edit: 'setSection', section, lineNumbers: { ...rule, step: 0 } },
    ]),
  ).toHaveProperty('refused', 'invalid')
  expect(done(file.save())).toEqual(saved)
  done(file.edit([{ edit: 'setSection', section: 'all', lineNumbers: { ...rule, start: 1, restart: 'continuous' } }]))
  expect(numbers(file)).toEqual([['1'], ['2', '3', '4'], ['5', '6', '7']])
  done(file.edit([{ edit: 'setSection', section: 'all', lineNumbers: null }]))
  expect(numbers(file)).toEqual([[], [], []])
})
